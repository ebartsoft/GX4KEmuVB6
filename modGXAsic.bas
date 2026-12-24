Attribute VB_Name = "modGXAsic"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Amstrad AMS40489 ASIC: Gate Array compatibility, CRTC type 3 register file,
' lock state machine, RMR2 banking, 12-bit palette, sprite/scroll/split
' registers, interrupt vectoring and the three-channel DMA sound sequencer.
'//////////////////////////////////////////////////////////////////////////////

Private Const ASIC_SEQ_LEN      As Long = 16
Private Const ASIC_STATE_UNLOCK As Long = &HCD&
Private Const ASIC_RASTER_OFF   As Long = &H2800&
Private Const ASIC_SPLIT_OFF    As Long = &H2801&
Private Const ASIC_SPLITHI_OFF  As Long = &H2802&
Private Const ASIC_SPLITLO_OFF  As Long = &H2803&
Private Const ASIC_SCROLL_OFF   As Long = &H2804&
Private Const ASIC_VECTOR_OFF   As Long = &H2805&
Private Const ASIC_ANALOG_OFF   As Long = &H2808&
Private Const ASIC_DMA_OFF      As Long = &H2C00&
Private Const ASIC_DCSR_OFF     As Long = &H2C0F&
Private Const ASIC_PAL_OFF      As Long = &H2400&

Private mSeq(0 To ASIC_SEQ_LEN - 1) As Long
Private mSeqReady                   As Boolean

'================================================
' EnsureSeq
' ASIC unlock protocol (handled on writes to the CRTC register-select port):
' any non-zero RQ00 byte followed by 00, FF, 77, B3, 51, A8, D4, 62, 39,
' 9C, 46, 2B, 15, 8A, then the STATE byte (0xCD unlocks, anything else
' locks) and an arbitrary ACK byte.  RQ00, STATE and ACK are not fixed, so
' software may send e.g. RQ00=0x01.  A mismatching 00 is re-used as the NUL
' sync byte of the previous non-zero write (this also lets the sequence
' start right after normal CRTC register selects).
'================================================
Private Sub EnsureSeq()
    If mSeqReady Then Exit Sub
    mSeq(0) = &H00&: mSeq(1) = &H00&: mSeq(2) = &HFF&: mSeq(3) = &H77&
    mSeq(4) = &HB3&: mSeq(5) = &H51&: mSeq(6) = &HA8&: mSeq(7) = &HD4&
    mSeq(8) = &H62&: mSeq(9) = &H39&: mSeq(10) = &H9C&: mSeq(11) = &H46&
    mSeq(12) = &H2B&: mSeq(13) = &H15&: mSeq(14) = &H8A&: mSeq(15) = ASIC_STATE_UNLOCK
    mSeqReady = True
End Sub

'================================================
' ClassicRgb
' Decode one of the 32 classic 5-bit Gate Array colour codes into 0x00RRGGBB.
'================================================
Public Function ClassicRgb(ByVal hw As Long) As Long
    Select Case hw And &H1F&
        Case 2: ClassicRgb = &H00FF66
        Case 3: ClassicRgb = &HFFFF66
        Case 4: ClassicRgb = &H000066
        Case 5: ClassicRgb = &HFF0066
        Case 6: ClassicRgb = &H006666
        Case 7: ClassicRgb = &HFF6666
        Case 8: ClassicRgb = &HFF0066
        Case 9: ClassicRgb = &HFFFF66
        Case 10: ClassicRgb = &HFFFF00
        Case 11: ClassicRgb = &HFFFFFF
        Case 12: ClassicRgb = &HFF0000
        Case 13: ClassicRgb = &HFF00FF
        Case 14: ClassicRgb = &HFF6600
        Case 15: ClassicRgb = &HFF66FF
        Case 16: ClassicRgb = &H000066
        Case 17: ClassicRgb = &H00FF66
        Case 18: ClassicRgb = &H00FF00
        Case 19: ClassicRgb = &H00FFFF
        Case 20: ClassicRgb = &H000000
        Case 21: ClassicRgb = &H0000FF
        Case 22: ClassicRgb = &H006600
        Case 23: ClassicRgb = &H0066FF
        Case 24: ClassicRgb = &H660066
        Case 25: ClassicRgb = &H66FF66
        Case 26: ClassicRgb = &H66FF00
        Case 27: ClassicRgb = &H66FFFF
        Case 28: ClassicRgb = &H660000
        Case 29: ClassicRgb = &H6600FF
        Case 30: ClassicRgb = &H666600
        Case 31: ClassicRgb = &H6666FF
        Case Else: ClassicRgb = &H666666
    End Select
End Function

'================================================
' LevelNibble
'================================================
Private Function LevelNibble(ByVal channel As Long) As Long
    Select Case channel And &HFF&
        Case &HFF&: LevelNibble = 15
        Case &H66&: LevelNibble = 6
        Case Else: LevelNibble = 0
    End Select
End Function

'================================================
' ASIC_UpdatePal
' Recompute one 12-bit ASIC palette entry from its two register-page bytes.
'================================================
Public Sub ASIC_UpdatePal(ByVal pen As Long)
    Dim even As Long
    Dim odd  As Long
    Dim r    As Long
    Dim g    As Long
    Dim b    As Long
    If pen < 0 Or pen > 31 Then Exit Sub
    even = gAsicPage(ASIC_PAL_OFF + pen * 2) And &HFF&
    odd = gAsicPage(ASIC_PAL_OFF + pen * 2 + 1) And &HFF&
    r = ((even \ 16) And 15) * 17
    b = (even And 15) * 17
    g = (odd And 15) * 17
    gAsicPalRgb(pen) = r * 65536 + g * 256 + b
End Sub

'================================================
' ASIC_SetClassicInk
' Classic Gate Array FN_COLOUR writes mirror into the ASIC palette RAM.
'================================================
Public Sub ASIC_SetClassicInk(ByVal pen As Long, ByVal hwColour As Long)
    Dim rgb  As Long
    Dim r    As Long
    Dim g    As Long
    Dim b    As Long
    Dim base As Long
    If pen < 0 Or pen > 16 Then Exit Sub
    hwColour = hwColour And &H1F&
    gGaHwColour(pen) = hwColour
    rgb = ClassicRgb(hwColour)
    r = (rgb \ 65536) And &HFF&
    g = (rgb \ 256) And &HFF&
    b = rgb And &HFF&
    base = ASIC_PAL_OFF + pen * 2
    gAsicPage(base) = (LevelNibble(r) * 16) Or LevelNibble(b)
    gAsicPage(base + 1) = LevelNibble(g)
    ASIC_UpdatePal pen
End Sub

'================================================
' ASIC_ResetPalette
'================================================
Public Sub ASIC_ResetPalette()
    Dim pen As Long
    For pen = 0 To 31
        gAsicPage(ASIC_PAL_OFF + pen * 2) = &H66&
        gAsicPage(ASIC_PAL_OFF + pen * 2 + 1) = &H06&
        ASIC_UpdatePal pen
    Next pen
End Sub

'================================================
' ASIC_PokeLockSequence
'================================================
Public Sub ASIC_PokeLockSequence(ByVal val As Long)
    EnsureSeq
    val = val And &HFF&
    If gAsicLockPos = 0 Then
        If val <> 0 Then gAsicLockPos = 1
        Exit Sub
    End If
    If gAsicLockPos < ASIC_SEQ_LEN Then
        If val = mSeq(gAsicLockPos) Then
            gAsicLockPos = gAsicLockPos + 1
            If gAsicLockPos = ASIC_SEQ_LEN Then
                gAsicLocked = False
            End If
        Else
            If gAsicLockPos = ASIC_SEQ_LEN - 1 Then
                gAsicLocked = True
                gAsicPageOn = False
                gAsicCartSlot = 0
            End If
            If val = 0 Then gAsicLockPos = 2 Else gAsicLockPos = 1
        End If
        Exit Sub
    End If
    If val = 0 Then gAsicLockPos = 0 Else gAsicLockPos = 1
End Sub

'================================================
' GX_GateArrayWrite
' Gate Array write (I/O with A15=0, A14=1).  In unlocked mode the %101xxxxx
' prefix is RMR2; otherwise bits 7:6 select pen / ink / mode / RAM config.
'================================================
Public Sub GX_GateArrayWrite(ByVal val As Long)
    Dim f    As Long
    Dim page As Long
    Dim slot As Long
    Dim d4d3 As Long
    val = val And &HFF&
    If (Not gAsicLocked) And ((val And &HE0&) = &HA0&) Then
        d4d3 = (val \ 8) And 3
        page = val And 7
        slot = 0
        If d4d3 = 1 Then slot = 1
        If d4d3 = 2 Then slot = 2
        gAsicCartPage = page
        gAsicCartSlot = slot
        gAsicPageOn = (d4d3 = 3)
        Exit Sub
    End If
    f = (val \ 64) And 3
    Select Case f
        Case 0
            If (val And &H10&) <> 0 Then gGaPen = 16 Else gGaPen = val And &HF&
        Case 1
            ASIC_SetClassicInk gGaPen, val And &H1F&
        Case 2
            gGaPendingMode = val And 3
            gGaLowerRom = ((val And 4) = 0)
            gGaUpperRom = ((val And 8) = 0)
            If (val And &H10&) <> 0 Then
                gGaRasterCount = 0
                gGaIntPending = False
            End If
        Case 3
    End Select
End Sub

'================================================
' GX_RomSelect
'================================================
Public Sub GX_RomSelect(ByVal val As Long)
    Dim page As Long
    val = val And &HFF&
    If val = 7 Then
        page = 3
    ElseIf val >= 128 Then
        page = val And 31
    Else
        page = 1
    End If
    gAsicUpperPage = page
End Sub

'================================================
' GX_CrtcSelect
' CRTC register-select write.  Every byte is snooped by the ASIC lock FSM.
'================================================
Public Sub GX_CrtcSelect(ByVal val As Long)
    val = val And &HFF&
    ASIC_PokeLockSequence val
    gCrtcSel = val And &H1F&
End Sub

'================================================
' GX_CrtcWrite
'================================================
Public Sub GX_CrtcWrite(ByVal val As Long)
    Dim r As Long
    val = val And &HFF&
    r = gCrtcSel
    If r > 15 Then Exit Sub
    Select Case r
        Case 0: gCrtcReg(0) = val
        Case 1: gCrtcReg(1) = val
        Case 2: gCrtcReg(2) = val
        Case 3: gCrtcReg(3) = val
        Case 4: gCrtcReg(4) = val And &H7F&
        Case 5: gCrtcReg(5) = val And &H1F&
        Case 6: gCrtcReg(6) = val And &H7F&
        Case 7: gCrtcReg(7) = val And &H7F&
        Case 8: gCrtcReg(8) = val And &HF3&
        Case 9: gCrtcReg(9) = val And &H1F&
        Case 10: gCrtcReg(10) = val And &H7F&
        Case 11: gCrtcReg(11) = val And &H1F&
        Case 12: gCrtcReg(12) = val And &H3F&
        Case 13: gCrtcReg(13) = val
        Case 14: gCrtcReg(14) = val And &H3F&
        Case 15: gCrtcReg(15) = val
    End Select
End Sub

'================================================
' GX_CrtcReadReg
' Type-3 CRTC register readback repeats R16, R17, status1, status2, R12, R13,
' 0, 0 every eight register numbers.
'================================================
Public Function GX_CrtcReadReg() As Long
    Select Case gCrtcSel And 7
        Case 0: GX_CrtcReadReg = gCrtcReg(16) And &H3F&
        Case 1: GX_CrtcReadReg = gCrtcReg(17) And &HFF&
        Case 2: GX_CrtcReadReg = GX_CrtcStatus1()
        Case 3: GX_CrtcReadReg = GX_CrtcStatus2()
        Case 4: GX_CrtcReadReg = gCrtcReg(12) And &H3F&
        Case 5: GX_CrtcReadReg = gCrtcReg(13) And &HFF&
        Case 6: GX_CrtcReadReg = gCrtcReg(14) And &H3F&
        Case Else: GX_CrtcReadReg = gCrtcReg(15) And &HFF&
    End Select
End Function

'================================================
' GX_CrtcHorizontalNow
' Approximate the live horizontal character counter C0 from the CPU T-state
' within the current scanline.  Used by the ASIC live Status 1/2 comparators.
'================================================
Private Function GX_CrtcHorizontalNow() As Long
    Dim r0 As Long
    Dim c0 As Long
    r0 = gCrtcReg(0) And &HFF&
    If gCrtcLineCharT < 4 Then GX_CrtcHorizontalNow = 0: Exit Function
    c0 = (gZ80Cyc - gCrtcLineStartT) \ gCrtcLineCharT
    If c0 < 0 Then c0 = 0
    If c0 > r0 Then c0 = r0
    GX_CrtcHorizontalNow = c0
End Function

'================================================
' GX_CrtcStatusBit
'================================================
Private Function GX_CrtcStatusBit(ByVal bit As Long, ByVal eventFlag As Boolean, ByVal valueOnEvent As Long) As Long
    Dim v As Long
    If eventFlag Then v = valueOnEvent And 1 Else v = (valueOnEvent And 1) Xor 1
    GX_CrtcStatusBit = v * (2 ^ bit)
End Function

'================================================
' GX_CrtcStatus1
' CRTC type-3 Status 1 (R10) live comparator bits, ACCC 21.3.4.
'================================================
Public Function GX_CrtcStatus1() As Long
    Dim c0        As Long
    Dim r0        As Long
    Dim r1        As Long
    Dim r2        As Long
    Dim hsync     As Long
    Dim r3h       As Long
    Dim s         As Long
    Dim vSw       As Long
    Dim vsElapsed As Long
    Dim ev        As Boolean
    Dim ma        As Long
    Dim nextLsb   As Long
    c0 = GX_CrtcHorizontalNow()
    r0 = gCrtcReg(0) And &HFF&
    r1 = gCrtcReg(1) And &HFF&
    r2 = gCrtcReg(2) And &HFF&
    hsync = gCrtcReg(3) And &HF&
    If hsync = 0 Then hsync = 16
    s = &H40&
    s = s Or GX_CrtcStatusBit(0, c0 = r0, 1)
    s = s Or GX_CrtcStatusBit(1, c0 = (r0 \ 2), 0)
    s = s Or GX_CrtcStatusBit(2, (r0 >= r1) And (c0 = ((r1 - 1) And &HFF&)), 0)
    s = s Or GX_CrtcStatusBit(3, c0 = r2, 0)
    s = s Or GX_CrtcStatusBit(4, c0 = ((r2 + hsync) And &HFF&), 0)
    r3h = (gCrtcReg(3) \ 16) And &HF&
    If r3h > 0 Then
        vSw = r3h
        vsElapsed = vSw - gVSyncLines
        If vsElapsed < 0 Then vsElapsed = 0
        ev = gVSync And (vsElapsed = (r3h - 1))
        s = s Or GX_CrtcStatusBit(5, ev, 0)
    Else
        vSw = 16
        vsElapsed = vSw - gVSyncLines
        If vsElapsed < 0 Then vsElapsed = 0
        ev = gVSync And (vsElapsed < 15)
        s = s Or GX_CrtcStatusBit(5, ev, 1)
    End If
    ma = gCrtcMa And &H3FFF&
    If c0 = r0 Then
        nextLsb = (ma + (gCrtcReg(1) And &HFF&)) And &HFF&
    Else
        nextLsb = (ma + 1) And &HFF&
    End If
    s = s Or GX_CrtcStatusBit(7, nextLsb = 0, 0)
    GX_CrtcStatus1 = s And &HFF&
End Function

'================================================
' GX_CrtcStatus2
' CRTC type-3 Status 2 (R11) live comparator bits, ACCC 21.3.4.
'================================================
Public Function GX_CrtcStatus2() As Long
    Dim c0   As Long
    Dim r0   As Long
    Dim c4   As Long
    Dim r4   As Long
    Dim r5   As Long
    Dim r6   As Long
    Dim r7   As Long
    Dim r9   As Long
    Dim s    As Long
    Dim c9r9 As Boolean
    Dim c0r0 As Boolean
    Dim ev   As Boolean
    c0 = GX_CrtcHorizontalNow()
    r0 = gCrtcReg(0) And &HFF&
    c4 = gCrtcRow And &H7F&
    r4 = gCrtcReg(4) And &H7F&
    r5 = gCrtcReg(5) And &H1F&
    r6 = gCrtcReg(6) And &H7F&
    r7 = gCrtcReg(7) And &H7F&
    r9 = gCrtcReg(9) And &H1F&
    s = 0
    If r5 = 0 Or (gCrtcInAdjust And (c0 = r0) And (((gCrtcRaster + 1) And &H1F&) = r5)) Then s = s Or &H10&
    c9r9 = (gCrtcRaster = r9)
    c0r0 = (c0 = r0)
    ev = (c4 = r4) And c9r9 And c0r0 And (Not gCrtcInAdjust) And (Not gCrtcInterlacePending)
    s = s Or GX_CrtcStatusBit(0, ev, 0)
    ev = (c4 = ((r6 - 1) And &H7F&)) And c9r9 And c0r0
    s = s Or GX_CrtcStatusBit(1, ev, 0)
    ev = (c4 = ((r7 - 1) And &H7F&)) And c9r9 And c0r0
    s = s Or GX_CrtcStatusBit(2, ev, 0)
    If ((gCrtcFieldCount \ 16) And 1) <> 0 Then s = s Or &H8&
    s = s Or GX_CrtcStatusBit(5, c9r9, 0)
    ev = (c9r9 And c0r0) Or ((gCrtcRaster = 0) And (c0 < r0))
    s = s Or GX_CrtcStatusBit(7, ev, 1)
    GX_CrtcStatus2 = s And &HFF&
End Function

'================================================
' GX_CrtcReadStatus
' On the Plus ASIC (CRTC type 3) both &BExx and &BFxx read the selected
' register through the same 8-entry readback window.
'================================================
Public Function GX_CrtcReadStatus() As Long
    GX_CrtcReadStatus = GX_CrtcReadReg()
End Function

'================================================
' ASIC_ComputeDcsr
'================================================
Public Function ASIC_ComputeDcsr() As Long
    Dim c As Long
    Dim v As Long
    For c = 0 To 2
        If gDmaEnabled(c) Then v = v Or (2 ^ c)
        If gDmaIntPending(c) Then v = v Or (16 * (2 ^ c))
    Next c
    If gAsicRasterPending Then v = v Or &H80&
    ASIC_ComputeDcsr = v And &HFF&
End Function

'================================================
' ASIC_UpdateDcsrPage
'================================================
Public Sub ASIC_UpdateDcsrPage()
    gAsicPage(ASIC_DCSR_OFF) = ASIC_ComputeDcsr()
End Sub

'================================================
' ASIC_AnalogValue
'================================================
Public Function ASIC_AnalogValue(ByVal channel As Long) As Long
    Select Case channel And 7
        Case 0
            If gInP2Left And Not gInP2Right Then
                ASIC_AnalogValue = &H0&
            ElseIf gInP2Right And Not gInP2Left Then
                ASIC_AnalogValue = &H3F&
            Else
                ASIC_AnalogValue = &H20&
            End If
        Case 1
            If gInP2Up And Not gInP2Down Then
                ASIC_AnalogValue = &H0&
            ElseIf gInP2Down And Not gInP2Up Then
                ASIC_AnalogValue = &H3F&
            Else
                ASIC_AnalogValue = &H20&
            End If
        Case 2, 3: ASIC_AnalogValue = &H20&
        Case 4, 6: ASIC_AnalogValue = &H3F&
        Case Else: ASIC_AnalogValue = 0
    End Select
End Function

'================================================
' ASIC_Read
' CPU read from the 16 KB ASIC register page (offset 0..3FFF).
'================================================
Public Function ASIC_Read(ByVal off As Long) As Long
    off = off And &H3FFF&
    If off >= ASIC_ANALOG_OFF And off < ASIC_ANALOG_OFF + 8 Then
        ASIC_Read = ASIC_AnalogValue(off - ASIC_ANALOG_OFF)
        Exit Function
    End If
    If off >= ASIC_DMA_OFF And off <= ASIC_DCSR_OFF Then
        ASIC_Read = ASIC_ComputeDcsr()
        Exit Function
    End If
    If off < &H1000& Then
        ASIC_Read = gAsicPage(off) And &HF&
        Exit Function
    End If
    ASIC_Read = gAsicPage(off) And &HFF&
End Function

'================================================
' ASIC_Write
' CPU write to the 16 KB ASIC register page (offset 0..3FFF).
'================================================
Public Sub ASIC_Write(ByVal off As Long, ByVal val As Long)
    Dim c    As Long
    Dim f    As Long
    Dim base As Long
    off = off And &H3FFF&
    val = val And &HFF&
    If off >= ASIC_ANALOG_OFF And off < ASIC_ANALOG_OFF + 8 Then Exit Sub
    If off < &H1000& Then
        gAsicPage(off) = val And &HF&
        Exit Sub
    End If
    If off >= ASIC_PAL_OFF And off < ASIC_PAL_OFF + 64 Then
        gAsicPage(off) = val
        ASIC_UpdatePal (off - ASIC_PAL_OFF) \ 2
        Exit Sub
    End If
    If off >= ASIC_DMA_OFF And off <= ASIC_DCSR_OFF Then
        If off = ASIC_DCSR_OFF Then
            For c = 0 To 2
                gDmaEnabled(c) = ((val And (2 ^ c)) <> 0)
                If (val And (16 * (2 ^ c))) <> 0 Then gDmaIntPending(c) = False
            Next c
            If (val And &H80&) <> 0 Then gAsicRasterPending = False
            If Not gGaIntPending Then
                If Not (gAsicRasterPending Or gDmaIntPending(0) Or gDmaIntPending(1) Or gDmaIntPending(2)) Then
                    gZ80IntPending = False
                End If
            End If
            ASIC_UpdateDcsrPage
            Exit Sub
        End If
        If off < ASIC_DCSR_OFF Then
            c = (off - ASIC_DMA_OFF) \ 4
            f = off And 3
            If c > 2 Then
                gAsicPage(off) = val
                Exit Sub
            End If
            Select Case f
                Case 0
                    val = val And &HFE&
                    gDmaAddr(c) = (gDmaAddr(c) And &HFF00&) Or val
                    gAsicPage(off) = val
                Case 1
                    gDmaAddr(c) = (gDmaAddr(c) And &H00FF&) Or (val * 256)
                    gAsicPage(off) = val
                Case 2
                    gDmaPrescaler(c) = val
                    gAsicPage(off) = val
                Case Else
                    gAsicPage(off) = val
            End Select
            Exit Sub
        End If
    End If
    gAsicPage(off) = val
    Select Case off
        Case ASIC_RASTER_OFF
            gAsicRasterLine = val
        Case ASIC_SPLIT_OFF
            gAsicSplitLine = val
        Case ASIC_SPLITHI_OFF
            gAsicSplitAddr = (gAsicSplitAddr And &H00FF&) Or ((val And &H3F&) * 256)
        Case ASIC_SPLITLO_OFF
            gAsicSplitAddr = (gAsicSplitAddr And &H3F00&) Or val
        Case ASIC_SCROLL_OFF
            gAsicHScroll = val And &HF&
            gAsicVScroll = (val \ 16) And 7
            gAsicExtendBorder = ((val And &H80&) <> 0)
        Case ASIC_VECTOR_OFF
            gAsicIntVector = val And &HF8&
            gAsicIntAutoClear = ((val And 1) = 0)
    End Select
End Sub

'================================================
' ASIC_DmaCycle
' Execute one 16-bit DMA instruction for every enabled channel.  Called once
' per HSYNC after the line has been rendered.
'================================================
Public Sub ASIC_DmaCycle()
    Dim c       As Long
    Dim addr    As Long
    Dim iw      As Long
    Dim opClass As Long
    Dim cnt     As Long
    Dim reg     As Long
    Dim r       As Long
    Dim a       As Long
    Dim mirror  As Long
    If gAsicLocked Then Exit Sub
    If Not (gDmaEnabled(0) Or gDmaEnabled(1) Or gDmaEnabled(2)) Then Exit Sub
    For c = 0 To 2
        If gDmaEnabled(c) Then
            If gDmaPause(c) > 0 Then
                gDmaPause(c) = gDmaPause(c) - 1
            Else
                addr = gDmaAddr(c) And &HFFFF&
                iw = gRam(addr) Or (gRam((addr + 1) And &HFFFF&) * 256)
                gDmaAddr(c) = (addr + 2) And &HFFFF&
                gFrameDmaOps = gFrameDmaOps + 1
                opClass = (iw \ 4096) And &HF&
                Select Case opClass
                    Case 0
                        reg = (iw \ 256) And &HF&
                        AY_WriteReg reg, iw And &HFF&
                    Case 1
                        cnt = (iw And &HFFF&) * (gDmaPrescaler(c) + 1)
                        gDmaPause(c) = cnt
                    Case 2
                        gDmaLoops(c) = iw And &HFFF&
                        gDmaLoopAddr(c) = gDmaAddr(c)
                    Case 4
                        If (iw And 1) <> 0 Then
                            If gDmaLoops(c) > 0 Then
                                gDmaLoops(c) = gDmaLoops(c) - 1
                                gDmaAddr(c) = gDmaLoopAddr(c) And &HFFFF&
                            End If
                        End If
                        If (iw And &H10&) <> 0 Then
                            If Not gDmaIntPending(c) Then
                                gDmaIntPending(c) = True
                                gZ80IntPending = True
                            End If
                        End If
                        If (iw And &H20&) <> 0 Then gDmaEnabled(c) = False
                    Case Else
                End Select
                mirror = ASIC_DMA_OFF + c * 4
                gAsicPage(mirror) = gDmaAddr(c) And &HFF&
                gAsicPage(mirror + 1) = (gDmaAddr(c) \ 256) And &HFF&
            End If
        End If
    Next c
    ASIC_UpdateDcsrPage
End Sub

'================================================
' GX_HsyncTick
' One HSYNC edge: latch the screen mode, advance the classic 52-line interrupt
' counter, check the programmable raster line, run DMA and advance the
' frame-relative line counter.  lineIndex is 0-based from frame start.
'================================================
Public Sub GX_HsyncTick(ByVal lineIndex As Long)
    gGaMode = gGaPendingMode And 3
    gGaRasterCount = gGaRasterCount + 1
    If gGaRasterCount >= 52 Then
        gGaRasterCount = 0
        If gAsicLocked Or gAsicRasterLine = 0 Then
            gGaIntPending = True
            gZ80IntPending = True
        End If
    End If
    If (Not gAsicLocked) And gAsicRasterLine <> 0 And lineIndex = gAsicRasterLine Then
        gAsicRasterPending = True
        gGaRasterCount = gGaRasterCount And (Not &H20&)
        gZ80IntPending = True
        ASIC_UpdateDcsrPage
    End If
    If gVSyncCountdown > 0 Then
        gVSyncCountdown = gVSyncCountdown - 1
        If gVSyncCountdown = 0 Then
            If gGaRasterCount >= 32 Then
                If gAsicLocked Or gAsicRasterLine = 0 Then
                    gGaIntPending = True
                    gZ80IntPending = True
                End If
            End If
            gGaRasterCount = 0
        End If
    End If
    If Not gAsicLocked Then ASIC_DmaCycle
    gAsicFrameLine = lineIndex + 1
End Sub

'================================================
' GX_IntAck
' Interrupt acknowledge: return the vector byte and resolve the highest
' priority pending source.  Priority: raster(6), DMA2(0), DMA1(2), DMA0(4).
' gAsicIntAutoClear comes from bit 0 of the &6805 vector register.
'================================================
Public Function GX_IntAck(ByVal im As Long) As Long
    Dim base    As Long
    Dim vec     As Long
    Dim i       As Long
    Dim more    As Boolean
    Dim autoAck As Boolean
    If gAsicLocked Then
        gGaIntPending = False
        GX_IntAck = &HFF&
        Exit Function
    End If
    base = gAsicIntVector And &HF8&
    vec = base
    autoAck = (im = 2) And gAsicIntAutoClear
    If gAsicRasterPending Then
        vec = base Or 6
        If im = 2 Then gAsicRasterPending = False
    ElseIf gDmaIntPending(2) Then
        vec = base Or 0
        If autoAck Then gDmaIntPending(2) = False
    ElseIf gDmaIntPending(1) Then
        vec = base Or 2
        If autoAck Then gDmaIntPending(1) = False
    ElseIf gDmaIntPending(0) Then
        vec = base Or 4
        If autoAck Then gDmaIntPending(0) = False
    ElseIf gGaIntPending Then
        gGaIntPending = False
    End If
    If im = 2 Then
        If gGaIntPending Then more = True
        If gAsicRasterPending Then more = True
        For i = 0 To 2
            If gDmaIntPending(i) Then more = True
        Next i
        gZ80IntPending = more
    Else
        gZ80IntPending = False
    End If
    ASIC_UpdateDcsrPage
    GX_IntAck = vec And &HFF&
End Function
