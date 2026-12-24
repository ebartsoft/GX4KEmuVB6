Attribute VB_Name = "modGXMachine"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' GX4000 machine: 64 KB RAM and cartridge bus, 8255 PPI / AY register bus,
' I/O port decode, reset and scanline frame scheduler.
'//////////////////////////////////////////////////////////////////////////////

'================================================
' GX_InitTables
'================================================
Public Sub GX_InitTables()
    If gTablesReady Then Exit Sub
    Z80_InitTables
    GX_VideoInitTables
End Sub

'================================================
' GX_ResetMachine
'================================================
Public Sub GX_ResetMachine()
    Dim i As Long
    GX_InitTables
    For i = 0 To 65535: gRam(i) = 0: Next i
    gCrtcReg(0) = 63: gCrtcReg(1) = 40: gCrtcReg(2) = 46: gCrtcReg(3) = &H8E&
    gCrtcReg(4) = 38: gCrtcReg(5) = 0: gCrtcReg(6) = 25: gCrtcReg(7) = 30
    gCrtcReg(8) = 0: gCrtcReg(9) = 7: gCrtcReg(10) = 0: gCrtcReg(11) = 0
    gCrtcReg(12) = &H30&: gCrtcReg(13) = 0: gCrtcReg(14) = 0: gCrtcReg(15) = 0
    gCrtcReg(16) = 0: gCrtcReg(17) = 0
    gCrtcSel = 0
    gCrtcRow = 0: gCrtcRaster = 0: gCrtcMa = &H3000&: gCrtcSlCount = 0
    gVSync = False: gVSyncCountdown = 0: gVSyncLines = 0: gCrtcFrameLine = 0
    gCrtcVDisplay = True
    gCrtcInAdjust = False: gCrtcAdjustRemain = 0
    gCrtcInterlacePending = False: gCrtcInterlaceField = 0: gCrtcFieldCount = 0
    gCrtcLineStartT = 0: gCrtcLineCharT = 4
    gGaMode = 1: gGaPendingMode = 1: gGaPen = 0
    For i = 0 To 16: gGaHwColour(i) = 0: Next i
    gGaLowerRom = True: gGaUpperRom = True
    gGaRasterCount = 0: gGaIntPending = False
    gAsicLocked = True: gAsicLockPos = 0: gAsicPageOn = False
    For i = 0 To 16383: gAsicPage(i) = 0: Next i
    gAsicCartPage = 0: gAsicCartSlot = 0: gAsicUpperPage = 1
    gAsicRasterLine = 0: gAsicRasterPending = False
    gAsicSplitLine = 0: gAsicSplitAddr = 0: gAsicSplitBase = 0
    gAsicHScroll = 0: gAsicVScroll = 0: gAsicExtendBorder = False
    gAsicIntVector = &HF8&: gAsicIntAutoClear = False
    gAsicFrameLine = 0
    ASIC_ResetPalette
    For i = 0 To 2
        gDmaAddr(i) = 0: gDmaPrescaler(i) = 0
        gDmaEnabled(i) = False: gDmaIntPending(i) = False
        gDmaPause(i) = 0: gDmaLoops(i) = 0: gDmaLoopAddr(i) = 0
    Next i
    ASIC_UpdateDcsrPage
    gPpiPortA = 0: gPpiPortB = 0: gPpiPortC = 0
    gPpiControl = &H9B&: gKeyRow = 0
    AY_Reset
    gZ80IntPending = False
    gZ80NmiPending = False
    Z80_Reset
    gFrameOriginT = 0
    gFrameCount = 0
    gFrameCycles = GX_STD_FRAME_T
    gFrameLines = GX_STD_LINES
    gFrameLineCycles = 256
    gFrameDmaOps = 0
    gFrameReady = False
    gDisplayW = GX_FB_W
    gDisplayH = GX_FB_H
    gPresentCropX = 0
    gPresentCropY = 0
    gPresentCropW = GX_FB_W
    gPresentCropH = GX_FB_H
    GX_VideoBeginFrame
End Sub

'================================================
' GX_CartReadPage
'================================================
Public Function GX_CartReadPage(ByVal page As Long, ByVal off As Long) As Long
    page = page And 31
    If Not gCartLoaded Then
        GX_CartReadPage = &HFF&
    ElseIf Not gCartPresent(page) Then
        GX_CartReadPage = &HFF&
    Else
        GX_CartReadPage = gCart(page * GX_CART_PAGE + (off And &H3FFF&)) And &HFF&
    End If
End Function

' ---------------------------------------------------------------------------
' Z80 memory bus
' ---------------------------------------------------------------------------

'================================================
' GX_MemRead8
'================================================
Public Function GX_MemRead8(ByVal addr As Long) As Long
    Dim slot As Long
    Dim off  As Long
    addr = addr And &HFFFF&
    If gCpuTestMode Then
        GX_MemRead8 = gTestMem(addr) And &HFF&
        Exit Function
    End If
    slot = addr \ GX_CART_PAGE
    off = addr And &H3FFF&
    If gAsicPageOn And slot = 1 Then
        GX_MemRead8 = ASIC_Read(off)
        Exit Function
    End If
    If gGaUpperRom And slot = 3 Then
        GX_MemRead8 = GX_CartReadPage(gAsicUpperPage, off)
        Exit Function
    End If
    If gGaLowerRom And slot = gAsicCartSlot Then
        GX_MemRead8 = GX_CartReadPage(gAsicCartPage, off)
        Exit Function
    End If
    GX_MemRead8 = gRam(addr) And &HFF&
End Function

'================================================
' GX_MemWrite8
'================================================
Public Sub GX_MemWrite8(ByVal addr As Long, ByVal val As Long)
    Dim slot As Long
    Dim off  As Long
    addr = addr And &HFFFF&
    val = val And &HFF&
    If gCpuTestMode Then
        gTestMem(addr) = val
        Exit Sub
    End If
    slot = addr \ GX_CART_PAGE
    off = addr And &H3FFF&
    If gAsicPageOn And slot = 1 Then
        ASIC_Write off, val
        Exit Sub
    End If
    gRam(addr) = val
End Sub

' ---------------------------------------------------------------------------
' 8255 PPI and AY bus
' ---------------------------------------------------------------------------

'================================================
' PPI_StrobeAy
'================================================
Private Sub PPI_StrobeAy()
    Dim f As Long
    f = (gPpiPortC \ 64) And 3
    If f = 3 Then
        AY_SelectReg gPpiPortA
    ElseIf f = 2 Then
        AY_WriteReg gAySel, gPpiPortA
    End If
End Sub

'================================================
' PPI_ReadPortA
'================================================
Private Function PPI_ReadPortA() As Long
    Dim f As Long
    If (gPpiControl And &H10&) = 0 Then
        PPI_ReadPortA = gPpiPortA And &HFF&
        Exit Function
    End If
    f = (gPpiPortC \ 64) And 3
    If f <> 1 Then
        PPI_ReadPortA = &HFF&
        Exit Function
    End If
    If gAySel = 14 And (gAyReg(7) And &H40&) = 0 Then
        PPI_ReadPortA = GX_KeyRow(gKeyRow)
    Else
        PPI_ReadPortA = AY_ReadReg(gAySel)
    End If
End Function

'================================================
' PPI_WriteA
'================================================
Private Sub PPI_WriteA(ByVal val As Long)
    gPpiPortA = val And &HFF&
    PPI_StrobeAy
End Sub

'================================================
' PPI_WriteC
'================================================
Private Sub PPI_WriteC(ByVal val As Long)
    gPpiPortC = val And &HFF&
    gKeyRow = gPpiPortC And &HF&
    PPI_StrobeAy
End Sub

'================================================
' PPI_WriteControl
'================================================
Private Sub PPI_WriteControl(ByVal val As Long)
    Dim bit  As Long
    Dim mask As Long
    val = val And &HFF&
    If (val And &H80&) <> 0 Then
        gPpiControl = val
    Else
        bit = (val \ 2) And 7
        mask = 2 ^ bit
        If (val And 1) <> 0 Then gPpiPortC = gPpiPortC Or mask Else gPpiPortC = gPpiPortC And (Not mask)
        gKeyRow = gPpiPortC And &HF&
        PPI_StrobeAy
    End If
End Sub

' ---------------------------------------------------------------------------
' Z80 I/O bus.  Decode is by address line, not just the low byte, so all
' 16 address bits are passed by the CPU core.
' ---------------------------------------------------------------------------

'================================================
' GX_IoRead8
'================================================
Public Function GX_IoRead8(ByVal port As Long) As Long
    Dim hi  As Long
    Dim fn  As Long
    Dim sel As Long
    port = port And &HFFFF&
    If gCpuTestMode Then
        GX_IoRead8 = (port Xor &H5A5A&) And &HFF&
        Exit Function
    End If
    hi = (port \ 256) And &HFF&
    If (port And &HC000&) = &H4000& Then
        GX_GateArrayWrite &HFF&
    End If
    If (port And &H4000&) = 0 Then
        fn = hi And 3
        If fn = 0 Then GX_CrtcSelect &HFF&
        If fn = 1 Then GX_CrtcWrite &HFF&
    End If
    If (port And &H4000&) = 0 Then
        fn = hi And 3
        If fn = 2 Then
            GX_IoRead8 = GX_CrtcReadStatus()
            Exit Function
        ElseIf fn = 3 Then
            GX_IoRead8 = GX_CrtcReadReg()
            Exit Function
        End If
    End If
    If (port And &H0800&) = 0 Then
        sel = hi And 3
        Select Case sel
            Case 0
                GX_IoRead8 = PPI_ReadPortA()
                Exit Function
            Case 1
                If gVSync Then GX_IoRead8 = &HFF& Else GX_IoRead8 = &HFE&
                Exit Function
            Case 2
                GX_IoRead8 = gPpiPortC And &HFF&
                Exit Function
            Case Else
                GX_IoRead8 = &HFF&
                Exit Function
        End Select
    End If
    GX_IoRead8 = &HFF&
End Function

'================================================
' GX_IoWrite8
'================================================
Public Sub GX_IoWrite8(ByVal port As Long, ByVal val As Long)
    Dim hi  As Long
    Dim fn  As Long
    Dim sel As Long
    port = port And &HFFFF&
    val = val And &HFF&
    If gCpuTestMode Then Exit Sub
    hi = (port \ 256) And &HFF&
    If (port And &HC000&) = &H4000& Then GX_GateArrayWrite val
    If (port And &H4000&) = 0 Then
        fn = hi And 3
        If fn = 0 Then
            GX_CrtcSelect val
        ElseIf fn = 1 Then
            GX_CrtcWrite val
        End If
    End If
    If (port And &H2000&) = 0 Then GX_RomSelect val
    If (port And &H0800&) = 0 Then
        sel = hi And 3
        Select Case sel
            Case 0: PPI_WriteA val
            Case 1: gPpiPortB = val
            Case 2: PPI_WriteC val
            Case 3: PPI_WriteControl val
        End Select
    End If
End Sub

' ---------------------------------------------------------------------------
' Frame scheduler
' ---------------------------------------------------------------------------
' CRTC type-3 frame geometry helpers.  Display mode 3 (R8 bits1:0 = 3) is
' interlace video mode: C9 steps by 2 from the field parity, while R9 itself
' is not halved.  Modes 1 and 3 add one interlace adjustment line on even
' fields after any R5 additional lines.

'================================================
' GX_CrtcBaseRaster
'================================================
Private Function GX_CrtcBaseRaster() As Long
    If (gCrtcReg(8) And 3) = 3 Then
        GX_CrtcBaseRaster = gCrtcInterlaceField And 1
    Else
        GX_CrtcBaseRaster = 0
    End If
End Function

'================================================
' GX_CrtcRowLinesNow
'================================================
Private Function GX_CrtcRowLinesNow() As Long
    Dim r9   As Long
    Dim mode As Long
    Dim r    As Long
    Dim n    As Long
    r9 = gCrtcReg(9) And &H1F&
    mode = gCrtcReg(8) And 3
    If mode = 3 Then
        r = GX_CrtcBaseRaster()
        Do
            r = (r + 2) And &H1F&
            n = n + 1
            If r > r9 Or n >= 32 Then Exit Do
        Loop
        GX_CrtcRowLinesNow = n
    Else
        GX_CrtcRowLinesNow = r9 + 1
    End If
End Function

'================================================
' GX_CrtcNeedsInterlaceLine
'================================================
Private Function GX_CrtcNeedsInterlaceLine() As Boolean
    GX_CrtcNeedsInterlaceLine = (((gCrtcReg(8) And 3) And 1) <> 0) And ((gCrtcInterlaceField And 1) = 0)
End Function

'================================================
' GX_CrtcStartNewFrame
'================================================
Private Sub GX_CrtcStartNewFrame(ByRef natMa As Long, ByRef splitActive As Boolean)
    gCrtcInterlaceField = (gCrtcInterlaceField And 1) Xor 1
    gCrtcFieldCount = gCrtcFieldCount + 1
    gCrtcRow = 0
    gCrtcRaster = GX_CrtcBaseRaster()
    gCrtcInAdjust = False
    gCrtcAdjustRemain = 0
    gCrtcInterlacePending = False
    gCrtcFrameLine = 0
    natMa = ((gCrtcReg(12) And &H3F&) * 256 + (gCrtcReg(13) And &HFF&)) And &H3FFF&
    gCrtcVDisplay = ((gCrtcReg(6) And &H7F&) <> 0)
    splitActive = False
    gAsicSplitBase = 0
End Sub

'================================================
' GX_RunFrame
'================================================
Public Sub GX_RunFrame()
    Dim physLine     As Long
    Dim guard        As Long
    Dim charH        As Long
    Dim rows         As Long
    Dim vta          As Long
    Dim nominalLines As Long
    Dim lineT        As Long
    Dim totalT       As Long
    Dim frameStartT  As Long
    Dim targetT      As Long
    Dim r1           As Long
    Dim r6           As Long
    Dim r7           As Long
    Dim vswLines     As Long
    Dim r8           As Long
    Dim displayTop   As Long
    Dim natMa        As Long
    Dim maRow        As Long
    Dim splitActive  As Boolean
    Dim vDisplay     As Boolean
    Dim physLines    As Long
    Dim newRaster    As Long
    Dim r9Now        As Long
    Dim stepRaster   As Long
    Dim rowsNow      As Long
    Dim r1Now        As Long
    Dim r5Now        As Long
    Dim ruptureMode  As Boolean
    Dim vSyncOnset   As Boolean
    Dim vDispLine    As Boolean
    Dim frameEnded   As Boolean
    GX_InitTables
    GX_VideoBeginFrame
    gFrameDmaOps = 0
    charH = GX_CrtcRowLinesNow()
    rows = (gCrtcReg(4) And &H7F&) + 1
    vta = gCrtcReg(5) And &H1F&
    nominalLines = rows * charH + vta
    If GX_CrtcNeedsInterlaceLine() Then nominalLines = nominalLines + 1
    ruptureMode = (nominalLines < 280)
    If ruptureMode Then
        physLines = 4096
        displayTop = -35
    Else
        physLines = 4096
        displayTop = GX_DisplayOriginY()
    End If
    If gCrtcFrameLine <= 0 Then
        gCrtcFrameLine = 0
        gCrtcRow = 0
        gCrtcRaster = GX_CrtcBaseRaster()
        gCrtcInAdjust = False
        gCrtcAdjustRemain = 0
        gCrtcInterlacePending = False
        natMa = ((gCrtcReg(12) And &H3F&) * 256 + (gCrtcReg(13) And &HFF&)) And &H3FFF&
        gCrtcMa = natMa
    Else
        natMa = gCrtcMa And &H3FFF&
    End If
    gAsicSplitBase = 0
    splitActive = False
    gAsicFrameLine = 0
    gCrtcSlCount = 0
    frameStartT = gFrameOriginT
    targetT = frameStartT
    totalT = 0
    physLine = 0
    lineT = 256
    Do
        lineT = ((gCrtcReg(0) And &HFF&) + 1) * 4
        If lineT < 32 Then lineT = 32
        If lineT > 1024 Then lineT = 1024
        r7 = gCrtcReg(7) And &H7F&
        vSyncOnset = (gCrtcRaster = GX_CrtcBaseRaster() And gCrtcRow = r7 And gVSyncLines = 0 And (Not gCrtcInAdjust) And (Not gCrtcInterlacePending))
        If ruptureMode Then
            If physLine > 0 And vSyncOnset Then Exit Do
            If physLine >= physLines Then Exit Do
        Else
            If physLine >= physLines Then Exit Do
        End If
        targetT = targetT + lineT
        totalT = totalT + lineT
        gCrtcLineStartT = targetT - lineT
        gCrtcLineCharT = lineT \ ((gCrtcReg(0) And &HFF&) + 1)
        If gCrtcLineCharT < 4 Then gCrtcLineCharT = 4
        If vSyncOnset Then
            vswLines = (gCrtcReg(3) \ 16) And &HF&
            If vswLines = 0 Then vswLines = 16
            gVSyncLines = vswLines
            gVSyncCountdown = 2
        End If
        gVSync = (gVSyncLines > 0)
        r6 = gCrtcReg(6) And &H7F&
        rowsNow = (gCrtcReg(4) And &H7F&) + 1
        r8 = gCrtcReg(8)
        If r6 = 0 And Not ruptureMode Then gCrtcVDisplay = False
        vDispLine = gCrtcVDisplay And (((gCrtcRow < r6) Or (ruptureMode And r6 = 0))) And (gCrtcRow < rowsNow)
        If gCrtcInAdjust Or gCrtcInterlacePending Then vDispLine = False
        If ((r8 \ 16) And 3) = 3 Then vDispLine = False
        guard = 0
        Do While gZ80Cyc < targetT
            Z80_Step
            guard = guard + 1
            If guard >= 200000 Then Exit Do
        Loop
        If (Not gAsicLocked) And gAsicSplitLine > 0 And physLine > gAsicSplitLine Then
            If Not splitActive Then
                If physLine = gAsicSplitLine + 1 Then
                    gAsicSplitBase = natMa
                    splitActive = True
                End If
            End If
        End If
        If splitActive Then
            maRow = (gAsicSplitAddr + natMa - gAsicSplitBase) And &H3FFF&
        Else
            maRow = natMa
        End If
        vDisplay = vDispLine
        If displayTop + physLine >= 0 And displayTop + physLine < GX_FB_H Then
            GX_RenderScanline displayTop + physLine, maRow, gCrtcRaster, vDisplay, splitActive
        End If
        GX_HsyncTick physLine
        AY_AdvanceCpuCycles lineT
        r1Now = gCrtcReg(1) And &HFF&
        r9Now = gCrtcReg(9) And &H1F&
        r5Now = gCrtcReg(5) And &H1F&
        frameEnded = False
        If gCrtcInterlacePending Then
            gCrtcRaster = 0
            frameEnded = True
        ElseIf gCrtcInAdjust Then
            gCrtcRaster = (gCrtcRaster + 1) And &H1F&
            gCrtcAdjustRemain = gCrtcAdjustRemain - 1
            If gCrtcAdjustRemain <= 0 Then
                If GX_CrtcNeedsInterlaceLine() Then
                    gCrtcInterlacePending = True
                    gCrtcRaster = 0
                Else
                    frameEnded = True
                End If
            End If
        Else
            stepRaster = 1
            If (gCrtcReg(8) And 3) = 3 Then stepRaster = 2
            newRaster = (gCrtcRaster + stepRaster) And &H1F&
            If newRaster > r9Now Then
                If gCrtcRow = (gCrtcReg(4) And &H7F&) Then
                    If r5Now > 0 Then
                        gCrtcInAdjust = True
                        gCrtcAdjustRemain = r5Now
                        gCrtcRaster = 0
                    ElseIf GX_CrtcNeedsInterlaceLine() Then
                        gCrtcInterlacePending = True
                        gCrtcRaster = 0
                    Else
                        frameEnded = True
                    End If
                Else
                    gCrtcRow = (gCrtcRow + 1) And &H7F&
                    natMa = (natMa + r1Now) And &H3FFF&
                    gCrtcRaster = GX_CrtcBaseRaster()
                End If
            Else
                gCrtcRaster = newRaster
            End If
        End If
        gCrtcFrameLine = gCrtcFrameLine + 1
        If frameEnded Then GX_CrtcStartNewFrame natMa, splitActive
        gCrtcMa = natMa
        gCrtcSlCount = gCrtcSlCount + 1
        If gVSyncLines > 0 Then gVSyncLines = gVSyncLines - 1
        physLine = physLine + 1
        If (Not ruptureMode) And frameEnded Then Exit Do
    Loop
    GX_VideoEndFrame
    gFrameOriginT = frameStartT + totalT
    gFrameCycles = totalT
    gFrameLines = physLine
    gFrameLineCycles = lineT
    gFrameCount = gFrameCount + 1
    gFrameReady = True
End Sub

'================================================
' GX_RunCpuSteps
' Run the CPU alone for a number of T-states (headless CPU trace modes).
'================================================
Public Sub GX_RunCpuSteps(ByVal maxSteps As Long)
    Dim i As Long
    For i = 1 To maxSteps
        Z80_Step
    Next i
End Sub
