Attribute VB_Name = "modGXHeadless"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Headless test and diagnostic driver for GX4KEmuVB6.  Links the same core
' modules as the GUI build and writes a key=value report plus optional PPM,
' WAV, RAM dump and save-state files.
'//////////////////////////////////////////////////////////////////////////////

Private Const MAX_PRESS As Long = 64

Private mPressFrame(0 To MAX_PRESS - 1) As Long
Private mPressMask(0 To MAX_PRESS - 1)  As Long
Private mPressLen(0 To MAX_PRESS - 1)   As Long
Private mPressCount                     As Long
Private mStatusPath                     As String
Private mPpmPath                        As String
Private mWavPath                        As String
Private mRamPath                        As String
Private mRomPath                        As String
Private mStatePath                      As String
Private mOraclePath                     As String
Private mTraceSteps                     As Long
Private mUiTestDir                      As String
Private mFrames                         As Long
Private mStatetest                      As Boolean
Private mPortSwapMode                   As Long

'================================================
' Main
'================================================
Public Sub Main()
    Dim toks()      As String
    Dim i           As Long
    Dim a           As String
    Dim p           As Long
    Dim n           As String
    Dim v           As Long
    Dim errTxt      As String
    Dim t0          As Long
    Dim elapsed     As Long
    Dim frameHash   As Long
    Dim nonBlack    As Long
    Dim peak        As Long
    Dim audioFrames As Long
    Dim stateCrc    As Long
    Dim haveState   As Boolean
    Dim runErr      As String
    On Error GoTo RunFail
    mPressCount = 0
    mFrames = 1
    mStatetest = False
    mPortSwapMode = 0
    mStatusPath = ""
    mPpmPath = ""
    mWavPath = ""
    mRamPath = ""
    mRomPath = ""
    mStatePath = ""
    mOraclePath = ""
    mTraceSteps = 100000
    mUiTestDir = ""
    gUseAudio = False
    gMuted = False
    gMasterVolume = 100
    gGamepadEnabled = False
    gBilinearFilter = False
    gUiHudEnabled = False
    toks = SplitCmd(Command$)
    For i = 0 To UBound(toks)
        a = toks(i)
        If Len(a) > 0 Then
            If Left$(a, 1) = "/" Or Left$(a, 1) = "-" Then
                p = InStr(1, a, ":", vbTextCompare)
                If p > 0 Then
                    n = LCase$(Mid$(a, 2, p - 2))
                    v = 0
                    Select Case n
                        Case "frames": v = CLng(Val(Mid$(a, p + 1))): mFrames = v
                        Case "out", "status": mStatusPath = Mid$(a, p + 1)
                        Case "ppm": mPpmPath = Mid$(a, p + 1)
                        Case "wav": mWavPath = Mid$(a, p + 1)
                        Case "ramdump": mRamPath = Mid$(a, p + 1)
                        Case "savestate": mStatePath = Mid$(a, p + 1)
                        Case "oracletrace": mOraclePath = Mid$(a, p + 1)
                        Case "uitest": mUiTestDir = Mid$(a, p + 1)
                        Case "steps": mTraceSteps = CLng(Val(Mid$(a, p + 1)))
                        Case "press": ParsePress Mid$(a, p + 1)
                        Case "portswap": ParsePortSwap Mid$(a, p + 1)
                    End Select
                Else
                    n = LCase$(Mid$(a, 2))
                    If n = "statetest" Then mStatetest = True
                End If
            ElseIf Len(mRomPath) = 0 Then
                mRomPath = a
            End If
        End If
    Next i
    If mFrames < 0 Then mFrames = 0
    If Len(mUiTestDir) > 0 Then
        RunGxUiTest mUiTestDir, mStatusPath
        Exit Sub
    End If
    If Len(mOraclePath) > 0 Then
        RunOracleTrace mOraclePath, mTraceSteps
        Exit Sub
    End If
    If Len(mRomPath) = 0 Then
        WriteStatus "LOAD_ERROR", "No cartridge path given."
        Exit Sub
    End If
    If Not GX_LoadFile(mRomPath, "", errTxt) Then
        WriteStatus "LOAD_ERROR", errTxt
        Exit Sub
    End If
    GX_ResetMachine
    Select Case mPortSwapMode
        Case 1: gSwapControllerPorts = True
        Case 2: gSwapControllerPorts = False
        Case Else: gSwapControllerPorts = GX_TitleRequiresPortSwap(gCartCrc)
    End Select
    If mStatetest Then
        RunStateTest
        Exit Sub
    End If
    If Len(mWavPath) > 0 Then Audio_WavStart
    t0 = timeGetTime
    RunFrames mFrames
    elapsed = timeGetTime - t0
    frameHash = FrameHash32()
    nonBlack = CountNonBlack()
    If Len(mPpmPath) > 0 Then WritePpm mPpmPath
    If Len(mRamPath) > 0 Then WriteRamDump mRamPath
    If Len(mWavPath) > 0 Then
        audioFrames = Audio_WavFrameCount()
        Audio_WavStop
        Audio_SaveWav mWavPath
    End If
    If Len(mStatePath) > 0 And Not mStatetest Then GX_StateSave mStatePath
    WriteStatus "OK", "", frameHash, nonBlack, elapsed
    Exit Sub
RunFail:
    runErr = "Runtime error " & CStr(Err.Number) & ": " & Err.Description
    WriteStatus "RUN_ERROR", runErr
End Sub

'================================================
' RunOracleTrace
' Deterministic CPU trace mode used to compare the Z80 core with the
' superzazu C oracle carried over from GGEmuVB6 (tests/reference/z80).
'================================================
Private Sub RunOracleTrace(ByVal path As String, ByVal steps As Long)
    Dim f As Long
    Dim i As Long
    Dim n As Long
    For i = 0 To 65535
        gTestMem(i) = (i * 37 + (i \ 256) * 11 + 5) And &HFF&
    Next i
    gCpuTestMode = True
    Z80_InitTables
    Z80_Reset
    f = FreeFile
    Open path For Output As #f
    For n = 1 To steps
        Print #f, Util_Hex4(gZ80PC) & " A=" & Util_Hex2(gZ80A) & " F=" & Util_Hex2(gZ80F) & " BC=" & Util_Hex4((gZ80B * 256) Or gZ80C) & " DE=" & Util_Hex4((gZ80D * 256) Or gZ80E) & " HL=" & Util_Hex4((gZ80H * 256) Or gZ80L) & " SP=" & Util_Hex4(gZ80SP) & " IX=" & Util_Hex4(gZ80IX) & " IY=" & Util_Hex4(gZ80IY) & " R=" & Util_Hex2(gZ80R) & " cyc=" & CStr(gZ80Cyc)
        Z80_Step
    Next n
    Close #f
    gCpuTestMode = False
End Sub

'================================================
' RunFrames
'================================================
Private Sub RunFrames(ByVal count As Long)
    Dim f As Long
    For f = 1 To count
        ApplyScheduledInput f
        GX_RunFrame
    Next f
End Sub

'================================================
' ApplyScheduledInput
'================================================
Private Sub ApplyScheduledInput(ByVal frameNo As Long)
    Dim i As Long
    Dim m As Long
    gInP1Up = False: gInP1Down = False: gInP1Left = False: gInP1Right = False
    gInP1Fire1 = False: gInP1Fire2 = False
    gInP2Up = False: gInP2Down = False: gInP2Left = False: gInP2Right = False
    gInP2Fire1 = False: gInP2Fire2 = False
    gInPause = False
    gInReturn = False
    For i = 0 To mPressCount - 1
        If frameNo >= mPressFrame(i) And frameNo < mPressFrame(i) + mPressLen(i) Then
            m = mPressMask(i)
            If (m And &H0001&) <> 0 Then gInP1Up = True
            If (m And &H0002&) <> 0 Then gInP1Down = True
            If (m And &H0004&) <> 0 Then gInP1Left = True
            If (m And &H0008&) <> 0 Then gInP1Right = True
            If (m And &H0010&) <> 0 Then gInP1Fire1 = True
            If (m And &H0020&) <> 0 Then gInP1Fire2 = True
            If (m And &H0040&) <> 0 Then gInP2Up = True
            If (m And &H0080&) <> 0 Then gInP2Down = True
            If (m And &H0100&) <> 0 Then gInP2Left = True
            If (m And &H0200&) <> 0 Then gInP2Right = True
            If (m And &H0400&) <> 0 Then gInP2Fire1 = True
            If (m And &H0800&) <> 0 Then gInP2Fire2 = True
            If (m And &H1000&) <> 0 Then gInPause = True
            If (m And &H2000&) <> 0 Then gInReturn = True
        End If
    Next i
End Sub

'================================================
' ParsePress
'================================================
Private Sub ParsePress(ByVal s As String)
    Dim p() As String
    If mPressCount >= MAX_PRESS Then Exit Sub
    p = Split(s, ":")
    If UBound(p) < 2 Then Exit Sub
    mPressFrame(mPressCount) = CLng(Val(p(0)))
    mPressMask(mPressCount) = CLng(Val(p(1)))
    mPressLen(mPressCount) = CLng(Val(p(2)))
    mPressCount = mPressCount + 1
End Sub

'================================================
' ParsePortSwap
'================================================
Private Sub ParsePortSwap(ByVal s As String)
    Dim t As String
    t = LCase$(Trim$(s))
    If t = "on" Or t = "1" Then
        mPortSwapMode = 1
    ElseIf t = "off" Or t = "2" Then
        mPortSwapMode = 2
    Else
        mPortSwapMode = 0
    End If
End Sub

'================================================
' Shr1
'================================================
Private Function Shr1(ByVal x As Long) As Long
    Dim r As Long
    r = (x And &H7FFFFFFF) \ 2
    If x < 0 Then r = r Or &H40000000
    Shr1 = r
End Function

'================================================
' CrcByte
'================================================
Private Function CrcByte(ByVal crc As Long, ByVal b As Long) As Long
    Dim j As Long
    crc = crc Xor (b And &HFF&)
    For j = 0 To 7
        If (crc And 1) <> 0 Then
            crc = Shr1(crc) Xor &HEDB88320
        Else
            crc = Shr1(crc)
        End If
    Next j
    CrcByte = crc
End Function

'================================================
' FrameHash32
'================================================
Public Function FrameHash32() As Long
    Dim i   As Long
    Dim crc As Long
    Dim c   As Long
    Dim b   As Long
    crc = &HFFFFFFFF
    For i = 0 To GX_FB_W * GX_FB_H - 1
        c = gFrameRgb(i) And &HFFFFFF
        b = c And &HFF&
        crc = CrcByte(crc, b)
        b = (c \ 256) And &HFF&
        crc = CrcByte(crc, b)
        b = (c \ 65536) And &HFF&
        crc = CrcByte(crc, b)
    Next i
    FrameHash32 = crc Xor &HFFFFFFFF
End Function

'================================================
' CountNonBlack
'================================================
Private Function CountNonBlack() As Long
    Dim i As Long
    Dim n As Long
    For i = 0 To GX_FB_W * GX_FB_H - 1
        If (gFrameRgb(i) And &HFFFFFF) <> 0 Then n = n + 1
    Next i
    CountNonBlack = n
End Function

'================================================
' Hex32
'================================================
Private Function Hex32(ByVal v As Long) As String
    Hex32 = Right$("00000000" & Hex$(v And &HFFFFFFFF), 8)
End Function

'================================================
' WriteStatus
'================================================
Private Sub WriteStatus(ByVal status As String, ByVal errTxt As String, Optional ByVal fHash As Long = 0, Optional ByVal nonBlack As Long = 0, Optional ByVal elapsedMs As Long = 0)
    Dim f     As Long
    Dim s     As String
    Dim i     As Long
    Dim pages As Long
    If Len(mStatusPath) = 0 Then Exit Sub
    On Error GoTo Fail
    f = FreeFile
    Open mStatusPath For Output As #f
    Print #f, "STATUS=" & status
    If Len(errTxt) > 0 Then Print #f, "ERROR=" & errTxt
    If status = "OK" Then
        For i = 0 To GX_CART_PAGES - 1
            If gCartPresent(i) Then pages = pages + 1
        Next i
        Print #f, "TITLE=" & gCartTitle
        Print #f, "CART_KIND=" & gCartKind
        Print #f, "CART_CRC=" & Hex32(gCartCrc)
        Print #f, "CART_PAGES=" & CStr(pages)
        Print #f, "FRAMES=" & CStr(mFrames)
        Print #f, "FRAME_HASH=" & Hex32(fHash)
        Print #f, "NONBLACK=" & CStr(nonBlack)
        Print #f, "SCREEN=" & CStr(gDisplayW) & "x" & CStr(gDisplayH)
        Print #f, "PC=" & Util_Hex4(gZ80PC)
        Print #f, "FRAME_CYCLES=" & CStr(gFrameCycles)
        Print #f, "LINES=" & CStr(gFrameLines)
        Print #f, "LINE_CYCLES=" & CStr(gFrameLineCycles)
        Print #f, "DMA_OPS=" & CStr(gFrameDmaOps)
        Print #f, "ASIC_LOCKED=" & CStr(Abs(CLng(gAsicLocked)))
        Print #f, "ASIC_PAGE=" & CStr(Abs(CLng(gAsicPageOn)))
        Print #f, "AUDIO_SAMPLES=" & CStr(gAudioFramesPushed)
        Print #f, "Z80_CYC=" & CStr(gZ80Cyc)
        Print #f, "DMA_EN=" & CStr(Abs(CLng(gDmaEnabled(0)))) & "," & CStr(Abs(CLng(gDmaEnabled(1)))) & "," & CStr(Abs(CLng(gDmaEnabled(2))))
        Print #f, "DMA_ADDR0=" & Util_Hex4(gDmaAddr(0))
        Print #f, "DCSR=" & Util_Hex2(ASIC_ComputeDcsr())
        Print #f, "AY_REGS=" & Util_Hex2(gAyReg(7)) & "," & Util_Hex2(gAyReg(8)) & "," & Util_Hex2(gAyReg(0)) & "," & Util_Hex2(gAyReg(1))
        Print #f, "CPU_INT=" & CStr(Abs(CLng(gZ80Iff1))) & "," & CStr(gZ80IM) & "," & Util_Hex2(gZ80I) & "," & CStr(Abs(CLng(gZ80IntPending))) & "," & CStr(gZ80IffDelay)
        Print #f, "IRQ_STATE=" & CStr(Abs(CLng(gAsicRasterPending))) & "," & CStr(Abs(CLng(gGaIntPending))) & "," & Util_Hex2(gAsicIntVector) & "," & CStr(gGaRasterCount) & "," & Util_Hex2(ASIC_ComputeDcsr())
        Print #f, "ASIC_VIDEO=" & CStr(gAsicSplitLine) & "," & Util_Hex4(gAsicSplitAddr) & "," & CStr(gAsicHScroll) & "," & CStr(gAsicVScroll) & "," & CStr(Abs(CLng(gAsicExtendBorder))) & "," & CStr(gAsicRasterLine)
        Print #f, "AY_DEBUG=" & CStr(gAyDebugTicks) & "," & CStr(gAyDebugToggles(0)) & "," & CStr(gAyDebugToggles(1)) & "," & CStr(gAyDebugToggles(2)) & "," & CStr(gAyToneCnt(0)) & "," & CStr(gAyToneDiv)
        Print #f, "PORT_SWAP=" & CStr(Abs(CLng(gSwapControllerPorts)))
        Print #f, "ADC0=" & Util_Hex2(ASIC_AnalogValue(0))
        Print #f, "ADC1=" & Util_Hex2(ASIC_AnalogValue(1))
        If mFrames > 0 And elapsedMs >= 0 Then
            Print #f, "MS=" & CStr(elapsedMs)
            Print #f, "MS_PER_FRAME=" & Format$(CDbl(elapsedMs) / CDbl(mFrames), "0.000")
        End If
    End If
    Close #f
    Exit Sub
Fail:
    On Error Resume Next
    Close #f
End Sub

'================================================
' WritePpm
'================================================
Private Sub WritePpm(ByVal path As String)
    Dim out() As Byte
    Dim n     As Long
    Dim i     As Long
    Dim c     As Long
    Dim x     As Long
    Dim y     As Long
    Dim pos   As Long
    Dim hdr   As String
    On Error GoTo Fail
    hdr = "P6" & vbLf & CStr(GX_FB_W) & " " & CStr(GX_FB_H) & vbLf & "255" & vbLf
    n = Len(hdr) + GX_FB_W * GX_FB_H * 3
    ReDim out(0 To n - 1)
    For i = 1 To Len(hdr): out(i - 1) = Asc(Mid$(hdr, i, 1)): Next i
    pos = Len(hdr)
    For y = 0 To GX_FB_H - 1
        For x = 0 To GX_FB_W - 1
            c = gFrameRgb(y * GX_FB_W + x)
            out(pos) = CByte((c \ 65536) And &HFF&)
            out(pos + 1) = CByte((c \ 256) And &HFF&)
            out(pos + 2) = CByte(c And &HFF&)
            pos = pos + 3
        Next x
    Next y
    Util_WriteFile path, out
    Exit Sub
Fail:
End Sub

'================================================
' WriteRamDump
'================================================
Private Sub WriteRamDump(ByVal path As String)
    Dim out() As Byte
    Dim i     As Long
    ReDim out(0 To 65535)
    For i = 0 To 65535: out(i) = CByte(gRam(i) And &HFF&): Next i
    Util_WriteFile path, out
End Sub

'================================================
' RunStateTest
' Run half the requested frames, save a state, finish, then reload and finish
' again.  The two final frame hashes must match for a passing save state.
'================================================
Private Sub RunStateTest()
    Dim half   As Long
    Dim f      As Long
    Dim h1     As Long
    Dim h2     As Long
    Dim tmp    As String
    Dim l1     As Long
    Dim l2     As Long
    Dim c1     As Long
    Dim c2     As Long
    Dim ok     As Boolean
    Dim errTxt As String
    tmp = mStatePath
    If Len(tmp) = 0 Then tmp = Environ$("TEMP") & "\gx4k_statetest.ss"
    half = mFrames \ 2
    RunFrames half
    ok = GX_StateSave(tmp)
    If ok Then
        RunFrames mFrames - half
        h1 = FrameHash32()
        l1 = gFrameLines
        c1 = gFrameCycles
        ok = GX_StateLoad(tmp, errTxt)
    End If
    If ok Then
        RunFrames mFrames - half
        h2 = FrameHash32()
        l2 = gFrameLines
        c2 = gFrameCycles
    End If
    If Len(mStatusPath) > 0 Then
        WriteTextStatus mStatusPath, "STATUS=" & StatusWord(ok) & vbCrLf & "STATE_MATCH=" & MatchWord(ok, (h1 = h2) And (l1 = l2) And (c1 = c2)) & vbCrLf & "FRAME_HASH_1=" & Hex32(h1) & vbCrLf & "FRAME_HASH_2=" & Hex32(h2) & vbCrLf & "FRAME_LINES_1=" & CStr(l1) & vbCrLf & "FRAME_LINES_2=" & CStr(l2) & vbCrLf & "FRAME_CYCLES_1=" & CStr(c1) & vbCrLf & "FRAME_CYCLES_2=" & CStr(c2) & vbCrLf & "NONBLACK=" & CStr(CountNonBlack()) & vbCrLf
    Else
        WriteTextStatus tmp & ".txt", "STATUS=" & StatusWord(ok) & vbCrLf & "STATE_MATCH=" & MatchWord(ok, (h1 = h2) And (l1 = l2) And (c1 = c2)) & vbCrLf & "FRAME_HASH_1=" & Hex32(h1) & vbCrLf & "FRAME_HASH_2=" & Hex32(h2) & vbCrLf & "FRAME_LINES_1=" & CStr(l1) & vbCrLf & "FRAME_LINES_2=" & CStr(l2) & vbCrLf & "FRAME_CYCLES_1=" & CStr(c1) & vbCrLf & "FRAME_CYCLES_2=" & CStr(c2) & vbCrLf & "NONBLACK=" & CStr(CountNonBlack()) & vbCrLf
    End If
End Sub

'================================================
' StatusWord
'================================================
Private Function StatusWord(ByVal ok As Boolean) As String
    If ok Then StatusWord = "OK" Else StatusWord = "STATE_ERROR"
End Function

'================================================
' MatchWord
'================================================
Private Function MatchWord(ByVal ok As Boolean, ByVal same As Boolean) As String
    If ok And same Then MatchWord = "True" Else MatchWord = "False"
End Function

'================================================
' WriteTextStatus
'================================================
Private Sub WriteTextStatus(ByVal path As String, ByVal s As String)
    Dim f As Long
    On Error GoTo Fail
    f = FreeFile
    Open path For Output As #f
    Print #f, s;
    Close #f
    Exit Sub
Fail:
    On Error Resume Next
    Close #f
End Sub

'================================================
' SplitCmd
'================================================
Private Function SplitCmd(ByVal cmd As String) As String()
    Dim i     As Long
    Dim c     As String
    Dim t     As String
    Dim k     As Long
    Dim inQ   As Boolean
    Dim res() As String
    k = 0
    For i = 1 To Len(cmd)
        c = Mid$(cmd, i, 1)
        If c = """" Then
            inQ = Not inQ
        ElseIf c = " " And Not inQ Then
            If Len(t) > 0 Then
                k = k + 1
                ReDim Preserve res(0 To k - 1)
                res(k - 1) = t
                t = ""
            End If
        Else
            t = t & c
        End If
    Next i
    If Len(t) > 0 Then
        k = k + 1
        ReDim Preserve res(0 To k - 1)
        res(k - 1) = t
    End If
    If k = 0 Then
        ReDim res(0 To 0)
        res(0) = ""
    End If
    SplitCmd = res
End Function
