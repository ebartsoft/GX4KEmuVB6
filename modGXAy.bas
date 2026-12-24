Attribute VB_Name = "modGXAy"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' General Instrument AY-3-8912 PSG at 1 MHz with GX4000 hard stereo:
' channel A left, channel B centre (both), channel C right.
' The PSG is reached from the CPU through the 8255 PPI (ports A and C).
'//////////////////////////////////////////////////////////////////////////////

Public gAudioFramesPushed As Long

'================================================
' AY_Reset
'================================================
Public Sub AY_Reset()
    Dim i As Long
    For i = 0 To 15: gAyReg(i) = 0: Next i
    gAySel = 0
    For i = 0 To 2
        gAyToneCnt(i) = 0
        gAyToneOut(i) = 0
    Next i
    gAyToneDiv = 0
    gAyNoiseCnt = 0
    gAyNoiseDiv = 0
    gAyNoiseOut = 0
    gAyNoiseLfsr = 1
    gAyEnvDiv = 0
    gAyEnvCnt = 0
    gAyEnvPhase = 0
    gAyEnvDir = 0
    gAyEnvRunning = False
    gAyEnvHold = False
    gAyEnvLevel = 0
    gAyClockAcc = 0
    gAySampleNum = 0
    gAySampleDen = 4000000
    gAyDebugTicks = 0
    gAyDebugToggles(0) = 0
    gAyDebugToggles(1) = 0
    gAyDebugToggles(2) = 0
End Sub

'================================================
' AY_SelectReg
'================================================
Public Sub AY_SelectReg(ByVal reg As Long)
    gAySel = reg And &HF&
End Sub

'================================================
' AY_RestartEnvelope
'================================================
Private Sub AY_RestartEnvelope(ByVal shape As Long)
    gAyEnvPhase = 0
    If (shape And 2) <> 0 Then gAyEnvDir = 1 Else gAyEnvDir = 0
    gAyEnvRunning = True
    If gAyEnvDir = 1 Then gAyEnvLevel = 0 Else gAyEnvLevel = 31
End Sub

'================================================
' AY_WriteReg
'================================================
Public Sub AY_WriteReg(ByVal reg As Long, ByVal val As Long)
    reg = reg And &HF&
    val = val And &HFF&
    Select Case reg
        Case 1, 3, 5
            val = val And &HF&
        Case 6
            val = val And &H1F&
        Case 8, 9, 10
            val = val And &H1F&
        Case 13
            val = val And &HF&
            gAyReg(13) = val
            AY_RestartEnvelope val
            Exit Sub
    End Select
    gAyReg(reg) = val
End Sub

'================================================
' AY_ReadReg
'================================================
Public Function AY_ReadReg(ByVal reg As Long) As Long
    reg = reg And &HF&
    If reg = 14 Then
        If (gAyReg(7) And &H40&) = 0 Then
            AY_ReadReg = GX_KeyRow(gKeyRow)
            Exit Function
        End If
    End If
    AY_ReadReg = gAyReg(reg)
End Function

'================================================
' AY_ChannelLevel
' Resolve one channel's 5-bit output level from tone/noise gates and volume.
'================================================
Private Function AY_ChannelLevel(ByVal ch As Long) As Long
    Dim mixer    As Long
    Dim amp      As Long
    Dim toneOff  As Boolean
    Dim noiseOff As Boolean
    Dim gate     As Boolean
    mixer = gAyReg(7)
    toneOff = (((mixer \ (2 ^ ch)) And 1) <> 0)
    noiseOff = (((mixer \ (2 ^ (ch + 3))) And 1) <> 0)
    gate = ((gAyToneOut(ch) <> 0) Or toneOff) And ((gAyNoiseOut <> 0) Or noiseOff)
    If Not gate Then Exit Function
    amp = gAyReg(8 + ch)
    If (amp And 16) <> 0 Then
        AY_ChannelLevel = gAyEnvLevel
    Else
        AY_ChannelLevel = (amp And 15) * 2
    End If
End Function

'================================================
' AY_EnvelopeStep
'================================================
Private Sub AY_EnvelopeStep()
    Dim shape As Long
    shape = gAyReg(13)
    gAyEnvPhase = gAyEnvPhase + 1
    If gAyEnvPhase <= 31 Then
        If gAyEnvDir = 1 Then gAyEnvLevel = gAyEnvPhase Else gAyEnvLevel = 31 - gAyEnvPhase
        Exit Sub
    End If
    If (shape And 1) = 0 Then
        gAyEnvRunning = False
        If (shape And 8) = 0 Then gAyEnvLevel = 0
        Exit Sub
    End If
    If (shape And 8) <> 0 And (shape And 4) = 0 Then
        gAyEnvRunning = False
        Exit Sub
    End If
    If (shape And 4) <> 0 Then gAyEnvDir = 1 - gAyEnvDir
    gAyEnvPhase = 0
    If gAyEnvDir = 1 Then gAyEnvLevel = 0 Else gAyEnvLevel = 31
End Sub

'================================================
' AY_Tick
'================================================
Private Sub AY_Tick()
    Dim ch     As Long
    Dim period As Long
    Dim bit    As Long
    Dim ep     As Long
    gAyDebugTicks = gAyDebugTicks + 1
    gAyToneDiv = gAyToneDiv + 1
    If gAyToneDiv >= 8 Then
        gAyToneDiv = 0
        For ch = 0 To 2
            period = gAyReg(ch * 2) Or ((gAyReg(ch * 2 + 1) And &HF&) * 256)
            If period < 1 Then period = 1
            gAyToneCnt(ch) = gAyToneCnt(ch) + 1
            If gAyToneCnt(ch) >= period Then
                gAyToneCnt(ch) = 0
                gAyDebugToggles(ch) = gAyDebugToggles(ch) + 1
                If gAyToneOut(ch) = 0 Then gAyToneOut(ch) = 1 Else gAyToneOut(ch) = 0
            End If
        Next ch
    End If
    gAyNoiseDiv = gAyNoiseDiv + 1
    If gAyNoiseDiv >= 16 Then
        gAyNoiseDiv = 0
        period = gAyReg(6) And &H1F&
        If period < 1 Then period = 1
        gAyNoiseCnt = gAyNoiseCnt + 1
        If gAyNoiseCnt >= period Then
            gAyNoiseCnt = 0
            bit = (gAyNoiseLfsr And 1) Xor ((gAyNoiseLfsr \ 8) And 1)
            gAyNoiseLfsr = (gAyNoiseLfsr \ 2) Or (bit * 65536)
            If gAyNoiseLfsr = 0 Then gAyNoiseLfsr = 1
            gAyNoiseOut = gAyNoiseLfsr And 1
        End If
    End If
    gAyEnvDiv = gAyEnvDiv + 1
    If gAyEnvDiv >= 8 Then
        gAyEnvDiv = 0
        If gAyEnvRunning Then
            ep = gAyReg(11) Or (gAyReg(12) * 256)
            If ep < 1 Then ep = 1
            gAyEnvCnt = gAyEnvCnt + 1
            If gAyEnvCnt >= ep Then
                gAyEnvCnt = 0
                AY_EnvelopeStep
            End If
        End If
    End If
End Sub

'================================================
' AY_AdvanceCpuCycles
' Advance the PSG and emit exactly 44.1 kHz stereo samples for a span of CPU
' T-states.  AY runs at CPU/4 (1 MHz).  Fractional accumulators carry across
' scanlines and frames so the sample stream stays continuous.
'================================================
Public Sub AY_AdvanceCpuCycles(ByVal cpuCycles As Long)
    Dim ticks   As Long
    Dim i       As Long
    Dim la      As Long
    Dim lb      As Long
    Dim lc      As Long
    Dim left    As Long
    Dim right   As Long
    Dim ch      As Long
    Dim period  As Long
    Dim bit     As Long
    Dim ep      As Long
    Dim t       As Long
    Dim running As Boolean
    If cpuCycles <= 0 Then Exit Sub
    If (Not gWavMode) And (Not gAudioOK) Then Exit Sub
    gAySampleNum = gAySampleNum + cpuCycles * GX_AUDIO_RATE
    Do While gAySampleNum >= gAySampleDen
        gAySampleNum = gAySampleNum - gAySampleDen
        gAyClockAcc = gAyClockAcc + 1000000
        ticks = gAyClockAcc \ GX_AUDIO_RATE
        gAyClockAcc = gAyClockAcc - ticks * GX_AUDIO_RATE
        If ticks > 0 Then
            gAyDebugTicks = gAyDebugTicks + ticks
            gAyToneDiv = gAyToneDiv + ticks
            Do While gAyToneDiv >= 8
                gAyToneDiv = gAyToneDiv - 8
                For ch = 0 To 2
                    period = gAyReg(ch * 2) Or ((gAyReg(ch * 2 + 1) And &HF&) * 256)
                    If period < 1 Then period = 1
                    gAyToneCnt(ch) = gAyToneCnt(ch) + 1
                    If gAyToneCnt(ch) >= period Then
                        gAyToneCnt(ch) = 0
                        gAyDebugToggles(ch) = gAyDebugToggles(ch) + 1
                        If gAyToneOut(ch) = 0 Then gAyToneOut(ch) = 1 Else gAyToneOut(ch) = 0
                    End If
                Next ch
            Loop
            gAyNoiseDiv = gAyNoiseDiv + ticks
            Do While gAyNoiseDiv >= 16
                gAyNoiseDiv = gAyNoiseDiv - 16
                period = gAyReg(6) And &H1F&
                If period < 1 Then period = 1
                gAyNoiseCnt = gAyNoiseCnt + 1
                If gAyNoiseCnt >= period Then
                    gAyNoiseCnt = 0
                    bit = (gAyNoiseLfsr And 1) Xor ((gAyNoiseLfsr \ 8) And 1)
                    gAyNoiseLfsr = (gAyNoiseLfsr \ 2) Or (bit * 65536)
                    If gAyNoiseLfsr = 0 Then gAyNoiseLfsr = 1
                    gAyNoiseOut = gAyNoiseLfsr And 1
                End If
            Loop
            gAyEnvDiv = gAyEnvDiv + ticks
            Do While gAyEnvDiv >= 8
                gAyEnvDiv = gAyEnvDiv - 8
                If gAyEnvRunning Then
                    ep = gAyReg(11) Or (gAyReg(12) * 256)
                    If ep < 1 Then ep = 1
                    gAyEnvCnt = gAyEnvCnt + 1
                    If gAyEnvCnt >= ep Then
                        gAyEnvCnt = 0
                        AY_EnvelopeStep
                    End If
                End If
            Loop
        End If
        running = ((gAyToneOut(0) <> 0) Or ((gAyReg(7) And 1) <> 0)) And ((gAyNoiseOut <> 0) Or ((gAyReg(7) And 8) <> 0))
        If running Then
            If (gAyReg(8) And 16) <> 0 Then la = gAyEnvLevel Else la = (gAyReg(8) And 15) * 2
        Else
            la = 0
        End If
        running = ((gAyToneOut(1) <> 0) Or ((gAyReg(7) And 2) <> 0)) And ((gAyNoiseOut <> 0) Or ((gAyReg(7) And 16) <> 0))
        If running Then
            If (gAyReg(9) And 16) <> 0 Then lb = gAyEnvLevel Else lb = (gAyReg(9) And 15) * 2
        Else
            lb = 0
        End If
        running = ((gAyToneOut(2) <> 0) Or ((gAyReg(7) And 4) <> 0)) And ((gAyNoiseOut <> 0) Or ((gAyReg(7) And 32) <> 0))
        If running Then
            If (gAyReg(10) And 16) <> 0 Then lc = gAyEnvLevel Else lc = (gAyReg(10) And 15) * 2
        Else
            lc = 0
        End If
        left = (la + lb) * 260
        right = (lc + lb) * 260
        Audio_PushSample left, right
        gAudioFramesPushed = gAudioFramesPushed + 1
    Loop
End Sub

'================================================
' GX_KeyRow
' The AY I/O port A is wired to the GX4000 controller matrix.  Bits are
' active low.  Player 1 uses matrix row 9, player 2 row 6, and the console
' Pause button is the CPC "P" key at row 3 bit 3.
'================================================
Public Function GX_KeyRow(ByVal row As Long) As Long
    Dim v  As Long
    Dim u  As Boolean
    Dim d  As Boolean
    Dim l  As Boolean
    Dim r  As Boolean
    Dim f1 As Boolean
    Dim f2 As Boolean
    row = row And &HF&
    v = &HFF&
    If row = 9 Or row = 6 Then
        If (row = 9 And Not gSwapControllerPorts) Or (row = 6 And gSwapControllerPorts) Then
            u = gInP1Up: d = gInP1Down: l = gInP1Left: r = gInP1Right
            f1 = gInP1Fire1: f2 = gInP1Fire2
        Else
            u = gInP2Up: d = gInP2Down: l = gInP2Left: r = gInP2Right
            f1 = gInP2Fire1: f2 = gInP2Fire2
        End If
        If u Then v = v And Not 1
        If d Then v = v And Not 2
        If l Then v = v And Not 4
        If r Then v = v And Not 8
        If f1 Then v = v And Not 16
        If f2 Then v = v And Not 32
    ElseIf row = 3 Then
        If gInPause Then v = v And Not 8
    ElseIf row = 2 Then
        If gInReturn Then v = v And Not 4
    End If
    GX_KeyRow = v And &HFF&
End Function
