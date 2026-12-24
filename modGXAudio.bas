Attribute VB_Name = "modGXAudio"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' 44.1 kHz stereo 16-bit output: winmm waveOut ring buffer, or WAV capture.
' Shared by the GUI and the headless test driver.
'//////////////////////////////////////////////////////////////////////////////

Private Const NUM_BUFS    As Long = 5
Private Const BUF_FRAMES  As Long = 2048
Private Const RING_FRAMES As Long = 16384
Private Const RING_MASK   As Long = RING_FRAMES - 1

Public gAudioOK                                      As Boolean
Public gWavMode                                      As Boolean
Public gAudioUnderruns                               As Long
Public gAudioOverruns                                As Long
Public gAudioWritten                                 As Long
Private gHwo                                         As Long
Private gHdr(0 To NUM_BUFS - 1)                      As WAVEHDR
Private gHdrBusy(0 To NUM_BUFS - 1)                  As Boolean
Private gWaveBuf(0 To NUM_BUFS * BUF_FRAMES * 2 - 1) As Integer
Private gRingL(0 To RING_FRAMES - 1)                 As Long
Private gRingR(0 To RING_FRAMES - 1)                 As Long
Private gRingHead                                    As Long
Private gRingTail                                    As Long
Private gRingCount                                   As Long
Private gAudioStarted                                As Boolean
Private gWavSamples()                                As Integer
Private gWavFrames                                   As Long

'================================================
' Audio_Init
'================================================
Public Function Audio_Init() As Boolean
    Dim rc As Long
    Dim i  As Long
    Dim wf As WAVEFORMATEX
    Audio_Shutdown
    gAudioOK = False
    gRingHead = 0: gRingTail = 0: gRingCount = 0
    gAudioUnderruns = 0: gAudioOverruns = 0
    gAudioStarted = False
    For i = 0 To NUM_BUFS - 1: gHdrBusy(i) = False: Next i
    If gWavMode Or Not gUseAudio Then Exit Function
    wf.wFormatTag = 1
    wf.nChannels = 2
    wf.nSamplesPerSec = 44100
    wf.wBitsPerSample = 16
    wf.nBlockAlign = 4
    wf.nAvgBytesPerSec = 44100 * 4
    wf.cbSize = 0
    rc = waveOutOpen(gHwo, WAVE_MAPPER, wf, 0, 0, 0)
    If rc <> 0 Then Exit Function
    gAudioOK = True
    Audio_Init = True
End Function

'================================================
' Audio_Shutdown
'================================================
Public Sub Audio_Shutdown()
    Dim i As Long
    If gHwo <> 0 Then
        waveOutReset gHwo
        For i = 0 To NUM_BUFS - 1
            If gHdrBusy(i) Then
                waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                gHdrBusy(i) = False
            End If
        Next i
        waveOutClose gHwo
        gHwo = 0
    End If
    gAudioOK = False
    gAudioStarted = False
End Sub

'================================================
' Audio_Clear
' Reset the streaming ring after pause / load / reset.  WAV capture keeps its
' accumulated data; call Audio_WavStart to begin a fresh capture.
'================================================
Public Sub Audio_Clear()
    gRingHead = 0: gRingTail = 0: gRingCount = 0
    gAudioStarted = False
End Sub

'================================================
' Audio_WavStart
'================================================
Public Sub Audio_WavStart()
    gWavMode = True
    gWavFrames = 0
    ReDim gWavSamples(0 To 131071)
End Sub

'================================================
' Audio_WavStop
'================================================
Public Sub Audio_WavStop()
    gWavMode = False
End Sub

'================================================
' Audio_WavFrameCount
'================================================
Public Function Audio_WavFrameCount() As Long
    Audio_WavFrameCount = gWavFrames
End Function

'================================================
' Audio_SaveWav
'================================================
Public Sub Audio_SaveWav(ByVal path As String)
    Dim f            As Long
    Dim n            As Long
    Dim dataLen      As Long
    Dim hdr(0 To 43) As Byte
    Dim i            As Long
    n = gWavFrames
    If n <= 0 Then Exit Sub
    dataLen = n * 4
    hdr(0) = 82: hdr(1) = 73: hdr(2) = 70: hdr(3) = 70
    PutU32 hdr, 4, 36 + dataLen
    hdr(8) = 87: hdr(9) = 65: hdr(10) = 86: hdr(11) = 69
    hdr(12) = 102: hdr(13) = 109: hdr(14) = 116: hdr(15) = 32
    PutU32 hdr, 16, 16
    PutU16 hdr, 20, 1
    PutU16 hdr, 22, 2
    PutU32 hdr, 24, 44100
    PutU32 hdr, 28, 176400
    PutU16 hdr, 32, 4
    PutU16 hdr, 34, 16
    hdr(36) = 100: hdr(37) = 97: hdr(38) = 116: hdr(39) = 97
    PutU32 hdr, 40, dataLen
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , hdr
    Dim outSamples() As Integer
    ReDim outSamples(0 To n * 2 - 1)
    CopyMemory outSamples(0), gWavSamples(0), n * 4
    Put #f, , outSamples
    Close #f
    Exit Sub
Fail:
    On Error Resume Next
    Close #f
End Sub

'================================================
' PutU16
'================================================
Private Sub PutU16(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&)
    b(off + 1) = CByte((v \ 256) And &HFF&)
End Sub

'================================================
' PutU32
'================================================
Private Sub PutU32(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&)
    b(off + 1) = CByte((v \ 256) And &HFF&)
    b(off + 2) = CByte((v \ 65536) And &HFF&)
    b(off + 3) = CByte(((v And &H7FFFFFFF) \ 16777216) And &HFF&)
End Sub

'================================================
' Audio_PushSample
' Called by the PSG for every 44.1 kHz stereo frame.  Samples are already
' centred around zero and carry a peak of about 12k per channel.
'================================================
Public Sub Audio_PushSample(ByVal left As Long, ByVal right As Long)
    Dim vol As Long
    Dim l   As Long
    Dim r   As Long
    vol = gMasterVolume
    If vol < 0 Then vol = 0
    If vol > 100 Then vol = 100
    l = (left * vol) \ 100
    r = (right * vol) \ 100
    If gMuted Then l = 0: r = 0
    If l > 32767 Then l = 32767
    If l < -32768 Then l = -32768
    If r > 32767 Then r = 32767
    If r < -32768 Then r = -32768
    gAudioWritten = gAudioWritten + 1
    If gWavMode Then
        If gWavFrames >= (UBound(gWavSamples) \ 2 + 1) Then
            ReDim Preserve gWavSamples(0 To UBound(gWavSamples) * 2 + 1)
        End If
        gWavSamples(gWavFrames * 2) = CInt(l)
        gWavSamples(gWavFrames * 2 + 1) = CInt(r)
        gWavFrames = gWavFrames + 1
        Exit Sub
    End If
    If Not gAudioOK Then Exit Sub
    If gRingCount < RING_FRAMES Then
        gRingL(gRingHead) = l
        gRingR(gRingHead) = r
        gRingHead = (gRingHead + 1) And RING_MASK
        gRingCount = gRingCount + 1
    Else
        gAudioOverruns = gAudioOverruns + 1
    End If
End Sub

'================================================
' Audio_Service
'================================================
Public Sub Audio_Service()
    Dim i       As Long
    Dim k       As Long
    Dim anyBusy As Boolean
    Dim base    As Long
    If Not gAudioOK Then Exit Sub
    anyBusy = False
    For i = 0 To NUM_BUFS - 1
        If gHdrBusy(i) Then
            If (gHdr(i).dwFlags And WHDR_DONE) <> 0 Then
                waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                gHdrBusy(i) = False
            Else
                anyBusy = True
            End If
        End If
    Next i
    If gAudioStarted And Not anyBusy And gRingCount < BUF_FRAMES * 3 Then gAudioStarted = False
    If Not gAudioStarted Then
        If gRingCount < BUF_FRAMES * 3 Then Exit Sub
        gAudioStarted = True
    End If
    For i = 0 To NUM_BUFS - 1
        If Not gHdrBusy(i) Then
            If gRingCount < BUF_FRAMES Then
                gAudioUnderruns = gAudioUnderruns + 1
                Exit For
            End If
            base = i * BUF_FRAMES * 2
            For k = 0 To BUF_FRAMES - 1
                gWaveBuf(base + k * 2) = CInt(gRingL(gRingTail))
                gWaveBuf(base + k * 2 + 1) = CInt(gRingR(gRingTail))
                gRingTail = (gRingTail + 1) And RING_MASK
                gRingCount = gRingCount - 1
            Next k
            gHdr(i).lpData = VarPtr(gWaveBuf(base))
            gHdr(i).dwBufferLength = BUF_FRAMES * 4
            gHdr(i).dwBytesRecorded = 0
            gHdr(i).dwUser = 0
            gHdr(i).dwFlags = 0
            gHdr(i).dwLoops = 0
            If waveOutPrepareHeader(gHwo, gHdr(i), Len(gHdr(i))) = 0 Then
                If waveOutWrite(gHwo, gHdr(i), Len(gHdr(i))) = 0 Then
                    gHdrBusy(i) = True
                Else
                    waveOutUnprepareHeader gHwo, gHdr(i), Len(gHdr(i))
                End If
            End If
        End If
    Next i
End Sub
