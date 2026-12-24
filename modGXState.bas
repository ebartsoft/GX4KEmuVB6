Attribute VB_Name = "modGXState"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Versioned binary save states tied to the loaded cartridge CRC.  Contains
' CPU, RAM, cartridge mapping, CRTC, Gate Array, ASIC register page, palette,
' DMA, PPI, AY generators, frame timing phase and the current framebuffer.
'//////////////////////////////////////////////////////////////////////////////

Private Const STATE_MAGIC   As String = "GX4KST01"
Private Const STATE_VERSION As Long = 4

'================================================
' GX_StateSave
'================================================
Public Function GX_StateSave(ByVal path As String) As Boolean
    Dim f As Long
    On Error GoTo Fail
    If Not gCartLoaded Then
        gLastError = "No cartridge loaded."
        Exit Function
    End If
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , STATE_MAGIC
    Put #f, , STATE_VERSION
    Put #f, , gCartCrc
    Put #f, , gFrameCount
    Put #f, , gZ80Cyc
    Put #f, , gZ80PC
    Put #f, , gZ80SP
    Put #f, , gZ80IX
    Put #f, , gZ80IY
    Put #f, , gZ80WZ
    Put #f, , gZ80A
    Put #f, , gZ80B
    Put #f, , gZ80C
    Put #f, , gZ80D
    Put #f, , gZ80E
    Put #f, , gZ80H
    Put #f, , gZ80L
    Put #f, , gZ80F
    Put #f, , gZ80A2
    Put #f, , gZ80B2
    Put #f, , gZ80C2
    Put #f, , gZ80D2
    Put #f, , gZ80E2
    Put #f, , gZ80H2
    Put #f, , gZ80L2
    Put #f, , gZ80F2
    Put #f, , gZ80I
    Put #f, , gZ80R
    Put #f, , gZ80IffDelay
    Put #f, , gZ80IM
    Put #f, , gZ80IntData
    Put #f, , gZ80Iff1
    Put #f, , gZ80Iff2
    Put #f, , gZ80Halted
    Put #f, , gZ80IntPending
    Put #f, , gZ80NmiPending
    Put #f, , gRam
    Put #f, , gCrtcReg
    Put #f, , gCrtcSel
    Put #f, , gCrtcRow
    Put #f, , gCrtcRaster
    Put #f, , gCrtcMa
    Put #f, , gCrtcSlCount
    Put #f, , gVSync
    Put #f, , gVSyncCountdown
    Put #f, , gVSyncLines
    Put #f, , gCrtcFrameLine
    Put #f, , gCrtcVDisplay
    Put #f, , gCrtcInAdjust
    Put #f, , gCrtcAdjustRemain
    Put #f, , gCrtcInterlacePending
    Put #f, , gCrtcInterlaceField
    Put #f, , gCrtcFieldCount
    Put #f, , gGaMode
    Put #f, , gGaPendingMode
    Put #f, , gGaPen
    Put #f, , gGaHwColour
    Put #f, , gGaLowerRom
    Put #f, , gGaUpperRom
    Put #f, , gGaRasterCount
    Put #f, , gGaIntPending
    Put #f, , gAsicLocked
    Put #f, , gAsicLockPos
    Put #f, , gAsicPageOn
    Put #f, , gAsicCartPage
    Put #f, , gAsicCartSlot
    Put #f, , gAsicUpperPage
    Put #f, , gAsicRasterLine
    Put #f, , gAsicRasterPending
    Put #f, , gAsicSplitLine
    Put #f, , gAsicSplitAddr
    Put #f, , gAsicSplitBase
    Put #f, , gAsicHScroll
    Put #f, , gAsicVScroll
    Put #f, , gAsicExtendBorder
    Put #f, , gAsicIntVector
    Put #f, , gAsicIntAutoClear
    Put #f, , gAsicFrameLine
    Put #f, , gAsicPage
    Put #f, , gAsicPalRgb
    Put #f, , gDmaAddr
    Put #f, , gDmaPrescaler
    Put #f, , gDmaEnabled
    Put #f, , gDmaIntPending
    Put #f, , gDmaPause
    Put #f, , gDmaLoops
    Put #f, , gDmaLoopAddr
    Put #f, , gPpiPortA
    Put #f, , gPpiPortB
    Put #f, , gPpiPortC
    Put #f, , gPpiControl
    Put #f, , gKeyRow
    Put #f, , gAyReg
    Put #f, , gAySel
    Put #f, , gAyToneCnt
    Put #f, , gAyToneOut
    Put #f, , gAyToneDiv
    Put #f, , gAyNoiseCnt
    Put #f, , gAyNoiseDiv
    Put #f, , gAyNoiseOut
    Put #f, , gAyNoiseLfsr
    Put #f, , gAyEnvDiv
    Put #f, , gAyEnvCnt
    Put #f, , gAyEnvPhase
    Put #f, , gAyEnvDir
    Put #f, , gAyEnvRunning
    Put #f, , gAyEnvHold
    Put #f, , gAyEnvLevel
    Put #f, , gAyClockAcc
    Put #f, , gAySampleNum
    Put #f, , gAySampleDen
    Put #f, , gFrameOriginT
    Put #f, , gFrameCycles
    Put #f, , gFrameLines
    Put #f, , gFrameLineCycles
    Put #f, , gFrameDmaOps
    Put #f, , gDisplayW
    Put #f, , gDisplayH
    Put #f, , gFrameReady
    Put #f, , gFrameRgb
    Close #f
    GX_StateSave = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    gLastError = "Save state failed: " & Err.Description
    GX_StateSave = False
End Function

'================================================
' GX_StateLoad
'================================================
Public Function GX_StateLoad(ByVal path As String, ByRef errMsg As String) As Boolean
    Dim f     As Long
    Dim magic As String * 8
    Dim ver   As Long
    Dim crc   As Long
    GX_StateLoad = False
    errMsg = ""
    On Error GoTo Fail
    If Not gCartLoaded Then
        errMsg = "No cartridge loaded."
        Exit Function
    End If
    If Not Util_FileExists(path) Then
        errMsg = "Save state not found: " & path
        Exit Function
    End If
    f = FreeFile
    Open path For Binary Access Read As #f
    Get #f, , magic
    Get #f, , ver
    Get #f, , crc
    If magic <> STATE_MAGIC Then
        errMsg = "Not a GX4KEmuVB6 save state."
        Close #f
        Exit Function
    End If
    If ver <> STATE_VERSION Then
        errMsg = "Unsupported save-state version " & CStr(ver) & "."
        Close #f
        Exit Function
    End If
    If crc <> gCartCrc Then
        errMsg = "Save state belongs to a different cartridge."
        Close #f
        Exit Function
    End If
    Get #f, , gFrameCount
    Get #f, , gZ80Cyc
    Get #f, , gZ80PC
    Get #f, , gZ80SP
    Get #f, , gZ80IX
    Get #f, , gZ80IY
    Get #f, , gZ80WZ
    Get #f, , gZ80A
    Get #f, , gZ80B
    Get #f, , gZ80C
    Get #f, , gZ80D
    Get #f, , gZ80E
    Get #f, , gZ80H
    Get #f, , gZ80L
    Get #f, , gZ80F
    Get #f, , gZ80A2
    Get #f, , gZ80B2
    Get #f, , gZ80C2
    Get #f, , gZ80D2
    Get #f, , gZ80E2
    Get #f, , gZ80H2
    Get #f, , gZ80L2
    Get #f, , gZ80F2
    Get #f, , gZ80I
    Get #f, , gZ80R
    Get #f, , gZ80IffDelay
    Get #f, , gZ80IM
    Get #f, , gZ80IntData
    Get #f, , gZ80Iff1
    Get #f, , gZ80Iff2
    Get #f, , gZ80Halted
    Get #f, , gZ80IntPending
    Get #f, , gZ80NmiPending
    Get #f, , gRam
    Get #f, , gCrtcReg
    Get #f, , gCrtcSel
    Get #f, , gCrtcRow
    Get #f, , gCrtcRaster
    Get #f, , gCrtcMa
    Get #f, , gCrtcSlCount
    Get #f, , gVSync
    Get #f, , gVSyncCountdown
    Get #f, , gVSyncLines
    Get #f, , gCrtcFrameLine
    Get #f, , gCrtcVDisplay
    Get #f, , gCrtcInAdjust
    Get #f, , gCrtcAdjustRemain
    Get #f, , gCrtcInterlacePending
    Get #f, , gCrtcInterlaceField
    Get #f, , gCrtcFieldCount
    Get #f, , gGaMode
    Get #f, , gGaPendingMode
    Get #f, , gGaPen
    Get #f, , gGaHwColour
    Get #f, , gGaLowerRom
    Get #f, , gGaUpperRom
    Get #f, , gGaRasterCount
    Get #f, , gGaIntPending
    Get #f, , gAsicLocked
    Get #f, , gAsicLockPos
    Get #f, , gAsicPageOn
    Get #f, , gAsicCartPage
    Get #f, , gAsicCartSlot
    Get #f, , gAsicUpperPage
    Get #f, , gAsicRasterLine
    Get #f, , gAsicRasterPending
    Get #f, , gAsicSplitLine
    Get #f, , gAsicSplitAddr
    Get #f, , gAsicSplitBase
    Get #f, , gAsicHScroll
    Get #f, , gAsicVScroll
    Get #f, , gAsicExtendBorder
    Get #f, , gAsicIntVector
    Get #f, , gAsicIntAutoClear
    Get #f, , gAsicFrameLine
    Get #f, , gAsicPage
    Get #f, , gAsicPalRgb
    Get #f, , gDmaAddr
    Get #f, , gDmaPrescaler
    Get #f, , gDmaEnabled
    Get #f, , gDmaIntPending
    Get #f, , gDmaPause
    Get #f, , gDmaLoops
    Get #f, , gDmaLoopAddr
    Get #f, , gPpiPortA
    Get #f, , gPpiPortB
    Get #f, , gPpiPortC
    Get #f, , gPpiControl
    Get #f, , gKeyRow
    Get #f, , gAyReg
    Get #f, , gAySel
    Get #f, , gAyToneCnt
    Get #f, , gAyToneOut
    Get #f, , gAyToneDiv
    Get #f, , gAyNoiseCnt
    Get #f, , gAyNoiseDiv
    Get #f, , gAyNoiseOut
    Get #f, , gAyNoiseLfsr
    Get #f, , gAyEnvDiv
    Get #f, , gAyEnvCnt
    Get #f, , gAyEnvPhase
    Get #f, , gAyEnvDir
    Get #f, , gAyEnvRunning
    Get #f, , gAyEnvHold
    Get #f, , gAyEnvLevel
    Get #f, , gAyClockAcc
    Get #f, , gAySampleNum
    Get #f, , gAySampleDen
    Get #f, , gFrameOriginT
    Get #f, , gFrameCycles
    Get #f, , gFrameLines
    Get #f, , gFrameLineCycles
    Get #f, , gFrameDmaOps
    Get #f, , gDisplayW
    Get #f, , gDisplayH
    Get #f, , gFrameReady
    Get #f, , gFrameRgb
    Close #f
    GX_StateLoad = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    errMsg = "Load state failed: " & Err.Description
End Function
