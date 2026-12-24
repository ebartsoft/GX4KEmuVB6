Attribute VB_Name = "modGXGlobals"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Shared Amstrad GX4000 machine, video, audio and front-end state.
'//////////////////////////////////////////////////////////////////////////////

Public Const GX_FB_W        As Long = 768
Public Const GX_FB_H        As Long = 320
Public Const GX_MAX_CART    As Long = 524288
Public Const GX_CART_PAGE   As Long = 16384
Public Const GX_CART_PAGES  As Long = 32
Public Const GX_STD_FRAME_T As Long = 79872
Public Const GX_STD_LINES   As Long = 312
Public Const GX_AUDIO_RATE  As Long = 44100

' ---------------------------------------------------------------------------
' Cartridge
' ---------------------------------------------------------------------------
Public gCart(0 To GX_MAX_CART - 1)           As Long
Public gCartPresent(0 To GX_CART_PAGES - 1)  As Boolean
Public gCartLoaded                           As Boolean
Public gCartPath                             As String
Public gCartEntry                            As String
Public gCartTitle                            As String
Public gCartCrc                              As Long
Public gCartCrcOk                            As Boolean
Public gCartKind                             As String
Public gCartMediaHash                        As String
' ---------------------------------------------------------------------------
' Z80 test harness (headless CPU trace only)
' ---------------------------------------------------------------------------
Public gCpuTestMode                          As Boolean
Public gTestMem(0 To 65535)                  As Long
Public gTestIo                               As Long
' ---------------------------------------------------------------------------
' RAM, CRTC, Gate Array, ASIC
' ---------------------------------------------------------------------------
Public gRam(0 To 65535)                      As Long
Public gCrtcReg(0 To 17)                     As Long
Public gCrtcSel                              As Long
Public gCrtcRow                              As Long
Public gCrtcRaster                           As Long
Public gCrtcMa                               As Long
Public gCrtcSlCount                          As Long
Public gVSync                                As Boolean
Public gVSyncCountdown                       As Long
Public gVSyncLines                           As Long
Public gCrtcFrameLine                        As Long
Public gCrtcVDisplay                         As Boolean
Public gCrtcInAdjust                         As Boolean
Public gCrtcAdjustRemain                     As Long
Public gCrtcInterlacePending                 As Boolean
Public gCrtcInterlaceField                   As Long
Public gCrtcFieldCount                       As Long
Public gCrtcLineStartT                       As Long
Public gCrtcLineCharT                        As Long
Public gGaMode                               As Long
Public gGaPendingMode                        As Long
Public gGaPen                                As Long
Public gGaHwColour(0 To 16)                  As Long
Public gGaLowerRom                           As Boolean
Public gGaUpperRom                           As Boolean
Public gGaRasterCount                        As Long
Public gGaIntPending                         As Boolean
Public gAsicLocked                           As Boolean
Public gAsicLockPos                          As Long
Public gAsicPageOn                           As Boolean
Public gAsicPage(0 To 16383)                 As Long
Public gAsicPalRgb(0 To 31)                  As Long
Public gAsicCartPage                         As Long
Public gAsicCartSlot                         As Long
Public gAsicUpperPage                        As Long
Public gAsicRasterLine                       As Long
Public gAsicRasterPending                    As Boolean
Public gAsicSplitLine                        As Long
Public gAsicSplitAddr                        As Long
Public gAsicSplitBase                        As Long
Public gAsicHScroll                          As Long
Public gAsicVScroll                          As Long
Public gAsicExtendBorder                     As Boolean
Public gAsicIntVector                        As Long
Public gAsicIntAutoClear                     As Boolean
Public gAsicFrameLine                        As Long
' DMA sound channels.
Public gDmaAddr(0 To 2)                      As Long
Public gDmaPrescaler(0 To 2)                 As Long
Public gDmaEnabled(0 To 2)                   As Boolean
Public gDmaIntPending(0 To 2)                As Boolean
Public gDmaPause(0 To 2)                     As Long
Public gDmaLoops(0 To 2)                     As Long
Public gDmaLoopAddr(0 To 2)                  As Long
' 8255 PPI.
Public gPpiPortA                             As Long
Public gPpiPortB                             As Long
Public gPpiPortC                             As Long
Public gPpiControl                           As Long
Public gKeyRow                               As Long
' AY-3-8912.
Public gAyReg(0 To 15)                       As Long
Public gAySel                                As Long
Public gAyToneCnt(0 To 2)                    As Long
Public gAyToneOut(0 To 2)                    As Long
Public gAyToneDiv                            As Long
Public gAyNoiseCnt                           As Long
Public gAyNoiseDiv                           As Long
Public gAyNoiseOut                           As Long
Public gAyNoiseLfsr                          As Long
Public gAyEnvDiv                             As Long
Public gAyEnvCnt                             As Long
Public gAyEnvPhase                           As Long
Public gAyEnvDir                             As Long
Public gAyEnvRunning                         As Boolean
Public gAyEnvHold                            As Boolean
Public gAyEnvLevel                           As Long
Public gAyDebugTicks                         As Long
Public gAyDebugToggles(0 To 2)               As Long
Public gAyClockAcc                           As Long
Public gAySampleNum                          As Long
Public gAySampleDen                          As Long
' ---------------------------------------------------------------------------
' Input (pressed = True)
' ---------------------------------------------------------------------------
Public gInP1Up                               As Boolean
Public gInP1Down                             As Boolean
Public gInP1Left                             As Boolean
Public gInP1Right                            As Boolean
Public gInP1Fire1                            As Boolean
Public gInP1Fire2                            As Boolean
Public gInP2Up                               As Boolean
Public gInP2Down                             As Boolean
Public gInP2Left                             As Boolean
Public gInP2Right                            As Boolean
Public gInP2Fire1                            As Boolean
Public gInP2Fire2                            As Boolean
Public gInPause                              As Boolean
Public gInReturn                             As Boolean
Public gSwapControllerPorts                  As Boolean
' ---------------------------------------------------------------------------
' Video output and frame statistics
' ---------------------------------------------------------------------------
Public gFrameRgb(0 To GX_FB_W * GX_FB_H - 1) As Long
Public gDisplayW                             As Long
Public gDisplayH                             As Long
Public gPresentCropX                         As Long
Public gPresentCropY                         As Long
Public gPresentCropW                         As Long
Public gPresentCropH                         As Long
Public gFrameCount                           As Long
Public gFrameReady                           As Boolean
Public gFrameCycles                          As Long
Public gFrameLines                           As Long
Public gFrameLineCycles                      As Long
Public gFrameDmaOps                          As Long
Public gFrameOriginT                         As Long
' Mode decoder tables: pen value and horizontal clocks per logical pixel.
Public gDecPen(0 To 3, 0 To 255, 0 To 7)     As Long
Public gDecPix(0 To 3)                       As Long
Public gDecWidth(0 To 3)                     As Long
Public gTablesReady                          As Boolean
' ---------------------------------------------------------------------------
' Host settings / shared UI state
' ---------------------------------------------------------------------------
Public gLastError                            As String
Public gMuted                                As Boolean
Public gMasterVolume                         As Long
Public gUseAudio                             As Boolean
Public gBilinearFilter                       As Boolean
Public gGamepadEnabled                       As Boolean
Public gFullscreenTopmost                    As Boolean
Public gUiHudEnabled                         As Boolean
Public gUiHudMode                            As Long
Public gUiHudCorner                          As Long
Public gUiNotifyEnabled                      As Boolean
Public gUiPointerMode                        As Long
Public gLetterboxR                           As Long
Public gLetterboxG                           As Long
Public gLetterboxB                           As Long
Public gUiSlot                               As Long
Public gRomDir                               As String
Public gSavesDir                             As String
Public gPaused                               As Boolean
Public gAutoResume                           As Boolean
Public gMachineProfile                       As String
