Attribute VB_Name = "modEmuAdapter"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' GX4KEmuVB6 adapter for the RetroUI VB6 v2.0.0 application shell.
' Hardware emulation, audio output and save-state serialization remain owned by
' the GX4000 core; RetroUI owns window/loop, menu, input, video presentation,
' screenshots, settings and the standard state slots.
'//////////////////////////////////////////////////////////////////////////////

Private Const PORT_SWAP_AUTO As Long = 0
Private Const PORT_SWAP_ON   As Long = 1
Private Const PORT_SWAP_OFF  As Long = 2

Private mLastError         As String
Private mGameTitle         As String
Private mSavesDir          As String
Private mStartupRom        As String
Private mExplicitRom       As Boolean
Private mForceMute         As Boolean
Private mTransferPath      As String
Private mOpenMenuWhenEmpty As Boolean
Private mCropOverscan      As Boolean
Private mPortSwapMode      As Long

'================================================
' DeviceTitle
'================================================
Private Function DeviceTitle() As String
    DeviceTitle = "Amstrad GX4000"
End Function

'================================================
' OnOffWord
'================================================
Private Function OnOffWord(ByVal v As Boolean) As String
    If v Then OnOffWord = "On" Else OnOffWord = "Off"
End Function

'================================================
' PortSwapLabel
'================================================
Private Function PortSwapLabel(ByVal mode As Long) As String
    Select Case mode
        Case PORT_SWAP_ON: PortSwapLabel = "On"
        Case PORT_SWAP_OFF: PortSwapLabel = "Off"
        Case Else: PortSwapLabel = "Auto"
    End Select
End Function

'================================================
' UpdatePortSwap
'================================================
Private Sub UpdatePortSwap()
    Select Case mPortSwapMode
        Case PORT_SWAP_ON
            gSwapControllerPorts = True
        Case PORT_SWAP_OFF
            gSwapControllerPorts = False
        Case Else
            gSwapControllerPorts = gCartLoaded And GX_TitleRequiresPortSwap(gCartCrc)
    End Select
End Sub

'================================================
' ChangePortSwap
'================================================
Private Sub ChangePortSwap(ByVal dir As Long)
    If dir < 0 Then
        If mPortSwapMode <= PORT_SWAP_AUTO Then mPortSwapMode = PORT_SWAP_OFF Else mPortSwapMode = mPortSwapMode - 1
    Else
        If mPortSwapMode >= PORT_SWAP_OFF Then mPortSwapMode = PORT_SWAP_AUTO Else mPortSwapMode = mPortSwapMode + 1
    End If
    RetroSettings_SetLong "PortSwap", mPortSwapMode
    RetroMenu_SetValue "input", "gx_port_swap", PortSwapLabel(mPortSwapMode)
    UpdatePortSwap
End Sub

'================================================
' QuickStatePath
'================================================
Private Function QuickStatePath(ByVal ext As String) As String
    Dim stem As String
    If Len(mSavesDir) = 0 Then mSavesDir = App.Path & "\saves"
    Util_EnsureDir mSavesDir
    stem = Util_SafeStem(Util_NoExt(Util_BaseName(gCartPath)))
    If Len(gCartEntry) > 0 Then stem = stem & "_" & Util_SafeStem(Util_NoExt(Util_BaseName(gCartEntry)))
    QuickStatePath = UiSlots_MakePath(mSavesDir, stem, ext)
End Function

'================================================
' UpdateGameTitle
'================================================
Private Sub UpdateGameTitle()
    If gCartLoaded Then
        mGameTitle = gCartTitle
        If Len(mGameTitle) = 0 Then
            mGameTitle = Util_NoExt(Util_BaseName(gCartPath))
        End If
    Else
        mGameTitle = ""
    End If
End Sub

'================================================
' SplitCommand
'================================================
Private Function SplitCommand(ByVal cmd As String) As String()
    Dim i     As Long
    Dim c     As String
    Dim t     As String
    Dim k     As Long
    Dim inQ   As Boolean
    Dim res() As String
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
    SplitCommand = res
End Function

'================================================
' ParseCommandLine
'================================================
Private Sub ParseCommandLine()
    Dim toks()   As String
    Dim i        As Long
    Dim a        As String
    Dim rom      As String
    Dim wantMute As Boolean
    Dim noAudio  As Boolean
    mStartupRom = ""
    mExplicitRom = False
    If Len(Command$) = 0 Then Exit Sub
    toks = SplitCommand(Command$)
    For i = 0 To UBound(toks)
        a = toks(i)
        If Len(a) > 0 Then
            If left$(a, 1) = "/" Or left$(a, 1) = "-" Then
                If StrComp(Mid$(a, 2), "mute", vbTextCompare) = 0 Then wantMute = True
                If StrComp(Mid$(a, 2), "noaudio", vbTextCompare) = 0 Then noAudio = True
            ElseIf Len(rom) = 0 Then
                rom = a
            End If
        End If
    Next i
    mForceMute = wantMute
    If wantMute Then gMuted = True
    If noAudio Then gUseAudio = False
    If Len(rom) > 0 Then
        mStartupRom = rom
        mExplicitRom = True
    End If
End Sub

'================================================
' MigrateLegacyBindings
'================================================
Private Sub MigrateLegacyBindings()
    Dim legacy As String
    If RetroSettings_HasKey("InputBindings") Then Exit Sub
    If Not RetroSettings_HasKey("Bindings") Then Exit Sub
    legacy = Trim$(RetroSettings_GetString("Bindings", ""))
    If Len(legacy) = 0 Then Exit Sub
    If InStr(1, legacy, ";", vbBinaryCompare) > 0 Then Exit Sub
    RetroSettings_SetString "InputBindings", Replace$(legacy, ",", ";")
End Sub

'================================================
' LoadCartPath
'================================================
Private Function LoadCartPath(ByVal Path As String) As Boolean
    Dim full     As String
    Dim errTxt   As String
    Dim autoPath As String
    mLastError = ""
    full = Util_AbsPath(Path)
    If Not GX_LoadFile(full, "", errTxt) Then
        mLastError = errTxt
        Exit Function
    End If
    GX_ResetMachine
    Audio_Clear
    gPaused = False
    If gAutoResume Then
        autoPath = QuickStatePath(".auto")
        If Util_FileExists(autoPath) Then
            If GX_StateLoad(autoPath, errTxt) Then
                Audio_Clear
            Else
                gLastError = errTxt
            End If
        End If
    End If
    UpdateGameTitle
    gRomDir = Util_DirName(full)
    RetroSettings_SetString "LastRom", full
    mOpenMenuWhenEmpty = False
    UpdatePortSwap
    LoadCartPath = True
End Function

'================================================
' EmuAdapter_GetInfo
'================================================
Public Sub EmuAdapter_GetInfo(ByRef info As RetroEmuInfo)
    info.DeviceName = DeviceTitle()
    info.ScreenWidth = GX_FB_W
    info.ScreenHeight = GX_FB_H
    info.aspectW = 4
    info.aspectH = 3
    info.TargetFps = 50.08
    info.DefaultVolume = 50
    info.DefaultMuted = False
    info.SupportsRotation = False
    info.DefaultRotation = RETRO_ROT_0
    info.RotationModes = 0
    info.AdapterHandlesRotation = False
    info.SupportsState = True
End Sub

'================================================
' EmuAdapter_Init
'================================================
Public Sub EmuAdapter_Init()
    Dim lastRom As String
    mLastError = ""
    mGameTitle = ""
    mForceMute = False
    mExplicitRom = False
    mStartupRom = ""
    mOpenMenuWhenEmpty = False
    mSavesDir = App.Path & "\saves"
    Util_EnsureDir mSavesDir
    gRomDir = App.Path & "\roms"
    If Not Util_DirExists(gRomDir) Then gRomDir = App.Path
    mTransferPath = App.Path & "\_gx_state_transfer.tmp"
    gAutoResume = RetroSettings_GetBool("AutoResume", True)
    gUseAudio = RetroSettings_GetBool("Audio", True)
    gMasterVolume = RetroSettings_GetLong("Volume", 50)
    gMuted = RetroSettings_GetBool("Muted", False)
    gGamepadEnabled = RetroSettings_GetBool("Gamepad", False)
    mCropOverscan = RetroSettings_GetBool("CropOverscan", True)
    mPortSwapMode = RetroSettings_GetLong("PortSwap", PORT_SWAP_AUTO)
    If mPortSwapMode < PORT_SWAP_AUTO Or mPortSwapMode > PORT_SWAP_OFF Then mPortSwapMode = PORT_SWAP_AUTO
    gSwapControllerPorts = False
    MigrateLegacyBindings
    ParseCommandLine
    If Len(mStartupRom) = 0 Then
        lastRom = RetroSettings_GetString("LastRom", "")
        If Len(lastRom) > 0 And Util_FileExists(lastRom) Then mStartupRom = lastRom
    End If
    If Len(mStartupRom) > 0 Then
        If Not LoadCartPath(mStartupRom) Then
            If mExplicitRom Then Exit Sub
            mLastError = ""
            GX_ResetMachine
        End If
    Else
        GX_ResetMachine
        mOpenMenuWhenEmpty = True
    End If
    UpdatePortSwap
    If gUseAudio Then
        If Not Audio_Init() Then gUseAudio = False
    End If
End Sub

'================================================
' EmuAdapter_Register
'================================================
Public Sub EmuAdapter_Register()
    Dim a       As Long
    Dim role    As Long
    Dim padCode As Long
    For a = 0 To GX_BIND_COUNT - 1
        RetroInput_DefineActionAt a, InputActionLabel(a), InputActionIcon(a)
        role = InputDefaultRole(a)
        If role >= 0 Then
            RetroInput_AddDefaultKeyForRole a, role
        Else
            RetroInput_AddDefaultKey a, InputDefaultKey(a)
        End If
        padCode = InputDefaultPadCode(a)
        If padCode <> 0 Then RetroInput_AddDefaultPad a, padCode
    Next a
    RetroMenu_AddItem "video", UI_ITEM_TOGGLE, "gx_crop_overscan", "Crop Overscan", OnOffWord(mCropOverscan), "Crop the CRT border and scale the active display to fill 4:3", UiIcons_Find("gx4k.video.crop")
    RetroMenu_AddItem "input", UI_ITEM_CHOICE, "gx_port_swap", "Controller Ports", PortSwapLabel(mPortSwapMode), "Auto swaps reversed-port games; On swaps Joystick 1 and 2", UiIcons_Find("gx4k.input.swaps")
End Sub

'================================================
' EmuAdapter_GetMediaFilter
'================================================
Public Function EmuAdapter_GetMediaFilter() As String
    EmuAdapter_GetMediaFilter = "GX4000 Cartridges (*.cpr;*.bin;*.zip)|*.cpr;*.bin;*.zip|" & "CPR cartridges (*.cpr)|*.cpr|" & "Raw EPROM images (*.bin)|*.bin|" & "ZIP archives (*.zip)|*.zip|" & "All files (*.*)|*.*"
End Function

'================================================
' EmuAdapter_GetMediaDialogTitle
'================================================
Public Function EmuAdapter_GetMediaDialogTitle() As String
    EmuAdapter_GetMediaDialogTitle = "Open GX4000 Cartridge"
End Function

'================================================
' EmuAdapter_GetMediaStartDir
'================================================
Public Function EmuAdapter_GetMediaStartDir() As String
    If Len(gRomDir) > 0 Then
        On Error Resume Next
        If Len(dir$(gRomDir, vbDirectory)) > 0 Then
            EmuAdapter_GetMediaStartDir = gRomDir
            Exit Function
        End If
        On Error GoTo 0
    End If
    EmuAdapter_GetMediaStartDir = App.Path
End Function

'================================================
' EmuAdapter_GetStartupMedia
'================================================
Public Function EmuAdapter_GetStartupMedia() As String
    EmuAdapter_GetStartupMedia = ""
End Function

'================================================
' EmuAdapter_GetGameTitle
'================================================
Public Function EmuAdapter_GetGameTitle() As String
    EmuAdapter_GetGameTitle = mGameTitle
End Function

'================================================
' EmuAdapter_GetMediaHash
' Uppercase MD5 of the extracted cartridge payload (not the ZIP container).
'================================================
Public Function EmuAdapter_GetMediaHash() As String
    If gCartLoaded Then EmuAdapter_GetMediaHash = gCartMediaHash
End Function

'================================================
' EmuAdapter_LoadMedia
'================================================
Public Function EmuAdapter_LoadMedia(ByVal Path As String) As Boolean
    EmuAdapter_LoadMedia = LoadCartPath(Path)
End Function

'================================================
' EmuAdapter_Reset
'================================================
Public Sub EmuAdapter_Reset()
    mLastError = ""
    If Not gCartLoaded Then Exit Sub
    GX_ResetMachine
    Audio_Clear
    gPaused = False
    UpdateGameTitle
    UpdatePortSwap
End Sub

'================================================
' EmuAdapter_RunFrame
'================================================
Public Function EmuAdapter_RunFrame() As Boolean
    If Not gCartLoaded Then
        If mOpenMenuWhenEmpty Then
            mOpenMenuWhenEmpty = False
            Ui_Open
        End If
        Exit Function
    End If
    GX_SyncInputsFromShell
    GX_RunFrame
    GXOut_UpdateDib
    Audio_Service
    EmuAdapter_RunFrame = True
End Function

'================================================
' EmuAdapter_GetFrameDib
' Emulator-owned 32-bpp top-down DIB; RetroUI presents/saves it directly.
'================================================
Public Function EmuAdapter_GetFrameDib(ByRef width As Long, ByRef height As Long) As Long
    width = GX_FB_W
    height = GX_FB_H
    If mCropOverscan Then
        RetroVideo_SetSourceRect gPresentCropX, gPresentCropY, gPresentCropW, gPresentCropH
    Else
        RetroVideo_SetSourceRect 0, 0, 0, 0
    End If
    EmuAdapter_GetFrameDib = GXOut_DibPtr()
End Function

'================================================
' EmuAdapter_SaveState
'================================================
Public Function EmuAdapter_SaveState(ByRef Data() As Byte) As Boolean
    mLastError = ""
    If Not GX_StateSave(mTransferPath) Then
        mLastError = gLastError
        Exit Function
    End If
    If Not Util_ReadFile(mTransferPath, Data) Then
        mLastError = "State transfer read failed"
        On Error Resume Next
        Kill mTransferPath
        Exit Function
    End If
    On Error Resume Next
    Kill mTransferPath
    EmuAdapter_SaveState = True
End Function

'================================================
' EmuAdapter_LoadState
'================================================
Public Function EmuAdapter_LoadState(ByRef Data() As Byte) As Boolean
    Dim errTxt As String
    mLastError = ""
    If Not Util_WriteFile(mTransferPath, Data) Then
        mLastError = "State transfer write failed"
        Exit Function
    End If
    If Not GX_StateLoad(mTransferPath, errTxt) Then
        mLastError = errTxt
        On Error Resume Next
        Kill mTransferPath
        Exit Function
    End If
    On Error Resume Next
    Kill mTransferPath
    Audio_Clear
    UpdateGameTitle
    EmuAdapter_LoadState = True
End Function

'================================================
' EmuAdapter_SetAudio
'================================================
Public Sub EmuAdapter_SetAudio(ByVal volume As Long, ByVal muted As Boolean)
    If volume < 0 Then volume = 0
    If volume > 100 Then volume = 100
    gMasterVolume = volume
    gMuted = muted Or mForceMute
    If gMuted And gUseAudio And gAudioOK Then Audio_Clear
End Sub

'================================================
' EmuAdapter_SetPaused
'================================================
Public Sub EmuAdapter_SetPaused(ByVal paused As Boolean)
    gPaused = paused
    If paused And gUseAudio And gAudioOK Then Audio_Clear
End Sub

'================================================
' EmuAdapter_RefreshMenu
'================================================
Public Sub EmuAdapter_RefreshMenu()
    RetroMenu_SetValue "video", "gx_crop_overscan", OnOffWord(mCropOverscan)
    RetroMenu_SetValue "input", "gx_port_swap", PortSwapLabel(mPortSwapMode)
End Sub

'================================================
' EmuAdapter_MenuAction
'================================================
Public Function EmuAdapter_MenuAction(ByVal key As String) As Boolean
    If key = "gx_crop_overscan" Then
        mCropOverscan = Not mCropOverscan
        RetroSettings_SetBool "CropOverscan", mCropOverscan
        RetroMenu_SetValue "video", "gx_crop_overscan", OnOffWord(mCropOverscan)
        EmuAdapter_MenuAction = True
    ElseIf key = "gx_port_swap" Then
        ChangePortSwap 1
        EmuAdapter_MenuAction = True
    End If
End Function

'================================================
' EmuAdapter_MenuChange
'================================================
Public Function EmuAdapter_MenuChange(ByVal key As String, ByVal dir As Long) As Boolean
    If key = "gx_port_swap" Then
        ChangePortSwap dir
        EmuAdapter_MenuChange = True
    End If
End Function

'================================================
' EmuAdapter_GetLastError
'================================================
Public Function EmuAdapter_GetLastError() As String
    EmuAdapter_GetLastError = mLastError
End Function

'================================================
' EmuAdapter_Shutdown
'================================================
Public Sub EmuAdapter_Shutdown()
    On Error Resume Next
    If gCartLoaded And gAutoResume And Len(mSavesDir) > 0 Then GX_StateSave QuickStatePath(".auto")
    Audio_Shutdown
    GXOut_Shutdown
End Sub

'================================================
' EmuAdapter_GetTargetFps
'================================================
Public Function EmuAdapter_GetTargetFps() As Double
    EmuAdapter_GetTargetFps = 50.08
End Function
