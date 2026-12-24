Attribute VB_Name = "modUiHost"
Option Explicit

' GX4KEmuVB6 headless UI-only fixture for the RetroUI VB6 v2.0.0 menu model.
' The GUI build uses the real RetroUI shell and modEmuAdapter instead.

Public Const GXUI_ACT_NONE       As Long = 0
Public Const GXUI_ACT_RESUME     As Long = 1
Public Const GXUI_ACT_RESET      As Long = 2
Public Const GXUI_ACT_OPEN       As Long = 3
Public Const GXUI_ACT_SAVE       As Long = 4
Public Const GXUI_ACT_LOAD       As Long = 5
Public Const GXUI_ACT_SHOT       As Long = 6
Public Const GXUI_ACT_FULLSCREEN As Long = 9
Public Const GXUI_ACT_EXIT       As Long = 10
Public Const GXUI_ACT_SYNC_AUDIO As Long = 11
Public Const GXUI_ACT_COPY_HASH  As Long = 12

Public gGxUiAction      As Long
Public gGxUiArg         As Long
Private mBuilt          As Boolean
Private mPgMain         As Long
Private mPgState        As Long
Private mPgVideo        As Long
Private mPgAudio        As Long
Private mPgInput        As Long
Private mPgSystem       As Long
Private mPgUi           As Long
Private mItSound        As Long
Private mItVolume       As Long
Private mItFull         As Long
Private mItFullTop      As Long
Private mItBilinear     As Long
Private mItSlot         As Long
Private mItGamepad      As Long
Private mItFocusPause   As Long
Private mItPointer      As Long
Private mItCopyHash     As Long
Private mItHud          As Long
Private mItHudMode      As Long
Private mItHudCorner    As Long
Private mItNotify       As Long
Private mItLbR          As Long
Private mItLbG          As Long
Private mItLbB          As Long
Private mHotFirst       As Long
Private mItHotReset     As Long
Private mInputBindFirst As Long
Private mItInputReset   As Long
Private mCaptureKind    As Long
Private mCaptureAction  As Long
Private mFocusPause     As Boolean

'================================================
' SetAction
'================================================
Private Sub SetAction(ByVal act As Long, ByVal arg As Long)
    gGxUiAction = act
    gGxUiArg = arg
End Sub

'================================================
' GxUiHost_TakeAction
'================================================
Public Function GxUiHost_TakeAction(ByRef arg As Long) As Long
    GxUiHost_TakeAction = gGxUiAction
    arg = gGxUiArg
    gGxUiAction = GXUI_ACT_NONE
    gGxUiArg = 0
End Function

'================================================
' ActionLabel
'================================================
Private Function ActionLabel(ByVal actionId As Long) As String
    ActionLabel = InputActionLabel(actionId)
End Function

'================================================
' DeviceTitle
'================================================
Private Function DeviceTitle() As String
    DeviceTitle = "Amstrad GX4000"
End Function

'================================================
' HotkeyIcon
'================================================
Private Function HotkeyIcon(ByVal actionId As Long) As Long
    If actionId >= 0 And actionId <= 9 Then
        HotkeyIcon = UiIcons_Find("ui.hot_" & CStr(actionId))
    Else
        HotkeyIcon = UiIcons_Find("ui.hot_0")
    End If
End Function

'================================================
' GxUiHost_Build
'================================================
Public Sub GxUiHost_Build()
    Dim p                                 As Long
    Dim a                                 As Long
    Dim act                               As Long
    Dim it                                As Long
    Dim bindIcons(0 To GX_BIND_COUNT - 1) As Long
    Dim hotIcons(0 To UI_HOT_COUNT - 1)   As Long
    If gUiSlot < 1 Or gUiSlot > 5 Then gUiSlot = 1
    gGxUiAction = GXUI_ACT_NONE
    gGxUiArg = 0
    mCaptureKind = 0
    mCaptureAction = -1
    Ui_Reset
    Ui_SetTitle DeviceTitle()
    For a = 0 To GX_BIND_COUNT - 1
        bindIcons(a) = InputActionIcon(a)
    Next a
    For a = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(a)
        If act >= 0 Then hotIcons(act) = HotkeyIcon(act)
    Next a
    p = Ui_AddPage("main", "Main Menu", "Main")
    mPgMain = p
    Ui_AddItem p, UI_ITEM_ACTION, "resume", "Resume", "", "Return to the game", UiIcons_Find("main.resume"), True
    Ui_AddItem p, UI_ITEM_ACTION, "reset", "Reset", "", "Restart the emulated machine", UiIcons_Find("main.reset"), True
    Ui_AddItem p, UI_ITEM_ACTION, "open", "Open Media", "", "Load a game image or archive", UiIcons_Find("main.open"), True
    Ui_AddItem p, UI_ITEM_ACTION, "shot", "Screenshot", "", "Save a BMP screenshot of the game frame", UiIcons_Find("main.shot"), True
    Ui_AddItem p, UI_ITEM_ACTION, "exit", "Exit", "", "Close the emulator", UiIcons_Find("main.exit"), True
    p = Ui_AddPage("state", "Save States", "State")
    mPgState = p
    mItSlot = Ui_AddItem(p, UI_ITEM_CHOICE, "slot", "State Slot", "Slot 1", "Select save slot 1-5", UiIcons_Find("state.slot"), True)
    Ui_AddItem p, UI_ITEM_ACTION, "save", "Save State", "", "Save to the selected slot", UiIcons_Find("state.save"), True
    Ui_AddItem p, UI_ITEM_ACTION, "load", "Load State", "", "Load from the selected slot", UiIcons_Find("state.load"), True
    p = Ui_AddPage("video", "Video", "Video")
    mPgVideo = p
    mItFull = Ui_AddItem(p, UI_ITEM_TOGGLE, "fullscreen", "Fullscreen", "Off", "Toggle borderless fullscreen (Alt+Enter)", UiIcons_Find("video.fullscreen"), True)
    mItFullTop = Ui_AddItem(p, UI_ITEM_TOGGLE, "full_topmost", "Always-on-Top", "Off", "Keep the fullscreen window above other windows", UiIcons_Find("video.full_topmost"), True)
    mItBilinear = Ui_AddItem(p, UI_ITEM_TOGGLE, "bilinear", "Bilinear Filter", "Off", "Smooth the game image with bilinear filtering", UiIcons_Find("video.bilinear"), True)
    p = Ui_AddPage("audio", "Audio", "Audio")
    mPgAudio = p
    mItSound = Ui_AddItem(p, UI_ITEM_TOGGLE, "sound", "Sound", "On", "Mute or unmute emulator audio", UiIcons_Find("audio.sound"), True)
    mItVolume = Ui_AddItem(p, UI_ITEM_RANGE, "volume", "Volume", "50%", "Left/Right adjust volume by 5", UiIcons_Find("audio.volume"), True)
    p = Ui_AddPage("input", "Input", "Input")
    mPgInput = p
    mInputBindFirst = 0
    For a = 0 To GX_BIND_COUNT - 1
        Ui_AddItem p, UI_ITEM_KEY, "bind_" & CStr(a), ActionLabel(a), InputBindingDisplay(a), "Press Confirm to rebind key or pad control", bindIcons(a), True
    Next a
    mItInputReset = Ui_AddItem(p, UI_ITEM_ACTION, "reset_defaults", "Reset Defaults", "", "Restore default keyboard and pad bindings", UiIcons_Find("input.reset_defaults"), True)
    p = Ui_AddPage("system", "System", "System")
    mPgSystem = p
    mItGamepad = Ui_AddItem(p, UI_ITEM_TOGGLE, "gamepad", "Gamepad", "Off", "Enable optional gamepads", UiIcons_Find("system.gamepad"), True)
    mItFocusPause = Ui_AddItem(p, UI_ITEM_TOGGLE, "focus_pause", "Pause On Focus Loss", "Off", "Pause emulation when the window loses focus", UiIcons_Find("system.focus_pause"), True)
    mItPointer = Ui_AddItem(p, UI_ITEM_CHOICE, "pointer", "Mouse Pointer", "Idle", "Never: always visible; idle: hides after 3s; always: hidden", UiIcons_Find("system.pointer"), True)
    mItCopyHash = Ui_AddItem(p, UI_ITEM_ACTION, "copy_hash", "Copy Media Hash", "", "Copy the MD5 hash of the loaded ROM to the clipboard", UiIcons_Find("system.copy_hash"), False)
    p = Ui_AddPage("ui", "RetroUI Settings", "UI")
    mPgUi = p
    mItHud = Ui_AddItem(p, UI_ITEM_TOGGLE, "hud", "Info Overlay", "Off", "Show the FPS/status badge over the game", UiIcons_Find("ui.hud"), True)
    mItHudMode = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_mode", "Overlay Mode", "Clear", "Compact / Detailed / Clear", UiIcons_Find("ui.hud_mode"), True)
    mItHudCorner = Ui_AddItem(p, UI_ITEM_CHOICE, "hud_corner", "Overlay Corner", "Top Left", "Where to place the RetroUI info badge", UiIcons_Find("ui.hud_corner"), True)
    mItNotify = Ui_AddItem(p, UI_ITEM_TOGGLE, "notify", "Notifications", "On", "Show RetroUI notifications during gameplay", UiIcons_Find("ui.notify"), True)
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_ui_bg", "", "", "", -1, False
    mItLbR = Ui_AddItem(p, UI_ITEM_RANGE, "lb_r", "Background R", "0", "Red channel of the background", UiIcons_Find("ui.lb_r"), True)
    mItLbG = Ui_AddItem(p, UI_ITEM_RANGE, "lb_g", "Background G", "0", "Green channel of the background", UiIcons_Find("ui.lb_g"), True)
    mItLbB = Ui_AddItem(p, UI_ITEM_RANGE, "lb_b", "Background B", "0", "Blue channel of the background", UiIcons_Find("ui.lb_b"), True)
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_hotkeys", "", "", "", -1, False
    mHotFirst = -1
    For a = 0 To UI_HOT_COUNT - 1
        act = UiHotkeys_DisplayAction(a)
        If act >= 0 Then
            it = Ui_AddItem(p, UI_ITEM_KEY, "hot_" & CStr(act), UiHotkeys_ActionLabel(act), UiHotkeys_KeyName(UiHotkeys_GetKey(act)), "Press Confirm to rebind RetroUI hotkey", hotIcons(act), True)
            If mHotFirst < 0 Then mHotFirst = it
        End If
    Next a
    Ui_AddItem p, UI_ITEM_SEPARATOR, "sep_reset_hotkeys", "", "", "", -1, False
    mItHotReset = Ui_AddItem(p, UI_ITEM_ACTION, "hot_reset", "Reset Hotkeys", "", "Restore default RetroUI shortcuts", UiIcons_Find("ui.hot_reset"), True)
    mBuilt = True
    GxUiHost_Refresh
End Sub

'================================================
' GxUiHost_Init
'================================================
Public Sub GxUiHost_Init()
    If Not mBuilt Then GxUiHost_Build
End Sub

'================================================
' HudModeLabel
'================================================
Private Function HudModeLabel(ByVal v As Long) As String
    If v = UI_HUD_MODE_DETAILED Then
        HudModeLabel = "Detailed"
    ElseIf v = UI_HUD_MODE_CLEAR Then
        HudModeLabel = "Clear"
    Else
        HudModeLabel = "Compact"
    End If
End Function

'================================================
' HudCornerLabel
'================================================
Private Function HudCornerLabel(ByVal v As Long) As String
    Select Case v
        Case UI_HUD_TR: HudCornerLabel = "Top Right"
        Case UI_HUD_BL: HudCornerLabel = "Bottom Left"
        Case UI_HUD_BR: HudCornerLabel = "Bottom Right"
        Case Else: HudCornerLabel = "Top Left"
    End Select
End Function

'================================================
' PointerModeLabel
'================================================
Private Function PointerModeLabel(ByVal v As Long) As String
    If v = UI_POINTER_NEVER Then
        PointerModeLabel = "Never"
    ElseIf v = UI_POINTER_ALWAYS Then
        PointerModeLabel = "Always"
    Else
        PointerModeLabel = "Idle"
    End If
End Function

'================================================
' GxUiHost_ApplyPointerSettings
'================================================
Public Sub GxUiHost_ApplyPointerSettings()
    UiPointer_SetMode gUiPointerMode
End Sub

'================================================
' GxUiHost_ApplyHudSettings
'================================================
Public Sub GxUiHost_ApplyHudSettings()
    Ui_HudSetEnabled gUiHudEnabled
    If gUiHudCorner < 0 Or gUiHudCorner >= UI_HUD_CORNER_COUNT Then gUiHudCorner = UI_HUD_TL
    Ui_HudSetCorner gUiHudCorner
    If gUiHudMode < 0 Or gUiHudMode >= UI_HUD_MODE_COUNT Then gUiHudMode = UI_HUD_MODE_CLEAR
    Ui_HudSetMode gUiHudMode
End Sub

'================================================
' GxUiHost_ToggleHud
' Shared Info Overlay toggle for the settings item and UI_HOT_INFO hotkey.
'================================================
Public Sub GxUiHost_ToggleHud(ByVal announce As Boolean, ByVal nowMs As Long)
    gUiHudEnabled = Not gUiHudEnabled
    GxUiHost_ApplyHudSettings
    If announce Then
        If gUiHudEnabled Then
            GxUiHost_Notify "Info Overlay enabled", UI_NOTIFY_INFO, nowMs
        Else
            GxUiHost_Notify "Info Overlay disabled", UI_NOTIFY_INFO, nowMs
        End If
    End If
End Sub

'================================================
' GxUiHost_ApplyBackColor
'================================================
Public Sub GxUiHost_ApplyBackColor()
    If gLetterboxR < 0 Then gLetterboxR = 0
    If gLetterboxR > 255 Then gLetterboxR = 255
    If gLetterboxG < 0 Then gLetterboxG = 0
    If gLetterboxG > 255 Then gLetterboxG = 255
    If gLetterboxB < 0 Then gLetterboxB = 0
    If gLetterboxB > 255 Then gLetterboxB = 255
    UiPresent_SetBackColor gLetterboxR, gLetterboxG, gLetterboxB
    GXOut_SetBackColor gLetterboxR, gLetterboxG, gLetterboxB
End Sub

'================================================
' GxUiHost_Refresh
'================================================
Public Sub GxUiHost_Refresh()
    Dim s As String
    Dim a As Long
    If Not mBuilt Then Exit Sub
    Ui_SetTitle DeviceTitle()
    If gUseAudio Then
        Ui_SetItemEnabled mPgAudio, mItSound, True
        If gMuted Then s = "Off" Else s = "On"
    Else
        Ui_SetItemEnabled mPgAudio, mItSound, False
        s = "Off"
    End If
    Ui_SetItemValue mPgAudio, mItSound, s
    Ui_SetItemValue mPgAudio, mItVolume, CStr(gMasterVolume) & "%"
    If UiFullscreen_IsActive() Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFull, s
    If gFullscreenTopmost Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItFullTop, s
    If gBilinearFilter Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgVideo, mItBilinear, s
    Ui_SetItemValue mPgState, mItSlot, "Slot " & CStr(gUiSlot)
    If gGamepadEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgSystem, mItGamepad, s
    If mFocusPause Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgSystem, mItFocusPause, s
    Ui_SetItemValue mPgSystem, mItPointer, PointerModeLabel(gUiPointerMode)
    Ui_SetItemEnabled mPgSystem, mItCopyHash, False
    For a = 0 To GX_BIND_COUNT - 1
        Ui_SetItemValue mPgInput, mInputBindFirst + a, InputBindingDisplay(a)
    Next a
    If gUiHudEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItHud, s
    Ui_SetItemValue mPgUi, mItHudMode, HudModeLabel(gUiHudMode)
    Ui_SetItemValue mPgUi, mItHudCorner, HudCornerLabel(gUiHudCorner)
    If gUiNotifyEnabled Then s = "On" Else s = "Off"
    Ui_SetItemValue mPgUi, mItNotify, s
    Ui_SetItemValue mPgUi, mItLbR, CStr(gLetterboxR)
    Ui_SetItemValue mPgUi, mItLbG, CStr(gLetterboxG)
    Ui_SetItemValue mPgUi, mItLbB, CStr(gLetterboxB)
    For a = 0 To UI_HOT_COUNT - 1
        Ui_SetItemValue mPgUi, mHotFirst + a, UiHotkeys_KeyName(UiHotkeys_GetKey(UiHotkeys_DisplayAction(a)))
    Next a
    GxUiHost_ApplyHudSettings
    GxUiHost_ApplyPointerSettings
    GxUiHost_ApplyBackColor
End Sub

'================================================
' GxUiHost_UpdateHud
'================================================
Public Sub GxUiHost_UpdateHud(ByVal fps As Double, ByVal paused As Boolean)
    Dim s     As String
    Dim title As String
    GxUiHost_ApplyHudSettings
    Ui_HudClearLines
    s = Format$(fps, "0.0") & " FPS"
    If paused Then s = s & "  Paused"
    If gUiHudMode = UI_HUD_MODE_DETAILED Then
        If gMuted Then s = s & "  Mute" Else s = s & "  Vol " & CStr(gMasterVolume) & "%"
        Ui_HudSetLine 0, s
        Ui_HudSetLine 1, DeviceTitle()
        If gCartLoaded Then title = gCartTitle Else title = "No cartridge"
        If Len(title) > 24 Then title = Left$(title, 21) & "..."
        Ui_HudSetLine 2, title
    Else
        If gMuted Then s = s & "  Mute"
        Ui_HudSetLine 0, s
    End If
End Sub

'================================================
' GxUiHost_Notify
'================================================
Public Sub GxUiHost_Notify(ByVal msg As String, ByVal kind As Long, ByVal nowMs As Long)
    If gUiNotifyEnabled Then Ui_Notify msg, kind, nowMs
End Sub

'================================================
' GxUiHost_NotifyScreenshot
'================================================
Public Sub GxUiHost_NotifyScreenshot(ByVal ok As Boolean, ByVal nowMs As Long)
    If Not gUiNotifyEnabled Then Exit Sub
    If ok Then
        Ui_Notify "Screenshot saved", UI_NOTIFY_SCREENSHOT, nowMs
    Else
        Ui_Notify "Screenshot failed", UI_NOTIFY_WARN, nowMs
    End If
End Sub

'================================================
' GxUiHost_NotifyTimeLeft
'================================================
Public Function GxUiHost_NotifyTimeLeft(ByVal nowMs As Long) As Long
    If Not gUiNotifyEnabled Then Exit Function
    GxUiHost_NotifyTimeLeft = Ui_NotifyTimeLeft(nowMs)
End Function

'================================================
' GxUiHost_CaptureBackdrop
'================================================
Public Sub GxUiHost_CaptureBackdrop()
    Dim x  As Long
    Dim y  As Long
    Dim sx As Long
    Dim sy As Long
    Dim c  As Long
    Dim r  As Long
    Dim g  As Long
    Dim b  As Long
    If Not gCartLoaded Or gDisplayW < 16 Or gDisplayH < 16 Then
        gUiHasBackdrop = False
        Exit Sub
    End If
    For y = 0 To UI_H - 1
        sy = (y * gDisplayH) \ UI_H
        For x = 0 To UI_W - 1
            sx = (x * gDisplayW) \ UI_W
            c = gFrameRgb(sy * GX_FB_W + sx)
            r = ((c \ 65536) And &HFF&) \ 4
            g = ((c \ 256) And &HFF&) \ 4
            b = (c And &HFF&) \ 4
            gUiBackdrop(y * UI_W + x) = r * 65536 + g * 256 + b
        Next x
    Next y
    gUiHasBackdrop = True
End Sub

'================================================
' GxUiHost_OpenMenu
'================================================
Public Sub GxUiHost_OpenMenu()
    GxUiHost_Init
    GxUiHost_Refresh
    GxUiHost_CaptureBackdrop
    mCaptureKind = 0
    mCaptureAction = -1
    Ui_Open
End Sub

'================================================
' GxUiHost_KeyAction
'================================================
Public Function GxUiHost_KeyAction(ByVal keyCode As Long, ByVal shift As Long, ByRef action As Long) As Boolean
    GxUiHost_KeyAction = UiKeys_ActionForKey(keyCode, shift, action)
End Function

'================================================
' GxUiHost_CaptureKey
'================================================
Public Function GxUiHost_CaptureKey(ByVal keyCode As Long, ByVal nowMs As Long) As Boolean
    Dim nm As String
    If Not Ui_IsCapturing() Then Exit Function
    GxUiHost_CaptureKey = True
    If keyCode = 27 Then
        Ui_EndKeyCapture
        mCaptureKind = 0
        mCaptureAction = -1
        GxUiHost_Notify "Rebind cancelled", UI_NOTIFY_INFO, nowMs
        GxUiHost_Refresh
        Exit Function
    End If
    If mCaptureKind = 2 Then
        If UiHotkeys_KeyReserved(keyCode) Then
            GxUiHost_Notify "Key reserved by menu shortcut", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If UiHotkeys_KeyInUse(keyCode) And keyCode <> UiHotkeys_GetKey(mCaptureAction) Then
            GxUiHost_Notify "Key used by RetroUI hotkey", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If InputKeyInUse(keyCode) Then
            GxUiHost_Notify "Key used by emulator control", UI_NOTIFY_WARN, nowMs
            Exit Function
        End If
        If mCaptureAction >= 0 And mCaptureAction < UI_HOT_COUNT Then
            UiHotkeys_SetKey mCaptureAction, keyCode
            nm = UiHotkeys_KeyName(keyCode)
            Ui_EndKeyCapture
            GxUiHost_Refresh
            GxUiHost_Notify "Bound " & UiHotkeys_ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
            mCaptureKind = 0
            mCaptureAction = -1
        End If
        Exit Function
    End If
    If InputKeyReserved(keyCode) Then
        GxUiHost_Notify "Key reserved by system shortcut", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If UiHotkeys_KeyInUse(keyCode) Then
        GxUiHost_Notify "Key used by RetroUI hotkey", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If InputKeyInUse(keyCode) Then
        GxUiHost_Notify "Key used by another control", UI_NOTIFY_WARN, nowMs
        Exit Function
    End If
    If mCaptureAction >= 0 And mCaptureAction < GX_BIND_COUNT Then
        InputBindAction mCaptureAction, keyCode
        nm = InputKeyName(keyCode)
        Ui_EndKeyCapture
        GxUiHost_Refresh
        GxUiHost_Notify "Bound " & ActionLabel(mCaptureAction) & " to " & nm, UI_NOTIFY_SUCCESS, nowMs
        mCaptureKind = 0
        mCaptureAction = -1
    End If
End Function

'================================================
' OnOffWord
'================================================
Private Function OnOffWord(ByVal v As Boolean) As String
    If v Then OnOffWord = "enabled" Else OnOffWord = "disabled"
End Function

'================================================
' GxUiHost_ProcessRequests
'================================================
Public Sub GxUiHost_ProcessRequests()
    Dim req As Long
    Dim pg  As Long
    Dim it  As Long
    Dim dir As Long
    Dim key As String
    If Not mBuilt Then Exit Sub
    Do While Ui_NextRequest(req, pg, it, dir)
        If req = UI_REQ_PAGE Then
            GxUiHost_Refresh
        ElseIf req = UI_REQ_ACTIVATE Or req = UI_REQ_CHANGE Then
            If pg = mPgInput Then
                HandleInputRequest req, it
            ElseIf pg = mPgUi Then
                HandleUiRequest req, it, dir
            Else
                key = LCase$(Ui_GetItemKey(pg, it))
                HandleItem key, req, dir
            End If
        End If
    Loop
    GxUiHost_Refresh
End Sub

'================================================
' HandleInputRequest
'================================================
Private Sub HandleInputRequest(ByVal req As Long, ByVal it As Long)
    Dim a As Long
    If it >= mInputBindFirst And it < mInputBindFirst + GX_BIND_COUNT Then
        a = it - mInputBindFirst
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 1
            mCaptureAction = a
            Ui_BeginKeyCapture ActionLabel(a), InputBindingDisplay(a)
        End If
    ElseIf it = mItInputReset Then
        If req = UI_REQ_ACTIVATE Then
            InputResetBindings
            GxUiHost_Refresh
            GxUiHost_Notify "Default bindings restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
    End If
End Sub

'================================================
' ResetUiHotkeys
'================================================
Private Sub ResetUiHotkeys()
    Dim a As Long
    Dim k As Long
    UiHotkeys_Reset
    For a = 0 To UI_HOT_COUNT - 1
        k = UiHotkeys_GetKey(a)
        If k <> 0 Then InputRemoveKeyFromAll k
    Next a
End Sub

'================================================
' HandleUiRequest
'================================================
Private Sub HandleUiRequest(ByVal req As Long, ByVal it As Long, ByVal dir As Long)
    Dim key As String
    If it >= mHotFirst And it < mHotFirst + UI_HOT_COUNT Then
        If req = UI_REQ_ACTIVATE Then
            mCaptureKind = 2
            mCaptureAction = UiHotkeys_DisplayAction(it - mHotFirst)
            If mCaptureAction < 0 Then Exit Sub
            Ui_BeginKeyCapture UiHotkeys_ActionLabel(mCaptureAction), UiHotkeys_KeyName(UiHotkeys_GetKey(mCaptureAction))
        End If
        Exit Sub
    End If
    If it = mItHotReset Then
        If req = UI_REQ_ACTIVATE Then
            ResetUiHotkeys
            GxUiHost_Refresh
            GxUiHost_Notify "Default hotkeys restored", UI_NOTIFY_SUCCESS, timeGetTime()
        End If
        Exit Sub
    End If
    key = LCase$(Ui_GetItemKey(mPgUi, it))
    HandleItem key, req, dir
End Sub

'================================================
' HandleItem
'================================================
Private Sub HandleItem(ByVal key As String, ByVal req As Long, ByVal dir As Long)
    Dim v As Long
    Select Case key
        Case "resume"
            Ui_Close
            SetAction GXUI_ACT_RESUME, 0
        Case "reset"
            Ui_Close
            SetAction GXUI_ACT_RESET, 0
        Case "open"
            SetAction GXUI_ACT_OPEN, 0
        Case "shot"
            SetAction GXUI_ACT_SHOT, 0
        Case "exit"
            SetAction GXUI_ACT_EXIT, 0
        Case "slot"
            v = gUiSlot
            If dir < 0 Then
                v = v - 1
                If v < 1 Then v = 5
            Else
                v = v + 1
                If v > 5 Then v = 1
            End If
            gUiSlot = v
        Case "save"
            SetAction GXUI_ACT_SAVE, gUiSlot
        Case "load"
            SetAction GXUI_ACT_LOAD, gUiSlot
        Case "sound"
            If gUseAudio Then
                gMuted = Not gMuted
                SetAction GXUI_ACT_SYNC_AUDIO, 0
            End If
        Case "volume"
            If req = UI_REQ_CHANGE Then
                v = gMasterVolume + dir * 5
                If v < 0 Then v = 0
                If v > 100 Then v = 100
            Else
                v = gMasterVolume + 5
                If v > 100 Then v = 0
            End If
            gMasterVolume = v
            SetAction GXUI_ACT_SYNC_AUDIO, 0
        Case "fullscreen"
            SetAction GXUI_ACT_FULLSCREEN, 0
        Case "full_topmost"
            gFullscreenTopmost = Not gFullscreenTopmost
            UiFullscreen_SetTopmost gFullscreenTopmost
        Case "bilinear"
            gBilinearFilter = Not gBilinearFilter
        Case "gamepad"
            gGamepadEnabled = Not gGamepadEnabled
            GxUiHost_Notify "Gamepad " & OnOffWord(gGamepadEnabled), UI_NOTIFY_INFO, timeGetTime()
        Case "focus_pause"
            mFocusPause = Not mFocusPause
        Case "copy_hash"
            If req = UI_REQ_ACTIVATE Then SetAction GXUI_ACT_COPY_HASH, 0
        Case "hud"
            GxUiHost_ToggleHud False, 0
        Case "hud_mode"
            v = gUiHudMode
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_HUD_MODE_COUNT - 1
            Else
                v = v + 1
                If v >= UI_HUD_MODE_COUNT Then v = 0
            End If
            gUiHudMode = v
            GxUiHost_ApplyHudSettings
        Case "hud_corner"
            v = gUiHudCorner
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_HUD_CORNER_COUNT - 1
            Else
                v = v + 1
                If v >= UI_HUD_CORNER_COUNT Then v = 0
            End If
            gUiHudCorner = v
            GxUiHost_ApplyHudSettings
        Case "notify"
            gUiNotifyEnabled = Not gUiNotifyEnabled
            If Not gUiNotifyEnabled Then Ui_NotifyClear
        Case "pointer"
            v = gUiPointerMode
            If req = UI_REQ_CHANGE And dir < 0 Then
                v = v - 1
                If v < 0 Then v = UI_POINTER_COUNT - 1
            Else
                v = v + 1
                If v >= UI_POINTER_COUNT Then v = 0
            End If
            gUiPointerMode = v
            GxUiHost_ApplyPointerSettings
        Case "lb_r"
            v = gLetterboxR
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxR = v
            GxUiHost_ApplyBackColor
        Case "lb_g"
            v = gLetterboxG
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxG = v
            GxUiHost_ApplyBackColor
        Case "lb_b"
            v = gLetterboxB
            If req = UI_REQ_CHANGE And dir < 0 Then v = v - 8 Else v = v + 8
            If v < 0 Then v = 0
            If v > 255 Then v = 255
            gLetterboxB = v
            GxUiHost_ApplyBackColor
    End Select
End Sub

#If RETROUI_SHELL = 0 Then

'================================================
' PathDirExists
' Upstream v2.0.0 currently declares PathDirExists inside the shell-only
' section while UiFileDialog_Open (compiled in UI-only builds) calls it.
' Keep the UI-only/headless build linkable without editing synced copies.
'================================================
Public Function PathDirExists(ByVal path As String) As Boolean
    PathDirExists = (Len(Dir$(path, vbDirectory)) > 0)
End Function

#End If
