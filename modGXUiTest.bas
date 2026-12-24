Attribute VB_Name = "modGXUiTest"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' RetroUI v2.0.0 headless menu, capture, hotkey, OSD and snapshot test.
'//////////////////////////////////////////////////////////////////////////////

Private mReport As String
Private mFails  As Long
Private mSnaps  As Long

'================================================
' UiTestFail
'================================================
Private Sub UiTestFail(ByVal msg As String)
    mFails = mFails + 1
    mReport = mReport & msg & vbCrLf
End Sub

'================================================
' UiTestTap
'================================================
Private Sub UiTestTap(ByVal action As Long, ByVal nowMs As Long)
    Ui_Input action, True, nowMs
    Ui_Input action, False, nowMs
    GxUiHost_ProcessRequests
End Sub

'================================================
' UiTestSnapshot
'================================================
Private Sub UiTestSnapshot(ByVal dir As String, ByVal fileName As String)
    Dim p As String
    Ui_Render
    p = dir & "\" & fileName
    If UiPresent_SavePpm(p) Then
        mSnaps = mSnaps + 1
    Else
        UiTestFail "Could not write " & fileName
    End If
End Sub

'================================================
' UiTestPage
'================================================
Private Sub UiTestPage(ByVal dir As String, ByVal pageKey As String, ByVal fileName As String)
    Ui_GotoPageByKey pageKey
    GxUiHost_ProcessRequests
    UiTestSnapshot dir, fileName
End Sub

'================================================
' UiTestOsdTake
'================================================
Private Sub UiTestOsdTake(ByVal dir As String, ByVal fileName As String, ByVal expectContent As Boolean)
    Dim p As String
    UiOsd_Render
    If UiOsd_HasContent() <> expectContent Then
        UiTestFail "OSD content mismatch for " & fileName & " got=" & CStr(UiOsd_HasContent())
    End If
    If expectContent Then
        p = dir & "\" & fileName
        If UiPresent_SaveOsdPpm(p) Then
            mSnaps = mSnaps + 1
        Else
            UiTestFail "Could not write " & fileName
        End If
    End If
End Sub

'================================================
' SelectedKey
'================================================
Private Function SelectedKey() As String
    Dim p As Long
    Dim i As Long
    p = gUiPage
    If p < 0 Or p >= gUiPageCount Then Exit Function
    i = gUiSel(p)
    If i < 0 Or i >= gUiPageItems(p) Then Exit Function
    SelectedKey = gUiItemKey(p, i)
End Function

'================================================
' WriteUiReport
'================================================
Private Sub WriteUiReport(ByVal statusPath As String)
    Dim f      As Long
    Dim okLine As String
    If mFails = 0 Then
        okLine = "STATUS=OK" & vbCrLf & "UITEST=PASS"
    Else
        okLine = "STATUS=FAIL" & vbCrLf & "UITEST=FAIL"
    End If
    On Error GoTo Fail
    If Len(statusPath) = 0 Then Exit Sub
    f = FreeFile
    Open statusPath For Output As #f
    Print #f, okLine
    Print #f, "UI_VERSION=" & CStr(UI_VERSION)
    Print #f, "UI_SNAPSHOTS=" & CStr(mSnaps)
    If Len(mReport) > 0 Then Print #f, mReport;
    Close #f
    Exit Sub
Fail:
    On Error Resume Next
    Close #f
End Sub

'================================================
' RunGxUiTest
'================================================
Public Sub RunGxUiTest(ByVal outDir As String, ByVal statusPath As String)
    Dim t  As Long
    Dim i  As Long
    Dim ok As Boolean
    Util_EnsureDir outDir
    mReport = ""
    mFails = 0
    mSnaps = 0
    gUiSlot = 1
    gUseAudio = True: gMuted = False: gMasterVolume = 50
    gBilinearFilter = False: gGamepadEnabled = False: gFullscreenTopmost = False
    gCartLoaded = False: gCartTitle = ""
    gUiHudEnabled = False
    gUiHudMode = UI_HUD_MODE_CLEAR: gUiHudCorner = UI_HUD_TL
    gUiNotifyEnabled = True
    gUiPointerMode = UI_POINTER_IDLE
    gLetterboxR = 0: gLetterboxG = 0: gLetterboxB = 0
    InputResetBindings
    UiHotkeys_Reset
    UiPresent_Init
    GxUiHost_Init
    GxUiHost_Refresh
    If UI_VERSION <> 200 Then UiTestFail "UI_VERSION=" & CStr(UI_VERSION) & " expected 200"
    If gUiPageCount <> 7 Then UiTestFail "Page count=" & CStr(gUiPageCount) & " expected 7"
    If gUiTitle <> "Amstrad GX4000" Then UiTestFail "Title=" & gUiTitle & " expected Amstrad GX4000"
    If gUiHudEnabled Then UiTestFail "Info Overlay default was not Off"
    If gUiHudMode <> UI_HUD_MODE_CLEAR Then UiTestFail "Overlay Mode default=" & CStr(gUiHudMode)
    If UiHotkeys_GetKey(UI_HOT_MENU) <> 27 Then UiTestFail "Default Menu hotkey=" & CStr(UiHotkeys_GetKey(UI_HOT_MENU))
    If UiHotkeys_GetKey(UI_HOT_FULLSCREEN) <> 122 Then UiTestFail "Default Fullscreen hotkey=" & CStr(UiHotkeys_GetKey(UI_HOT_FULLSCREEN))
    If UiHotkeys_GetKey(UI_HOT_OPEN_MEDIA) <> 121 Then UiTestFail "Default Open Media hotkey=" & CStr(UiHotkeys_GetKey(UI_HOT_OPEN_MEDIA))
    If UiHotkeys_GetKey(UI_HOT_INFO) <> 112 Then UiTestFail "Default Info hotkey=" & CStr(UiHotkeys_GetKey(UI_HOT_INFO))
    Ui_Open
    UiTestPage outDir, "main", "ui_main.ppm"
    UiTestPage outDir, "state", "ui_state.ppm"
    UiTestPage outDir, "video", "ui_video.ppm"
    UiTestPage outDir, "audio", "ui_audio.ppm"
    UiTestPage outDir, "input", "ui_input.ppm"
    UiTestPage outDir, "system", "ui_system.ppm"
    UiTestPage outDir, "ui", "ui_settings.ppm"
    Ui_GotoPageByKey "ui": GxUiHost_ProcessRequests
    t = 2000
    UiTestTap UI_ACT_HOME, t: t = t + 10
    If SelectedKey() <> "hud" Then UiTestFail "UI page first item=" & SelectedKey()
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    If Not gUiHudEnabled Then UiTestFail "Info Overlay toggle on failed"
    UiTestTap UI_ACT_LEFT, t: t = t + 10
    If gUiHudEnabled Then UiTestFail "Info Overlay left toggle off failed"
    UiTestTap UI_ACT_RIGHT, t: t = t + 10
    If Not gUiHudEnabled Then UiTestFail "Info Overlay right toggle on failed"
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    If gUiHudEnabled Then UiTestFail "Info Overlay toggle off failed"
    UiTestTap UI_ACT_DOWN, t: t = t + 10
    If SelectedKey() <> "hud_mode" Then UiTestFail "UI page second item=" & SelectedKey()
    UiTestTap UI_ACT_RIGHT, t: t = t + 10
    If gUiHudMode <> UI_HUD_MODE_COMPACT Then UiTestFail "Overlay Mode right failed"
    UiTestTap UI_ACT_LEFT, t: t = t + 10
    If gUiHudMode <> UI_HUD_MODE_CLEAR Then UiTestFail "Overlay Mode left failed"
    Ui_GotoPageByKey "system": GxUiHost_ProcessRequests
    t = 2500
    UiTestTap UI_ACT_HOME, t: t = t + 10
    If SelectedKey() <> "gamepad" Then UiTestFail "System page first item=" & SelectedKey()
    UiTestTap UI_ACT_DOWN, t: t = t + 10
    If SelectedKey() <> "focus_pause" Then UiTestFail "System page second item=" & SelectedKey()
    UiTestTap UI_ACT_DOWN, t: t = t + 10
    If SelectedKey() <> "pointer" Then UiTestFail "Pointer item=" & SelectedKey()
    UiTestTap UI_ACT_RIGHT, t: t = t + 10
    If gUiPointerMode <> UI_POINTER_ALWAYS Then UiTestFail "Pointer right failed"
    UiTestTap UI_ACT_LEFT, t: t = t + 10
    If gUiPointerMode <> UI_POINTER_IDLE Then UiTestFail "Pointer left failed"
    Ui_GotoPageByKey "ui": GxUiHost_ProcessRequests
    t = 2600
    UiTestTap UI_ACT_HOME, t: t = t + 10
    For i = 1 To 8
        UiTestTap UI_ACT_DOWN, t: t = t + 10
    Next i
    If SelectedKey() <> "hot_" & CStr(UI_HOT_INFO) Then UiTestFail "Hotkey item=" & SelectedKey()
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Hotkey capture did not open"
    GxUiHost_CaptureKey vbKeyX, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Hotkey capture accepted emulator key X"
    GxUiHost_CaptureKey 121, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Hotkey capture accepted Open Media key F10"
    GxUiHost_CaptureKey vbKeyB, t: t = t + 10
    GxUiHost_ProcessRequests
    If Ui_IsCapturing() Then UiTestFail "Hotkey capture did not close"
    If UiHotkeys_GetKey(UI_HOT_INFO) <> vbKeyB Then UiTestFail "Hotkey was not bound to B"
    gLetterboxR = 64
    UiTestTap UI_ACT_END, t: t = t + 10
    If SelectedKey() <> "hot_reset" Then UiTestFail "Last UI item=" & SelectedKey()
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    ok = (gLetterboxR = 64) And (UiHotkeys_GetKey(UI_HOT_INFO) = 112) And (UiHotkeys_GetKey(UI_HOT_PAUSE) = 113) And (UiHotkeys_GetKey(UI_HOT_STEP) = 114) And (UiHotkeys_GetKey(UI_HOT_RESET) = 115) And (UiHotkeys_GetKey(UI_HOT_QUICK_SAVE) = 116) And (UiHotkeys_GetKey(UI_HOT_QUICK_LOAD) = 117) And (UiHotkeys_GetKey(UI_HOT_MUTE) = 118) And (UiHotkeys_GetKey(UI_HOT_VOL_UP) = 119) And (UiHotkeys_GetKey(UI_HOT_VOL_DOWN) = 120) And (UiHotkeys_GetKey(UI_HOT_OPEN_MEDIA) = 121) And (UiHotkeys_GetKey(UI_HOT_FULLSCREEN) = 122) And (UiHotkeys_GetKey(UI_HOT_SCREENSHOT) = 123) And (UiHotkeys_GetKey(UI_HOT_MENU) = 27)
    If Not ok Then UiTestFail "Reset Hotkeys failed"
    gLetterboxR = 0
    Ui_GotoPageByKey "input": GxUiHost_ProcessRequests
    t = 3000
    UiTestTap UI_ACT_HOME, t: t = t + 10
    If SelectedKey() <> "bind_0" Then UiTestFail "Input item=" & SelectedKey()
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Bind capture did not open"
    UiTestSnapshot outDir, "ui_capture.ppm"
    GxUiHost_CaptureKey vbKeyX, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Bind capture accepted emulator key X"
    GxUiHost_CaptureKey 113, t: t = t + 10
    If Not Ui_IsCapturing() Then UiTestFail "Bind capture accepted hotkey F2"
    GxUiHost_CaptureKey vbKeyA, t: t = t + 10
    GxUiHost_ProcessRequests
    If Ui_IsCapturing() Then UiTestFail "Bind capture did not close"
    If InputBindingDisplay(0) <> "A" Then UiTestFail "Bind capture value=" & InputBindingDisplay(0)
    UiTestTap UI_ACT_END, t: t = t + 10
    If SelectedKey() <> "reset_defaults" Then UiTestFail "Last input item=" & SelectedKey()
    UiTestTap UI_ACT_CONFIRM, t: t = t + 10
    If InputBindingDisplay(0) <> "Up" Then UiTestFail "Input defaults reset failed"
    If InputBindingDisplay(GX_BIND_P1_FIRE1) <> "X" Then UiTestFail "P1 Fire1 default=" & InputBindingDisplay(GX_BIND_P1_FIRE1)
    If InputBindingDisplay(GX_BIND_P1_FIRE2) <> "C" Then UiTestFail "P1 Fire2 default=" & InputBindingDisplay(GX_BIND_P1_FIRE2)
    If InputBindingDisplay(GX_BIND_P2_FIRE1) <> "R" Then UiTestFail "P2 Fire1 default=" & InputBindingDisplay(GX_BIND_P2_FIRE1)
    If InputBindingDisplay(GX_BIND_P2_FIRE2) <> "V" Then UiTestFail "P2 Fire2 default=" & InputBindingDisplay(GX_BIND_P2_FIRE2)
    If InputBindingDisplay(GX_BIND_PAUSE) <> "Space" Then UiTestFail "Pause default=" & InputBindingDisplay(GX_BIND_PAUSE)
    If InputBindingDisplay(GX_BIND_RETURN) <> "Enter" Then UiTestFail "Return default=" & InputBindingDisplay(GX_BIND_RETURN)
    InputResetAll
    InputSetKey vbKeyZ, True
    If gInP1Fire1 Or gInP1Fire2 Then UiTestFail "Old Z default is still a fire button"
    InputResetAll
    InputSetKey vbKeyX, True
    If Not (gInP1Fire1 And Not gInP1Fire2) Then UiTestFail "Default X is not P1 Fire1"
    InputSetKey vbKeyC, True
    If Not (gInP1Fire2 And gInP1Fire1) Then UiTestFail "Default C is not P1 Fire2"
    InputResetAll
    InputSetKey vbKeySpace, True
    If Not gInPause Then UiTestFail "Default Space is not Console Pause"
    InputResetAll
    Ui_Close
    gUiHudEnabled = True: gUiHudMode = UI_HUD_MODE_COMPACT: gUiHudCorner = UI_HUD_TL
    gUiNotifyEnabled = True
    GxUiHost_ApplyHudSettings
    Ui_NotifyClear
    GxUiHost_UpdateHud 50#, False
    UiTestOsdTake outDir, "ui_osd_compact.ppm", True
    gUiHudMode = UI_HUD_MODE_DETAILED
    GxUiHost_ApplyHudSettings
    GxUiHost_UpdateHud 50#, True
    UiTestOsdTake outDir, "ui_osd_detailed.ppm", True
    gUiHudMode = UI_HUD_MODE_CLEAR
    GxUiHost_ApplyHudSettings
    GxUiHost_UpdateHud 50#, False
    UiTestOsdTake outDir, "ui_osd_clear.ppm", True
    GxUiHost_Notify "State saved (slot 1)", UI_NOTIFY_SUCCESS, 5000
    Ui_NotifyTick 5000
    UiTestOsdTake outDir, "ui_osd_notify.ppm", True
    gUiHudEnabled = False
    gUiHudMode = UI_HUD_MODE_COMPACT
    GxUiHost_ApplyHudSettings
    GxUiHost_Notify "Saved", UI_NOTIFY_INFO, 6000
    Ui_NotifyTick 6000
    UiTestOsdTake outDir, "ui_osd_notify_only.ppm", True
    GxUiHost_Notify "First", UI_NOTIFY_INFO, 6100
    GxUiHost_Notify "Second", UI_NOTIFY_SUCCESS, 6110
    Ui_NotifyTick 6110
    If Ui_NotifyText() <> "Second" Then UiTestFail "Latest-wins notification failed: " & Ui_NotifyText()
    Ui_NotifyTick 8000
    UiTestOsdTake outDir, "ui_osd_expired.ppm", False
    gUiNotifyEnabled = False
    GxUiHost_Notify "Hidden", UI_NOTIFY_INFO, 9000
    Ui_NotifyTick 9000
    UiTestOsdTake outDir, "ui_osd_disabled.ppm", False
    gLetterboxR = 300: gLetterboxG = -5: gLetterboxB = 128
    GxUiHost_ApplyBackColor
    If gLetterboxR <> 255 Or gLetterboxG <> 0 Or gLetterboxB <> 128 Then UiTestFail "Letterbox clamp failed"
    gLetterboxR = 0: gLetterboxG = 0: gLetterboxB = 0
    GxUiHost_ApplyBackColor
    WriteUiReport statusPath
End Sub
