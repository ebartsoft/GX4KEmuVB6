Attribute VB_Name = "modGXInput"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' GX4000 controls backed by RetroUI v2.0.0 shared input state.
' Fixed action IDs are the emulator control slots; keyboard bindings live in
' gUiKeyBind/gUiKeyState and optional gamepads in gUiPadState(0/1).
'//////////////////////////////////////////////////////////////////////////////

Public Const GX_BIND_P1_UP    As Long = 0
Public Const GX_BIND_P1_DOWN  As Long = 1
Public Const GX_BIND_P1_LEFT  As Long = 2
Public Const GX_BIND_P1_RIGHT As Long = 3
Public Const GX_BIND_P1_FIRE2 As Long = 4
Public Const GX_BIND_P1_FIRE1 As Long = 5
Public Const GX_BIND_P2_UP    As Long = 6
Public Const GX_BIND_P2_DOWN  As Long = 7
Public Const GX_BIND_P2_LEFT  As Long = 8
Public Const GX_BIND_P2_RIGHT As Long = 9
Public Const GX_BIND_P2_FIRE2 As Long = 10
Public Const GX_BIND_P2_FIRE1 As Long = 11
Public Const GX_BIND_PAUSE    As Long = 12
Public Const GX_BIND_RETURN   As Long = 13
Public Const GX_BIND_COUNT    As Long = 14

Private mDefaultKey(0 To GX_BIND_COUNT - 1) As Long
Private mDefaultTableBuilt                  As Boolean

'================================================
' InputEnsureDefaultTable
'================================================
Private Sub InputEnsureDefaultTable()
    If mDefaultTableBuilt Then Exit Sub
    mDefaultKey(GX_BIND_P1_UP) = vbKeyUp
    mDefaultKey(GX_BIND_P1_DOWN) = vbKeyDown
    mDefaultKey(GX_BIND_P1_LEFT) = vbKeyLeft
    mDefaultKey(GX_BIND_P1_RIGHT) = vbKeyRight
    mDefaultKey(GX_BIND_P1_FIRE1) = vbKeyX
    mDefaultKey(GX_BIND_P1_FIRE2) = vbKeyC
    mDefaultKey(GX_BIND_P2_UP) = vbKeyT
    mDefaultKey(GX_BIND_P2_DOWN) = vbKeyG
    mDefaultKey(GX_BIND_P2_LEFT) = vbKeyF
    mDefaultKey(GX_BIND_P2_RIGHT) = vbKeyH
    mDefaultKey(GX_BIND_P2_FIRE1) = vbKeyR
    mDefaultKey(GX_BIND_P2_FIRE2) = vbKeyV
    mDefaultKey(GX_BIND_PAUSE) = vbKeySpace
    mDefaultKey(GX_BIND_RETURN) = vbKeyReturn
    mDefaultTableBuilt = True
End Sub

'================================================
' InputDefaultKey
'================================================
Public Function InputDefaultKey(ByVal actionId As Long) As Long
    If actionId < 0 Or actionId >= GX_BIND_COUNT Then Exit Function
    InputEnsureDefaultTable
    InputDefaultKey = mDefaultKey(actionId)
End Function

#If RETROUI_SHELL Then

'================================================
' InputDefaultRole
' RetroUI standard role for player 1 controls; -1 means custom keyboard key.
'================================================
Public Function InputDefaultRole(ByVal actionId As Long) As Long
    Select Case actionId
        Case GX_BIND_P1_UP: InputDefaultRole = RETRO_INPUT_UP
        Case GX_BIND_P1_DOWN: InputDefaultRole = RETRO_INPUT_DOWN
        Case GX_BIND_P1_LEFT: InputDefaultRole = RETRO_INPUT_LEFT
        Case GX_BIND_P1_RIGHT: InputDefaultRole = RETRO_INPUT_RIGHT
        Case GX_BIND_P1_FIRE1: InputDefaultRole = RETRO_INPUT_BTN1
        Case GX_BIND_P1_FIRE2: InputDefaultRole = RETRO_INPUT_BTN2
        Case GX_BIND_PAUSE: InputDefaultRole = RETRO_INPUT_SELECT
        Case GX_BIND_RETURN: InputDefaultRole = RETRO_INPUT_START
        Case Else: InputDefaultRole = -1
    End Select
End Function

#End If

'================================================
' InputDefaultPadCode
' Default pad binding: P1 actions use pad 0, P2 actions use pad 1.
'================================================
Public Function InputDefaultPadCode(ByVal actionId As Long) As Long
    Dim padIndex As Long
    Dim ctl      As Long
    Select Case actionId
        Case GX_BIND_P1_UP: padIndex = 0: ctl = UI_PADCTL_UP
        Case GX_BIND_P1_DOWN: padIndex = 0: ctl = UI_PADCTL_DOWN
        Case GX_BIND_P1_LEFT: padIndex = 0: ctl = UI_PADCTL_LEFT
        Case GX_BIND_P1_RIGHT: padIndex = 0: ctl = UI_PADCTL_RIGHT
        Case GX_BIND_P1_FIRE1: padIndex = 0: ctl = UI_PADCTL_FIRE1
        Case GX_BIND_P1_FIRE2: padIndex = 0: ctl = UI_PADCTL_FIRE2
        Case GX_BIND_P2_UP: padIndex = 1: ctl = UI_PADCTL_UP
        Case GX_BIND_P2_DOWN: padIndex = 1: ctl = UI_PADCTL_DOWN
        Case GX_BIND_P2_LEFT: padIndex = 1: ctl = UI_PADCTL_LEFT
        Case GX_BIND_P2_RIGHT: padIndex = 1: ctl = UI_PADCTL_RIGHT
        Case GX_BIND_P2_FIRE1: padIndex = 1: ctl = UI_PADCTL_FIRE1
        Case GX_BIND_P2_FIRE2: padIndex = 1: ctl = UI_PADCTL_FIRE2
        Case Else: Exit Function
    End Select
    InputDefaultPadCode = UiGamepad_MakeCode(padIndex, ctl)
End Function

'================================================
' InputActionLabel
'================================================
Public Function InputActionLabel(ByVal actionId As Long) As String
    Select Case actionId
        Case GX_BIND_P1_UP: InputActionLabel = "P1 Up"
        Case GX_BIND_P1_DOWN: InputActionLabel = "P1 Down"
        Case GX_BIND_P1_LEFT: InputActionLabel = "P1 Left"
        Case GX_BIND_P1_RIGHT: InputActionLabel = "P1 Right"
        Case GX_BIND_P1_FIRE1: InputActionLabel = "P1 Fire 1 (Primary)"
        Case GX_BIND_P1_FIRE2: InputActionLabel = "P1 Fire 2 (Secondary)"
        Case GX_BIND_P2_UP: InputActionLabel = "P2 Up"
        Case GX_BIND_P2_DOWN: InputActionLabel = "P2 Down"
        Case GX_BIND_P2_LEFT: InputActionLabel = "P2 Left"
        Case GX_BIND_P2_RIGHT: InputActionLabel = "P2 Right"
        Case GX_BIND_P2_FIRE1: InputActionLabel = "P2 Fire 1 (Primary)"
        Case GX_BIND_P2_FIRE2: InputActionLabel = "P2 Fire 2 (Secondary)"
        Case GX_BIND_PAUSE: InputActionLabel = "Console Pause"
        Case GX_BIND_RETURN: InputActionLabel = "Start (Return)"
        Case Else: InputActionLabel = "Control " & CStr(actionId)
    End Select
End Function

'================================================
' InputActionIcon
'================================================
Public Function InputActionIcon(ByVal actionId As Long) As Long
    Select Case actionId
        Case GX_BIND_P1_UP, GX_BIND_P2_UP: InputActionIcon = UiIcons_Find("input.up")
        Case GX_BIND_P1_DOWN, GX_BIND_P2_DOWN: InputActionIcon = UiIcons_Find("input.down")
        Case GX_BIND_P1_LEFT, GX_BIND_P2_LEFT: InputActionIcon = UiIcons_Find("input.left")
        Case GX_BIND_P1_RIGHT, GX_BIND_P2_RIGHT: InputActionIcon = UiIcons_Find("input.right")
        Case GX_BIND_P1_FIRE1, GX_BIND_P2_FIRE1: InputActionIcon = UiIcons_Find("input.btn1")
        Case GX_BIND_P1_FIRE2, GX_BIND_P2_FIRE2: InputActionIcon = UiIcons_Find("input.btn2")
        Case GX_BIND_PAUSE: InputActionIcon = UiIcons_Find("input.btnselect")
        Case GX_BIND_RETURN: InputActionIcon = UiIcons_Find("input.btnstart")
        Case Else: InputActionIcon = UI_ICON_INFO
    End Select
End Function

'================================================
' InputEnsureBindings
'================================================
Private Sub InputEnsureBindings()
    Dim a As Long
    InputEnsureDefaultTable
    If UiBindings_IsBuilt() Then Exit Sub
    UiBindings_Init GX_BIND_COUNT
    For a = 0 To GX_BIND_COUNT - 1
        UiBindings_AddDefault a, mDefaultKey(a)
    Next a
End Sub

'================================================
' InputKeyName
'================================================
Public Function InputKeyName(ByVal keyCode As Long) As String
    InputKeyName = UiKeys_Name(keyCode)
End Function

'================================================
' InputKeyReserved
'================================================
Public Function InputKeyReserved(ByVal keyCode As Long) As Boolean
    InputKeyReserved = UiKeys_ReservedControl(keyCode)
End Function

'================================================
' InputKeyInUse
'================================================
Public Function InputKeyInUse(ByVal keyCode As Long) As Boolean
    InputEnsureBindings
    InputKeyInUse = UiBindings_KeyInUse(keyCode)
End Function

'================================================
' InputRemoveKeyFromAll
'================================================
Public Sub InputRemoveKeyFromAll(ByVal keyCode As Long)
    InputEnsureBindings
    UiBindings_RemoveKey keyCode
    GX_SyncInputsFromShell
End Sub

'================================================
' InputBindingDisplay
'================================================
Public Function InputBindingDisplay(ByVal actionId As Long) As String
    InputEnsureBindings
    InputBindingDisplay = UiBindings_Display(actionId)
End Function

'================================================
' InputBindAction
'================================================
Public Sub InputBindAction(ByVal actionId As Long, ByVal keyCode As Long)
    InputEnsureBindings
    UiBindings_BindAction actionId, keyCode
    GX_SyncInputsFromShell
End Sub

'================================================
' InputBindingsGetString
'================================================
Public Function InputBindingsGetString() As String
    InputEnsureBindings
    InputBindingsGetString = UiBindings_GetString()
End Function

'================================================
' InputBindingsSetString
'================================================
Public Sub InputBindingsSetString(ByVal s As String)
    Dim p()    As String
    Dim i      As Long
    Dim outStr As String
    InputEnsureBindings
    If Len(s) = 0 Then
        UiBindings_ResetDefaults
        GX_SyncInputsFromShell
        Exit Sub
    End If
    If InStr(1, s, ";", vbBinaryCompare) = 0 Then
        p = Split(s, ",")
        For i = 0 To UBound(p)
            If i > 0 Then outStr = outStr & ";"
            outStr = outStr & Trim$(p(i))
        Next i
        s = outStr
    End If
    UiBindings_SetString s, GX_BIND_COUNT
    GX_SyncInputsFromShell
End Sub

'================================================
' InputResetBindings
'================================================
Public Sub InputResetBindings()
    InputEnsureBindings
    UiBindings_ResetDefaults
    GX_SyncInputsFromShell
End Sub

'================================================
' InputResetAll
'================================================
Public Sub InputResetAll()
    Dim i As Long
    For i = 0 To 255
        gUiKeyState(i) = 0
    Next i
    gUiPadState(0) = 0
    gUiPadState(1) = 0
    GX_SyncInputsFromShell
End Sub

'================================================
' InputSetKey
' Headless test hook: production GUI updates gUiKeyState in the shell.
'================================================
Public Sub InputSetKey(ByVal keyCode As Long, ByVal pressed As Boolean)
    If keyCode <= 0 Or keyCode > 255 Then Exit Sub
    If pressed Then
        gUiKeyState(keyCode And &HFF&) = 1
    Else
        gUiKeyState(keyCode And &HFF&) = 0
    End If
    GX_SyncInputsFromShell
End Sub

'================================================
' InputPollGamepads
'================================================
Public Sub InputPollGamepads()
End Sub

'================================================
' ActionDown
'================================================
Private Function ActionDown(ByVal actionId As Long) As Boolean
    Dim k As Long
    k = gUiKeyBind(actionId)
    If k = 0 Then Exit Function
    ActionDown = (gUiKeyState(k) <> 0)
End Function

'================================================
' GX_SyncInputsFromShell
' Resolve the shell's raw keyboard/pad state into the GX4000 PPI input flags.
'================================================
Public Sub GX_SyncInputsFromShell()
#If RETROUI_SHELL Then
    gInP1Up = RetroInput_ActionDown(GX_BIND_P1_UP)
    gInP1Down = RetroInput_ActionDown(GX_BIND_P1_DOWN)
    gInP1Left = RetroInput_ActionDown(GX_BIND_P1_LEFT)
    gInP1Right = RetroInput_ActionDown(GX_BIND_P1_RIGHT)
    gInP1Fire1 = RetroInput_ActionDown(GX_BIND_P1_FIRE1)
    gInP1Fire2 = RetroInput_ActionDown(GX_BIND_P1_FIRE2)
    gInP2Up = RetroInput_ActionDown(GX_BIND_P2_UP)
    gInP2Down = RetroInput_ActionDown(GX_BIND_P2_DOWN)
    gInP2Left = RetroInput_ActionDown(GX_BIND_P2_LEFT)
    gInP2Right = RetroInput_ActionDown(GX_BIND_P2_RIGHT)
    gInP2Fire1 = RetroInput_ActionDown(GX_BIND_P2_FIRE1)
    gInP2Fire2 = RetroInput_ActionDown(GX_BIND_P2_FIRE2)
    gInPause = RetroInput_ActionDown(GX_BIND_PAUSE)
    gInReturn = RetroInput_ActionDown(GX_BIND_RETURN)
#Else
    Dim pad0 As Long
    Dim pad1 As Long
    pad0 = gUiPadState(0)
    pad1 = gUiPadState(1)
    gInP1Up = ActionDown(GX_BIND_P1_UP) Or ((pad0 And UI_PAD_UP) <> 0)
    gInP1Down = ActionDown(GX_BIND_P1_DOWN) Or ((pad0 And UI_PAD_DOWN) <> 0)
    gInP1Left = ActionDown(GX_BIND_P1_LEFT) Or ((pad0 And UI_PAD_LEFT) <> 0)
    gInP1Right = ActionDown(GX_BIND_P1_RIGHT) Or ((pad0 And UI_PAD_RIGHT) <> 0)
    gInP1Fire1 = ActionDown(GX_BIND_P1_FIRE1) Or ((pad0 And UI_PAD_FIRE1) <> 0)
    gInP1Fire2 = ActionDown(GX_BIND_P1_FIRE2) Or ((pad0 And UI_PAD_FIRE2) <> 0)
    gInP2Up = ActionDown(GX_BIND_P2_UP) Or ((pad1 And UI_PAD_UP) <> 0)
    gInP2Down = ActionDown(GX_BIND_P2_DOWN) Or ((pad1 And UI_PAD_DOWN) <> 0)
    gInP2Left = ActionDown(GX_BIND_P2_LEFT) Or ((pad1 And UI_PAD_LEFT) <> 0)
    gInP2Right = ActionDown(GX_BIND_P2_RIGHT) Or ((pad1 And UI_PAD_RIGHT) <> 0)
    gInP2Fire1 = ActionDown(GX_BIND_P2_FIRE1) Or ((pad1 And UI_PAD_FIRE1) <> 0)
    gInP2Fire2 = ActionDown(GX_BIND_P2_FIRE2) Or ((pad1 And UI_PAD_FIRE2) <> 0)
    gInPause = ActionDown(GX_BIND_PAUSE)
    gInReturn = ActionDown(GX_BIND_RETURN)
#End If
End Sub
