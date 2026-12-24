Attribute VB_Name = "modGXUtil"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' File, path and formatting helpers shared by the emulator and tests.
'//////////////////////////////////////////////////////////////////////////////

'================================================
' Util_FileExists
'================================================
Public Function Util_FileExists(ByVal path As String) As Boolean
    On Error GoTo Fail
    If Len(path) = 0 Then Exit Function
    If (GetAttr(path) And vbDirectory) <> vbDirectory Then Util_FileExists = True
    Exit Function
Fail:
    Util_FileExists = False
End Function

'================================================
' Util_DirExists
'================================================
Public Function Util_DirExists(ByVal path As String) As Boolean
    On Error GoTo Fail
    If Len(path) = 0 Then Exit Function
    If (GetAttr(path) And vbDirectory) = vbDirectory Then Util_DirExists = True
    Exit Function
Fail:
    Util_DirExists = False
End Function

'================================================
' Util_ReadFile
'================================================
Public Function Util_ReadFile(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Long
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Read As #f
    If LOF(f) > 0 Then
        ReDim data(0 To LOF(f) - 1)
        Get #f, , data
    Else
        ReDim data(0 To 0)
    End If
    Close #f
    Util_ReadFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    Util_ReadFile = False
End Function

'================================================
' Util_WriteFile
'================================================
Public Function Util_WriteFile(ByVal path As String, ByRef data() As Byte) As Boolean
    Dim f As Long
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , data
    Close #f
    Util_WriteFile = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    Util_WriteFile = False
End Function

'================================================
' Util_Ext
'================================================
Public Function Util_Ext(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, ".")
    If p > 0 Then Util_Ext = LCase$(Mid$(path, p + 1))
End Function

'================================================
' Util_AbsPath
' Resolve a relative command-line path against the executable folder so INI
' entries such as LastRom remain usable regardless of the process CWD.
'================================================
Public Function Util_AbsPath(ByVal path As String) As String
    If Len(path) = 0 Then Exit Function
    If Mid$(path, 2, 1) = ":" Then
        Util_AbsPath = path
    ElseIf Left$(path, 1) = "\" Then
        Util_AbsPath = path
    ElseIf Left$(path, 2) = "\\" Then
        Util_AbsPath = path
    Else
        Util_AbsPath = App.Path & "\" & path
    End If
End Function

'================================================
' Util_BaseName
'================================================
Public Function Util_BaseName(ByVal path As String) As String
    Dim s As String
    Dim p As Long
    s = path
    p = InStrRev(s, "\")
    If p > 0 Then s = Mid$(s, p + 1)
    p = InStrRev(s, "/")
    If p > 0 Then s = Mid$(s, p + 1)
    Util_BaseName = s
End Function

'================================================
' Util_DirName
'================================================
Public Function Util_DirName(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p > 0 Then Util_DirName = Left$(path, p - 1) Else Util_DirName = "."
End Function

'================================================
' Util_NoExt
'================================================
Public Function Util_NoExt(ByVal path As String) As String
    Dim p As Long
    Dim d As Long
    p = InStrRev(path, ".")
    d = InStrRev(path, "\")
    If p > d And p > 0 Then
        Util_NoExt = Left$(path, p - 1)
    Else
        Util_NoExt = path
    End If
End Function

'================================================
' Util_Hex2
'================================================
Public Function Util_Hex2(ByVal v As Long) As String
    Util_Hex2 = Right$("0" & Hex$(v And &HFF&), 2)
End Function

'================================================
' Util_Hex4
'================================================
Public Function Util_Hex4(ByVal v As Long) As String
    Util_Hex4 = Right$("000" & Hex$(v And &HFFFF&), 4)
End Function

'================================================
' Util_SafeStem
'================================================
Public Function Util_SafeStem(ByVal s As String) As String
    Dim i As Long
    Dim c As String
    Dim r As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (c >= "a" And c <= "z") Or (c >= "A" And c <= "Z") Or (c >= "0" And c <= "9") Or c = "_" Or c = "-" Then
            r = r & c
        Else
            r = r & "_"
        End If
    Next i
    If Len(r) = 0 Then r = "rom"
    Util_SafeStem = r
End Function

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
' Util_Crc32Bytes
'================================================
Public Function Util_Crc32Bytes(ByRef data() As Byte, ByVal n As Long) As Long
    Dim i   As Long
    Dim j   As Long
    Dim crc As Long
    Dim b   As Long
    crc = &HFFFFFFFF
    For i = 0 To n - 1
        b = data(i) And &HFF&
        crc = crc Xor b
        For j = 0 To 7
            If (crc And 1) <> 0 Then
                crc = Shr1(crc) Xor &HEDB88320
            Else
                crc = Shr1(crc)
            End If
        Next j
    Next i
    Util_Crc32Bytes = crc Xor &HFFFFFFFF
End Function

'================================================
' Util_Flag01
'================================================
Public Function Util_Flag01(ByVal v As Boolean) As String
    If v Then Util_Flag01 = "1" Else Util_Flag01 = "0"
End Function

'================================================
' Util_EnsureDir
'================================================
Public Sub Util_EnsureDir(ByVal path As String)
    On Error Resume Next
    If Len(path) = 0 Then Exit Sub
    If Not Util_DirExists(path) Then MkDir path
    On Error GoTo 0
End Sub
