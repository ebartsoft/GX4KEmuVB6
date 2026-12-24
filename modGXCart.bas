Attribute VB_Name = "modGXCart"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' GX4000 cartridge loading: CPR (RIFF "AMS!" with cb00..cb1f 16 KB pages),
' raw EPROM-order .bin images and .zip archives containing either.
'//////////////////////////////////////////////////////////////////////////////

'================================================
' GX_LoadFile
'================================================
Public Function GX_LoadFile(ByVal path As String, ByVal entryChoice As String, ByRef errMsg As String) As Boolean
    Dim data()  As Byte
    Dim ext     As String
    Dim isZip   As Boolean
    Dim n       As Long
    Dim title   As String
    Dim entry   As String
    Dim kindExt As String
    GX_LoadFile = False
    errMsg = ""
    If Len(path) = 0 Then
        errMsg = "No file specified."
        Exit Function
    End If
    path = Util_AbsPath(path)
    If Not Util_FileExists(path) Then
        errMsg = "File not found: " & path
        Exit Function
    End If
    ext = Util_Ext(path)
    isZip = (ext = "zip") Or LooksLikeZip(path)
    If isZip Then
        errMsg = LoadFromZip(path, entryChoice, data, entry, title)
        If Len(errMsg) > 0 Then Exit Function
        kindExt = Util_Ext(entry)
    Else
        If ext <> "cpr" And ext <> "bin" Then
            errMsg = "Unsupported file type (expected .cpr, .bin or .zip): " & Util_BaseName(path)
            Exit Function
        End If
        If Not Util_ReadFile(path, data) Then
            errMsg = "Cannot read cartridge: " & path
            Exit Function
        End If
        entry = ""
        title = Util_NoExt(Util_BaseName(path))
        kindExt = ext
    End If
    n = UBound(data) + 1
    If n < 16 Then
        errMsg = "Cartridge file is too small."
        Exit Function
    End If
    Erase gCart
    Dim i As Long
    For i = 0 To GX_CART_PAGES - 1: gCartPresent(i) = False: Next i
    gCartLoaded = False
    gCartMediaHash = ""
    If kindExt = "cpr" Then
        errMsg = ParseCpr(data, n)
    ElseIf kindExt = "bin" Then
        errMsg = ParseBin(data, n)
    Else
        errMsg = "Unsupported cartridge entry (expected .cpr or .bin)."
    End If
    If Len(errMsg) > 0 Then
        gCartLoaded = False
        Exit Function
    End If
    gCartLoaded = True
    gCartPath = path
    gCartEntry = entry
    gCartTitle = title
    gCartCrc = Util_Crc32Bytes(data, n)
    gCartCrcOk = True
    If kindExt = "cpr" Then gCartKind = "CPR" Else gCartKind = "BIN"
#If RETROUI_SHELL Then
    gCartMediaHash = RetroHash_MD5Hex(data)
#End If
    GX_LoadFile = True
End Function

'================================================
' U16
'================================================
Private Function U16(ByRef d() As Byte, ByVal off As Long) As Long
    U16 = (d(off) And &HFF) Or ((d(off + 1) And &HFF) * 256)
End Function

'================================================
' U32
'================================================
Private Function U32(ByRef d() As Byte, ByVal off As Long) As Long
    Dim b0 As Long
    Dim b1 As Long
    Dim b2 As Long
    Dim b3 As Long
    b0 = d(off) And &HFF
    b1 = d(off + 1) And &HFF
    b2 = d(off + 2) And &HFF
    b3 = d(off + 3) And &HFF
    If b3 >= 128 Then
        U32 = &H7FFFFFFF
    Else
        U32 = b0 Or (b1 * 256) Or (b2 * 65536) Or (b3 * 16777216)
    End If
End Function

'================================================
' FourCC
'================================================
Private Function FourCC(ByRef d() As Byte, ByVal off As Long) As String
    FourCC = Chr$(d(off) And &HFF) & Chr$(d(off + 1) And &HFF) & Chr$(d(off + 2) And &HFF) & Chr$(d(off + 3) And &HFF)
End Function

'================================================
' HexNibble
'================================================
Private Function HexNibble(ByVal c As Long) As Long
    If c >= 48 And c <= 57 Then
        HexNibble = c - 48
    ElseIf c >= 65 And c <= 70 Then
        HexNibble = c - 55
    ElseIf c >= 97 And c <= 102 Then
        HexNibble = c - 87
    Else
        HexNibble = -1
    End If
End Function

'================================================
' ParseCpr
' Parse a CPR RIFF container.  cb00..cb1f chunks each supply up to 16 KB for
' the matching cartridge page; short chunks are zero-padded inside the page,
' odd chunks carry one pad byte.  Unknown chunks are skipped.
'================================================
Private Function ParseCpr(ByRef d() As Byte, ByVal n As Long) As String
    Dim limit   As Long
    Dim off     As Long
    Dim csize   As Long
    Dim dataOff As Long
    Dim id      As String
    Dim c2      As Long
    Dim c3      As Long
    Dim page    As Long
    Dim copyLen As Long
    Dim k       As Long
    Dim i       As Long
    Dim pages   As Long
    limit = U32(d, 4) + 8
    If limit < 12 Or limit > n Then limit = n
    If StrComp(FourCC(d, 0), "RIFF", vbBinaryCompare) <> 0 Then
        ParseCpr = "Not a RIFF file."
        Exit Function
    End If
    If StrComp(FourCC(d, 8), "AMS!", vbTextCompare) <> 0 Then
        ParseCpr = "RIFF file is not an Amstrad cartridge (missing AMS! form type)."
        Exit Function
    End If
    off = 12
    pages = 0
    Do While off + 8 <= limit
        id = FourCC(d, off)
        csize = U32(d, off + 4)
        dataOff = off + 8
        If csize < 0 Then
            ParseCpr = "Invalid CPR chunk size."
            Exit Function
        End If
        If Len(id) = 4 Then
            If LCase$(Left$(id, 2)) = "cb" Then
                c2 = HexNibble(Asc(Mid$(id, 3, 1)))
                c3 = HexNibble(Asc(Mid$(id, 4, 1)))
            Else
                c2 = -1
                c3 = -1
            End If
        Else
            c2 = -1
            c3 = -1
        End If
        If Len(id) = 4 Then
            If c2 >= 0 And c3 >= 0 Then
                If c2 <= 9 And c3 <= 9 Then
                    page = c2 * 10 + c3
                Else
                    page = c2 * 16 + c3
                End If
                If page <= 31 Then
                    copyLen = csize
                    If copyLen > GX_CART_PAGE Then copyLen = GX_CART_PAGE
                    If dataOff + copyLen > limit Then
                        ParseCpr = "Truncated CPR chunk " & id & "."
                        Exit Function
                    End If
                    For i = 0 To copyLen - 1
                        gCart(page * GX_CART_PAGE + i) = d(dataOff + i) And &HFF
                    Next i
                    gCartPresent(page) = True
                    pages = pages + 1
                End If
            End If
        End If
        If csize > limit Then
            ParseCpr = "CPR chunk " & id & " extends past end of file."
            Exit Function
        End If
        off = dataOff + csize + (csize And 1)
    Loop
    If pages = 0 Then
        ParseCpr = "CPR contains no cartridge page chunks (cb00-cb1f)."
        Exit Function
    End If
    If Not gCartPresent(0) Then
        ParseCpr = "CPR has no page 0 (cb00); it is not a bootable GX4000 cartridge."
        Exit Function
    End If
End Function

'================================================
' ParseBin
' Raw EPROM-order image: 16 KB pages laid out consecutively.
'================================================
Private Function ParseBin(ByRef d() As Byte, ByVal n As Long) As String
    Dim pages As Long
    Dim p     As Long
    Dim i     As Long
    If n > GX_MAX_CART Then
        ParseBin = "Raw cartridge image is larger than 512 KB."
        Exit Function
    End If
    If n < GX_CART_PAGE Or (n Mod GX_CART_PAGE) <> 0 Then
        ParseBin = "Raw cartridge image must be a multiple of 16 KB (16 KB to 512 KB)."
        Exit Function
    End If
    pages = n \ GX_CART_PAGE
    For p = 0 To pages - 1
        For i = 0 To GX_CART_PAGE - 1
            gCart(p * GX_CART_PAGE + i) = d(p * GX_CART_PAGE + i) And &HFF
        Next i
        gCartPresent(p) = True
    Next p
End Function

'================================================
' LooksLikeZip
'================================================
Public Function LooksLikeZip(ByVal path As String) As Boolean
    Dim f           As Long
    Dim sig(0 To 3) As Byte
    On Error GoTo Fail
    f = FreeFile
    Open path For Binary Access Read As #f
    Get #f, , sig
    Close #f
    LooksLikeZip = (sig(0) = &H50 And sig(1) = &H4B And sig(2) = 3 And sig(3) = 4)
    Exit Function
Fail:
    On Error Resume Next
    Close #f
End Function

'================================================
' GX_TitleRequiresPortSwap
' Some GX4000 titles expect Player 1 on joystick port 2 and Player 2 on
' joystick port 1.  Auto port swap keys off the unzipped cartridge CRC.
'================================================
Public Function GX_TitleRequiresPortSwap(ByVal cartCrc As Long) As Boolean
    GX_TitleRequiresPortSwap = (cartCrc = &HA5625F6C)
End Function

'================================================
' LoadFromZip
'================================================
Private Function LoadFromZip(ByVal path As String, ByVal entryChoice As String, ByRef data() As Byte, ByRef entryName As String, ByRef title As String) As String
    Dim z         As CZipFile
    Dim i         As Long
    Dim cnt       As Long
    Dim pick      As Long
    Dim firstCpr  As Long
    Dim firstBin  As Long
    Dim baseMatch As Long
    Dim nm        As String
    Dim base      As String
    Dim zipBase   As String
    Dim want      As String
    Dim ext       As String
    Dim sizeCur   As Currency
    LoadFromZip = ""
    On Error GoTo Bad
    Set z = New CZipFile
    z.MatchCase = False
    z.VerifyCrc = True
    If Not z.OpenFile(path) Then
        LoadFromZip = z.LastError
        If Len(LoadFromZip) = 0 Then LoadFromZip = "Cannot open ZIP: " & path
        z.CloseArchive
        Set z = Nothing
        Exit Function
    End If
    cnt = z.count
    zipBase = LCase$(Util_NoExt(Util_BaseName(path)))
    want = LCase$(entryChoice)
    pick = -1: firstCpr = -1: firstBin = -1: baseMatch = -1
    For i = 0 To cnt - 1
        If Not z.EntryIsDirectory(i) Then
            nm = z.EntryName(i)
            base = LCase$(Util_BaseName(nm))
            ext = Util_Ext(base)
            If InStr(1, nm, "__MACOSX/", vbTextCompare) > 0 Or Left$(base, 2) = "._" Then
                ext = ""
            End If
            If ext = "cpr" Or ext = "bin" Then
                If ext = "cpr" And firstCpr < 0 Then firstCpr = i
                If ext = "bin" And firstBin < 0 Then firstBin = i
                If Util_NoExt(base) = zipBase And baseMatch < 0 Then baseMatch = i
                If Len(want) > 0 Then
                    If LCase$(nm) = want Or base = want Or Util_NoExt(base) = want Then pick = i
                End If
            End If
        End If
    Next i
    If Len(want) > 0 And pick < 0 Then
        LoadFromZip = "ZIP entry not found (or not a .cpr/.bin cartridge): " & entryChoice
        z.CloseArchive
        Set z = Nothing
        Exit Function
    End If
    If Len(want) = 0 Then
        pick = baseMatch
        If pick < 0 Then pick = firstCpr
        If pick < 0 Then pick = firstBin
        If pick < 0 Then
            LoadFromZip = "No GX4000 .cpr or .bin cartridge inside " & Util_BaseName(path)
            z.CloseArchive
            Set z = Nothing
            Exit Function
        End If
    End If
    sizeCur = z.EntrySize(pick)
    If sizeCur > CCur(GX_MAX_CART + 1048576) Then
        LoadFromZip = "ZIP entry is too large to be a GX4000 cartridge."
        z.CloseArchive
        Set z = Nothing
        Exit Function
    End If
    If z.EntryEncrypted(pick) Then
        LoadFromZip = "Encrypted ZIP entries are not supported."
        z.CloseArchive
        Set z = Nothing
        Exit Function
    End If
    entryName = z.EntryName(pick)
    title = Util_NoExt(Util_BaseName(entryName))
    z.ExtractAt pick, data
    z.CloseArchive
    Set z = Nothing
    If UBound(data) + 1 < 12 Then
        LoadFromZip = "ZIP entry extracted no usable cartridge data."
    End If
    Exit Function
Bad:
    On Error Resume Next
    If Not z Is Nothing Then z.CloseArchive
    Set z = Nothing
    LoadFromZip = "Cannot read ZIP: " & path
End Function
