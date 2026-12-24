Attribute VB_Name = "modGXVideoOut"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' 32-bpp game frame presentation through GDI StretchDIBits (no OCX/DirectX).
' The DIB is 768x320 (full-height overscan field). The display window (gDisplayW x
' gDisplayH) is scaled uniformly to fit inside the viewport using its native
' aspect, centred with black letterbox/pillarbox bands where needed.
'//////////////////////////////////////////////////////////////////////////////

Private mDib(0 To GX_FB_W * GX_FB_H - 1) As Long
Private mBmi                             As BITMAPINFO
Private mBmiReady                        As Boolean
Private mBackR                           As Long
Private mBackG                           As Long
Private mBackB                           As Long
Private mBackBrush                       As Long

'================================================
' GXOut_SetBackColor
'================================================
Public Sub GXOut_SetBackColor(ByVal r As Long, ByVal g As Long, ByVal b As Long)
    If r < 0 Then r = 0
    If r > 255 Then r = 255
    If g < 0 Then g = 0
    If g > 255 Then g = 255
    If b < 0 Then b = 0
    If b > 255 Then b = 255
    If r = mBackR And g = mBackG And b = mBackB Then Exit Sub
    If mBackBrush <> 0 Then
        DeleteObject mBackBrush
        mBackBrush = 0
    End If
    mBackR = r: mBackG = g: mBackB = b
    If r <> 0 Or g <> 0 Or b <> 0 Then mBackBrush = CreateSolidBrush(RGB(r, g, b))
End Sub

'================================================
' GXOut_Shutdown
'================================================
Public Sub GXOut_Shutdown()
    If mBackBrush <> 0 Then
        DeleteObject mBackBrush
        mBackBrush = 0
    End If
End Sub

'================================================
' FillBack
'================================================
Private Sub FillBack(ByVal hdc As Long, ByVal w As Long, ByVal h As Long)
    Dim rc As RECT
    If mBackR = 0 And mBackG = 0 And mBackB = 0 Then
        PatBlt hdc, 0, 0, w, h, GDI_BLACKNESS
    Else
        If mBackBrush = 0 Then mBackBrush = CreateSolidBrush(RGB(mBackR, mBackG, mBackB))
        rc.Left = 0: rc.Top = 0: rc.Right = w: rc.Bottom = h
        Win32FillRect hdc, rc, mBackBrush
    End If
End Sub

'================================================
' GXOut_Init
'================================================
Public Sub GXOut_Init()
    Dim i As Long
    mBmi.bmiHeader.biSize = 40
    mBmi.bmiHeader.biWidth = GX_FB_W
    mBmi.bmiHeader.biHeight = -GX_FB_H
    mBmi.bmiHeader.biPlanes = 1
    mBmi.bmiHeader.biBitCount = 32
    mBmi.bmiHeader.biCompression = 0
    mBmi.bmiHeader.biSizeImage = GX_FB_W * GX_FB_H * 4
    For i = 0 To GX_FB_W * GX_FB_H - 1
        mDib(i) = 0
    Next i
    mBmiReady = True
End Sub

'================================================
' GXOut_UpdateDib
' Frame presentation uses the live top-down gFrameRgb buffer directly
' (little-endian Long = 0x00RRGGBB, matching a 32-bpp BI_RGB DIB row).
'================================================
Public Sub GXOut_UpdateDib()
End Sub

'================================================
' GXOut_DibPtr
'================================================
Public Function GXOut_DibPtr() As Long
    GXOut_DibPtr = VarPtr(gFrameRgb(0))
End Function

'================================================
' BuildDib
'================================================
Private Sub BuildDib()
    Dim i   As Long
    Dim w   As Long
    Dim h   As Long
    Dim x   As Long
    Dim y   As Long
    Dim src As Long
    Dim dst As Long
    w = GX_FB_W
    h = GX_FB_H
    For y = 0 To h - 1
        src = y * GX_FB_W
        dst = y * GX_FB_W
        For x = 0 To w - 1
            mDib(dst + x) = gFrameRgb(src + x) And &HFFFFFF
        Next x
    Next y
End Sub

'================================================
' GXOut_DestRect
'================================================
Public Function GXOut_DestRect(ByVal clientW As Long, ByVal clientH As Long, ByRef dx As Long, ByRef dy As Long, ByRef dw As Long, ByRef dh As Long) As Boolean
    If clientW < 8 Or clientH < 8 Then Exit Function
    If CDbl(clientW) * 3# > CDbl(clientH) * 4# Then
        dh = clientH
        dw = CLng(Int(CDbl(clientH) * 4# / 3#))
    Else
        dw = clientW
        dh = CLng(Int(CDbl(clientW) * 3# / 4#))
    End If
    If dw < 1 Then dw = 1
    If dh < 1 Then dh = 1
    If dw > clientW Then dw = clientW
    If dh > clientH Then dh = clientH
    dx = (clientW - dw) \ 2
    dy = (clientH - dh) \ 2
    GXOut_DestRect = True
End Function

'================================================
' GXOut_SourceY
' Source y offset for StretchDIBits. It addresses the DIB rectangle from the
' bottom edge even when the DIB is top-down, so this selects rows 0..srcH-1.
'================================================
Public Function GXOut_SourceY(ByVal srcH As Long) As Long
    If srcH < 1 Then srcH = 1
    If srcH > GX_FB_H Then srcH = GX_FB_H
    GXOut_SourceY = GX_FB_H - srcH
End Function

'================================================
' GXOut_Paint
'================================================
Public Sub GXOut_Paint(ByVal hdc As Long, ByVal clientW As Long, ByVal clientH As Long)
    Dim dx   As Long
    Dim dy   As Long
    Dim dw   As Long
    Dim dh   As Long
    Dim srcW As Long
    Dim srcH As Long
    If Not mBmiReady Then GXOut_Init
    If gDisplayW < 16 Or gDisplayH < 16 Then
        gDisplayW = GX_FB_W
        gDisplayH = GX_FB_H
    End If
    BuildDib
    FillBack hdc, clientW, clientH
    If Not GXOut_DestRect(clientW, clientH, dx, dy, dw, dh) Then Exit Sub
    If gBilinearFilter Then
        SetStretchBltMode hdc, GDI_HALFTONE
        SetBrushOrgEx hdc, 0, 0, 0
    Else
        SetStretchBltMode hdc, GDI_COLORONCOLOR
    End If
    srcW = gDisplayW
    srcH = gDisplayH
    If srcW > GX_FB_W Then srcW = GX_FB_W
    If srcH > GX_FB_H Then srcH = GX_FB_H
    StretchDIBits hdc, dx, dy, dw, dh, 0, GXOut_SourceY(srcH), srcW, srcH, mDib(0), mBmi, 0, GDI_SRCCOPY
End Sub

'================================================
' GXOut_SaveBmp
' Save the current frame as a 24-bit bottom-up BMP at 1024x768 (4:3),
' nearest-neighbour scaled from the 768x320 full-height framebuffer.
'================================================
Public Function GXOut_SaveBmp(ByVal path As String) As Boolean
    Dim f            As Long
    Dim x            As Long
    Dim y            As Long
    Dim c            As Long
    Dim outW         As Long
    Dim outH         As Long
    Dim sx           As Long
    Dim sy           As Long
    Dim rowSize      As Long
    Dim imgSize      As Long
    Dim pad          As Long
    Dim hdr(0 To 53) As Byte
    Dim buf()        As Byte
    Dim pos          As Long
    On Error GoTo Fail
    outW = 1024
    outH = 768
    pad = (4 - ((outW * 3) Mod 4)) Mod 4
    rowSize = outW * 3 + pad
    imgSize = rowSize * outH
    PutU32B hdr, 0, &H4D42
    PutU32B hdr, 2, 54 + imgSize
    PutU32B hdr, 10, 54
    PutU32B hdr, 14, 40
    PutU32B hdr, 18, outW
    PutU32B hdr, 22, outH
    PutU16B hdr, 26, 1
    PutU16B hdr, 28, 24
    PutU32B hdr, 34, imgSize
    ReDim buf(0 To 54 + imgSize - 1)
    CopyMemory buf(0), hdr(0), 54
    pos = 54
    For y = outH - 1 To 0 Step -1
        sy = (y * GX_FB_H) \ outH
        For x = 0 To outW - 1
            sx = (x * GX_FB_W) \ outW
            c = gFrameRgb(sy * GX_FB_W + sx)
            buf(pos) = CByte(c And &HFF&)
            buf(pos + 1) = CByte((c \ 256) And &HFF&)
            buf(pos + 2) = CByte((c \ 65536) And &HFF&)
            pos = pos + 3
        Next x
        pos = pos + pad
    Next y
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , buf
    Close #f
    GXOut_SaveBmp = True
    Exit Function
Fail:
    On Error Resume Next
    Close #f
    GXOut_SaveBmp = False
End Function

'================================================
' PutU16B
'================================================
Private Sub PutU16B(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&)
    b(off + 1) = CByte((v \ 256) And &HFF&)
End Sub

'================================================
' PutU32B
'================================================
Private Sub PutU32B(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    b(off) = CByte(v And &HFF&)
    b(off + 1) = CByte((v \ 256) And &HFF&)
    b(off + 2) = CByte((v \ 65536) And &HFF&)
    b(off + 3) = CByte(((v And &H7FFFFFFF) \ 16777216) And &HFF&)
End Sub
