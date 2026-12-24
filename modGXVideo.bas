Attribute VB_Name = "modGXVideo"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Amstrad GX4000 scanline renderer.
' The framebuffer is 768x320 pixels at the 16 MHz mode-2 pixel clock: a full
' 312/320-line monitor field including vertical overscan.  Modes 0/1/2 and
' the undocumented mode 3 are decoded into mode-2 pixel units.
' Plus sprites are composited after the background, transparent pen 0 skipped.
'//////////////////////////////////////////////////////////////////////////////

Private mDecOut(0 To 1023, 0 To 7)    As Long
Private mPal(0 To 15)                 As Long
Private mMag(0 To 3)                  As Long
Private mFillRow(0 To GX_FB_W - 1)    As Long
Private mFillRowColor                 As Long
Private mFillRowValid                 As Boolean
Private mRowPainted(0 To GX_FB_H - 1) As Boolean
Private mFrameBorderColor             As Long
Private mActiveMinX                   As Long
Private mActiveMaxX                   As Long
Private mActiveMinY                   As Long
Private mActiveMaxY                   As Long
Private mActiveSeen                   As Boolean

'================================================
' GX_VideoInitTables
'================================================
Public Sub GX_VideoInitTables()
    Dim b   As Long
    Dim j   As Long
    Dim k   As Long
    Dim m   As Long
    Dim pos As Long
    Dim p   As Long
    If gTablesReady Then Exit Sub
    gDecPix(0) = 2: gDecWidth(0) = 4
    gDecPix(1) = 4: gDecWidth(1) = 2
    gDecPix(2) = 8: gDecWidth(2) = 1
    gDecPix(3) = 2: gDecWidth(3) = 4
    For b = 0 To 255
        gDecPen(0, b, 0) = ((b And &H80&) \ 128) Or ((b And &H08&) \ 4) Or ((b And &H20&) \ 8) Or ((b And &H02&) * 4)
        gDecPen(0, b, 1) = ((b And &H40&) \ 64) Or ((b And &H04&) \ 2) Or ((b And &H10&) \ 4) Or ((b And &H01&) * 8)
        gDecPen(1, b, 0) = ((b And &H80&) \ 128) Or ((b And &H08&) \ 4)
        gDecPen(1, b, 1) = ((b And &H40&) \ 64) Or ((b And &H04&) \ 2)
        gDecPen(1, b, 2) = ((b And &H20&) \ 32) Or ((b And &H02&) \ 1)
        gDecPen(1, b, 3) = ((b And &H10&) \ 16) Or ((b And &H01&) * 2)
        For j = 0 To 7
            gDecPen(2, b, j) = (b \ (2 ^ (7 - j))) And 1
        Next j
        gDecPen(3, b, 0) = gDecPen(0, b, 0) And 3
        gDecPen(3, b, 1) = gDecPen(0, b, 1) And 3
    Next b
    For m = 0 To 3
        For b = 0 To 255
            pos = 0
            For j = 0 To gDecPix(m) - 1
                p = gDecPen(m, b, j)
                For k = 0 To gDecWidth(m) - 1
                    mDecOut(m * 256 + b, pos) = p
                    pos = pos + 1
                Next k
            Next j
        Next b
    Next m
    mMag(0) = 0: mMag(1) = 1: mMag(2) = 2: mMag(3) = 4
    mFillRowValid = False
    gTablesReady = True
End Sub

'================================================
' FillFrameBand
'================================================
Private Sub FillFrameBand(ByVal firstRow As Long, ByVal rowCount As Long, ByVal color As Long)
    Dim i       As Long
    Dim y       As Long
    Dim lastRow As Long
    If (Not mFillRowValid) Or mFillRowColor <> color Then
        For i = 0 To GX_FB_W - 1
            mFillRow(i) = color
        Next i
        mFillRowColor = color
        mFillRowValid = True
    End If
    lastRow = firstRow + rowCount - 1
    For y = firstRow To lastRow
        CopyMemory gFrameRgb(y * GX_FB_W), mFillRow(0), GX_FB_W * 4
    Next y
End Sub

'================================================
' GX_VideoBeginFrame
' Start a frame without clearing rows the renderer will paint itself.  Rows
' outside the active field (or never reached by a short field) are filled with
' the frame-start border colour in GX_VideoEndFrame.
'================================================
Public Sub GX_VideoBeginFrame()
    Dim i As Long
    mFrameBorderColor = gAsicPalRgb(16) And &HFFFFFF
    For i = 0 To GX_FB_H - 1
        mRowPainted(i) = False
    Next i
    mActiveMinX = GX_FB_W
    mActiveMaxX = -1
    mActiveMinY = GX_FB_H
    mActiveMaxY = -1
    mActiveSeen = False
    gFrameReady = False
End Sub

'================================================
' GX_VideoEndFrame
'================================================
Public Sub GX_VideoEndFrame()
    Dim y As Long
    For y = 0 To GX_FB_H - 1
        If Not mRowPainted(y) Then FillFrameBand y, 1, mFrameBorderColor
    Next y
    If mActiveSeen Then
        gPresentCropX = mActiveMinX
        gPresentCropY = mActiveMinY
        gPresentCropW = mActiveMaxX - mActiveMinX + 1
        gPresentCropH = mActiveMaxY - mActiveMinY + 1
    End If
End Sub

'================================================
' SignExtend10
'================================================
Private Function SignExtend10(ByVal v As Long) As Long
    v = v And &H3FF&
    If v > 767 Then v = v - 1024
    SignExtend10 = v
End Function

'================================================
' SignExtend9
'================================================
Private Function SignExtend9(ByVal v As Long) As Long
    v = v And &H1FF&
    If v > 255 Then v = v - 512
    SignExtend9 = v
End Function

'================================================
' MagMultiplier
'================================================
Private Function MagMultiplier(ByVal m As Long) As Long
    Select Case m And 3
        Case 1: MagMultiplier = 1
        Case 2: MagMultiplier = 2
        Case 3: MagMultiplier = 4
        Case Else: MagMultiplier = 0
    End Select
End Function

'================================================
' GX_DisplayOriginX
' Active display origin in the fixed framebuffer.  Horizontal placement
' follows the CRTC R0/R2/R3 timing used by the monitor/Plus video path
' (JavaGX4000 GateArray.vSync): standard 40-column geometry gives x=64,
' while e.g. R2=0x2B with 32 columns gives x=112.
'================================================
Public Function GX_DisplayOriginX() As Long
    Dim x  As Long
    Dim r3 As Long
    x = (&H32& - (gCrtcReg(2) And &HFF&)) * 16
    r3 = gCrtcReg(3) And &HF&
    If r3 < 6 Then x = x + r3 * 8
    x = x + (((gCrtcReg(0) And &HFF&) - &H3F&) * 16)
    GX_DisplayOriginX = x
End Function

'================================================
' GX_DisplayOriginY
' Vertical active-display origin from CRTC vertical timing (R4 vertical total,
' R7 VSYNC row), matching CPCSyntaxError displayOrigin/JavaGX4000: origin is
' (R4 - R7 - 3) * 8 scanlines, interpreted as a signed 9-bit value.
'================================================
Public Function GX_DisplayOriginY() As Long
    Dim y     As Long
    Dim rows  As Long
    Dim charH As Long
    Dim total As Long
    Dim r6    As Long
    charH = (gCrtcReg(9) And &H1F&) + 1
    rows = (gCrtcReg(4) And &H7F&) + 1
    total = rows * charH + (gCrtcReg(5) And &H1F&)
    If total < 280 Or total > 320 Then
        r6 = gCrtcReg(6) And &H7F&
        GX_DisplayOriginY = (GX_FB_H - r6 * charH) \ 2
        Exit Function
    End If
    y = ((gCrtcReg(4) And &H7F&) - (gCrtcReg(7) And &H7F&) - 3) * 8
    y = y And &H1FF&
    If y >= 256 Then y = y - 512
    GX_DisplayOriginY = y
End Function

'================================================
' GX_DrawSpritesLine
' Composite the 16 ASIC sprites onto one scanline.  Sprite 0 has the highest
' priority, so sprites are visited from 15 down to 0.  X is 10-bit signed
' (+767..-256), Y is 9-bit signed (+255..-256), both relative to the active
' display origin.  A magnification field of 0 hides the sprite on that axis.
'================================================
Public Sub GX_DrawSpritesLine(ByVal bufferY As Long, ByVal clipL As Long, ByVal clipR As Long, ByVal originX As Long, ByVal originY As Long)
    Dim id       As Long
    Dim base     As Long
    Dim mag      As Long
    Dim sx       As Long
    Dim sy       As Long
    Dim xm       As Long
    Dim ym       As Long
    Dim spriteH  As Long
    Dim srcRow   As Long
    Dim rowBase  As Long
    Dim sxi      As Long
    Dim outStart As Long
    Dim outEnd   As Long
    Dim pen      As Long
    Dim bx       As Long
    Dim dst      As Long
    Dim col      As Long
    If gAsicLocked Then Exit Sub
    If bufferY < 0 Or bufferY >= GX_FB_H Then Exit Sub
    If clipR <= clipL Then Exit Sub
    dst = bufferY * GX_FB_W
    For id = 15 To 0 Step -1
        base = &H2000& + id * 8
        mag = gAsicPage(base + 4)
        xm = mMag((mag \ 4) And 3)
        ym = mMag(mag And 3)
        If xm <> 0 And ym <> 0 Then
            sx = gAsicPage(base) Or (gAsicPage(base + 1) * 256)
            sy = gAsicPage(base + 2) Or (gAsicPage(base + 3) * 256)
            sx = originX + SignExtend10(sx)
            sy = originY + SignExtend9(sy)
            spriteH = 16 * ym
            If bufferY >= sy And bufferY < sy + spriteH Then
                srcRow = (bufferY - sy) \ ym
                If srcRow >= 0 And srcRow < 16 Then
                    rowBase = id * 256 + srcRow * 16
                    If xm = 1 Then
                        If sx >= clipL And sx + 16 <= clipR Then
                            For sxi = 0 To 15
                                pen = gAsicPage(rowBase + sxi) And &HF&
                                If pen <> 0 Then gFrameRgb(dst + sx + sxi) = gAsicPalRgb(16 + pen)
                            Next sxi
                        Else
                            For sxi = 0 To 15
                                bx = sx + sxi
                                If bx >= clipR Then Exit For
                                If bx >= clipL Then
                                    pen = gAsicPage(rowBase + sxi) And &HF&
                                    If pen <> 0 Then gFrameRgb(dst + bx) = gAsicPalRgb(16 + pen)
                                End If
                            Next sxi
                        End If
                    Else
                        For sxi = 0 To 15
                            outStart = sx + sxi * xm
                            If outStart >= clipR Then Exit For
                            outEnd = outStart + xm
                            If outEnd > clipL Then
                                pen = gAsicPage(rowBase + sxi) And &HF&
                                If pen <> 0 Then
                                    col = gAsicPalRgb(16 + pen)
                                    If outStart < clipL Then outStart = clipL
                                    If outEnd > clipR Then outEnd = clipR
                                    For bx = outStart To outEnd - 1
                                        gFrameRgb(dst + bx) = col
                                    Next bx
                                End If
                            End If
                        Next sxi
                    End If
                End If
            End If
        End If
    Next id
End Sub

'================================================
' GX_RenderScanline
' Render one CRTC scanline into framebuffer row bufferY.  maRow is the CRTC
' memory address at the start of the character row, rasterRow is RA (0..R9).
' Search for a unique marker in each hardware path below.
'================================================
Public Sub GX_RenderScanline(ByVal bufferY As Long, ByVal maRow As Long, ByVal rasterRow As Long, ByVal vDisplay As Boolean, ByVal splitActive As Boolean)
    Dim rowStart  As Long
    Dim borderCol As Long
    Dim i         As Long
    Dim r1        As Long
    Dim startX    As Long
    Dim clipL     As Long
    Dim clipR     As Long
    Dim endX      As Long
    Dim originX   As Long
    Dim originY   As Long
    Dim mode      As Long
    Dim delayed   As Long
    Dim mask      As Long
    Dim cStart    As Long
    Dim c         As Long
    Dim modeBase  As Long
    Dim idx       As Long
    Dim x         As Long
    Dim ma        As Long
    Dim addr      As Long
    Dim b0        As Long
    Dim b1        As Long
    Dim b         As Long
    Dim j         As Long
    Dim k         As Long
    Dim bi        As Long
    Dim w         As Long
    Dim npix      As Long
    Dim pen       As Long
    Dim col       As Long
    Dim effRow    As Long
    Dim toX       As Long
    Dim sprL      As Long
    If bufferY < 0 Or bufferY >= GX_FB_H Then Exit Sub
    rowStart = bufferY * GX_FB_W
    borderCol = gAsicPalRgb(16) And &HFFFFFF
    FillFrameBand bufferY, 1, borderCol
    mRowPainted(bufferY) = True
    clipL = 0: clipR = 0: startX = 0: mask = 0
    If vDisplay Then
        r1 = gCrtcReg(1) And &HFF&
        If r1 > 0 Then
            startX = GX_DisplayOriginX()
            If ((gCrtcReg(8) \ 16) And 3) < 3 Then
                startX = startX + (((gCrtcReg(8) \ 16) And 3) * 16)
            End If
            originX = startX
            originY = GX_DisplayOriginY()
            clipL = startX
            If clipL < 0 Then clipL = 0
            endX = startX + r1 * 16
            clipR = endX
            If clipR > GX_FB_W Then clipR = GX_FB_W
            If clipR > clipL Then
                mode = gGaMode And 3
                delayed = 0
                mask = 0
                effRow = rasterRow And 7
                If Not gAsicLocked Then
                    delayed = gAsicHScroll
                    If gAsicExtendBorder Then mask = 16
                    If gAsicVScroll <> 0 Then effRow = (effRow + gAsicVScroll) And 7
                End If
                x = startX + delayed
                cStart = 0
                If delayed > 0 Then
                    x = x - 16
                    cStart = -1
                End If
                For i = 0 To 15
                    mPal(i) = gAsicPalRgb(i)
                Next i
                modeBase = mode * 256
                For c = cStart To r1 - 1
                    If x >= GX_FB_W Or x >= clipR Then Exit For
                    ma = (maRow + c) And &H3FFF&
                    addr = (((ma And &H3000&) * 4) Or (effRow * 2048) Or ((ma And &H3FF&) * 2)) And &HFFFF&
                    b0 = gRam(addr)
                    b1 = gRam((addr + 1) And &HFFFF&)
                    For bi = 0 To 1
                        If x >= clipR Then Exit For
                        If bi = 0 Then b = b0 Else b = b1
                        If x >= clipL Then
                            If x + 8 <= clipR Then
                                idx = modeBase + b
                                gFrameRgb(rowStart + x) = mPal(mDecOut(idx, 0))
                                gFrameRgb(rowStart + x + 1) = mPal(mDecOut(idx, 1))
                                gFrameRgb(rowStart + x + 2) = mPal(mDecOut(idx, 2))
                                gFrameRgb(rowStart + x + 3) = mPal(mDecOut(idx, 3))
                                gFrameRgb(rowStart + x + 4) = mPal(mDecOut(idx, 4))
                                gFrameRgb(rowStart + x + 5) = mPal(mDecOut(idx, 5))
                                gFrameRgb(rowStart + x + 6) = mPal(mDecOut(idx, 6))
                                gFrameRgb(rowStart + x + 7) = mPal(mDecOut(idx, 7))
                                x = x + 8
                            Else
                                idx = modeBase + b
                                For j = 0 To 7
                                    If x >= clipR Then Exit For
                                    gFrameRgb(rowStart + x) = mPal(mDecOut(idx, j))
                                    x = x + 1
                                Next j
                            End If
                        Else
                            idx = modeBase + b
                            For j = 0 To 7
                                If x >= clipR Then Exit For
                                If x >= clipL Then gFrameRgb(rowStart + x) = mPal(mDecOut(idx, j))
                                x = x + 1
                            Next j
                        End If
                    Next bi
                Next c
                If mask > 0 Then
                    toX = startX + mask
                    If toX > clipR Then toX = clipR
                    If toX > clipL Then
                        For x = clipL To toX - 1
                            gFrameRgb(rowStart + x) = borderCol
                        Next x
                    End If
                End If
            End If
        End If
        If clipR > clipL Then
            If clipL < mActiveMinX Then mActiveMinX = clipL
            If clipR - 1 > mActiveMaxX Then mActiveMaxX = clipR - 1
            If bufferY < mActiveMinY Then mActiveMinY = bufferY
            If bufferY > mActiveMaxY Then mActiveMaxY = bufferY
            mActiveSeen = True
            sprL = clipL
            If mask > 0 Then
                If startX + mask > sprL Then sprL = startX + mask
            End If
            If sprL < 0 Then sprL = 0
            GX_DrawSpritesLine bufferY, sprL, clipR, originX, originY
        End If
    End If
End Sub
