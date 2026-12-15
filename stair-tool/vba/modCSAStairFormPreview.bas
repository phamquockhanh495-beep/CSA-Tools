Attribute VB_Name = "modCSAStairFormPreview"
Option Explicit

' Pure Win32 GDI vector preview renderer for frmCSAStair Image controls.
' Converts offscreen HBITMAP to IPictureDisp via modCSAStairWinApi so MSForms
' handles repaints, MultiPage switching and memory cleanup automatically.
' Supports instant live updates for Section View (with 4 zoom presets),
' Plan View, and simultaneous Section + Plan split view.

Private Const CLR_BG As Long = &HFFFFFF         ' White
Private Const CLR_GRID As Long = &HF9F3EE       ' Subtle blueprint grid (BGR)
Private Const CLR_BORDER As Long = &HDCCABE     ' Light steel border
Private Const CLR_TITLE As Long = &H82491B      ' CSA Navy (#1B4982)
Private Const CLR_CONCRETE As Long = &H553A26   ' Dark slate outline
Private Const CLR_FILL_CONC As Long = &HF0E8E0  ' Soft concrete fill
Private Const CLR_FILL_LAND As Long = &HF5F0EC  ' Soft landing fill
Private Const CLR_REBAR As Long = &H2222CC      ' Rebar crimson (#CC2222)
Private Const CLR_TIE As Long = &HD200D2        ' Neck stirrup magenta (19-CSA-Tie, color 210)
Private Const CLR_DIM As Long = &H99551B        ' Dimension & Leader blue (04-CSA-Dim)
Private Const CLR_TEXT As Long = &H403020       ' Dark charcoal text
Private Const CLR_GUIDE As Long = &HC0B4A8      ' Elevation guide grey
Private Const CLR_HATCH As Long = &H9A8C80      ' Concrete/brick hatch grey (05-CSA-Hatch)
Private Const CLR_CUT As Long = &H339900        ' Section breakline green (22-CSA-NC, BGR)

Public Function CSA_RenderStairIconBitmap(ByVal widthPx As Long, ByVal heightPx As Long) As Object
    Dim canvas As CSA_GdiCanvas
    Dim pad As Long, stepW As Long, stepH As Long, i As Long
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long
    On Error GoTo Failed
    CSA_BeginCanvas widthPx, heightPx, canvas
    CSA_CanvasFillRect canvas, 0, 0, widthPx, heightPx, CLR_BG
    pad = 4
    stepW = (widthPx - 2 * pad) \ 4
    stepH = (heightPx - 2 * pad) \ 4
    If stepW < 4 Then stepW = 4
    If stepH < 4 Then stepH = 4
    ' Draw stylized stepped stair silhouette in CSA navy
    For i = 0 To 2
        x1 = pad + i * stepW
        y2 = heightPx - pad - i * stepH
        y1 = y2 - stepH
        x2 = widthPx - pad
        CSA_CanvasFillRect canvas, x1, y1, x2, y2, CLR_TITLE
    Next i
    ' Top handrail accent line
    CSA_CanvasLine canvas, pad, heightPx - pad - stepH - 5, widthPx - pad - stepW, pad + 3, CLR_DIM, 2
    Set CSA_RenderStairIconBitmap = CSA_EndCanvasToPicture(canvas)
    Exit Function
Failed:
    CSA_DiscardCanvas canvas
End Function

Public Function CSA_RenderSectionBitmap(ByRef v As CSAStairInput, _
                                        ByVal widthPx As Long, ByVal heightPx As Long, _
                                        Optional ByVal zoomMode As String = "FIT") As Object
    Dim canvas As CSA_GdiCanvas
    On Error GoTo Failed
    CSA_BeginCanvas widthPx, heightPx, canvas
    DrawGridBackground canvas, widthPx, heightPx
    DrawSection24Canvas canvas, v, 0, 0, widthPx, heightPx, zoomMode
    Set CSA_RenderSectionBitmap = CSA_EndCanvasToPicture(canvas)
    Exit Function
Failed:
    CSA_DiscardCanvas canvas
End Function

Public Function CSA_RenderPlanBitmap(ByRef v As CSAStairInput, _
                                     ByVal widthPx As Long, ByVal heightPx As Long, _
                                     Optional ByVal zoomMode As String = "FIT") As Object
    Dim canvas As CSA_GdiCanvas
    On Error GoTo Failed
    CSA_BeginCanvas widthPx, heightPx, canvas
    DrawGridBackground canvas, widthPx, heightPx
    DrawPlanCanvas canvas, v, 0, 0, widthPx, heightPx, zoomMode
    Set CSA_RenderPlanBitmap = CSA_EndCanvasToPicture(canvas)
    Exit Function
Failed:
    CSA_DiscardCanvas canvas
End Function

Public Function CSA_RenderBothBitmap(ByRef v As CSAStairInput, _
                                     ByVal widthPx As Long, ByVal heightPx As Long, _
                                     Optional ByVal zoomMode As String = "FIT") As Object
    Dim canvas As CSA_GdiCanvas
    Dim splitY As Long
    On Error GoTo Failed
    CSA_BeginCanvas widthPx, heightPx, canvas
    DrawGridBackground canvas, widthPx, heightPx
    splitY = CLng(heightPx * 0.54)
    If splitY < 90 Then splitY = 90
    DrawSection24Canvas canvas, v, 0, 0, widthPx, splitY - 1, zoomMode
    CSA_CanvasFillRect canvas, 1, splitY - 1, widthPx - 1, splitY + 2, CLR_BORDER
    DrawPlanCanvas canvas, v, 0, splitY + 2, widthPx, heightPx - splitY - 2, "FIT"
    Set CSA_RenderBothBitmap = CSA_EndCanvasToPicture(canvas)
    Exit Function
Failed:
    CSA_DiscardCanvas canvas
End Function

Private Sub DrawGridBackground(ByRef canvas As CSA_GdiCanvas, ByVal w As Long, ByVal h As Long)
    Dim x As Long, y As Long, stepPx As Long
    CSA_CanvasFillRect canvas, 0, 0, w, h, CLR_BG
    stepPx = 18
    For x = stepPx To w - 1 Step stepPx
        CSA_CanvasLine canvas, x, 0, x, h, CLR_GRID, 1
    Next x
    For y = stepPx To h - 1 Step stepPx
        CSA_CanvasLine canvas, 0, y, w, y, CLR_GRID, 1
    Next y
    CSA_CanvasRect canvas, 0, 0, w - 1, h - 1, CLR_BORDER, 1
End Sub

Private Sub DrawPanelTitle(ByRef canvas As CSA_GdiCanvas, ByVal vLeft As Long, ByVal vTop As Long, _
                           ByVal vWidth As Long, ByVal title As String, ByVal compact As Boolean)
    Dim cx As Long, fH As Long, yT As Long
    cx = vLeft + vWidth \ 2
    fH = IIf(compact, 12, 13)
    yT = vTop + IIf(compact, 4, 6)
    CSA_CanvasText canvas, cx, yT, title, CLR_TITLE, fH, True, CSA_ALIGN_CENTER
    CSA_CanvasLine canvas, cx - 54, yT + fH + 3, cx + 54, yT + fH + 3, CLR_TITLE, 2
End Sub

Private Sub DrawDimH(ByRef canvas As CSA_GdiCanvas, ByVal x1 As Long, ByVal x2 As Long, _
                     ByVal y As Long, ByVal text As String)
    If Abs(x2 - x1) < 12 Then Exit Sub
    CSA_CanvasLine canvas, x1, y, x2, y, CLR_DIM, 1
    CSA_CanvasLine canvas, x1, y - 4, x1, y + 4, CLR_DIM, 1
    CSA_CanvasLine canvas, x2, y - 4, x2, y + 4, CLR_DIM, 1
    CSA_CanvasText canvas, (x1 + x2) \ 2, y - 12, text, CLR_DIM, 10, False, CSA_ALIGN_CENTER
End Sub

Private Sub DrawDimV(ByRef canvas As CSA_GdiCanvas, ByVal x As Long, ByVal yTop As Long, _
                     ByVal yBot As Long, ByVal text As String)
    If Abs(yBot - yTop) < 12 Then Exit Sub
    CSA_CanvasLine canvas, x, yTop, x, yBot, CLR_DIM, 1
    CSA_CanvasLine canvas, x - 4, yTop, x + 4, yTop, CLR_DIM, 1
    CSA_CanvasLine canvas, x - 4, yBot, x + 4, yBot, CLR_DIM, 1
    CSA_CanvasText canvas, x + 4, (yTop + yBot) \ 2 - 5, text, CLR_DIM, 10, False, CSA_ALIGN_LEFT
End Sub

Private Sub DrawArrowH(ByRef canvas As CSA_GdiCanvas, ByVal xStart As Long, ByVal xEnd As Long, _
                       ByVal y As Long, ByVal pointingRight As Boolean, ByVal label As String)
    Dim dirSign As Long
    CSA_CanvasLine canvas, xStart, y, xEnd, y, CLR_TITLE, 2
    dirSign = IIf(pointingRight, -1, 1)
    CSA_CanvasLine canvas, xEnd, y, xEnd + dirSign * 7, y - 4, CLR_TITLE, 2
    CSA_CanvasLine canvas, xEnd, y, xEnd + dirSign * 7, y + 4, CLR_TITLE, 2
    CSA_CanvasText canvas, (xStart + xEnd) \ 2, y - 14, label, CLR_TITLE, 10, True, CSA_ALIGN_CENTER
End Sub

Private Function ClipEdgeTest(ByVal pVal As Double, ByVal qVal As Double, _
                              ByRef t0 As Double, ByRef t1 As Double) As Boolean
    Dim rVal As Double
    If Abs(pVal) < 0.000001 Then
        ClipEdgeTest = (qVal >= 0#)
        Exit Function
    End If
    rVal = qVal / pVal
    If pVal < 0# Then
        If rVal > t1 Then Exit Function
        If rVal > t0 Then t0 = rVal
    Else
        If rVal < t0 Then Exit Function
        If rVal < t1 Then t1 = rVal
    End If
    ClipEdgeTest = True
End Function

Private Sub DrawClippedLine(ByRef canvas As CSA_GdiCanvas, _
                            ByVal x1 As Double, ByVal y1 As Double, _
                            ByVal x2 As Double, ByVal y2 As Double, _
                            ByVal cL As Double, ByVal cT As Double, _
                            ByVal cR As Double, ByVal cB As Double, _
                            ByVal lineColor As Long, ByVal lineWidth As Long, _
                            Optional ByVal penStyle As Long = CSA_PEN_SOLID)
    Dim dx As Double, dy As Double, t0 As Double, t1 As Double
    Dim cx1 As Long, cy1 As Long, cx2 As Long, cy2 As Long
    dx = x2 - x1: dy = y2 - y1
    t0 = 0#: t1 = 1#
    If Not ClipEdgeTest(-dx, x1 - cL, t0, t1) Then Exit Sub
    If Not ClipEdgeTest(dx, cR - x1, t0, t1) Then Exit Sub
    If Not ClipEdgeTest(-dy, y1 - cT, t0, t1) Then Exit Sub
    If Not ClipEdgeTest(dy, cB - y1, t0, t1) Then Exit Sub
    cx1 = CLng(x1 + t0 * dx): cy1 = CLng(y1 + t0 * dy)
    cx2 = CLng(x1 + t1 * dx): cy2 = CLng(y1 + t1 * dy)
    CSA_CanvasLine canvas, cx1, cy1, cx2, cy2, lineColor, lineWidth, penStyle
End Sub

Private Function ZoomBadgeText(ByVal modeKey As String) As String
    Select Case UCase$(Trim$(modeKey))
        Case "LOWER": ZoomBadgeText = CSA_Tr("PV_ZOOM_LOW")
        Case "UPPER": ZoomBadgeText = CSA_Tr("PV_ZOOM_UP")
        Case "OUTER": ZoomBadgeText = CSA_Tr("PV_ZOOM_OUT")
        Case Else: ZoomBadgeText = ""
    End Select
End Function

Private Sub DrawSection24Canvas(ByRef canvas As CSA_GdiCanvas, ByRef v As CSAStairInput, _
                                ByVal vLeft As Long, ByVal vTop As Long, _
                                ByVal vWidth As Long, ByVal vHeight As Long, _
                                ByVal zoomMode As String)
    Dim vPrev As CSAStairInput, m As CSASectionModel, rawCheck(0 To 23) As CSAPt2D
    Dim issue As String, geomErr As String, preflightOk As Boolean
    Dim compact As Boolean, modeU As String, mark As String, titleStr As String, zTag As String
    Dim padL As Long, padR As Long, padT As Long, padB As Long
    Dim cL As Double, cT As Double, cR As Double, cB As Double
    Dim drawW As Double, drawH As Double
    Dim winMinX As Double, winMaxX As Double, winMinY As Double, winMaxY As Double
    Dim spanX As Double, spanY As Double, fullSpanX As Double
    Dim sc As Double, ox As Double, oy As Double
    Dim i As Long, k As Long
    Dim wx1 As Double, wy1 As Double, wx2 As Double, wy2 As Double
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long
    Dim colr As Long, penW As Long, rPx As Long, origR As Long, tickR As Long
    Dim badge As String, stepLabel As String, dispSpec As String

    compact = (vHeight < 210)
    modeU = UCase$(Trim$(zoomMode))
    If Len(modeU) = 0 Then modeU = "FIT"

    mark = Trim$(v.SectionMark)
    If Len(mark) = 0 Then mark = "1-1"
    titleStr = CSA_Tr("PV_SEC") & " " & mark
    If Len(Trim$(v.StairName)) > 0 Then titleStr = titleStr & " - " & Trim$(v.StairName)
    zTag = ZoomBadgeText(modeU)
    If Len(zTag) > 0 Then titleStr = titleStr & " [" & zTag & "]"
    DrawPanelTitle canvas, vLeft, vTop, vWidth, titleStr, compact

    vPrev = v
    vPrev.InsertX = 0#: vPrev.InsertY = 0#
    If Not CSA_ComputeSection24Points(vPrev, 0#, 0#, rawCheck, geomErr) Then
        CSA_CanvasText canvas, vLeft + vWidth \ 2, vTop + vHeight \ 2 - 8, geomErr, CLR_REBAR, 11, True, CSA_ALIGN_CENTER
        Exit Sub
    End If

    preflightOk = CSA_ValidateSectionPreflight(vPrev, issue)
    If Not preflightOk Then vPrev.PreviewRebar = False
    CSA_BuildSectionModel vPrev, m

    padL = IIf(compact, 24, 34)
    padR = IIf(compact, 42, 54)
    padT = IIf(compact, 24, 34)
    padB = IIf(compact, 26, 40)
    cL = CDbl(vLeft + 4): cT = CDbl(vTop + IIf(compact, 20, 24))
    cR = CDbl(vLeft + vWidth - 4): cB = CDbl(vTop + vHeight - IIf(compact, 14, 16))
    drawW = CDbl(vWidth - padL - padR)
    drawH = CDbl(vHeight - padT - padB)
    If drawW < 40# Then drawW = 40#
    If drawH < 40# Then drawH = 40#

    fullSpanX = m.maxX - m.minX
    If fullSpanX < 1# Then fullSpanX = 1000#

    Select Case modeU
        Case "LOWER"
            If v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
                winMinX = m.minX - 140#
                winMaxX = rawCheck(15).X + IIf(v.LowInnerBeamW > rawCheck(15).X, v.LowInnerBeamW - rawCheck(15).X, 0#) + 760#
                winMinY = m.minY - 160#
                winMaxY = rawCheck(2).Y + 420#
            Else
                winMinX = rawCheck(1).X - 650#
                winMaxX = rawCheck(14).X + 680#
                winMinY = rawCheck(22).Y - 160#
                winMaxY = rawCheck(2).Y + 420#
            End If
        Case "UPPER"
            winMinX = rawCheck(3).X - 720#
            winMaxX = rawCheck(3).X + 820#
            winMinY = rawCheck(13).Y - 380#
            winMaxY = rawCheck(4).Y + 260#
        Case "OUTER"
            If v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
                winMinX = rawCheck(5).X - 960#
                winMaxX = rawCheck(5).X + 180#
                winMinY = rawCheck(6).Y - 180#
                winMaxY = m.maxY + 220#
            Else
                winMinX = rawCheck(0).X - 180#
                winMaxX = rawCheck(0).X + 960#
                winMinY = rawCheck(22).Y - 160#
                If UCase$(Trim$(v.LowOuterBeamAlign)) = "BOTTOM" And v.LowBeamDownstand > v.LowerSlab Then
                    winMaxY = rawCheck(0).Y + (v.LowBeamDownstand - v.LowerSlab) + 180#
                Else
                    winMaxY = rawCheck(0).Y + 280#
                End If
            End If
        Case Else
            winMinX = m.minX: winMaxX = m.maxX
            winMinY = m.minY: winMaxY = m.maxY
    End Select

    spanX = winMaxX - winMinX
    spanY = winMaxY - winMinY
    If spanX < 100# Then spanX = 100#
    If spanY < 100# Then spanY = 100#

    sc = drawW / spanX
    If (drawH / spanY) < sc Then sc = drawH / spanY
    If modeU = "FIT" Then sc = sc * 0.88
    ox = CDbl(vLeft + padL) + (drawW - spanX * sc) * 0.5 - winMinX * sc
    oy = CDbl(vTop + padT) + (drawH + spanY * sc) * 0.5 + winMinY * sc

    ' 1. Elevation guides (elevation label on LEFT side matching image.png)
    For i = 0 To m.levelCount - 1
        wx1 = ox + m.levels(i).xLeft * sc
        wx2 = ox + m.levels(i).xRight * sc
        wy1 = oy - m.levels(i).y * sc
        DrawClippedLine canvas, wx1, wy1, wx2, wy1, cL, cT, cR, cB, CLR_GUIDE, 1, CSA_PEN_DASH
        If wy1 >= cT + 4# And wy1 <= cB - 4# And modeU = "FIT" Then
            x1 = CLng(wx1)
            If x1 < vLeft + 6 Then x1 = vLeft + 6
            CSA_CanvasText canvas, x1 + 2, CLng(wy1) - 11, m.levels(i).elevText, CLR_TEXT, 9, True, CSA_ALIGN_LEFT
        End If
    Next i

    ' 1a. Vertical Section Grid Axes (synced from Plan View)
    For i = 0 To m.gridCount - 1
        wx1 = ox + m.grids(i).x * sc
        wy1 = oy - m.grids(i).yTop * sc
        wy2 = oy - m.grids(i).yBot * sc
        DrawClippedLine canvas, wx1, wy1, wx1, wy2, cL, cT, cR, cB, CLR_GUIDE, 1, CSA_PEN_DASHDOT
        If modeU = "FIT" And wx1 >= cL + 8# And wx1 <= cR - 8# Then
            y1 = CLng(wy2)
            If y1 > CLng(cB) - 10 Then y1 = CLng(cB) - 10
            CSA_CanvasCircle canvas, CLng(wx1), y1, 7, CLR_DIM, CLR_BG
            CSA_CanvasText canvas, CLng(wx1), y1 - 5, m.grids(i).label, CLR_REBAR, 8, True, CSA_ALIGN_CENTER
        End If
    Next i

    ' 1b. Beam dashed rectangles & subtle concrete hatch (05-CSA-Hatch)
    For i = 0 To m.beamHatchCount - 1
        wx1 = ox + m.beamHatches(i).x1 * sc
        wx2 = ox + m.beamHatches(i).x2 * sc
        wy1 = oy - m.beamHatches(i).y2 * sc
        wy2 = oy - m.beamHatches(i).y1 * sc
        DrawClippedLine canvas, wx1, wy1, wx2, wy1, cL, cT, cR, cB, CLR_HATCH, 1, CSA_PEN_DASH
        DrawClippedLine canvas, wx2, wy1, wx2, wy2, cL, cT, cR, cB, CLR_HATCH, 1, CSA_PEN_DASH
        DrawClippedLine canvas, wx2, wy2, wx1, wy2, cL, cT, cR, cB, CLR_HATCH, 1, CSA_PEN_DASH
        DrawClippedLine canvas, wx1, wy2, wx1, wy1, cL, cT, cR, cB, CLR_HATCH, 1, CSA_PEN_DASH
        If (wx2 - wx1) >= 6# And (wy2 - wy1) >= 6# Then
            DrawClippedLine canvas, wx1 + 2#, wy1 + (wy2 - wy1) * 0.35, wx1 + (wx2 - wx1) * 0.65, wy1 + 2#, cL, cT, cR, cB, CLR_HATCH, 1
            DrawClippedLine canvas, wx1 + 2#, wy2 - 2#, wx2 - 2#, wy1 + (wy2 - wy1) * 0.35, cL, cT, cR, cB, CLR_HATCH, 1
            DrawClippedLine canvas, wx1 + (wx2 - wx1) * 0.35, wy2 - 2#, wx2 - 2#, wy1 + (wy2 - wy1) * 0.72, cL, cT, cR, cB, CLR_HATCH, 1
        End If
    Next i

    ' 1c. Brick masonry steps (05-CSA-Hatch)
    For i = 0 To m.stepHatchCount - 1
        For k = 0 To m.stepHatches(i).ptCount - 2
            wx1 = ox + m.stepHatches(i).xs(k) * sc: wy1 = oy - m.stepHatches(i).ys(k) * sc
            wx2 = ox + m.stepHatches(i).xs(k + 1) * sc: wy2 = oy - m.stepHatches(i).ys(k + 1) * sc
            DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_HATCH, 1
        Next k
        If m.stepHatches(i).closed And m.stepHatches(i).ptCount >= 3 Then
            k = m.stepHatches(i).ptCount - 1
            wx1 = ox + m.stepHatches(i).xs(k) * sc: wy1 = oy - m.stepHatches(i).ys(k) * sc
            wx2 = ox + m.stepHatches(i).xs(0) * sc: wy2 = oy - m.stepHatches(i).ys(0) * sc
            DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_HATCH, 1
        End If
    Next i

    ' 2. Polylines (concrete outline + RC steps + 22-CSA-NC breaklines + rebar + magenta 19-CSA-Tie neck stirrups)
    For i = 0 To m.polyCount - 1
        If m.polys(i).layerName = CSA_LAYER_TIE Then
            colr = CLR_TIE: penW = 2
        ElseIf m.polys(i).layerName = CSA_LAYER_REBAR Then
            colr = CLR_REBAR: penW = 2
        ElseIf m.polys(i).layerName = CSA_LAYER_CUT Then
            colr = CLR_CUT: penW = 1
        Else
            colr = CLR_CONCRETE: penW = 2
        End If
        For k = 0 To m.polys(i).ptCount - 2
            wx1 = ox + m.polys(i).xs(k) * sc: wy1 = oy - m.polys(i).ys(k) * sc
            wx2 = ox + m.polys(i).xs(k + 1) * sc: wy2 = oy - m.polys(i).ys(k + 1) * sc
            DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, colr, penW
        Next k
        If m.polys(i).closed And m.polys(i).ptCount >= 3 Then
            k = m.polys(i).ptCount - 1
            wx1 = ox + m.polys(i).xs(k) * sc: wy1 = oy - m.polys(i).ys(k) * sc
            wx2 = ox + m.polys(i).xs(0) * sc: wy2 = oy - m.polys(i).ys(0) * sc
            DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, colr, penW
        End If
    Next i

    ' 2b. Auxiliary dimension/callout lines (including 4-bar X-spider lines inside lower neck)
    For i = 0 To m.lineCount - 1
        wx1 = ox + m.lines(i).x1 * sc: wy1 = oy - m.lines(i).y1 * sc
        wx2 = ox + m.lines(i).x2 * sc: wy2 = oy - m.lines(i).y2 * sc
        DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_DIM, 1
    Next i

    ' 3. Dot rebar blocks (CHAM THEP @ 0.65 scale, spaced 10 mm from longitudinal bars)
    rPx = CLng(6.5 * sc)
    If rPx < 2 Then rPx = 2
    If rPx > 8 Then rPx = 8
    For i = 0 To m.dotCount - 1
        wx1 = ox + m.dots(i).cx * sc
        wy1 = oy - m.dots(i).cy * sc
        If wx1 >= cL + rPx And wx1 <= cR - rPx And wy1 >= cT + rPx And wy1 <= cB - rPx Then
            CSA_CanvasCircle canvas, CLng(wx1), CLng(wy1), rPx, CLR_REBAR, CLR_REBAR
        End If
    Next i

    ' 4. Callout Leaders: Origin indicator (circle) for dots & Architectural tick (slash) for bars
    origR = CLng(v.DotBlankSizeMm * CSA_LEADER_SCALE * 0.5 * sc)
    If origR < 4 Then origR = 4
    If origR > 12 Then origR = 12
    tickR = CLng(v.TickSizeMm * CSA_LEADER_SCALE * 0.35 * sc)
    If tickR < 4 Then tickR = 4
    If tickR > 10 Then tickR = 10
    For i = 0 To m.calloutCount - 1
        wx1 = ox + m.callouts(i).targetX * sc
        wy1 = oy - m.callouts(i).targetY * sc
        wx2 = ox + m.callouts(i).shelfX * sc
        wy2 = oy - m.callouts(i).shelfY * sc
        If wx1 >= cL And wx1 <= cR And wy1 >= cT And wy1 <= cB Then
            DrawClippedLine canvas, wx1, wy1, wx1, wy2, cL, cT, cR, cB, CLR_DIM, 1
            DrawClippedLine canvas, wx1, wy2, wx2, wy2, cL, cT, cR, cB, CLR_DIM, 1
            x1 = CLng(wx1): y1 = CLng(wy1)
            If m.callouts(i).isDot Then
                CSA_CanvasCircle canvas, x1, y1, origR, CLR_DIM, -1
            Else
                CSA_CanvasLine canvas, x1 - tickR, y1 + tickR, x1 + tickR, y1 - tickR, CLR_DIM, 2
            End If
            If wy2 >= cT + 10# And wy2 <= cB - 4# And wx2 >= cL + 16# And wx2 <= cR - 16# Then
                If modeU <> "FIT" Then
                    dispSpec = "#" & m.callouts(i).markText & " " & _
                               Replace(m.callouts(i).barSpecText, "%%C", ChrW$(&H00D8))
                Else
                    dispSpec = "#" & m.callouts(i).markText
                End If
                CSA_CanvasText canvas, CLng(wx2), CLng(wy2) - 11, dispSpec, CLR_DIM, 9, True, _
                               IIf(m.callouts(i).isRight, CSA_ALIGN_LEFT, CSA_ALIGN_RIGHT)
            End If
        End If
    Next i

    ' 5. Live UI length parameter annotations (L1, L2, L3, H, total L) in Fit mode
    If modeU = "FIT" Then
        If Not compact Then
            y1 = CLng(oy - m.maxY * sc) - 10
            If y1 < vTop + 34 Then y1 = vTop + 34
            If v.StairType <> CSA_TYPE_SINGLE_FLIGHT And (rawCheck(1).X - rawCheck(0).X) > 1# Then
                DrawDimH canvas, CLng(ox + rawCheck(0).X * sc), CLng(ox + rawCheck(1).X * sc), y1, _
                         "L1=" & Format$(v.LowerLandingLen, "0")
            End If
            If v.DrawStepCounts And v.FlightSteps > 0 Then
                stepLabel = "L2=" & Format$(v.FlightRunLen, "0") & " (" & CStr(v.FlightSteps) & "x" & _
                            Replace(Format$(v.FlightRunLen / CDbl(v.FlightSteps), "0.#"), ",", ".") & ")"
            Else
                stepLabel = "L2=" & Format$(v.FlightRunLen, "0")
            End If
            DrawDimH canvas, CLng(ox + rawCheck(1).X * sc), CLng(ox + rawCheck(3).X * sc), y1, stepLabel
            DrawDimH canvas, CLng(ox + rawCheck(3).X * sc), CLng(ox + rawCheck(5).X * sc), y1, _
                     "L3=" & Format$(v.UpperLandingLen, "0")
        End If
        stepLabel = "L=" & Format$(fullSpanX, "0") & " mm"
        If v.DrawStepCounts And compact And v.FlightSteps > 0 Then
            stepLabel = stepLabel & " (" & CStr(v.FlightSteps) & "x" & _
                        Replace(Format$(v.FlightRunLen / CDbl(v.FlightSteps), "0.#"), ",", ".") & ")"
        End If
        DrawDimH canvas, CLng(ox + m.minX * sc), CLng(ox + m.maxX * sc), vTop + vHeight - IIf(compact, 16, 22), stepLabel
        DrawDimV canvas, CLng(ox + m.maxX * sc) + 14, CLng(oy - v.FloorHeight * sc), CLng(oy), _
                 "H=" & Format$(v.FloorHeight, "0")
    End If

    If Not preflightOk Then
        badge = issue
        If Len(badge) > 76 Then badge = Left$(badge, 73) & "..."
        CSA_CanvasText canvas, vLeft + vWidth \ 2, vTop + vHeight - 13, badge, CLR_REBAR, 9, True, CSA_ALIGN_CENTER
    ElseIf Not compact Then
        badge = CSA_SupportLabel(vPrev)
        If v.DrawSectionSymbol Then
            badge = badge & "  |  " & CSA_Tr("CAD_TITLE_SEC") & mark & _
                    " (" & CSA_Tr("CAD_SCALE_PREFIX") & CSA_FormatScaleSlash(v.ScaleText) & ")"
        End If
        CSA_CanvasText canvas, vLeft + vWidth \ 2, vTop + vHeight - 13, badge, CLR_TITLE, 9, False, CSA_ALIGN_CENTER
    End If
End Sub

Private Sub DrawPlanCanvas(ByRef canvas As CSA_GdiCanvas, ByRef v As CSAStairInput, _
                           ByVal vLeft As Long, ByVal vTop As Long, _
                           ByVal vWidth As Long, ByVal vHeight As Long, _
                           Optional ByVal zoomMode As String = "FIT")
    Dim vPrev As CSAStairInput, pm As CSAPlanModel
    Dim msg As String, planTitle As String, compact As Boolean, modeU As String, zTag As String
    Dim padL As Long, padR As Long, padT As Long, padB As Long
    Dim drawW As Double, drawH As Double
    Dim winMinX As Double, winMaxX As Double, winMinY As Double, winMaxY As Double
    Dim spanX As Double, spanY As Double, rot90 As Boolean
    Dim uMin As Double, uMax As Double, vMin As Double, vMax As Double, uSpan As Double, vSpan As Double
    Dim sc As Double, ox As Double, oy As Double
    Dim cL As Double, cT As Double, cR As Double, cB As Double
    Dim i As Long, wx1 As Double, wy1 As Double, wx2 As Double, wy2 As Double, wx3 As Double, wy3 As Double
    Dim colr As Long, penStyle As Long, penW As Long, rPx As Long, fillC As Long

    compact = (vHeight < 185)
    modeU = UCase$(Trim$(zoomMode))
    If Len(modeU) = 0 Then modeU = "FIT"
    planTitle = CSA_Tr("PV_PLAN")
    If Len(Trim$(v.StairName)) > 0 Then planTitle = planTitle & " - " & Trim$(v.StairName)
    zTag = ZoomBadgeText(modeU)
    If Len(zTag) > 0 Then planTitle = planTitle & " [" & zTag & "]"
    DrawPanelTitle canvas, vLeft, vTop, vWidth, planTitle, compact

    If Not CSA_ValidateInput(v, msg) Then
        CSA_CanvasText canvas, vLeft + vWidth \ 2, vTop + vHeight \ 2 - 6, msg, CLR_REBAR, 11, True, CSA_ALIGN_CENTER
        Exit Sub
    End If

    vPrev = v
    vPrev.InsertX = 0#: vPrev.InsertY = 0#
    CSA_ClearPlanPickedGrids
    CSA_BuildPlanModel vPrev, pm

    ' Frame tightly around the actual stair body (not outer dim margins) so details are 2.2x larger!
    winMinX = pm.stairMinX - 280#: winMaxX = pm.stairMaxX + 280#
    winMinY = pm.stairMinY - 220#: winMaxY = pm.stairMaxY + 220#
    spanX = winMaxX - winMinX: spanY = winMaxY - winMinY
    rot90 = (spanY > spanX * 1.15) ' Auto-fit tall portrait 2-flight plan horizontally in landscape preview

    If modeU = "LOWER" Then
        If rot90 Then
            winMaxY = winMinY + spanY * 0.5
        Else
            winMaxX = winMinX + spanX * 0.5
        End If
    ElseIf modeU = "UPPER" Then
        If rot90 Then
            winMinY = winMaxY - spanY * 0.5
        Else
            winMinX = winMaxX - spanX * 0.5
        End If
    ElseIf modeU = "OUTER" Then
        If rot90 Then
            winMinY = winMinY + spanY * 0.25
            winMaxY = winMaxY - spanY * 0.25
        Else
            winMinX = winMinX + spanX * 0.25
            winMaxX = winMaxX - spanX * 0.25
        End If
    End If

    padL = IIf(compact, 8, 12)
    padR = IIf(compact, 8, 12)
    padT = IIf(compact, 18, 22)
    padB = IIf(compact, 6, 8)
    drawW = CDbl(vWidth - padL - padR)
    drawH = CDbl(vHeight - padT - padB)
    If drawW < 40# Then drawW = 40#
    If drawH < 36# Then drawH = 36#
    cL = CDbl(vLeft + 4): cT = CDbl(vTop + IIf(compact, 16, 20))
    cR = CDbl(vLeft + vWidth - 4): cB = CDbl(vTop + vHeight - 4)

    If rot90 Then
        uMin = winMinY: uMax = winMaxY
        vMin = winMinX: vMax = winMaxX
    Else
        uMin = winMinX: uMax = winMaxX
        vMin = winMinY: vMax = winMaxY
    End If
    uSpan = uMax - uMin: vSpan = vMax - vMin
    If uSpan < 200# Then uSpan = 200#
    If vSpan < 200# Then vSpan = 200#
    sc = drawW / uSpan
    If (drawH / vSpan) < sc Then sc = drawH / vSpan
    sc = sc * 0.95
    ox = CDbl(vLeft + padL) + (drawW - uSpan * sc) * 0.5 - uMin * sc
    oy = CDbl(vTop + padT) + (drawH + vSpan * sc) * 0.5 + vMin * sc

    ' 1. Grid lines & KH bubbles
    For i = 0 To pm.gridCount - 1
        If pm.grids(i).isVertical Then
            PlanPtToPx pm.grids(i).coord, pm.grids(i).spanStart, rot90, ox, oy, sc, wx1, wy1
            PlanPtToPx pm.grids(i).coord, pm.grids(i).spanEnd, rot90, ox, oy, sc, wx2, wy2
        Else
            PlanPtToPx pm.grids(i).spanStart, pm.grids(i).coord, rot90, ox, oy, sc, wx1, wy1
            PlanPtToPx pm.grids(i).spanEnd, pm.grids(i).coord, rot90, ox, oy, sc, wx2, wy2
        End If
        DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_GUIDE, 1, CSA_PEN_DASHDOT
    Next i

    ' 2. Rectangles (slab outlines, hatched side walls, dashed beams DT1..DT4 with ANSI32 hatch strokes)
    For i = 0 To pm.rectCount - 1
        PlanPtToPx pm.rects(i).x1, pm.rects(i).y1, rot90, ox, oy, sc, wx1, wy1
        PlanPtToPx pm.rects(i).x2, pm.rects(i).y2, rot90, ox, oy, sc, wx2, wy2
        If pm.rects(i).layerName = CSA_LAYER_BEAM Then
            colr = CLR_TIE: penStyle = CSA_PEN_DASH: penW = 1
        ElseIf pm.rects(i).hatched Then
            colr = CLR_HATCH: penStyle = CSA_PEN_SOLID: penW = 1
        Else
            colr = CLR_CONCRETE: penStyle = CSA_PEN_SOLID: penW = 2
        End If
        DrawClippedLine canvas, wx1, wy1, wx2, wy1, cL, cT, cR, cB, colr, penW, penStyle
        DrawClippedLine canvas, wx2, wy1, wx2, wy2, cL, cT, cR, cB, colr, penW, penStyle
        DrawClippedLine canvas, wx2, wy2, wx1, wy2, cL, cT, cR, cB, colr, penW, penStyle
        DrawClippedLine canvas, wx1, wy2, wx1, wy1, cL, cT, cR, cB, colr, penW, penStyle
        If Len(pm.rects(i).hatchPattern) > 0 Then
            DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_HATCH, 1
        End If
    Next i

    ' 3. Lines (trimmed solid & dashed treads, hatch strokes, double breakline, walking path)
    For i = 0 To pm.lineCount - 1
        PlanPtToPx pm.lines(i).x1, pm.lines(i).y1, rot90, ox, oy, sc, wx1, wy1
        PlanPtToPx pm.lines(i).x2, pm.lines(i).y2, rot90, ox, oy, sc, wx2, wy2
        penStyle = CSA_PEN_SOLID: penW = 1
        If UCase$(pm.lines(i).linetypeName) = "DASHED" Then
            penStyle = CSA_PEN_DASH
        ElseIf UCase$(pm.lines(i).linetypeName) = "CENTER" Then
            penStyle = CSA_PEN_DASHDOT
        End If
        Select Case pm.lines(i).layerName
            Case CSA_LAYER_HATCH: colr = CLR_HATCH
            Case CSA_LAYER_CUT: colr = CLR_CUT: penW = 2
            Case CSA_LAYER_SYMBOL: colr = CLR_REBAR: penW = 2
            Case CSA_LAYER_BEAM: colr = CLR_TIE
            Case CSA_LAYER_GRID: colr = CLR_GUIDE
            Case Else: colr = CLR_CONCRETE
        End Select
        DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, colr, penW, penStyle
    Next i

    ' 4. Circles (walking path start dot) & 20-deg filled arrowheads
    For i = 0 To pm.circleCount - 1
        PlanPtToPx pm.circles(i).cx, pm.circles(i).cy, rot90, ox, oy, sc, wx1, wy1
        rPx = CLng(pm.circles(i).radius * sc)
        If rPx < 3 Then rPx = 3
        fillC = IIf(pm.circles(i).filled, CLR_REBAR, -1)
        If wx1 >= cL And wx1 <= cR And wy1 >= cT And wy1 <= cB Then
            CSA_CanvasCircle canvas, CLng(wx1), CLng(wy1), rPx, CLR_REBAR, fillC
        End If
    Next i
    For i = 0 To pm.arrowCount - 1
        PlanPtToPx pm.arrows(i).tipX, pm.arrows(i).tipY, rot90, ox, oy, sc, wx1, wy1
        PlanPtToPx pm.arrows(i).p1X, pm.arrows(i).p1Y, rot90, ox, oy, sc, wx2, wy2
        PlanPtToPx pm.arrows(i).p2X, pm.arrows(i).p2Y, rot90, ox, oy, sc, wx3, wy3
        DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_REBAR, 2
        DrawClippedLine canvas, wx2, wy2, wx3, wy3, cL, cT, cR, cB, CLR_REBAR, 2
        DrawClippedLine canvas, wx3, wy3, wx1, wy1, cL, cT, cR, cB, CLR_REBAR, 2
    Next i

    ' 5. MATCATSAN1 section cut shaft & head marker
    For i = 0 To pm.cutSymCount - 1
        PlanPtToPx pm.cutSyms(i).x, pm.cutSyms(i).y, rot90, ox, oy, sc, wx1, wy1
        PlanPtToPx pm.cutSyms(i).x2, pm.cutSyms(i).y2, rot90, ox, oy, sc, wx2, wy2
        DrawClippedLine canvas, wx1, wy1, wx2, wy2, cL, cT, cR, cB, CLR_REBAR, 1, CSA_PEN_DASHDOT
        rPx = IIf(compact, 6, 8)
        If wx1 >= cL + rPx And wx1 <= cR - rPx And wy1 >= cT + rPx And wy1 <= cB - rPx Then
            CSA_CanvasCircle canvas, CLng(wx1), CLng(wy1), rPx, CLR_REBAR, CLR_BG
            CSA_CanvasText canvas, CLng(wx1), CLng(wy1) - 5, pm.cutSyms(i).mark, CLR_REBAR, 8, True, CSA_ALIGN_CENTER
        End If
    Next i

    ' 6. Cao do elevation markers (exact Section elevations)
    For i = 0 To pm.levelCount - 1
        PlanPtToPx pm.levels(i).x, pm.levels(i).y, rot90, ox, oy, sc, wx1, wy1
        If wx1 >= cL + 12# And wx1 <= cR - 12# And wy1 >= cT + 10# And wy1 <= cB - 8# Then
            CSA_CanvasText canvas, CLng(wx1), CLng(wy1) - 6, pm.levels(i).elevText, CLR_TITLE, 9, True, CSA_ALIGN_CENTER
        End If
    Next i

    ' 7. Plan Texts (step numbers & DT1..DT4 beam labels above hatch)
    If Not compact Then
        For i = 0 To pm.textCount - 1
            PlanPtToPx pm.texts(i).x, pm.texts(i).y, rot90, ox, oy, sc, wx1, wy1
            If wx1 >= cL + 6# And wx1 <= cR - 6# And wy1 >= cT + 6# And wy1 <= cB - 6# Then
                If Len(pm.texts(i).caption) <= 3 Then
                    CSA_CanvasText canvas, CLng(wx1), CLng(wy1) - 5, pm.texts(i).caption, CLR_TEXT, 8, True, CSA_ALIGN_CENTER
                Else
                    CSA_CanvasText canvas, CLng(wx1), CLng(wy1) - 5, pm.texts(i).caption, CLR_DIM, 9, True, CSA_ALIGN_CENTER
                End If
            End If
        Next i
    End If
End Sub

Private Sub PlanPtToPx(ByVal mx As Double, ByVal my As Double, ByVal rot90 As Boolean, _
                       ByVal ox As Double, ByVal oy As Double, ByVal sc As Double, _
                       ByRef outX As Double, ByRef outY As Double)
    If rot90 Then
        outX = ox + my * sc
        outY = oy - mx * sc
    Else
        outX = ox + mx * sc
        outY = oy - my * sc
    End If
End Sub
