Attribute VB_Name = "modCSAStairPlanDraw"
Option Explicit

' ActiveX renderer for CSA Plan View v2 geometry computed by modCSAStairPlanGeom.
' - Optional interactive CAD grid-line picker (syncs picked axes to Section via gCSACachedSecGrids)
' - Native KH grid bubble block (TRUC att height = 3.5 * scaleDenom = 87.5 mm @ 1/25)
' - Native Cao do elevation blocks @ 1.4x section scale (0.35 @ 1/25)
' - Dynamic MATCATSAN1 section cut block @ 1.4x scale (att A = StairName, S-111 = SectionMark)
'   with self-calibrating dynamic stretch length & bounding-box alignment (never flies off)
' - ANSI32 beam hatch on 05-CSA-Hatch (10x section hatch scale, 30% dimmed transparency)
' - Filled SOLID 20-deg arrowhead + underlined MText Plan title with RED scale (62.5 mm @ 1/25)
' - Transactional StartUndoMark / EndUndoMark with rollback and Defpoints frame

Private Const PI_HALF As Double = 1.5707963267949
Private Const PI_VAL As Double = 3.14159265358979

Public Sub CSA_DrawPlanModel(ByRef v As CSAStairInput, ByVal isPreview As Boolean)
    Dim m As CSAPlanModel
    Dim doc As Object, space As Object, created As Collection
    Dim i As Long, targetLayer As String, allowCreate As Boolean
    Dim hasMatCat As Boolean, hasKhBlock As Boolean, hasCaoDo As Boolean
    Dim hasDimStyle As Boolean, arialStyle As String, dimStyleUse As String
    Dim dashedLt As String, centerLt As String, gridLtScale As Double
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long
    Dim secRefs() As CSAGridRef, usedPickedGrids As Boolean, isSecAlongY As Boolean
    Dim pMinX As Double, pMinY As Double, pMaxX As Double, pMaxY As Double
    Dim undoStarted As Boolean, errNum As Long, errText As String, item As Variant

    If Not CSA_HostReady() Then Exit Sub
    Set doc = CSA_CadDocument()
    Set space = doc.ModelSpace
    Set created = New Collection
    allowCreate = v.CreateLayers
    usedPickedGrids = False

    ' Optional interactive CAD grid picking on Final draw (also caches axes for Section!)
    CSA_ClearPlanPickedGrids
    If (Not isPreview) And v.PlanPickGridAxes Then
        If PickPlanGridAxesFromCad(doc, gx, gxN, gy, gyN) Then
            CSA_SetPlanPickedGrids gx, gxN, gy, gyN
            usedPickedGrids = True
            isSecAlongY = ((v.StairType = CSA_TYPE_TWO_FLIGHT) Xor v.PlanRotate90)
            If isSecAlongY Then
                If gyN >= 2 Then
                    ReDim secRefs(0 To gyN - 1)
                    For i = 0 To gyN - 1
                        secRefs(i).coord = gy(i).coord - v.InsertY
                        secRefs(i).label = gy(i).label
                    Next i
                    CSA_SetCachedSecGrids secRefs, gyN
                Else
                    CSA_ClearCachedSecGrids
                End If
            Else
                If gxN >= 2 Then
                    ReDim secRefs(0 To gxN - 1)
                    For i = 0 To gxN - 1
                        secRefs(i).coord = gx(i).coord - v.InsertX
                        secRefs(i).label = gx(i).label
                    Next i
                    CSA_SetCachedSecGrids secRefs, gxN
                Else
                    CSA_ClearCachedSecGrids
                End If
            End If
        Else
            CSA_ClearCachedSecGrids
        End If
    End If

    CSA_BuildPlanModel v, m
    gridLtScale = m.scaleDenom / 100#

    On Error GoTo Failed
    If isPreview Then
        CSA_EnsureLayer CSA_LAYER_PREVIEW, 4, True
    Else
        PrepareFinalPlanLayers m, allowCreate
    End If

    hasMatCat = BlockExists(doc, CSA_BLOCK_MATCAT)
    hasKhBlock = BlockExists(doc, CSA_BLOCK_GRID_BUBBLE)
    hasCaoDo = BlockExists(doc, "Cao do")
    dimStyleUse = CSA_NormalizeDimStyleName(v.DimStyleName)
    hasDimStyle = CSA_EnsureDimStyle(doc, dimStyleUse)
    If Not hasDimStyle Then hasDimStyle = DimStyleExists(doc, dimStyleUse)
    arialStyle = CSA_ResolveArialStyle(doc)
    dashedLt = ResolvePlanLinetype(doc, "DASHED", "DASHED2", "ACAD_ISO02W100")
    centerLt = ResolvePlanLinetype(doc, "CENTER", "CENTER2", "DASHDOT")

    doc.StartUndoMark
    undoStarted = True

    ' 0. Standalone grid axes & KH bubbles (skip duplicating if user picked existing CAD grid lines)
    If Not usedPickedGrids Then
        For i = 0 To m.gridCount - 1
            DrawPlanGridEntity space, m.grids(i), isPreview, hasKhBlock, gridLtScale, arialStyle, created
        Next i
    End If

    ' 1. Closed rectangles (outlines, side walls, dashed beams DT1..DT4 + ANSI32 hatch 30% dimmed)
    For i = 0 To m.rectCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.rects(i).layerName)
        DrawRectEntity space, m.rects(i), targetLayer, isPreview, dashedLt, gridLtScale, created
    Next i

    ' 2. Lines (solid & dashed trimmed treads, hatch strokes, double angled breakline, walking path)
    For i = 0 To m.lineCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.lines(i).layerName)
        DrawLineEntity space, m.lines(i), targetLayer, isPreview, dashedLt, centerLt, created
    Next i

    ' 3. Circles (filled walking path start marker) & Filled 20-deg arrowheads
    For i = 0 To m.circleCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.circles(i).layerName)
        DrawCircleEntity space, m.circles(i), targetLayer, isPreview, created
    Next i
    For i = 0 To m.arrowCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.arrows(i).layerName)
        DrawArrowEntity space, m.arrows(i), targetLayer, isPreview, created
    Next i

    ' 4. Native Cao do elevation blocks @ 1.4x section scale (0.35 @ 1/25)
    For i = 0 To m.levelCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.levels(i).layerName)
        DrawPlanLevelEntity space, m.levels(i), targetLayer, isPreview, hasCaoDo, arialStyle, created
    Next i

    ' 5. Dynamic MATCATSAN1 section cut block @ 1.4x scale (att A = StairName, S-111 = Mark, height = 87.5mm @ 1/25)
    For i = 0 To m.cutSymCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.cutSyms(i).layerName)
        DrawCutSymbolEntity space, m.cutSyms(i), targetLayer, isPreview, hasMatCat, m.scaleDenom, centerLt, arialStyle, created
    Next i

    ' 6. Texts (step numbers, DT1..DT4 beam labels above hatch) + Underlined Title with RED scale text
    For i = 0 To m.textCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.texts(i).layerName)
        DrawTextEntity space, m.texts(i), targetLayer, isPreview, arialStyle, created
    Next i
    If m.hasTitle Then
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.titleLayer)
        DrawPlanTitleMText space, m, targetLayer, isPreview, arialStyle, created
    End If

    ' 7. Dimensions (native AddDimRotated using CSA DimStyle + step-count TextOverride)
    For i = 0 To m.dimCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.dims(i).layerName)
        DrawDimEntity space, m.dims(i), targetLayer, isPreview, dimStyleUse, hasDimStyle, created
    Next i

    ' 8. Non-plottable Defpoints bounding frame surrounding entire Plan View
    If Not isPreview Then
        If ComputePlanBBox(created, pMinX, pMinY, pMaxX, pMaxY) Then
            DrawPlanDefpointsFrame space, doc, pMinX, pMinY, pMaxX, pMaxY, 300#, created
        End If
    End If

    doc.EndUndoMark
    undoStarted = False
    CSA_ClearPlanPickedGrids
    Exit Sub

Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    On Error Resume Next
    For i = created.Count To 1 Step -1
        Set item = created.Item(i)
        If Not item Is Nothing Then item.Delete
    Next i
    If undoStarted Then doc.EndUndoMark
    CSA_ClearPlanPickedGrids
    On Error GoTo 0
    If errNum = 0 Then errNum = vbObjectError + 460
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    Err.Raise errNum, "CSA Plan Draw", errText
End Sub

' =============================================================================
' INTERACTIVE CAD GRID PICKER (READS X/Y AXIS LINES + NEARBY AXIS LABELS)
' =============================================================================
Private Function PickPlanGridAxesFromCad(ByVal doc As Object, _
                                         ByRef outX() As CSAGridRef, ByRef outXN As Long, _
                                         ByRef outY() As CSAGridRef, ByRef outYN As Long) As Boolean
    Dim ss As Object, ent As Object, objName As String
    Dim sp As Variant, ep As Variant, coords As Variant
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double
    Dim lbl As String, idx As Long
    Dim txts() As String, txtX() As Double, txtY() As Double, txtN As Long

    outXN = 0: outYN = 0: txtN = 0
    On Error Resume Next
    doc.SelectionSets.Item("CSA_GRID_PICK").Delete
    Err.Clear
    Set ss = doc.SelectionSets.Add("CSA_GRID_PICK")
    If Err.Number <> 0 Or ss Is Nothing Then
        Err.Clear
        Exit Function
    End If
    doc.Utility.Prompt vbCrLf & CSA_Tr("PICK_PLAN_GRIDS")
    ss.SelectOnScreen
    If Err.Number <> 0 Or ss.Count = 0 Then
        Err.Clear
        ss.Delete
        Exit Function
    End If

    For Each ent In ss
        objName = CStr(ent.ObjectName)
        If objName = "AcDbText" Or objName = "AcDbMText" Then
            sp = ent.InsertionPoint
            If IsArray(sp) Then
                lbl = CleanAxisLabel(CStr(ent.TextString))
                If Len(lbl) > 0 And Len(lbl) <= 8 Then
                    If txtN = 0 Then
                        ReDim txts(0 To 0): ReDim txtX(0 To 0): ReDim txtY(0 To 0)
                    Else
                        ReDim Preserve txts(0 To txtN): ReDim Preserve txtX(0 To txtN): ReDim Preserve txtY(0 To txtN)
                    End If
                    txts(txtN) = lbl: txtX(txtN) = CDbl(sp(0)): txtY(txtN) = CDbl(sp(1))
                    txtN = txtN + 1
                End If
            End If
        ElseIf objName = "AcDbBlockReference" Then
            If ent.HasAttributes Then
                lbl = FirstBlockAttrText(ent)
                sp = ent.InsertionPoint
                If Len(lbl) > 0 And Len(lbl) <= 8 And IsArray(sp) Then
                    If txtN = 0 Then
                        ReDim txts(0 To 0): ReDim txtX(0 To 0): ReDim txtY(0 To 0)
                    Else
                        ReDim Preserve txts(0 To txtN): ReDim Preserve txtX(0 To txtN): ReDim Preserve txtY(0 To txtN)
                    End If
                    txts(txtN) = lbl: txtX(txtN) = CDbl(sp(0)): txtY(txtN) = CDbl(sp(1))
                    txtN = txtN + 1
                End If
            End If
        End If
        Err.Clear
    Next ent

    For Each ent In ss
        objName = CStr(ent.ObjectName)
        If objName = "AcDbLine" Then
            sp = ent.StartPoint: ep = ent.EndPoint
            If IsArray(sp) And IsArray(ep) Then
                x1 = CDbl(sp(0)): y1 = CDbl(sp(1)): x2 = CDbl(ep(0)): y2 = CDbl(ep(1))
                ClassifyGridSegment x1, y1, x2, y2, txts, txtX, txtY, txtN, outX, outXN, outY, outYN
            End If
        ElseIf objName = "AcDbPolyline" Then
            coords = ent.Coordinates
            If IsArray(coords) Then
                If UBound(coords) >= 3 Then
                    x1 = CDbl(coords(0)): y1 = CDbl(coords(1))
                    x2 = CDbl(coords(UBound(coords) - 1)): y2 = CDbl(coords(UBound(coords)))
                    ClassifyGridSegment x1, y1, x2, y2, txts, txtX, txtY, txtN, outX, outXN, outY, outYN
                End If
            End If
        End If
        Err.Clear
    Next ent

    ss.Delete
    Err.Clear
    On Error GoTo 0

    SortGridRefs outX, outXN
    SortGridRefs outY, outYN
    For idx = 0 To outXN - 1
        If Len(outX(idx).label) = 0 Then outX(idx).label = CStr(idx + 1)
    Next idx
    For idx = 0 To outYN - 1
        If Len(outY(idx).label) = 0 Then outY(idx).label = Chr$(65 + (idx Mod 26))
    Next idx
    PickPlanGridAxesFromCad = (outXN > 0 Or outYN > 0)
End Function

Private Sub ClassifyGridSegment(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                                ByRef txts() As String, ByRef txtX() As Double, ByRef txtY() As Double, ByVal txtN As Long, _
                                ByRef outX() As CSAGridRef, ByRef outXN As Long, _
                                ByRef outY() As CSAGridRef, ByRef outYN As Long)
    Dim lbl As String
    If Abs(x2 - x1) <= 1# And Abs(y2 - y1) >= 100# Then
        lbl = FindNearestAxisLabel(x1, y1, x2, y2, txts, txtX, txtY, txtN)
        AddUniqueGridRef outX, outXN, (x1 + x2) * 0.5, lbl
    ElseIf Abs(y2 - y1) <= 1# And Abs(x2 - x1) >= 100# Then
        lbl = FindNearestAxisLabel(x1, y1, x2, y2, txts, txtX, txtY, txtN)
        AddUniqueGridRef outY, outYN, (y1 + y2) * 0.5, lbl
    End If
End Sub

Private Sub AddUniqueGridRef(ByRef arr() As CSAGridRef, ByRef cnt As Long, ByVal coordVal As Double, ByVal lbl As String)
    Dim i As Long
    For i = 0 To cnt - 1
        If Abs(arr(i).coord - coordVal) <= 5# Then
            If Len(arr(i).label) = 0 And Len(lbl) > 0 Then arr(i).label = lbl
            Exit Sub
        End If
    Next i
    If cnt = 0 Then ReDim arr(0 To 0) Else ReDim Preserve arr(0 To cnt)
    arr(cnt).coord = coordVal
    arr(cnt).label = lbl
    cnt = cnt + 1
End Sub

Private Sub SortGridRefs(ByRef arr() As CSAGridRef, ByVal cnt As Long)
    Dim i As Long, j As Long, tmp As CSAGridRef
    For i = 0 To cnt - 2
        For j = i + 1 To cnt - 1
            If arr(j).coord < arr(i).coord Then
                tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            End If
        Next j
    Next i
End Sub

Private Function FindNearestAxisLabel(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                                      ByRef txts() As String, ByRef txtX() As Double, ByRef txtY() As Double, _
                                      ByVal txtN As Long) As String
    Dim i As Long, d1 As Double, d2 As Double, dMin As Double, bestD As Double
    bestD = 650#
    For i = 0 To txtN - 1
        d1 = Sqr((txtX(i) - x1) ^ 2 + (txtY(i) - y1) ^ 2)
        d2 = Sqr((txtX(i) - x2) ^ 2 + (txtY(i) - y2) ^ 2)
        dMin = IIf(d1 < d2, d1, d2)
        If dMin < bestD Then
            bestD = dMin
            FindNearestAxisLabel = txts(i)
        End If
    Next i
End Function

Private Function FirstBlockAttrText(ByVal blk As Object) As String
    Dim attrs As Variant, att As Variant, s As String
    On Error Resume Next
    attrs = blk.GetAttributes
    If IsArray(attrs) Then
        For Each att In attrs
            s = CleanAxisLabel(CStr(att.TextString))
            If Len(s) > 0 Then
                FirstBlockAttrText = s
                Exit Function
            End If
        Next att
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Function CleanAxisLabel(ByVal rawText As String) As String
    Dim s As String, semi As Long
    s = Trim$(rawText)
    If Left$(s, 1) = "{" And Right$(s, 1) = "}" Then s = Mid$(s, 2, Len(s) - 2)
    semi = InStrRev(s, ";")
    If semi > 0 And InStr(1, s, "\") > 0 Then s = Mid$(s, semi + 1)
    CleanAxisLabel = Trim$(s)
End Function

' =============================================================================
' LAYERS & ENTITY RENDERERS
' =============================================================================
Private Sub PrepareFinalPlanLayers(ByRef m As CSAPlanModel, ByVal allowCreate As Boolean)
    Dim i As Long
    CSA_EnsureLayer CSA_LAYER_PLAN, CSA_DefaultLayerColor(CSA_LAYER_PLAN), allowCreate
    CSA_EnsureLayer CSA_LAYER_GRID, CSA_DefaultLayerColor(CSA_LAYER_GRID), allowCreate
    CSA_EnsureLayer CSA_LAYER_BEAM, CSA_DefaultLayerColor(CSA_LAYER_BEAM), allowCreate
    CSA_EnsureLayer CSA_LAYER_LEVEL, CSA_DefaultLayerColor(CSA_LAYER_LEVEL), allowCreate
    CSA_EnsureLayer CSA_LAYER_SYMBOL, CSA_DefaultLayerColor(CSA_LAYER_SYMBOL), allowCreate
    CSA_EnsureLayer CSA_LAYER_TEXT, CSA_DefaultLayerColor(CSA_LAYER_TEXT), allowCreate
    CSA_EnsureLayer CSA_LAYER_DIM, CSA_DefaultLayerColor(CSA_LAYER_DIM), allowCreate
    CSA_EnsureLayer CSA_LAYER_CUT, CSA_DefaultLayerColor(CSA_LAYER_CUT), allowCreate
    CSA_EnsureLayer CSA_LAYER_HATCH, CSA_DefaultLayerColor(CSA_LAYER_HATCH), allowCreate
    For i = 0 To m.rectCount - 1
        CSA_EnsureLayer m.rects(i).layerName, CSA_DefaultLayerColor(m.rects(i).layerName), allowCreate
    Next i
    For i = 0 To m.lineCount - 1
        CSA_EnsureLayer m.lines(i).layerName, CSA_DefaultLayerColor(m.lines(i).layerName), allowCreate
    Next i
End Sub

Private Sub DrawPlanGridEntity(ByVal space As Object, ByRef gd As CSAPlanGrid, _
                               ByVal isPreview As Boolean, ByVal hasKhBlock As Boolean, _
                               ByVal gridLtScale As Double, ByVal arialStyle As String, _
                               ByVal created As Collection)
    ' Draws grid line on 01-CSA-Grid + native KH bubble block @ scaleDenom/100
    ' with TRUC attribute text height = 3.5 * scaleDenom (87.5 mm @ 1/25).
    Dim gLayer As String, sLayer As String, ln As Object, circ As Object, txt As Object
    Dim blkObj As Object, attrs As Variant, att As Variant
    Dim scaleDenom As Double, scMult As Double, attH As Double, r As Double, tickExt As Double
    Dim bx As Double, by As Double

    gLayer = IIf(isPreview, CSA_LAYER_PREVIEW, gd.layerName)
    sLayer = IIf(isPreview, CSA_LAYER_PREVIEW, CSA_LAYER_SYMBOL)
    scaleDenom = IIf(gridLtScale > 0#, gridLtScale * 100#, 25#)
    scMult = scaleDenom / 25#
    If scMult < 0.5 Then scMult = 1#
    attH = CSA_GRID_TEXT_PAPER_MM * scaleDenom
    r = 155# * scMult: tickExt = 32# * scMult

    If gd.isVertical Then
        Set ln = space.AddLine(CSA_Point3D(gd.coord, gd.spanStart, 0#), CSA_Point3D(gd.coord, gd.spanEnd, 0#))
        bx = gd.coord
        by = IIf(gd.bubbleAtStart, gd.spanStart - r, gd.spanEnd + r)
    Else
        Set ln = space.AddLine(CSA_Point3D(gd.spanStart, gd.coord, 0#), CSA_Point3D(gd.spanEnd, gd.coord, 0#))
        bx = IIf(gd.bubbleAtStart, gd.spanStart - r, gd.spanEnd + r)
        by = gd.coord
    End If
    ApplyByLayer ln, gLayer, isPreview, created
    If gridLtScale > 0# Then
        On Error Resume Next
        ln.LinetypeScale = gridLtScale
        Err.Clear
        On Error GoTo 0
    End If

    If hasKhBlock And Not isPreview Then
        On Error Resume Next
        Err.Clear
        Set blkObj = space.InsertBlock(CSA_Point3D(bx, by, 0#), CSA_BLOCK_GRID_BUBBLE, _
                                       gridLtScale, gridLtScale, gridLtScale, 0#)
        If Err.Number = 0 And Not blkObj Is Nothing Then
            If blkObj.HasAttributes Then
                attrs = blkObj.GetAttributes
                For Each att In attrs
                    att.TextString = gd.label
                    att.Height = attH
                    att.Update
                Next att
            End If
            ApplyByLayer blkObj, sLayer, isPreview, created
            blkObj.Update
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
        Err.Clear
        On Error GoTo 0
    End If

    Set circ = space.AddCircle(CSA_Point3D(bx, by, 0#), r)
    ApplyByLayer circ, sLayer, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(bx - r - tickExt, by, 0#), CSA_Point3D(bx - r + 12# * scMult, by, 0#)): ApplyByLayer ln, sLayer, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(bx + r - 12# * scMult, by, 0#), CSA_Point3D(bx + r + tickExt, by, 0#)): ApplyByLayer ln, sLayer, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(bx, by - r - tickExt, 0#), CSA_Point3D(bx, by - r + 12# * scMult, 0#)): ApplyByLayer ln, sLayer, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(bx, by + r - 12# * scMult, 0#), CSA_Point3D(bx, by + r + tickExt, 0#)): ApplyByLayer ln, sLayer, isPreview, created

    Set txt = space.AddText(gd.label, CSA_Point3D(bx, by, 0#), attH)
    On Error Resume Next
    If Len(arialStyle) > 0 Then txt.StyleName = arialStyle
    txt.Alignment = 10
    txt.TextAlignmentPoint = CSA_Point3D(bx, by, 0#)
    Err.Clear
    On Error GoTo 0
    ApplyByLayer txt, sLayer, isPreview, created
    If Not isPreview Then
        On Error Resume Next
        txt.color = 1
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Sub DrawRectEntity(ByVal space As Object, ByRef r As CSAPlanRect, _
                           ByVal layerName As String, ByVal isPreview As Boolean, _
                           ByVal dashedLt As String, ByVal gridLtScale As Double, _
                           ByVal created As Collection)
    Dim coords(0 To 7) As Double, pl As Object
    coords(0) = r.x1: coords(1) = r.y1
    coords(2) = r.x2: coords(3) = r.y1
    coords(4) = r.x2: coords(5) = r.y2
    coords(6) = r.x1: coords(7) = r.y2
    Set pl = space.AddLightWeightPolyline(coords)
    pl.Closed = True
    ApplyByLayer pl, layerName, isPreview, created
    If UCase$(r.linetypeName) = "DASHED" And Len(dashedLt) > 0 And StrComp(dashedLt, "ByLayer", vbTextCompare) <> 0 Then
        On Error Resume Next
        pl.Linetype = dashedLt
        If gridLtScale > 0# Then pl.LinetypeScale = gridLtScale
        Err.Clear
        On Error GoTo 0
    End If
    If Len(r.hatchPattern) > 0 And Not isPreview Then
        TryCreatePlanHatch space, pl, r.hatchPattern, "ANSI31", r.hatchScale, _
                           CSA_LAYER_HATCH, r.transparencyPct, created
    End If
End Sub

Private Sub TryCreatePlanHatch(ByVal space As Object, ByVal boundEnt As Object, _
                               ByVal prefPattern As String, ByVal fallbackPattern As String, _
                               ByVal patScale As Double, ByVal layerName As String, _
                               ByVal transparencyPct As Long, ByVal created As Collection)
    Dim outerLoop(0 To 0) As Object, hatchObj As Object, attempt As Long, patName As String, useScale As Double
    Set outerLoop(0) = boundEnt
    useScale = IIf(patScale > 0.01, patScale, 125#)
    For attempt = 0 To 1
        patName = IIf(attempt = 0, prefPattern, fallbackPattern)
        If Len(patName) = 0 Then Exit For
        Set hatchObj = Nothing
        On Error Resume Next
        Err.Clear
        Set hatchObj = space.AddHatch(0, patName, True)
        If Err.Number = 0 And Not hatchObj Is Nothing Then
            If UCase$(patName) <> "SOLID" Then hatchObj.PatternScale = useScale
            hatchObj.AppendOuterLoop outerLoop
            hatchObj.Evaluate
            If Err.Number = 0 Then
                ApplyByLayer hatchObj, layerName, False, created
                If transparencyPct > 0 And transparencyPct <= 90 Then
                    hatchObj.EntityTransparency = CStr(transparencyPct)
                End If
                Err.Clear
                On Error GoTo 0
                Exit Sub
            End If
            hatchObj.Delete
        End If
        Err.Clear
        On Error GoTo 0
    Next attempt
End Sub

Private Sub DrawLineEntity(ByVal space As Object, ByRef seg As CSAPlanLine, _
                           ByVal layerName As String, ByVal isPreview As Boolean, _
                           ByVal dashedLt As String, ByVal centerLt As String, _
                           ByVal created As Collection)
    Dim ent As Object, useLt As String
    Set ent = space.AddLine(CSA_Point3D(seg.x1, seg.y1, 0#), CSA_Point3D(seg.x2, seg.y2, 0#))
    ApplyByLayer ent, layerName, isPreview, created
    useLt = ""
    If UCase$(seg.linetypeName) = "DASHED" Then
        useLt = dashedLt
    ElseIf UCase$(seg.linetypeName) = "CENTER" Then
        useLt = centerLt
    End If
    If Len(useLt) > 0 And StrComp(useLt, "ByLayer", vbTextCompare) <> 0 Then
        On Error Resume Next
        ent.Linetype = useLt
        If seg.ltScale > 0# Then ent.LinetypeScale = seg.ltScale
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Sub DrawCircleEntity(ByVal space As Object, ByRef c As CSAPlanCircle, _
                             ByVal layerName As String, ByVal isPreview As Boolean, _
                             ByVal created As Collection)
    Dim ent As Object, coords(0 To 3) As Double
    If c.filled Then
        coords(0) = c.cx - c.radius * 0.5: coords(1) = c.cy
        coords(2) = c.cx + c.radius * 0.5: coords(3) = c.cy
        Set ent = space.AddLightWeightPolyline(coords)
        ent.Closed = True
        ent.SetBulge 0, 1#
        ent.SetBulge 1, 1#
        ent.ConstantWidth = c.radius
        ApplyByLayer ent, layerName, isPreview, created
    Else
        Set ent = space.AddCircle(CSA_Point3D(c.cx, c.cy, 0#), c.radius)
        ApplyByLayer ent, layerName, isPreview, created
    End If
End Sub

Private Sub DrawArrowEntity(ByVal space As Object, ByRef ar As CSAPlanArrow, _
                            ByVal layerName As String, ByVal isPreview As Boolean, _
                            ByVal created As Collection)
    ' Closed 20-deg apex triangle filled with SOLID hatch on 12-CSA-Ky hieu
    Dim coords(0 To 5) As Double, pl As Object
    coords(0) = ar.tipX: coords(1) = ar.tipY
    coords(2) = ar.p1X: coords(3) = ar.p1Y
    coords(4) = ar.p2X: coords(5) = ar.p2Y
    Set pl = space.AddLightWeightPolyline(coords)
    pl.Closed = True
    ApplyByLayer pl, layerName, isPreview, created
    If Not isPreview Then
        TryCreatePlanHatch space, pl, "SOLID", "", 1#, layerName, 0, created
    End If
End Sub

Private Sub DrawPlanLevelEntity(ByVal space As Object, ByRef lv As CSAPlanLevel, _
                                ByVal layerName As String, ByVal isPreview As Boolean, _
                                ByVal hasCaoDo As Boolean, ByVal arialStyle As String, _
                                ByVal created As Collection)
    ' Inserts native "Cao do" block at scale = (scaleDenom / 100) * 1.4 (0.35 @ 1/25)
    Dim blkObj As Object, attrs As Variant, att As Variant
    Dim ln As Object, txt As Object, scMult As Double
    If hasCaoDo And Not isPreview Then
        On Error Resume Next
        Err.Clear
        Set blkObj = space.InsertBlock(CSA_Point3D(lv.x, lv.y, 0#), "Cao do", _
                                       lv.blkScale, lv.blkScale, lv.blkScale, 0#)
        If Err.Number = 0 And Not blkObj Is Nothing Then
            If blkObj.HasAttributes Then
                attrs = blkObj.GetAttributes
                For Each att In attrs
                    att.TextString = lv.elevText
                    att.Update
                Next att
            End If
            ApplyByLayer blkObj, layerName, isPreview, created
            blkObj.Update
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
        Err.Clear
        On Error GoTo 0
    End If

    ' Clean vector fallback if "Cao do" block is absent
    scMult = IIf(lv.blkScale > 0#, lv.blkScale / 0.25, 1.4)
    Set ln = space.AddLine(CSA_Point3D(lv.x, lv.y, 0#), CSA_Point3D(lv.x - 80# * scMult, lv.y + 95# * scMult, 0#)): ApplyByLayer ln, layerName, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(lv.x, lv.y, 0#), CSA_Point3D(lv.x + 80# * scMult, lv.y + 95# * scMult, 0#)): ApplyByLayer ln, layerName, isPreview, created
    Set ln = space.AddLine(CSA_Point3D(lv.x - 80# * scMult, lv.y + 95# * scMult, 0#), CSA_Point3D(lv.x + 80# * scMult, lv.y + 95# * scMult, 0#)): ApplyByLayer ln, layerName, isPreview, created
    Set txt = space.AddText(lv.elevText, CSA_Point3D(lv.x, lv.y + 135# * scMult, 0#), 95# * scMult)
    On Error Resume Next
    If Len(arialStyle) > 0 Then txt.StyleName = arialStyle
    txt.Alignment = 10
    txt.TextAlignmentPoint = CSA_Point3D(lv.x, lv.y + 135# * scMult, 0#)
    Err.Clear
    On Error GoTo 0
    ApplyByLayer txt, layerName, isPreview, created
End Sub

Private Sub DrawTextEntity(ByVal space As Object, ByRef t As CSAPlanText, _
                           ByVal layerName As String, ByVal isPreview As Boolean, _
                           ByVal arialStyle As String, ByVal created As Collection)
    Dim ent As Object, pt As Variant
    pt = CSA_Point3D(t.x, t.y, 0#)
    Set ent = space.AddText(t.caption, pt, t.height)
    On Error Resume Next
    If Len(arialStyle) > 0 Then ent.StyleName = arialStyle
    If t.centered Then
        ent.Alignment = 10
        ent.TextAlignmentPoint = pt
    End If
    If Abs(t.rotationRad) > 0.0001 Then ent.Rotation = t.rotationRad
    Err.Clear
    On Error GoTo 0
    ApplyByLayer ent, layerName, isPreview, created
    If (Not isPreview) And t.colorIndex > 0 Then
        On Error Resume Next
        ent.color = t.colorIndex
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Sub DrawPlanTitleMText(ByVal space As Object, ByRef m As CSAPlanModel, _
                               ByVal layerName As String, ByVal isPreview As Boolean, _
                               ByVal arialStyle As String, ByVal created As Collection)
    Dim ent As Object, pt As Variant, mtxtStr As String
    pt = CSA_Point3D(m.titleX, m.titleY, 0#)
    mtxtStr = CSA_BuildTitleScaleMText(m.titleText, m.titleScaleText, m.scaleText)
    Set ent = space.AddMText(pt, 0#, mtxtStr)
    On Error Resume Next
    ent.AttachmentPoint = 2
    ent.InsertionPoint = pt
    ent.Height = m.titleHeight
    If Len(arialStyle) > 0 Then ent.StyleName = arialStyle
    Err.Clear
    On Error GoTo 0
    ApplyByLayer ent, layerName, isPreview, created
    ent.Update
End Sub

Private Sub DrawCutSymbolEntity(ByVal space As Object, ByRef sym As CSAPlanCutSym, _
                                ByVal layerName As String, ByVal isPreview As Boolean, _
                                ByVal hasMatCat As Boolean, ByVal scaleDenom As Double, _
                                ByVal centerLt As String, ByVal arialStyle As String, _
                                ByVal created As Collection)
    ' MATCATSAN1 dynamic section-cut block (verified from Properties):
    ' - Native Angle = 0: shaft points horizontally RIGHT (+X), look-arrow points UP (+Y), text horizontal
    ' - Dynamic Angle = +PI/2 (+90 deg): shaft points vertically UP (+Y), look-arrow points LEFT (-X), text stays upright
    ' - Dynamic Distance: local shaft length -> world length = Distance * blkScale (NEVER overwrite Position X / Position Y!)
    ' - Scale = (scaleDenom / 100) * 1.4 (0.35 @ 1/25, 0.70 @ 1/50)
    ' - Attributes: A = StairName (e.g. ST01), S-111 / S-1111 = SectionMark (e.g. 1-1), Height = 3.5 * scaleDenom (87.5 mm @ 1/25)
    Dim dx As Double, dy As Double, isVertCut As Boolean, cutLenWorld As Double
    Dim cutAngleRad As Double, ux As Double, uy As Double, attH As Double
    Dim blkObj As Object, props As Variant, p As Variant, propNameU As String
    Dim setDynAngle As Boolean, setDynDist As Boolean, targetDist As Double, actualSpan As Double
    Dim lo As Variant, hi As Variant, midX As Double, midY As Double, boxMidX As Double, boxMidY As Double
    Dim shiftX As Double, shiftY As Double
    Dim attrs As Variant, att As Variant, tagU As String, matchedAny As Boolean
    Dim r As Double, scMult As Double, perpX As Double, perpY As Double, hookLen As Double
    Dim ln As Object, circ As Object, tri(0 To 5) As Double, pl As Object, txt As Object

    dx = sym.x2 - sym.x
    dy = sym.y2 - sym.y
    cutLenWorld = Sqr(dx * dx + dy * dy)
    isVertCut = (Abs(dy) >= Abs(dx))
    If isVertCut Then
        cutAngleRad = IIf(dy >= 0#, PI_HALF, -PI_HALF)
        ux = IIf(dy >= 0#, -1#, 1#): uy = 0#
    Else
        cutAngleRad = IIf(dx >= 0#, 0#, PI_VAL)
        ux = 0#: uy = IIf(dx >= 0#, 1#, -1#)
    End If
    attH = CSA_GRID_TEXT_PAPER_MM * IIf(scaleDenom > 0#, scaleDenom, 25#) ' 87.5 mm @ 1/25

    If hasMatCat And Not isPreview Then
        On Error GoTo FallbackVector
        ' Insert with Rotation = 0 so attributes remain horizontal; orient shaft via dynamic Angle
        Set blkObj = space.InsertBlock(CSA_Point3D(sym.x, sym.y, 0#), CSA_BLOCK_MATCAT, _
                                       sym.blkScale, sym.blkScale, sym.blkScale, 0#)
        setDynAngle = False
        setDynDist = False
        On Error Resume Next
        If blkObj.IsDynamicBlock Then
            props = blkObj.GetDynamicBlockProperties
            If IsArray(props) Then
                For Each p In props
                    If Not p.ReadOnly Then
                        propNameU = UCase$(Trim$(CStr(p.PropertyName)))
                        If propNameU = "ANGLE" Or propNameU = "ANGLE1" Then
                            p.Value = cutAngleRad
                            If Err.Number = 0 Then setDynAngle = True
                            Err.Clear
                        ElseIf propNameU = "DISTANCE" Or propNameU = "DISTANCE1" Then
                            ' Dynamic Distance on MATCATSAN1 is in model/world units (do NOT divide by blkScale!)
                            targetDist = cutLenWorld
                            p.Value = targetDist
                            If Err.Number = 0 Then setDynDist = True
                            Err.Clear
                        End If
                    End If
                Next p
            End If
        End If
        If Not setDynAngle Then
            blkObj.Rotation = cutAngleRad
            Err.Clear
        End If
        blkObj.Update

        ' Self-calibrate Distance only if a custom DWG defines Distance in unscaled local units
        If setDynDist And blkObj.IsDynamicBlock Then
            Err.Clear
            blkObj.GetBoundingBox lo, hi
            If Err.Number = 0 And IsArray(lo) And IsArray(hi) Then
                actualSpan = IIf(isVertCut, CDbl(hi(1)) - CDbl(lo(1)), CDbl(hi(0)) - CDbl(lo(0)))
                If actualSpan > 100# And Abs(actualSpan - cutLenWorld) > cutLenWorld * 0.35 Then
                    props = blkObj.GetDynamicBlockProperties
                    If IsArray(props) Then
                        For Each p In props
                            If Not p.ReadOnly Then
                                propNameU = UCase$(Trim$(CStr(p.PropertyName)))
                                If propNameU = "DISTANCE" Or propNameU = "DISTANCE1" Then
                                    p.Value = targetDist * (cutLenWorld / actualSpan)
                                    Err.Clear
                                    Exit For
                                End If
                            End If
                        Next p
                    End If
                    blkObj.Update
                End If
            End If
        End If

        ' Safety guard: only shift if a custom DWG's block origin drifts > 350 mm off the cut midpoint
        Err.Clear
        blkObj.GetBoundingBox lo, hi
        If Err.Number = 0 And IsArray(lo) And IsArray(hi) Then
            midX = (sym.x + sym.x2) * 0.5
            midY = (sym.y + sym.y2) * 0.5
            boxMidX = (CDbl(lo(0)) + CDbl(hi(0))) * 0.5
            boxMidY = (CDbl(lo(1)) + CDbl(hi(1))) * 0.5
            shiftX = midX - boxMidX
            shiftY = midY - boxMidY
            If Abs(shiftX) > 350# Or Abs(shiftY) > 350# Then
                blkObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(shiftX, shiftY, 0#)
                blkObj.Update
            End If
        End If
        Err.Clear
        On Error GoTo FallbackVector

        ' Populate attributes A = StairName (ST01), S-111 / S-1111 = SectionMark (1-1) at Height = 87.5 mm (@ 1/25)
        If blkObj.HasAttributes Then
            attrs = blkObj.GetAttributes
            matchedAny = False
            For Each att In attrs
                tagU = UCase$(Trim$(CStr(att.TagString)))
                If tagU = "A" Then
                    att.TextString = sym.stairName
                    att.Height = attH
                    att.Update
                    matchedAny = True
                ElseIf tagU = "S-111" Or tagU = "S-1111" Or tagU = "S111" Or tagU = "SH" Or tagU = "MC" Or tagU = "TEN" Then
                    att.TextString = sym.mark
                    att.Height = attH
                    att.Update
                    matchedAny = True
                End If
            Next att
            If Not matchedAny And IsArray(attrs) Then
                If UBound(attrs) >= LBound(attrs) Then
                    attrs(LBound(attrs)).TextString = sym.mark
                    attrs(LBound(attrs)).Height = attH
                    attrs(LBound(attrs)).Update
                End If
            End If
        End If
        ApplyByLayer blkObj, layerName, isPreview, created
        blkObj.Update
        Exit Sub
    End If
    GoTo FallbackVectorResume
FallbackVector:
    Resume FallbackVectorResume
FallbackVectorResume:
    On Error Resume Next
    If Not blkObj Is Nothing Then blkObj.Delete
    Err.Clear
    On Error GoTo 0

    ' Clean vector fallback (shaft line + bottom circle/triangle head + opposite square hook)
    Set ln = space.AddLine(CSA_Point3D(sym.x, sym.y, 0#), CSA_Point3D(sym.x2, sym.y2, 0#))
    ApplyByLayer ln, layerName, isPreview, created
    If Len(centerLt) > 0 And StrComp(centerLt, "ByLayer", vbTextCompare) <> 0 Then
        On Error Resume Next
        ln.Linetype = centerLt
        ln.LinetypeScale = sym.blkScale
        Err.Clear
        On Error GoTo 0
    End If
    scMult = IIf(sym.blkScale > 0#, sym.blkScale / 0.25, 1.4)
    If scMult < 0.5 Then scMult = 1#
    r = 120# * scMult
    perpX = -uy: perpY = ux
    Set circ = space.AddCircle(CSA_Point3D(sym.x, sym.y, 0#), r)
    ApplyByLayer circ, layerName, isPreview, created
    tri(0) = sym.x + perpX * r: tri(1) = sym.y + perpY * r
    tri(2) = sym.x + ux * (r * 1.65): tri(3) = sym.y + uy * (r * 1.65)
    tri(4) = sym.x - perpX * r: tri(5) = sym.y - perpY * r
    Set pl = space.AddLightWeightPolyline(tri)
    pl.Closed = True
    ApplyByLayer pl, layerName, isPreview, created
    Set txt = space.AddText(sym.mark, CSA_Point3D(sym.x, sym.y, 0#), 95# * scMult)
    On Error Resume Next
    If Len(arialStyle) > 0 Then txt.StyleName = arialStyle
    txt.Alignment = 10
    txt.TextAlignmentPoint = CSA_Point3D(sym.x, sym.y, 0#)
    Err.Clear
    On Error GoTo 0
    ApplyByLayer txt, layerName, isPreview, created
    hookLen = 110# * scMult
    Set ln = space.AddLine(CSA_Point3D(sym.x2, sym.y2, 0#), _
                           CSA_Point3D(sym.x2 + ux * hookLen, sym.y2 + uy * hookLen, 0#))
    ApplyByLayer ln, layerName, isPreview, created
End Sub

Private Sub DrawDimEntity(ByVal space As Object, ByRef d As CSAPlanDim, _
                          ByVal layerName As String, ByVal isPreview As Boolean, _
                          ByVal styleName As String, ByVal hasDimStyle As Boolean, _
                          ByVal created As Collection)
    Dim ent As Object
    Set ent = space.AddDimRotated(CSA_Point3D(d.x1, d.y1, 0#), _
                                  CSA_Point3D(d.x2, d.y2, 0#), _
                                  CSA_Point3D(d.locX, d.locY, 0#), _
                                  d.angleRad)
    If hasDimStyle Then
        On Error Resume Next
        ent.StyleName = styleName
        Err.Clear
        On Error GoTo 0
    End If
    If Len(d.overrideText) > 0 Then
        On Error Resume Next
        ent.TextOverride = d.overrideText
        Err.Clear
        On Error GoTo 0
    End If
    ApplyByLayer ent, layerName, isPreview, created
    ent.Update
End Sub

Private Sub DrawPlanDefpointsFrame(ByVal space As Object, ByVal doc As Object, _
                                   ByVal minX As Double, ByVal minY As Double, _
                                   ByVal maxX As Double, ByVal maxY As Double, _
                                   ByVal pad As Double, ByVal created As Collection)
    Dim lyr As Object, coords(0 To 7) As Double, pl As Object
    On Error Resume Next
    Set lyr = doc.Layers.Item("Defpoints")
    If lyr Is Nothing Then
        Err.Clear
        Set lyr = doc.Layers.Add("Defpoints")
    End If
    If Not lyr Is Nothing Then lyr.Plottable = False
    Err.Clear
    On Error GoTo 0
    coords(0) = minX - pad: coords(1) = minY - pad
    coords(2) = maxX + pad: coords(3) = minY - pad
    coords(4) = maxX + pad: coords(5) = maxY + pad
    coords(6) = minX - pad: coords(7) = maxY + pad
    Set pl = space.AddLightWeightPolyline(coords)
    pl.Closed = True
    ApplyByLayer pl, "Defpoints", False, created
End Sub

Private Function ComputePlanBBox(ByVal ents As Collection, _
                                 ByRef outMinX As Double, ByRef outMinY As Double, _
                                 ByRef outMaxX As Double, ByRef outMaxY As Double) As Boolean
    Dim i As Long, ent As Object, lo As Variant, hi As Variant, hasAny As Boolean
    Dim lx As Double, ly As Double, hx As Double, hy As Double
    hasAny = False
    For i = 1 To ents.Count
        Set ent = ents.Item(i)
        On Error Resume Next
        Err.Clear
        ent.GetBoundingBox lo, hi
        If Err.Number = 0 And IsArray(lo) And IsArray(hi) Then
            lx = CDbl(lo(0)): ly = CDbl(lo(1)): hx = CDbl(hi(0)): hy = CDbl(hi(1))
            If Not hasAny Then
                outMinX = lx: outMinY = ly: outMaxX = hx: outMaxY = hy
                hasAny = True
            Else
                If lx < outMinX Then outMinX = lx
                If ly < outMinY Then outMinY = ly
                If hx > outMaxX Then outMaxX = hx
                If hy > outMaxY Then outMaxY = hy
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next i
    ComputePlanBBox = hasAny
End Function

Private Function ResolvePlanLinetype(ByVal doc As Object, ByVal pref1 As String, _
                                     ByVal pref2 As String, ByVal pref3 As String) As String
    Dim names As Variant, i As Long, lt As Object, nm As String
    names = Array(pref1, pref2, pref3)
    For i = LBound(names) To UBound(names)
        nm = CStr(names(i))
        If Len(nm) > 0 Then
            Set lt = Nothing
            On Error Resume Next
            Err.Clear
            Set lt = doc.Linetypes.Item(nm)
            If lt Is Nothing Then
                Err.Clear
                doc.Linetypes.Load nm, "acadiso.lin"
                Set lt = doc.Linetypes.Item(nm)
            End If
            If lt Is Nothing Then
                Err.Clear
                doc.Linetypes.Load nm, "acad.lin"
                Set lt = doc.Linetypes.Item(nm)
            End If
            Err.Clear
            On Error GoTo 0
            If Not lt Is Nothing Then
                ResolvePlanLinetype = nm
                Exit Function
            End If
        End If
    Next i
    ResolvePlanLinetype = "ByLayer"
End Function

Private Sub ApplyByLayer(ByVal ent As Object, ByVal layerName As String, _
                         ByVal isPreview As Boolean, ByVal created As Collection)
    ent.Layer = layerName
    ent.color = 256
    ent.Linetype = "ByLayer"
    ent.Lineweight = -1
    If isPreview Then CSA_MarkPreview ent
    If Not created Is Nothing Then created.Add ent
End Sub

Private Function BlockExists(ByVal doc As Object, ByVal blockName As String) As Boolean
    Dim obj As Object
    On Error Resume Next
    Set obj = doc.Blocks.Item(blockName)
    BlockExists = Not (obj Is Nothing)
    On Error GoTo 0
End Function

Private Function DimStyleExists(ByVal doc As Object, ByVal styleName As String) As Boolean
    Dim obj As Object
    If Len(Trim$(styleName)) = 0 Then Exit Function
    On Error Resume Next
    Set obj = doc.DimStyles.Item(styleName)
    DimStyleExists = Not (obj Is Nothing)
    On Error GoTo 0
End Function
