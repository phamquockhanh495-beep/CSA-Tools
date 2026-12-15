Attribute VB_Name = "modCSAStairSectionDraw"
Option Explicit

' ActiveX renderer for CSASectionModel with CSA CAD standard parity:
' - Transactional StartUndoMark / EndUndoMark with full rollback on error
' - Real CSA blocks (Cao do 0.25, Daucat 0.01, CSA_Sohieu-KCthep 1.0, CHAM THEP 0.65)
'   on both Preview and Final (with vector fallback only when a block is missing)
' - R4 rounded neck stirrup bulges on 19-CSA-Tie and CHAM THEP dot rebar @ 0.65 scale
' - DK-KC Arial StyleName override, ReverseNote for right-side labels, exact NoteShift
' - 144-candidate collision avoidance + guaranteed outer-row fallback against
'   ModelSpace entities and planned rebar/dots
' - Native AutoCAD Leader on 04-CSA-Dim (Origin indicator for dots, Arch tick for bars, scale 0.25)
' - GetBoundingBox-centered Title + MAT CAT + Daucat caption

Private Const PI_HALF As Double = 1.5707963267949
Private Const ARCH_HALF_FACTOR As Double = 0.353553390593274 ' sqrt(2)/4
Private Const COL_MARGIN As Double = 20#
Private Const COL_GRID_STEP As Double = 200#
Private Const AC_LINE_WITH_ARROW As Long = 2
Private Const AC_ARROW_ARCH_TICK As Long = 4
Private Const AC_ARROW_ORIGIN As Long = 7
Private Const AC_COLOR_BYLAYER As Long = 256
Private Const AC_LWT_BYBLOCK As Long = -2

Private Type CSASecObstacle
    isBox As Boolean
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
End Type

Public Sub CSA_DrawSectionModel(ByRef v As CSAStairInput, ByVal isPreview As Boolean, _
                                Optional ByVal excludedHandles As Object = Nothing)
    Dim m As CSASectionModel
    Dim doc As Object, space As Object, created As Collection
    Dim i As Long, targetLayer As String, allowCreate As Boolean
    Dim hasCaoDo As Boolean, hasBarNote As Boolean, hasKhBlock As Boolean
    Dim hasDotBlock As Boolean, hasDimStyle As Boolean
    Dim arialStyle As String, dashedLt As String, appTag As String, dimStyleUse As String
    Dim dimTextH As Double, firstDim As Object, dObj As Object, gridLtScale As Double
    Dim obs() As CSASecObstacle, obsCount As Long, obsCap As Long
    Dim undoStarted As Boolean, stage As String
    Dim errNum As Long, errText As String, item As Variant
    Dim dotSize As Double, tickSize As Double, draftIdx As Long, baseDraftY As Double
    Dim secMinX As Double, secMinY As Double, secMaxX As Double, secMaxY As Double
    Dim beamOriginX As Double, beamOriginY As Double

    If Not CSA_HostReady() Then Exit Sub

    stage = "Section: build geometry model"
    CSA_BuildSectionModel v, m

    Set doc = CSA_CadDocument()
    Set space = doc.ModelSpace
    Set created = New Collection
    allowCreate = v.CreateLayers
    appTag = IIf(isPreview, CSA_PREVIEW_APP, CSA_FINAL_APP)
    dotSize = IIf(v.DotBlankSizeMm > 0#, v.DotBlankSizeMm, 150#)
    tickSize = IIf(v.TickSizeMm > 0#, v.TickSizeMm, 100#)
    gridLtScale = CSA_ParseScaleDenom(v.ScaleText) / 100#

    On Error GoTo Failed

    stage = "Section: prepare layers & UndoMark"
    If isPreview Then
        CSA_EnsureLayer CSA_LAYER_PREVIEW, 4, True
    Else
        PrepareFinalSectionLayers m, allowCreate
    End If
    EnsureRegisteredApp doc, appTag

    hasCaoDo = SecBlockExists(doc, "Cao do")
    hasBarNote = SecBlockExists(doc, "CSA_Sohieu-KCthep")
    hasDotBlock = SecBlockExists(doc, CSA_BLOCK_DOT)
    hasKhBlock = SecBlockExists(doc, CSA_BLOCK_GRID_BUBBLE)
    dimStyleUse = CSA_NormalizeDimStyleName(v.DimStyleName)
    hasDimStyle = CSA_EnsureDimStyle(doc, dimStyleUse)
    If Not hasDimStyle Then hasDimStyle = SecDimStyleExists(doc, dimStyleUse)
    arialStyle = CSA_ResolveArialStyle(doc)
    dashedLt = ResolveDashedLinetype(doc)

    doc.StartUndoMark
    undoStarted = True

    ' 1. Concrete & structural polylines (non-rebar first so they exist before obstacles)
    stage = "Concrete: draw outlines"
    For i = 0 To m.polyCount - 1
        If m.polys(i).layerName <> CSA_LAYER_REBAR And m.polys(i).layerName <> CSA_LAYER_TIE Then
            targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.polys(i).layerName)
            DrawSecPoly space, m.polys(i), targetLayer, appTag, created
        End If
    Next i

    ' 1b. Beam dashed rectangles & concrete hatch + brick step AR-B88 hatches (05-CSA-Hatch)
    stage = "Concrete: beam hatches & brick steps"
    For i = 0 To m.beamHatchCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.beamHatches(i).layerName)
        DrawSecBeamHatch space, m.beamHatches(i), targetLayer, dashedLt, appTag, created
    Next i
    For i = 0 To m.stepHatchCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.stepHatches(i).layerName)
        DrawSecStepHatch space, m.stepHatches(i), targetLayer, m.hatchScale, appTag, created
    Next i

    ' 2. Centered MText section title + scale (underlined title over TL: 1/xx)
    stage = "Caption: section MText title"
    If m.caption.enabled Then
        DrawSecCaption space, doc, m.caption, isPreview, arialStyle, appTag, created
    End If

    ' 3. Native AutoCAD dimensions (suppressed ext lines) + 200mm short feet + hatch lines
    stage = "Concrete: dimensions and short feet"
    For i = 0 To m.dimCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.dims(i).layerName)
        Set dObj = DrawSecDim(space, m.dims(i), targetLayer, dimStyleUse, hasDimStyle, appTag, created)
        If firstDim Is Nothing And Not dObj Is Nothing Then Set firstDim = dObj
    Next i
    For i = 0 To m.lineCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.lines(i).layerName)
        DrawSecLine space, m.lines(i), targetLayer, appTag, created
    Next i

    dimTextH = ResolveDimTextHeight(doc, dimStyleUse, firstDim)

    ' 4. Elevation horizontal guides (01-CSA-Grid, LinetypeScale = scale/100) + Cao do blocks (LEFT side)
    stage = "Elevations: guides and Cao do"
    For i = 0 To m.levelCount - 1
        DrawSecLevel space, doc, m.levels(i), isPreview, hasCaoDo, gridLtScale, arialStyle, appTag, created
    Next i

    ' 4b. Vertical structural grid axes synced from Plan View (01-CSA-Grid + KH bubble @ scale/100)
    stage = "Grids: draw section vertical axes"
    For i = 0 To m.gridCount - 1
        DrawSecGrid space, m.grids(i), isPreview, hasKhBlock, gridLtScale, arialStyle, appTag, created
    Next i

    ' 5. Collect collision obstacles before rebar callouts (ModelSpace + planned rebar & dots)
    If m.calloutCount > 0 Then
        stage = "Rebar: collect collision obstacles"
        obsCount = 0: obsCap = 0
        CollectModelSpaceObstacles space, excludedHandles, _
                                   m.minX - 4000#, m.minY - 4000#, m.maxX + 4000#, m.maxY + 4000#, _
                                   obs, obsCount, obsCap
        AddModelDimLineObstacles m, obs, obsCount, obsCap
        AddModelPlannedObstacles m, obs, obsCount, obsCap
    End If

    ' 6. Rebar polylines (longitudinal bars & R4 rounded neck stirrups with bulges)
    stage = "Rebar: draw longitudinal bars & stirrups"
    For i = 0 To m.polyCount - 1
        If m.polys(i).layerName = CSA_LAYER_REBAR Or m.polys(i).layerName = CSA_LAYER_TIE Then
            targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.polys(i).layerName)
            DrawSecPoly space, m.polys(i), targetLayer, appTag, created
        End If
    Next i

    ' 7. Dot rebar blocks (CHAM THEP @ scale 0.65, fallback to solid LWPOLYLINE if missing)
    stage = "Rebar: draw transverse dots"
    For i = 0 To m.dotCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.dots(i).layerName)
        DrawSolidRebarDot space, m.dots(i), targetLayer, hasDotBlock, appTag, created
    Next i

    ' 8. Rebar callouts (CSA_Sohieu-KCthep 1.0 + native Leader on 04-CSA-Dim)
    stage = "Rebar: place callouts and markers"
    For i = 0 To m.calloutCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.callouts(i).layerName)
        DrawSecCallout space, doc, m.callouts(i), targetLayer, isPreview, _
                       dimStyleUse, hasDimStyle, hasBarNote, arialStyle, _
                       dimTextH, dotSize, tickSize, appTag, created, obs, obsCount, obsCap
    Next i

    ' 9. Auxiliary texts (if any)
    stage = "Section: auxiliary notes"
    draftIdx = 0
    For i = 0 To m.textCount - 1
        targetLayer = IIf(isPreview, CSA_LAYER_PREVIEW, m.texts(i).layerName)
        If m.texts(i).layerName = CSA_LAYER_NOTE And Not m.texts(i).centered Then
            If draftIdx = 0 Then baseDraftY = m.texts(i).y
            DrawSecTextAt space, m.texts(i).x, baseDraftY - CDbl(draftIdx) * 2# * dimTextH, _
                          dimTextH, m.texts(i).caption, targetLayer, False, arialStyle, appTag, created
            draftIdx = draftIdx + 1
        Else
            DrawSecTextAt space, m.texts(i).x, m.texts(i).y, m.texts(i).height, _
                          m.texts(i).caption, targetLayer, m.texts(i).centered, arialStyle, appTag, created
        End If
    Next i

    ' 10. Non-plottable Defpoints bounding frame surrounding entire section drawing (image_6)
    If Not isPreview Then
        stage = "Section: Defpoints bounding frame"
        If ComputeCollectionBBox(created, secMinX, secMinY, secMaxX, secMaxY) Then
            DrawDefpointsFrame space, doc, secMinX, secMinY, secMaxX, secMaxY, 300#, appTag, created
            secMaxX = secMaxX + 300#
        Else
            secMaxX = m.maxX + 1200#
            secMinY = m.minY - 800#
        End If

        ' 11. Landing/stair beam cross-section details DT1..DT4 (image_7) placed beside the section
        If m.beamDetailCount > 0 Then
            stage = "Beams: draw DT1..DT4 cross-sections"
            beamOriginX = secMaxX + 900#
            beamOriginY = m.minY + 300#
            For i = 0 To m.beamDetailCount - 1
                DrawBeamCrossSection space, doc, m.beamDetails(i), _
                                     beamOriginX + CDbl(i) * 1850#, beamOriginY, _
                                     dimStyleUse, hasDimStyle, hasCaoDo, hasBarNote, hasDotBlock, _
                                     arialStyle, dimTextH, tickSize, appTag, created
            Next i
        End If
    End If

    doc.EndUndoMark
    undoStarted = False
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
    doc.Regen CSA_AC_ACTIVE_VIEWPORT
    On Error GoTo 0
    If errNum = 0 Then errNum = vbObjectError + 450
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    Err.Raise errNum, "CSA Section Draw", CSA_Tr("MSG_SEC_STOPPED") & stage & "]: " & errText
End Sub

' =============================================================================
' LAYER & XDATA PREPARATION
' =============================================================================
Private Sub PrepareFinalSectionLayers(ByRef m As CSASectionModel, ByVal allowCreate As Boolean)
    Dim i As Long
    CSA_EnsureLayer CSA_LAYER_CONCRETE, CSA_DefaultLayerColor(CSA_LAYER_CONCRETE), allowCreate
    CSA_EnsureLayer CSA_LAYER_TEXT, CSA_DefaultLayerColor(CSA_LAYER_TEXT), allowCreate
    For i = 0 To m.polyCount - 1
        CSA_EnsureLayer m.polys(i).layerName, CSA_DefaultLayerColor(m.polys(i).layerName), allowCreate
    Next i
    For i = 0 To m.beamHatchCount - 1
        CSA_EnsureLayer m.beamHatches(i).layerName, CSA_DefaultLayerColor(m.beamHatches(i).layerName), allowCreate
    Next i
    For i = 0 To m.stepHatchCount - 1
        CSA_EnsureLayer m.stepHatches(i).layerName, CSA_DefaultLayerColor(m.stepHatches(i).layerName), allowCreate
    Next i
    For i = 0 To m.lineCount - 1
        CSA_EnsureLayer m.lines(i).layerName, CSA_DefaultLayerColor(m.lines(i).layerName), allowCreate
    Next i
    For i = 0 To m.dotCount - 1
        CSA_EnsureLayer m.dots(i).layerName, CSA_DefaultLayerColor(m.dots(i).layerName), allowCreate
    Next i
    For i = 0 To m.levelCount - 1
        CSA_EnsureLayer m.levels(i).guideLayer, CSA_DefaultLayerColor(m.levels(i).guideLayer), allowCreate
        CSA_EnsureLayer m.levels(i).blockLayer, CSA_DefaultLayerColor(m.levels(i).blockLayer), allowCreate
    Next i
    If m.gridCount > 0 Then
        CSA_EnsureLayer CSA_LAYER_GRID, CSA_DefaultLayerColor(CSA_LAYER_GRID), allowCreate
        CSA_EnsureLayer CSA_LAYER_SYMBOL, CSA_DefaultLayerColor(CSA_LAYER_SYMBOL), allowCreate
    End If
    For i = 0 To m.calloutCount - 1
        CSA_EnsureLayer m.callouts(i).layerName, CSA_DefaultLayerColor(m.callouts(i).layerName), allowCreate
    Next i
    If m.calloutCount > 0 Or m.beamDetailCount > 0 Then
        CSA_EnsureLayer CSA_LAYER_DIM, CSA_DefaultLayerColor(CSA_LAYER_DIM), allowCreate
    End If
    If m.beamDetailCount > 0 Then
        CSA_EnsureLayer CSA_LAYER_REBAR, CSA_DefaultLayerColor(CSA_LAYER_REBAR), allowCreate
        CSA_EnsureLayer CSA_LAYER_TIE, CSA_DefaultLayerColor(CSA_LAYER_TIE), allowCreate
        CSA_EnsureLayer CSA_LAYER_SYMBOL, CSA_DefaultLayerColor(CSA_LAYER_SYMBOL), allowCreate
        CSA_EnsureLayer CSA_LAYER_LEVEL, CSA_DefaultLayerColor(CSA_LAYER_LEVEL), allowCreate
    End If
    For i = 0 To m.textCount - 1
        CSA_EnsureLayer m.texts(i).layerName, CSA_DefaultLayerColor(m.texts(i).layerName), allowCreate
    Next i
    For i = 0 To m.dimCount - 1
        CSA_EnsureLayer m.dims(i).layerName, CSA_DefaultLayerColor(m.dims(i).layerName), allowCreate
    Next i
End Sub

Private Sub EnsureRegisteredApp(ByVal doc As Object, ByVal appName As String)
    Dim app As Object
    On Error Resume Next
    Set app = doc.RegisteredApplications.Item(appName)
    On Error GoTo 0
    If app Is Nothing Then doc.RegisteredApplications.Add appName
End Sub

Private Sub TrackEntity(ByVal ent As Object, ByVal layerName As String, _
                        ByVal appTag As String, ByVal created As Collection)
    Dim codes(0 To 1) As Integer, values(0 To 1) As Variant
    ent.Layer = layerName
    ent.color = 256
    ent.Linetype = "ByLayer"
    ent.Lineweight = -1
    codes(0) = 1001: values(0) = appTag
    codes(1) = 1000: values(1) = "v5.6"
    On Error Resume Next
    ent.SetXData codes, values
    On Error GoTo 0
    created.Add ent
End Sub

' =============================================================================
' PRIMITIVES: POLYLINES (WITH BULGES), LINES, SOLID 1.5*d DOTS, TEXT, DIMS
' =============================================================================
Private Sub DrawSecPoly(ByVal space As Object, ByRef p As CSASecPoly, _
                        ByVal layerName As String, ByVal appTag As String, _
                        ByVal created As Collection)
    Dim coords() As Double, i As Long, ent As Object
    If p.ptCount < 2 Then Exit Sub
    ReDim coords(0 To p.ptCount * 2 - 1)
    For i = 0 To p.ptCount - 1
        coords(i * 2) = p.xs(i)
        coords(i * 2 + 1) = p.ys(i)
    Next i
    Set ent = space.AddLightWeightPolyline(coords)
    ent.Closed = p.closed
    For i = 0 To p.ptCount - 1
        If Abs(p.bulges(i)) > 0.000001 Then
            ent.SetBulge i, p.bulges(i)
        End If
    Next i
    TrackEntity ent, layerName, appTag, created
End Sub

Private Function LinetypeExists(ByVal doc As Object, ByVal ltName As String) As Boolean
    Dim ltObj As Object
    On Error Resume Next
    Set ltObj = doc.Linetypes.Item(ltName)
    LinetypeExists = Not (ltObj Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function

Private Function TryLoadLinetype(ByVal doc As Object, ByVal ltName As String, ByVal linFile As String) As Boolean
    On Error Resume Next
    doc.Linetypes.Load ltName, linFile
    Err.Clear
    On Error GoTo 0
    TryLoadLinetype = LinetypeExists(doc, ltName)
End Function

Private Function ResolveDashedLinetype(ByVal doc As Object) As String
    Dim candidates As Variant, files As Variant, c As Variant, f As Variant
    candidates = Array("DASHED", "DASHEDX2", "DASHED2")
    For Each c In candidates
        If LinetypeExists(doc, CStr(c)) Then
            ResolveDashedLinetype = CStr(c)
            Exit Function
        End If
    Next c
    files = Array("acadiso.lin", "acad.lin")
    For Each c In candidates
        For Each f In files
            If TryLoadLinetype(doc, CStr(c), CStr(f)) Then
                ResolveDashedLinetype = CStr(c)
                Exit Function
            End If
        Next f
    Next c
    ResolveDashedLinetype = "ByLayer"
End Function

Private Sub TryCreateClosedHatch(ByVal space As Object, ByVal boundEnt As Object, _
                                 ByVal primaryPat As String, ByVal fallbackPat As String, _
                                 ByVal patScale As Double, ByVal layerName As String, _
                                 ByVal appTag As String, ByVal created As Collection)
    Dim hatchObj As Object, outerLoop(0 To 0) As Object
    Dim useScale As Double, patName As String, attempt As Long
    If boundEnt Is Nothing Then Exit Sub
    useScale = IIf(patScale > 0.01, patScale, 12.5)
    Set outerLoop(0) = boundEnt

    For attempt = 1 To 2
        patName = IIf(attempt = 1, primaryPat, fallbackPat)
        If Len(patName) = 0 Then Exit For
        Set hatchObj = Nothing
        On Error Resume Next
        Err.Clear
        Set hatchObj = space.AddHatch(0, patName, True)
        If Err.Number = 0 And Not hatchObj Is Nothing Then
            hatchObj.PatternScale = useScale
            hatchObj.AppendOuterLoop outerLoop
            hatchObj.Evaluate
            If Err.Number = 0 Then
                On Error GoTo 0
                TrackEntity hatchObj, layerName, appTag, created
                Exit Sub
            End If
            hatchObj.Delete
        End If
        Err.Clear
        On Error GoTo 0
    Next attempt
End Sub

Private Sub DrawSecBeamHatch(ByVal space As Object, ByRef bh As CSASecBeamHatch, _
                             ByVal layerName As String, ByVal dashedLt As String, _
                             ByVal appTag As String, ByVal created As Collection)
    Dim coords(0 To 7) As Double, rectEnt As Object
    If Abs(bh.x2 - bh.x1) < 1# Or Abs(bh.y2 - bh.y1) < 1# Then Exit Sub
    coords(0) = bh.x1: coords(1) = bh.y1
    coords(2) = bh.x2: coords(3) = bh.y1
    coords(4) = bh.x2: coords(5) = bh.y2
    coords(6) = bh.x1: coords(7) = bh.y2
    Set rectEnt = space.AddLightWeightPolyline(coords)
    rectEnt.Closed = True
    TrackEntity rectEnt, layerName, appTag, created
    If Len(dashedLt) > 0 And StrComp(dashedLt, "ByLayer", vbTextCompare) <> 0 Then
        On Error Resume Next
        rectEnt.Linetype = dashedLt
        Err.Clear
        On Error GoTo 0
    End If
    TryCreateClosedHatch space, rectEnt, "AR-CONC", "ANSI31", bh.hatchScale, layerName, appTag, created
End Sub

Private Sub DrawSecStepHatch(ByVal space As Object, ByRef p As CSASecPoly, _
                             ByVal layerName As String, ByVal hatchScale As Double, _
                             ByVal appTag As String, ByVal created As Collection)
    Dim coords() As Double, i As Long, boundEnt As Object
    If p.ptCount < 3 Then Exit Sub
    ReDim coords(0 To p.ptCount * 2 - 1)
    For i = 0 To p.ptCount - 1
        coords(i * 2) = p.xs(i)
        coords(i * 2 + 1) = p.ys(i)
    Next i
    Set boundEnt = space.AddLightWeightPolyline(coords)
    boundEnt.Closed = True
    TrackEntity boundEnt, layerName, appTag, created
    TryCreateClosedHatch space, boundEnt, "AR-B88", "ANSI31", hatchScale, layerName, appTag, created
End Sub

Private Sub DrawSecLine(ByVal space As Object, ByRef seg As CSASecLine, _
                        ByVal layerName As String, ByVal appTag As String, _
                        ByVal created As Collection)
    Dim ent As Object
    Set ent = space.AddLine(CSA_Point3D(seg.x1, seg.y1, 0#), CSA_Point3D(seg.x2, seg.y2, 0#))
    TrackEntity ent, layerName, appTag, created
End Sub

Private Sub DrawSolidRebarDot(ByVal space As Object, ByRef dot As CSASecDot, _
                              ByVal layerName As String, ByVal hasDotBlock As Boolean, _
                              ByVal appTag As String, ByVal created As Collection, _
                              Optional ByVal dotScaleOverride As Double = 0#)
    ' Inserts CSA dot rebar block "CHAM THEP" at scale 0.65 (slab) or 0.85 (beam cross-sections) on 18-CSA-Reinf.
    ' Falls back to solid filled LWPOLYLINE dot only when CHAM THEP is missing in a bare DWG.
    Dim blkObj As Object, useScale As Double
    Dim drawDiam As Double, coords(0 To 3) As Double, ent As Object
    useScale = IIf(dotScaleOverride > 0#, dotScaleOverride, CSA_DOT_BLOCK_SCALE)
    If hasDotBlock Then
        Set blkObj = TryInsertSectionBlock(space, CSA_BLOCK_DOT, layerName, _
                                           CSA_Point3D(dot.cx, dot.cy, 0#), _
                                           useScale, Empty, Empty, appTag, created)
        If Not blkObj Is Nothing Then Exit Sub
    End If
    drawDiam = 1.5 * dot.trueDiamMm * (useScale / CSA_DOT_BLOCK_SCALE)
    If drawDiam <= 0.001 Then drawDiam = 12#
    coords(0) = dot.cx - drawDiam * 0.25: coords(1) = dot.cy
    coords(2) = dot.cx + drawDiam * 0.25: coords(3) = dot.cy
    Set ent = space.AddLightWeightPolyline(coords)
    ent.Closed = True
    ent.SetBulge 0, 1#
    ent.SetBulge 1, 1#
    ent.ConstantWidth = drawDiam * 0.5
    TrackEntity ent, layerName, appTag, created
End Sub

Private Function DrawSecTextAt(ByVal space As Object, ByVal x As Double, ByVal y As Double, _
                               ByVal height As Double, ByVal caption As String, _
                               ByVal layerName As String, ByVal centered As Boolean, _
                               ByVal arialStyle As String, ByVal appTag As String, _
                               ByVal created As Collection) As Object
    Dim ent As Object, pt As Variant
    pt = CSA_Point3D(x, y, 0#)
    Set ent = space.AddText(caption, pt, height)
    If Len(arialStyle) > 0 Then
        On Error Resume Next
        ent.StyleName = arialStyle
        On Error GoTo 0
    End If
    If centered Then
        On Error Resume Next
        ent.Alignment = 1 ' acAlignmentCenter
        ent.TextAlignmentPoint = pt
        On Error GoTo 0
    End If
    TrackEntity ent, layerName, appTag, created
    ent.Update
    Set DrawSecTextAt = ent
End Function

Private Function DrawSecDim(ByVal space As Object, ByRef d As CSASecDim, _
                            ByVal layerName As String, ByVal styleName As String, _
                            ByVal hasDimStyle As Boolean, ByVal appTag As String, _
                            ByVal created As Collection) As Object
    Dim ent As Object
    If d.kind = "A" Then
        Set ent = space.AddDimAligned(CSA_Point3D(d.x1, d.y1, 0#), _
                                      CSA_Point3D(d.x2, d.y2, 0#), _
                                      CSA_Point3D(d.locX, d.locY, 0#))
    Else
        Set ent = space.AddDimRotated(CSA_Point3D(d.x1, d.y1, 0#), _
                                      CSA_Point3D(d.x2, d.y2, 0#), _
                                      CSA_Point3D(d.locX, d.locY, 0#), _
                                      IIf(d.kind = "H", 0#, PI_HALF))
    End If
    If hasDimStyle Then
        On Error Resume Next
        ent.StyleName = styleName
        On Error GoTo 0
    End If
    If Len(d.overrideText) > 0 Then
        On Error Resume Next
        ent.TextOverride = d.overrideText
        On Error GoTo 0
    End If
    On Error Resume Next
    ent.ExtLine1Suppress = True
    ent.ExtLine2Suppress = True
    On Error GoTo 0
    TrackEntity ent, layerName, appTag, created
    ent.Update
    Set DrawSecDim = ent
End Function

' =============================================================================
' ELEVATIONS & CAPTION (EXACT LISP v5.6 BOUNDING-BOX CENTERING)
' =============================================================================
Private Sub DrawSecLevel(ByVal space As Object, ByVal doc As Object, ByRef lv As CSASecLevel, _
                         ByVal isPreview As Boolean, ByVal hasCaoDo As Boolean, _
                         ByVal gridLtScale As Double, ByVal arialStyle As String, _
                         ByVal appTag As String, ByVal created As Collection)
    Dim gLayer As String, bLayer As String, lnObj As Object, blkObj As Object
    Dim markX As Double
    gLayer = IIf(isPreview, CSA_LAYER_PREVIEW, lv.guideLayer)
    bLayer = IIf(isPreview, CSA_LAYER_PREVIEW, lv.blockLayer)

    Set lnObj = space.AddLine(CSA_Point3D(lv.xLeft, lv.y, 0#), CSA_Point3D(lv.xRight, lv.y, 0#))
    TrackEntity lnObj, gLayer, appTag, created
    If gridLtScale > 0# Then
        On Error Resume Next
        lnObj.LinetypeScale = gridLtScale
        Err.Clear
        On Error GoTo 0
    End If

    markX = lv.xLeft + 180#
    If hasCaoDo Then
        Set blkObj = TryInsertSectionBlock(space, "Cao do", bLayer, CSA_Point3D(markX, lv.y, 0#), _
                                           0.25, Array("%%P0.000"), Array(lv.elevText), appTag, created)
        If Not blkObj Is Nothing Then Exit Sub
    End If

    Set lnObj = space.AddLine(CSA_Point3D(markX, lv.y, 0#), CSA_Point3D(markX - 90#, lv.y + 110#, 0#))
    TrackEntity lnObj, bLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(markX, lv.y, 0#), CSA_Point3D(markX + 90#, lv.y + 110#, 0#))
    TrackEntity lnObj, bLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(markX - 90#, lv.y + 110#, 0#), CSA_Point3D(markX + 90#, lv.y + 110#, 0#))
    TrackEntity lnObj, bLayer, appTag, created
    DrawSecTextAt space, markX - 80#, lv.y + 140#, 110#, lv.elevText, bLayer, False, arialStyle, appTag, created
End Sub

Private Sub DrawSecGrid(ByVal space As Object, ByRef gd As CSASecGrid, _
                        ByVal isPreview As Boolean, ByVal hasKhBlock As Boolean, _
                        ByVal gridLtScale As Double, ByVal arialStyle As String, _
                        ByVal appTag As String, ByVal created As Collection)
    ' Draws vertical grid line on 01-CSA-Grid + native KH bubble block at bottom
    ' (scale = scaleDenom / 100, TRUC attribute text height = 3.5 * scaleDenom = 87.5 mm @ 1/25).
    Dim gLayer As String, sLayer As String, lnObj As Object, circObj As Object, txtObj As Object
    Dim blkObj As Object, attrs As Variant, att As Variant
    Dim bubbleR As Double, cy As Double, tickExt As Double, scMult As Double, scaleDenom As Double, attH As Double
    gLayer = IIf(isPreview, CSA_LAYER_PREVIEW, gd.layerName)
    sLayer = IIf(isPreview, CSA_LAYER_PREVIEW, CSA_LAYER_SYMBOL)
    scaleDenom = IIf(gridLtScale > 0#, gridLtScale * 100#, 25#)
    scMult = scaleDenom / 25#
    If scMult < 0.5 Then scMult = 1#
    attH = CSA_GRID_TEXT_PAPER_MM * scaleDenom
    bubbleR = 140# * scMult
    tickExt = 30# * scMult
    cy = gd.yBot - bubbleR

    Set lnObj = space.AddLine(CSA_Point3D(gd.x, gd.yBot, 0#), CSA_Point3D(gd.x, gd.yTop, 0#))
    TrackEntity lnObj, gLayer, appTag, created
    If gridLtScale > 0# Then
        On Error Resume Next
        lnObj.LinetypeScale = gridLtScale
        Err.Clear
        On Error GoTo 0
    End If

    If hasKhBlock And Not isPreview Then
        Set blkObj = TryInsertSectionBlock(space, CSA_BLOCK_GRID_BUBBLE, sLayer, _
                                           CSA_Point3D(gd.x, cy, 0#), gridLtScale, _
                                           Array("TRUC"), Array(gd.label), appTag, created)
        If Not blkObj Is Nothing Then
            On Error Resume Next
            If blkObj.HasAttributes Then
                attrs = blkObj.GetAttributes
                For Each att In attrs
                    att.TextString = gd.label
                    att.Height = attH
                    att.Update
                Next att
            End If
            blkObj.Update
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
    End If

    Set circObj = space.AddCircle(CSA_Point3D(gd.x, cy, 0#), bubbleR)
    TrackEntity circObj, sLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(gd.x - bubbleR - tickExt, cy, 0#), CSA_Point3D(gd.x - bubbleR + 12# * scMult, cy, 0#))
    TrackEntity lnObj, sLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(gd.x + bubbleR - 12# * scMult, cy, 0#), CSA_Point3D(gd.x + bubbleR + tickExt, cy, 0#))
    TrackEntity lnObj, sLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(gd.x, cy - bubbleR - tickExt, 0#), CSA_Point3D(gd.x, cy - bubbleR + 12# * scMult, 0#))
    TrackEntity lnObj, sLayer, appTag, created
    Set lnObj = space.AddLine(CSA_Point3D(gd.x, cy + bubbleR - 12# * scMult, 0#), CSA_Point3D(gd.x, cy + bubbleR + tickExt, 0#))
    TrackEntity lnObj, sLayer, appTag, created

    Set txtObj = DrawSecTextAt(space, gd.x, cy, attH, gd.label, sLayer, False, arialStyle, appTag, created)
    If Not txtObj Is Nothing Then
        CenterObjectAt txtObj, gd.x, cy
        If Not isPreview Then
            On Error Resume Next
            txtObj.color = 1 ' Red grid axis label
            Err.Clear
            On Error GoTo 0
        End If
    End If
End Sub

Private Sub DrawSecCaption(ByVal space As Object, ByVal doc As Object, ByRef cap As CSASecCaption, _
                           ByVal isPreview As Boolean, ByVal arialStyle As String, _
                           ByVal appTag As String, ByVal created As Collection)
    ' Underlined section title with RED scale line below at exact printed rebar height (2.5 * scaleDenom mm):
    '   MAT CAT 1-1 / SECTION 1-1 (underlined)
    '   TL: 1/25 (red, 62.5 mm) / TL: 1/50 (red, 125 mm)
    Dim cx As Double, cy As Double, offY As Double
    Dim txtLayer As String, mark As String, scaleTxt As String
    Dim titleLine As String, scaleLine As String, mtxtStr As String
    Dim insPt As Variant, ent As Object

    txtLayer = IIf(isPreview, CSA_LAYER_PREVIEW, CSA_LAYER_TEXT)

    cx = (cap.minX + cap.maxX) * 0.5
    offY = IIf(2# * cap.dimGap > 3# * cap.titleHeight, 2# * cap.dimGap, 3# * cap.titleHeight)
    cy = cap.minY - offY

    mark = Trim$(cap.sectionMark)
    If Len(mark) = 0 Then mark = "1-1"
    scaleTxt = Trim$(cap.scaleText)
    If Len(scaleTxt) = 0 Then scaleTxt = "1/25"

    titleLine = CSA_Tr("CAD_TITLE_SEC") & mark
    scaleLine = CSA_Tr("CAD_SCALE_PREFIX") & scaleTxt
    mtxtStr = CSA_BuildTitleScaleMText(titleLine, scaleLine, scaleTxt)

    insPt = CSA_Point3D(cx, cy, 0#)
    Set ent = space.AddMText(insPt, 0#, mtxtStr)
    On Error Resume Next
    ent.AttachmentPoint = 2 ' acAttachmentPointTopCenter
    ent.InsertionPoint = insPt
    ent.Height = cap.titleHeight
    If Len(arialStyle) > 0 Then ent.StyleName = arialStyle
    Err.Clear
    On Error GoTo 0
    TrackEntity ent, txtLayer, appTag, created
    ent.Update
End Sub

Private Sub CenterObjectAt(ByVal obj As Object, ByVal targetX As Double, ByVal targetY As Double)
    Dim lx As Double, ly As Double, hx As Double, hy As Double, cx As Double, cy As Double
    If Not TryGetBBox(obj, lx, ly, hx, hy) Then Exit Sub
    cx = (lx + hx) * 0.5
    cy = (ly + hy) * 0.5
    On Error Resume Next
    obj.Move CSA_Point3D(cx, cy, 0#), CSA_Point3D(targetX, targetY, 0#)
    obj.Update
    On Error GoTo 0
End Sub

Private Function ObjectWidth(ByVal obj As Object) As Double
    Dim lx As Double, ly As Double, hx As Double, hy As Double
    If TryGetBBox(obj, lx, ly, hx, hy) Then
        ObjectWidth = hx - lx
    End If
End Function

' =============================================================================
' REBAR CALLOUTS, ARIAL OVERRIDE, REVERSE-NOTE, COLLISION AVOIDANCE & MARKERS
' =============================================================================
Private Sub DrawSecCallout(ByVal space As Object, ByVal doc As Object, ByRef co As CSASecCallout, _
                           ByVal layerName As String, ByVal isPreview As Boolean, _
                           ByVal dimStyleName As String, ByVal hasDimStyle As Boolean, _
                           ByVal hasBarNote As Boolean, ByVal arialStyle As String, _
                           ByVal dimTextH As Double, ByVal dotSize As Double, ByVal tickSize As Double, _
                           ByVal appTag As String, ByVal created As Collection, _
                           ByRef obs() As CSASecObstacle, ByRef obsCount As Long, ByRef obsCap As Long)
    Dim margin As Double, noteObj As Object, textAtt As Object, placedBlock As Boolean
    Dim nLx As Double, nLy As Double, nHx As Double, nHy As Double
    Dim tLx As Double, tLy As Double, tHx As Double, tHy As Double
    Dim origCx As Double, origCy As Double, rad As Double
    Dim moveDx As Double, moveDy As Double, edgeX As Double, shX As Double, shY As Double
    Dim curCx As Double, curCy As Double, colDx As Double, colDy As Double
    Dim finalCx As Double, finalCy As Double, bubbleOnRight As Boolean
    Dim shelfY As Double, farX As Double
    Dim p0 As CSAPt2D, p1 As CSAPt2D, p2 As CSAPt2D, p0Trim As CSAPt2D
    Dim routeCoords(0 To 5) As Double, routeCoords2(0 To 3) As Double
    Dim plObj As Object, circObj As Object
    Dim halfTick As Double, tickCoords(0 To 3) As Double, tickObj As Object
    Dim ldrLayer As String, ldrObj As Object, isHorizOnly As Boolean

    margin = IIf(0.2 * dimTextH > 10#, 0.2 * dimTextH, 10#)
    placedBlock = False

    If hasBarNote Then
        Set noteObj = TryInsertSectionBlock(space, "CSA_Sohieu-KCthep", layerName, _
                                            CSA_Point3D(co.shelfX, co.shelfY, 0#), 1#, _
                                            Array("SH", "DK-KC"), Array(co.markText, co.barSpecText), _
                                            appTag, created)
        If Not noteObj Is Nothing Then
            Set textAtt = FormatNoteArial(noteObj, co.barSpecText, arialStyle)
            If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                ' Measure the SH mark bubble circle BEFORE lifting DK-KC above the horizontal equator
                rad = (nHy - nLy) * 0.5
                origCy = (nLy + nHy) * 0.5
                origCx = nLx + rad
                If Not textAtt Is Nothing Then
                    If TryGetBBox(textAtt, tLx, tLy, tHx, tHy) Then
                        ' 1. Lift DK-KC above the bubble equator (origCy + margin) and flip left when co.isRight
                        moveDx = IIf(co.isRight, nLx - margin - tHx, 0#)
                        moveDy = (origCy + margin) - tLy
                        On Error Resume Next
                        textAtt.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(moveDx, moveDy, 0#)
                        textAtt.Update
                        noteObj.Update
                        On Error GoTo 0

                        ' 2. Align DK-KC outer edge to co.shelfX and bubble horizontal centerline to co.shelfY
                        curCx = origCx: curCy = origCy
                        If TryGetBBox(textAtt, tLx, tLy, tHx, tHy) Then
                            edgeX = IIf(co.isRight, tLx, tHx)
                            shX = co.shelfX - edgeX
                            shY = co.shelfY - origCy
                            On Error Resume Next
                            noteObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(shX, shY, 0#)
                            noteObj.Update
                            On Error GoTo 0
                            curCx = origCx + shX
                            curCy = origCy + shY
                        End If

                        ' 3. 144-candidate collision avoidance + guaranteed outer clear row
                        colDx = 0#: colDy = 0#
                        If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                            FindLabelShift nLx, nLy, nHx, nHy, _
                                           co.targetX, co.targetY, co.isRight, obs, obsCount, colDx, colDy
                            On Error Resume Next
                            noteObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(colDx, colDy, 0#)
                            noteObj.Update
                            On Error GoTo 0
                        End If
                        finalCx = curCx + colDx
                        finalCy = curCy + colDy

                        ' 4. Record final label bbox as obstacle and meet bubble at exact 9/3 o'clock equator
                        If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                            AddObs obs, obsCount, obsCap, True, nLx, nLy, nHx, nHy
                        End If
                        shelfY = finalCy
                        bubbleOnRight = (co.targetX < finalCx)
                        farX = IIf(bubbleOnRight, finalCx - rad, finalCx + rad)
                        placedBlock = True
                    End If
                End If

                If Not placedBlock Then
                    shY = co.shelfY - origCy
                    On Error Resume Next
                    noteObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(0#, shY, 0#)
                    noteObj.Update
                    On Error GoTo 0
                    curCx = origCx: curCy = origCy + shY
                    colDx = 0#: colDy = 0#
                    If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                        FindLabelShift nLx, nLy, nHx, nHy, _
                                       co.targetX, co.targetY, co.isRight, obs, obsCount, colDx, colDy
                        On Error Resume Next
                        noteObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(colDx, colDy, 0#)
                        noteObj.Update
                        On Error GoTo 0
                    End If
                    finalCx = curCx + colDx: finalCy = curCy + colDy
                    If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                        AddObs obs, obsCount, obsCap, True, nLx, nLy, nHx, nHy
                        shelfY = finalCy
                        farX = ComputeBubbleTouchX(nLx, nLy, nHx, nHy, shelfY, _
                                                   co.isRight, IIf(co.isRight, nHx, nLx))
                    Else
                        shelfY = co.shelfY
                        farX = co.shelfX + IIf(co.isRight, 200#, -200#)
                    End If
                    placedBlock = True
                End If
            Else
                ' Block inserted but has unreadable extents: delete cleanly and draw vector fallback
                On Error Resume Next
                noteObj.Delete
                On Error GoTo 0
            End If
        End If
    End If

    If Not placedBlock Then
        DrawFallbackBarNote space, co, layerName, arialStyle, dimTextH, margin, appTag, created, _
                            obs, obsCount, obsCap, shelfY, farX
    End If

    ldrLayer = IIf(isPreview, CSA_LAYER_PREVIEW, CSA_LAYER_DIM)
    p0 = CSA_Pt(co.targetX, co.targetY)
    p1 = CSA_Pt(co.targetX, shelfY)
    p2 = CSA_Pt(farX, shelfY)
    isHorizOnly = (CSA_Dist2D(p0, p1) < 1#)

    Set ldrObj = TryAddCalloutLeader(space, p0, p1, p2, co.isDot, ldrLayer, _
                                     dimStyleName, hasDimStyle, _
                                     IIf(co.isDot, dotSize, tickSize), appTag, created)
    If ldrObj Is Nothing Then
        If co.isDot Then
            If isHorizOnly Then
                p0Trim = CSA_AdvancePt(p0, p2, dotSize * CSA_LEADER_SCALE * 0.5)
            Else
                p0Trim = CSA_AdvancePt(p0, p1, dotSize * CSA_LEADER_SCALE * 0.5)
            End If
            Set circObj = space.AddCircle(CSA_Point3D(co.targetX, co.targetY, 0#), _
                                          dotSize * CSA_LEADER_SCALE * 0.5)
            TrackEntity circObj, ldrLayer, appTag, created
        Else
            p0Trim = p0
            halfTick = tickSize * CSA_LEADER_SCALE * ARCH_HALF_FACTOR
            tickCoords(0) = co.targetX - halfTick: tickCoords(1) = co.targetY + halfTick
            tickCoords(2) = co.targetX + halfTick: tickCoords(3) = co.targetY - halfTick
            Set tickObj = space.AddLightWeightPolyline(tickCoords)
            tickObj.Closed = False
            tickObj.ConstantWidth = (tickSize * CSA_LEADER_SCALE) / 8#
            TrackEntity tickObj, ldrLayer, appTag, created
        End If

        If isHorizOnly Then
            routeCoords2(0) = p0Trim.X: routeCoords2(1) = p0Trim.Y
            routeCoords2(2) = p2.X: routeCoords2(3) = p2.Y
            Set plObj = space.AddLightWeightPolyline(routeCoords2)
        Else
            routeCoords(0) = p0Trim.X: routeCoords(1) = p0Trim.Y
            routeCoords(2) = p1.X: routeCoords(3) = p1.Y
            routeCoords(4) = p2.X: routeCoords(5) = p2.Y
            Set plObj = space.AddLightWeightPolyline(routeCoords)
        End If
        plObj.Closed = False
        TrackEntity plObj, ldrLayer, appTag, created
    End If

    If Not isHorizOnly Then AddObs obs, obsCount, obsCap, False, p0.X, p0.Y, p1.X, p1.Y
    AddObs obs, obsCount, obsCap, False, p1.X, p1.Y, p2.X, p2.Y
End Sub

Private Function ComputeBubbleTouchX(ByVal nLx As Double, ByVal nLy As Double, _
                                     ByVal nHx As Double, ByVal nHy As Double, _
                                     ByVal shelfY As Double, ByVal bubbleOnRight As Boolean, _
                                     ByVal fallbackX As Double) As Double
    ' Computes the exact X where the horizontal leader shelf at Y = shelfY touches
    ' the circumference of the rebar mark circle bubble in CSA_Sohieu-KCthep.
    Dim diam As Double, rad As Double, cy As Double, cx As Double, dy As Double, dx As Double
    diam = nHy - nLy
    If diam <= 1# Then
        ComputeBubbleTouchX = fallbackX
        Exit Function
    End If
    rad = diam * 0.5
    cy = (nLy + nHy) * 0.5
    cx = IIf(bubbleOnRight, nHx - rad, nLx + rad)
    dy = Abs(cy - shelfY)
    If dy < rad Then
        dx = Sqr(rad * rad - dy * dy)
        ComputeBubbleTouchX = IIf(bubbleOnRight, cx - dx, cx + dx)
    Else
        ComputeBubbleTouchX = IIf(bubbleOnRight, cx - rad, cx + rad)
    End If
End Function

Private Function TryAddCalloutLeader(ByVal space As Object, _
                                     ByRef p0 As CSAPt2D, ByRef p1 As CSAPt2D, ByRef p2 As CSAPt2D, _
                                     ByVal isDot As Boolean, ByVal leaderLayer As String, _
                                     ByVal dimStyleName As String, ByVal hasDimStyle As Boolean, _
                                     ByVal arrowSize As Double, ByVal appTag As String, _
                                     ByVal created As Collection) As Object
    ' Native AutoCAD Leader (Associative=No, Type=Line with arrow, Dim scale overall=0.25):
    ' - Dot rebar: Origin indicator (acArrowOrigin = 7, Arrow size = 150)
    ' - Longitudinal / stirrup rebar: Architectural tick (acArrowArchTick = 4, Arrow size = 100)
    ' Uses a clean 2-point leader when p0 == p1 (pure horizontal callout) so AutoCAD's
    ' Origin indicator trims the horizontal line cleanly at the outer rim of the circle.
    Dim pts(0 To 8) As Double, pts2(0 To 5) As Double, annotObj As Object, ldr As Object
    On Error GoTo FailedLeader
    Set annotObj = Nothing
    If CSA_Dist2D(p0, p1) < 1# Then
        pts2(0) = p0.X: pts2(1) = p0.Y: pts2(2) = 0#
        pts2(3) = p2.X: pts2(4) = p2.Y: pts2(5) = 0#
        Set ldr = space.AddLeader(pts2, annotObj, AC_LINE_WITH_ARROW)
    Else
        pts(0) = p0.X: pts(1) = p0.Y: pts(2) = 0#
        pts(3) = p1.X: pts(4) = p1.Y: pts(5) = 0#
        pts(6) = p2.X: pts(7) = p2.Y: pts(8) = 0#
        Set ldr = space.AddLeader(pts, annotObj, AC_LINE_WITH_ARROW)
    End If
    If ldr Is Nothing Then Exit Function
    On Error Resume Next
    If hasDimStyle Then ldr.StyleName = dimStyleName
    ldr.Type = AC_LINE_WITH_ARROW
    ldr.ArrowheadType = IIf(isDot, AC_ARROW_ORIGIN, AC_ARROW_ARCH_TICK)
    ldr.ArrowheadSize = arrowSize
    ldr.ScaleFactor = CSA_LEADER_SCALE
    ldr.TextGap = 100#
    ldr.DimensionLineColor = AC_COLOR_BYLAYER
    ldr.DimensionLineWeight = AC_LWT_BYBLOCK
    Err.Clear
    On Error GoTo FailedLeader
    TrackEntity ldr, leaderLayer, appTag, created
    On Error Resume Next
    ldr.Update
    Err.Clear
    Set TryAddCalloutLeader = ldr
    Exit Function
FailedLeader:
    On Error Resume Next
    If Not ldr Is Nothing Then ldr.Delete
    Set TryAddCalloutLeader = Nothing
    Err.Clear
End Function

Private Function FormatNoteArial(ByVal noteObj As Object, ByVal valueText As String, _
                                 ByVal arialStyle As String) As Object
    ' Exact port of csar:format-note: override ONLY the inserted DK-KC attribute's StyleName.
    Dim attrs As Variant, att As Variant
    If Not noteObj.HasAttributes Then Exit Function
    attrs = noteObj.GetAttributes
    For Each att In attrs
        If StrComp(CStr(att.TagString), "DK-KC", vbTextCompare) = 0 Then
            If Len(arialStyle) > 0 Then
                On Error Resume Next
                att.StyleName = arialStyle
                On Error GoTo 0
            End If
            att.TextString = valueText
            att.Update
            Set FormatNoteArial = att
            Exit For
        End If
    Next att
    noteObj.Update
End Function

Private Sub DrawFallbackBarNote(ByVal space As Object, ByRef co As CSASecCallout, _
                                ByVal layerName As String, ByVal arialStyle As String, _
                                ByVal dimTextH As Double, ByVal margin As Double, _
                                ByVal appTag As String, ByVal created As Collection, _
                                ByRef obs() As CSASecObstacle, ByRef obsCount As Long, ByRef obsCap As Long, _
                                ByRef outShelfY As Double, ByRef outFarX As Double)
    ' Clean vector fallback when CSA_Sohieu-KCthep block is missing from a bare DWG:
    ' bubble centered vertically on the horizontal leader line (equator touch) with DK-KC text above it.
    Dim rCirc As Double, specW As Double, bx1 As Double, by1 As Double, bx2 As Double, by2 As Double
    Dim colDx As Double, colDy As Double, circX As Double, circY As Double, textX As Double, baseY As Double
    Dim topY As Double
    Dim circObj As Object, markObj As Object, specObj As Object

    rCirc = IIf(dimTextH > 40#, dimTextH * 0.9, 55#)
    specW = CDbl(Len(co.barSpecText)) * dimTextH * 0.65
    If specW < 180# Then specW = 180#

    circY = co.shelfY
    baseY = circY + margin
    If co.isRight Then
        bx1 = co.shelfX
        bx2 = co.shelfX + specW + margin + 2# * rCirc
    Else
        bx2 = co.shelfX
        bx1 = co.shelfX - specW - margin - 2# * rCirc
    End If
    by1 = circY - rCirc
    topY = baseY + dimTextH
    by2 = IIf(topY > circY + rCirc, topY, circY + rCirc)

    FindLabelShift bx1, by1, bx2, by2, co.targetX, co.targetY, co.isRight, obs, obsCount, colDx, colDy
    bx1 = bx1 + colDx: bx2 = bx2 + colDx
    by1 = by1 + colDy: by2 = by2 + colDy
    circY = circY + colDy
    baseY = baseY + colDy

    outShelfY = circY
    If co.isRight Then
        textX = bx1
        circX = bx2 - rCirc
        outFarX = circX - rCirc
    Else
        circX = bx1 + rCirc
        textX = bx1 + 2# * rCirc + margin
        outFarX = circX + rCirc
    End If

    Set circObj = space.AddCircle(CSA_Point3D(circX, circY, 0#), rCirc)
    TrackEntity circObj, layerName, appTag, created
    Set markObj = DrawSecTextAt(space, circX, circY, dimTextH * 0.9, co.markText, _
                                layerName, False, arialStyle, appTag, created)
    CenterObjectAt markObj, circX, circY
    Set specObj = DrawSecTextAt(space, textX, baseY, dimTextH, co.barSpecText, _
                                layerName, False, arialStyle, appTag, created)
    AddObs obs, obsCount, obsCap, True, bx1, by1, bx2, by2
End Sub

' =============================================================================
' COLLISION OBSTACLES & 144-CANDIDATE + OUTER-ROW SEARCH (EXACT LISP v5.6)
' =============================================================================
Private Sub AddObs(ByRef obs() As CSASecObstacle, ByRef obsCount As Long, ByRef obsCap As Long, _
                   ByVal isBox As Boolean, ByVal x1 As Double, ByVal y1 As Double, _
                   ByVal x2 As Double, ByVal y2 As Double)
    Dim newCap As Long
    If obsCount >= obsCap Then
        newCap = IIf(obsCap = 0, 128, obsCap * 2)
        ReDim Preserve obs(0 To newCap - 1)
        obsCap = newCap
    End If
    obs(obsCount).isBox = isBox
    obs(obsCount).x1 = x1: obs(obsCount).y1 = y1
    obs(obsCount).x2 = x2: obs(obsCount).y2 = y2
    obsCount = obsCount + 1
End Sub

Private Sub AddBoxEdgesAsSegments(ByRef obs() As CSASecObstacle, ByRef obsCount As Long, ByRef obsCap As Long, _
                                  ByVal lx As Double, ByVal ly As Double, ByVal hx As Double, ByVal hy As Double)
    AddObs obs, obsCount, obsCap, False, lx, ly, hx, ly
    AddObs obs, obsCount, obsCap, False, hx, ly, hx, hy
    AddObs obs, obsCount, obsCap, False, hx, hy, lx, hy
    AddObs obs, obsCount, obsCap, False, lx, hy, lx, ly
End Sub

Private Sub CollectModelSpaceObstacles(ByVal space As Object, ByVal excludedHandles As Object, _
                                       ByVal padMinX As Double, ByVal padMinY As Double, _
                                       ByVal padMaxX As Double, ByVal padMaxY As Double, _
                                       ByRef obs() As CSASecObstacle, ByRef obsCount As Long, _
                                       ByRef obsCap As Long)
    Dim ent As Object
    For Each ent In space
        TryAddEntityObstacle ent, excludedHandles, padMinX, padMinY, padMaxX, padMaxY, obs, obsCount, obsCap
    Next ent
End Sub

Private Sub TryAddEntityObstacle(ByVal ent As Object, ByVal excludedHandles As Object, _
                                 ByVal padMinX As Double, ByVal padMinY As Double, _
                                 ByVal padMaxX As Double, ByVal padMaxY As Double, _
                                 ByRef obs() As CSASecObstacle, ByRef obsCount As Long, _
                                 ByRef obsCap As Long)
    Dim kind As String, hnd As String
    Dim lx As Double, ly As Double, hx As Double, hy As Double
    Dim sp As Variant, ep As Variant, coords As Variant
    Dim idx As Long, stride As Long, nVerts As Long, lb As Long
    Dim xA As Double, yA As Double, xB As Double, yB As Double, isClosed As Boolean

    On Error Resume Next
    If ent Is Nothing Then Exit Sub
    If Not excludedHandles Is Nothing Then
        hnd = ""
        Err.Clear
        hnd = CStr(ent.Handle)
        If Err.Number = 0 And Len(hnd) > 0 Then
            If excludedHandles.Exists(hnd) Then Exit Sub
        End If
    End If

    Err.Clear
    kind = CStr(ent.ObjectName)
    If Err.Number <> 0 Or Len(kind) = 0 Then Exit Sub

    ' Ignore invisible/infinite/hatch/non-model entity types that can throw on extents or pollute obstacles.
    If kind = "AcDbPoint" Or kind = "AcDbXline" Or kind = "AcDbRay" Or _
       kind = "AcDbViewport" Or kind = "AcDbProxyEntity" Or kind = "AcDbHatch" Then Exit Sub

    ' Spatial cull first so distant drawings never slow down or affect this section's callouts.
    If Not TryGetBBox(ent, lx, ly, hx, hy) Then Exit Sub
    If hx < padMinX Or lx > padMaxX Or hy < padMinY Or ly > padMaxY Then Exit Sub

    If Right$(kind, 9) = "Dimension" Then
        ' Never turn a dimension's empty bbox solid; convert to 4 boundary edges.
        AddBoxEdgesAsSegments obs, obsCount, obsCap, lx, ly, hx, hy
    ElseIf kind = "AcDbLine" Then
        Err.Clear
        sp = ent.StartPoint: ep = ent.EndPoint
        If Err.Number = 0 And IsArray(sp) And IsArray(ep) Then
            AddObs obs, obsCount, obsCap, False, CDbl(sp(0)), CDbl(sp(1)), CDbl(ep(0)), CDbl(ep(1))
        End If
    ElseIf kind = "AcDbPolyline" Or kind = "AcDbLeader" Then
        Err.Clear
        coords = ent.Coordinates
        If Err.Number = 0 And IsArray(coords) Then
            stride = IIf(kind = "AcDbLeader", 3, 2)
            lb = LBound(coords)
            nVerts = (UBound(coords) - lb + 1) \ stride
            If nVerts >= 2 Then
                For idx = 0 To nVerts - 2
                    xA = CDbl(coords(lb + idx * stride))
                    yA = CDbl(coords(lb + idx * stride + 1))
                    xB = CDbl(coords(lb + (idx + 1) * stride))
                    yB = CDbl(coords(lb + (idx + 1) * stride + 1))
                    AddObs obs, obsCount, obsCap, False, xA, yA, xB, yB
                Next idx
                If kind = "AcDbPolyline" And nVerts >= 3 Then
                    Err.Clear
                    isClosed = CBool(ent.Closed)
                    If Err.Number = 0 And isClosed Then
                        xA = CDbl(coords(lb + (nVerts - 1) * stride))
                        yA = CDbl(coords(lb + (nVerts - 1) * stride + 1))
                        xB = CDbl(coords(lb))
                        yB = CDbl(coords(lb + 1))
                        AddObs obs, obsCount, obsCap, False, xA, yA, xB, yB
                    End If
                End If
            End If
        End If
    Else
        AddObs obs, obsCount, obsCap, True, lx, ly, hx, hy
    End If
    Err.Clear
End Sub

Private Sub AddModelDimLineObstacles(ByRef m As CSASectionModel, _
                                     ByRef obs() As CSASecObstacle, ByRef obsCount As Long, _
                                     ByRef obsCap As Long)
    ' Add the exact dimension line stroke (foot1 -> foot2) for every generated dimension.
    Dim i As Long, d As CSASecDim, ax As Double, ay As Double, nx As Double, ny As Double
    Dim span As Double, amt1 As Double, amt2 As Double
    Dim f1x As Double, f1y As Double, f2x As Double, f2y As Double
    For i = 0 To m.dimCount - 1
        d = m.dims(i)
        If d.kind = "H" Then
            ax = 1#: ay = 0#
        ElseIf d.kind = "V" Then
            ax = 0#: ay = 1#
        Else
            span = CSA_Dist2D(CSA_Pt(d.x1, d.y1), CSA_Pt(d.x2, d.y2))
            If span < 0.000001 Then GoTo NextDimObs
            ax = (d.x2 - d.x1) / span: ay = (d.y2 - d.y1) / span
        End If
        nx = -ay: ny = ax
        amt1 = (d.locX - d.x1) * nx + (d.locY - d.y1) * ny
        amt2 = (d.locX - d.x2) * nx + (d.locY - d.y2) * ny
        f1x = d.x1 + amt1 * nx: f1y = d.y1 + amt1 * ny
        f2x = d.x2 + amt2 * nx: f2y = d.y2 + amt2 * ny
        AddObs obs, obsCount, obsCap, False, f1x, f1y, f2x, f2y
NextDimObs:
    Next i
End Sub

Private Sub AddModelPlannedObstacles(ByRef m As CSASectionModel, _
                                     ByRef obs() As CSASecObstacle, ByRef obsCount As Long, _
                                     ByRef obsCap As Long)
    ' Exact port of csar:plan-obstacles: include future bars and dots before placing labels.
    Dim i As Long, k As Long, rad As Double
    For i = 0 To m.polyCount - 1
        If m.polys(i).layerName = CSA_LAYER_REBAR Or m.polys(i).layerName = CSA_LAYER_TIE Then
            For k = 0 To m.polys(i).ptCount - 2
                AddObs obs, obsCount, obsCap, False, _
                       m.polys(i).xs(k), m.polys(i).ys(k), m.polys(i).xs(k + 1), m.polys(i).ys(k + 1)
            Next k
            If m.polys(i).closed And m.polys(i).ptCount >= 3 Then
                k = m.polys(i).ptCount - 1
                AddObs obs, obsCount, obsCap, False, _
                       m.polys(i).xs(k), m.polys(i).ys(k), m.polys(i).xs(0), m.polys(i).ys(0)
            End If
        End If
    Next i
    For i = 0 To m.dotCount - 1
        rad = 1.5 * m.dots(i).trueDiamMm * 0.5
        AddObs obs, obsCount, obsCap, True, _
               m.dots(i).cx - rad, m.dots(i).cy - rad, m.dots(i).cx + rad, m.dots(i).cy + rad
    Next i
End Sub

Private Function BoxHitsObstacle(ByVal lowX As Double, ByVal lowY As Double, _
                                 ByVal highX As Double, ByVal highY As Double, _
                                 ByRef ob As CSASecObstacle, ByVal margin As Double) As Boolean
    ' Exact port of csar:box-hit.
    Dim lx As Double, ly As Double, hx As Double, hy As Double
    Dim a As CSAPt2D, b As CSAPt2D
    Dim c0 As CSAPt2D, c1 As CSAPt2D, c2 As CSAPt2D, c3 As CSAPt2D
    lx = lowX - margin: ly = lowY - margin
    hx = highX + margin: hy = highY + margin
    If ob.isBox Then
        BoxHitsObstacle = (lx <= ob.x2 And hx >= ob.x1 And ly <= ob.y2 And hy >= ob.y1)
        Exit Function
    End If
    If (lx <= ob.x1 And ob.x1 <= hx And ly <= ob.y1 And ob.y1 <= hy) Or _
       (lx <= ob.x2 And ob.x2 <= hx And ly <= ob.y2 And ob.y2 <= hy) Then
        BoxHitsObstacle = True
        Exit Function
    End If
    a = CSA_Pt(ob.x1, ob.y1): b = CSA_Pt(ob.x2, ob.y2)
    c0 = CSA_Pt(lx, ly): c1 = CSA_Pt(hx, ly): c2 = CSA_Pt(hx, hy): c3 = CSA_Pt(lx, hy)
    If CSA_SegIntersect(a, b, c0, c1) Then BoxHitsObstacle = True: Exit Function
    If CSA_SegIntersect(a, b, c1, c2) Then BoxHitsObstacle = True: Exit Function
    If CSA_SegIntersect(a, b, c2, c3) Then BoxHitsObstacle = True: Exit Function
    If CSA_SegIntersect(a, b, c3, c0) Then BoxHitsObstacle = True: Exit Function
End Function

Private Sub FindLabelShift(ByVal lowX As Double, ByVal lowY As Double, _
                           ByVal highX As Double, ByVal highY As Double, _
                           ByVal targetX As Double, ByVal targetY As Double, _
                           ByVal isRight As Boolean, ByRef obs() As CSASecObstacle, _
                           ByVal obsCount As Long, ByRef outDx As Double, ByRef outDy As Double)
    ' Exact port of csar:label-shift (144 candidates) + csar:label-outside-shift fallback.
    Dim cols As Variant, attempt As Long, colVal As Long, rowVal As Long
    Dim vertSign As Double, horizSign As Double, dx As Double, dy As Double
    Dim mLowX As Double, mLowY As Double, mHighX As Double, mHighY As Double
    Dim hit As Boolean, idx As Long

    cols = Array(0, -1, 1, -2, 2, -3, 3, -4, 4)
    vertSign = IIf(lowY > targetY, 1#, -1#)
    horizSign = IIf(isRight, 1#, -1#)

    For attempt = 0 To 143
        colVal = CLng(cols(attempt Mod 9))
        rowVal = attempt \ 9
        dx = horizSign * CDbl(colVal) * COL_GRID_STEP
        dy = vertSign * CDbl(rowVal) * COL_GRID_STEP
        mLowX = lowX + dx: mLowY = lowY + dy
        mHighX = highX + dx: mHighY = highY + dy
        hit = False
        If isRight Then
            If mLowX <= targetX + COL_MARGIN Then hit = True
        Else
            If mHighX >= targetX - COL_MARGIN Then hit = True
        End If
        If Not hit Then
            For idx = 0 To obsCount - 1
                If BoxHitsObstacle(mLowX, mLowY, mHighX, mHighY, obs(idx), COL_MARGIN) Then
                    hit = True
                    Exit For
                End If
            Next idx
        End If
        If Not hit Then
            outDx = dx: outDy = dy
            Exit Sub
        End If
    Next attempt

    ' Guaranteed clear outer row beyond all obstacles overlapping this label's X span.
    LabelOutsideShift lowX, lowY, highX, highY, targetX, isRight, vertSign, obs, obsCount, outDx, outDy
End Sub

Private Sub LabelOutsideShift(ByVal lowX As Double, ByVal lowY As Double, _
                              ByVal highX As Double, ByVal highY As Double, _
                              ByVal targetX As Double, ByVal isRight As Boolean, _
                              ByVal vertSign As Double, ByRef obs() As CSASecObstacle, _
                              ByVal obsCount As Long, ByRef outDx As Double, ByRef outDy As Double)
    ' Exact port of csar:label-outside-shift.
    Dim dx As Double, leftEdge As Double, rightEdge As Double, boundary As Double
    Dim idx As Long, minOX As Double, maxOX As Double, minOY As Double, maxOY As Double
    If isRight Then
        dx = (targetX + 40#) - lowX
        If dx < 0# Then dx = 0#
    Else
        dx = (targetX - 40#) - highX
        If dx > 0# Then dx = 0#
    End If
    leftEdge = lowX + dx: rightEdge = highX + dx
    boundary = IIf(vertSign > 0#, lowY, highY)
    For idx = 0 To obsCount - 1
        minOX = IIf(obs(idx).x1 < obs(idx).x2, obs(idx).x1, obs(idx).x2)
        maxOX = IIf(obs(idx).x1 > obs(idx).x2, obs(idx).x1, obs(idx).x2)
        If (leftEdge - COL_MARGIN) <= maxOX And (rightEdge + COL_MARGIN) >= minOX Then
            minOY = IIf(obs(idx).y1 < obs(idx).y2, obs(idx).y1, obs(idx).y2)
            maxOY = IIf(obs(idx).y1 > obs(idx).y2, obs(idx).y1, obs(idx).y2)
            If vertSign > 0# Then
                If maxOY > boundary Then boundary = maxOY
            Else
                If minOY < boundary Then boundary = minOY
            End If
        End If
    Next idx
    outDx = dx
    If vertSign > 0# Then
        outDy = (boundary + 40#) - lowY
    Else
        outDy = (boundary - 40#) - highY
    End If
End Sub

' =============================================================================
' BLOCK INSERTION & DIMSTYLE RESOLUTION HELPERS
' =============================================================================
Private Function TryGetBBox(ByVal obj As Object, ByRef lx As Double, ByRef ly As Double, _
                            ByRef hx As Double, ByRef hy As Double) As Boolean
    Dim lowArr As Variant, highArr As Variant
    On Error Resume Next
    If obj Is Nothing Then Exit Function
    Err.Clear
    obj.GetBoundingBox lowArr, highArr
    If Err.Number <> 0 Or Not IsArray(lowArr) Or Not IsArray(highArr) Then
        Err.Clear
        Exit Function
    End If
    lx = CDbl(lowArr(0)): ly = CDbl(lowArr(1))
    hx = CDbl(highArr(0)): hy = CDbl(highArr(1))
    If Err.Number = 0 Then TryGetBBox = True
    Err.Clear
End Function

Private Function TryInsertSectionBlock(ByVal space As Object, ByVal blockName As String, _
                                       ByVal layerName As String, ByVal insPt As Variant, _
                                       ByVal blkScale As Double, ByVal tags As Variant, _
                                       ByVal texts As Variant, ByVal appTag As String, _
                                       ByVal created As Collection) As Object
    Dim obj As Object, actualScale As Double, attrs As Variant, att As Variant
    Dim i As Long, key As String
    On Error GoTo FailedInsert
    Set obj = space.InsertBlock(insPt, blockName, blkScale, blkScale, blkScale, 0#)
    actualScale = obj.XScaleFactor
    If actualScale > 0# And Abs(actualScale - blkScale) > 0.000000001 Then
        obj.ScaleEntity insPt, blkScale / actualScale
    End If
    If obj.HasAttributes And IsArray(tags) And IsArray(texts) Then
        attrs = obj.GetAttributes
        For Each att In attrs
            key = CStr(att.TagString)
            For i = LBound(tags) To UBound(tags)
                If StrComp(key, CStr(tags(i)), vbTextCompare) = 0 Then
                    att.TextString = CStr(texts(i - LBound(tags) + LBound(texts)))
                    att.Update
                    Exit For
                End If
            Next i
        Next att
    End If
    obj.Update
    TrackEntity obj, layerName, appTag, created
    Set TryInsertSectionBlock = obj
    Exit Function
FailedInsert:
    On Error Resume Next
    If Not obj Is Nothing Then obj.Delete
    Set TryInsertSectionBlock = Nothing
    Err.Clear
End Function

Private Function ResolveDimTextHeight(ByVal doc As Object, ByVal dimStyleName As String, _
                                      ByVal sampleDim As Object) As Double
    Dim th As Double, sf As Double
    On Error Resume Next
    If Not sampleDim Is Nothing Then
        th = CDbl(sampleDim.TextHeight)
        sf = CDbl(sampleDim.ScaleFactor)
        If th > 0# And sf > 0# Then
            ResolveDimTextHeight = th * sf
            Exit Function
        ElseIf th > 0# Then
            ResolveDimTextHeight = th
            Exit Function
        End If
    End If
    th = CDbl(doc.GetVariable("DIMTXT"))
    sf = CDbl(doc.GetVariable("DIMSCALE"))
    On Error GoTo 0
    If th > 0# And sf > 0# Then
        ResolveDimTextHeight = th * sf
    Else
        ResolveDimTextHeight = 62.5
    End If
End Function

Private Function SecBlockExists(ByVal doc As Object, ByVal blockName As String) As Boolean
    Dim obj As Object
    On Error Resume Next
    Set obj = doc.Blocks.Item(blockName)
    SecBlockExists = Not (obj Is Nothing)
    On Error GoTo 0
End Function

Private Function SecDimStyleExists(ByVal doc As Object, ByVal styleName As String) As Boolean
    Dim obj As Object
    If Len(Trim$(styleName)) = 0 Then Exit Function
    On Error Resume Next
    Set obj = doc.DimStyles.Item(styleName)
    SecDimStyleExists = Not (obj Is Nothing)
    On Error GoTo 0
End Function

' =============================================================================
' DEFPOINTS BOUNDING FRAME (IMAGE 6) & BEAM CROSS-SECTIONS DT1..DT4 (IMAGE 7)
' =============================================================================
Private Sub EnsureDefpointsLayer(ByVal doc As Object)
    Dim lyr As Object
    On Error Resume Next
    Set lyr = doc.Layers.Item("Defpoints")
    If lyr Is Nothing Then
        Err.Clear
        Set lyr = doc.Layers.Add("Defpoints")
    End If
    If Not lyr Is Nothing Then
        lyr.Plottable = False
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function ComputeCollectionBBox(ByVal ents As Collection, _
                                       ByRef outMinX As Double, ByRef outMinY As Double, _
                                       ByRef outMaxX As Double, ByRef outMaxY As Double) As Boolean
    Dim i As Long, ent As Object, lx As Double, ly As Double, hx As Double, hy As Double
    Dim hasAny As Boolean
    hasAny = False
    For i = 1 To ents.Count
        Set ent = ents.Item(i)
        If TryGetBBox(ent, lx, ly, hx, hy) Then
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
    Next i
    ComputeCollectionBBox = hasAny
End Function

Private Sub DrawDefpointsFrame(ByVal space As Object, ByVal doc As Object, _
                               ByVal minX As Double, ByVal minY As Double, _
                               ByVal maxX As Double, ByVal maxY As Double, _
                               ByVal pad As Double, ByVal appTag As String, _
                               ByVal created As Collection)
    Dim coords(0 To 7) As Double, pl As Object
    EnsureDefpointsLayer doc
    coords(0) = minX - pad: coords(1) = minY - pad
    coords(2) = maxX + pad: coords(3) = minY - pad
    coords(4) = maxX + pad: coords(5) = maxY + pad
    coords(6) = minX - pad: coords(7) = maxY + pad
    Set pl = space.AddLightWeightPolyline(coords)
    pl.Closed = True
    TrackEntity pl, "Defpoints", appTag, created
End Sub

Private Function DrawBeamDetailNote(ByVal space As Object, ByVal targetBubbleCx As Double, ByVal shelfY As Double, _
                                    ByVal markText As String, ByVal barSpecText As String, _
                                    ByVal hasBarNote As Boolean, ByVal arialStyle As String, _
                                    ByVal dimTextH As Double, ByVal appTag As String, _
                                    ByVal created As Collection, ByVal beamCreated As Collection) As Double
    ' Inserts CSA_Sohieu-KCthep with text above equator on LEFT of bubble, aligning the
    ' mark bubble circle center to exact X = targetBubbleCx so (1), (5), (2) line up vertically.
    ' Returns the exact X where the horizontal leader meets the left rim of the mark circle.
    Dim margin As Double, noteObj As Object, textAtt As Object
    Dim nLx As Double, nLy As Double, nHx As Double, nHy As Double
    Dim tLx As Double, tLy As Double, tHx As Double, tHy As Double
    Dim rad As Double, origCx As Double, origCy As Double, moveDx As Double, moveDy As Double
    Dim shX As Double, shY As Double, circX As Double, rCirc As Double, specRightX As Double
    Dim circObj As Object, markObj As Object, specObj As Object

    margin = IIf(0.2 * dimTextH > 10#, 0.2 * dimTextH, 10#)
    If hasBarNote Then
        Set noteObj = TryInsertSectionBlock(space, "CSA_Sohieu-KCthep", CSA_LAYER_SYMBOL, _
                                            CSA_Point3D(targetBubbleCx, shelfY, 0#), 1#, _
                                            Array("SH", "DK-KC"), Array(markText, barSpecText), _
                                            appTag, created)
        If Not noteObj Is Nothing Then
            beamCreated.Add noteObj
            Set textAtt = FormatNoteArial(noteObj, barSpecText, arialStyle)
            If TryGetBBox(noteObj, nLx, nLy, nHx, nHy) Then
                rad = (nHy - nLy) * 0.5
                origCy = (nLy + nHy) * 0.5
                origCx = nLx + rad
                If Not textAtt Is Nothing Then
                    If TryGetBBox(textAtt, tLx, tLy, tHx, tHy) Then
                        moveDx = nLx - margin - tHx
                        moveDy = (origCy + margin) - tLy
                        On Error Resume Next
                        textAtt.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(moveDx, moveDy, 0#)
                        textAtt.Update
                        noteObj.Update
                        On Error GoTo 0
                    End If
                End If
                shX = targetBubbleCx - origCx
                shY = shelfY - origCy
                On Error Resume Next
                noteObj.Move CSA_Point3D(0#, 0#, 0#), CSA_Point3D(shX, shY, 0#)
                noteObj.Update
                On Error GoTo 0
                DrawBeamDetailNote = targetBubbleCx - rad
                Exit Function
            End If
        End If
    End If

    ' Clean vector fallback if CSA_Sohieu-KCthep is not defined in the DWG
    rCirc = IIf(0.85 * dimTextH > 45#, 0.85 * dimTextH, 45#)
    circX = targetBubbleCx
    specRightX = circX - rCirc - margin
    Set specObj = DrawSecTextAt(space, specRightX, shelfY + margin, dimTextH, barSpecText, _
                                CSA_LAYER_SYMBOL, False, arialStyle, appTag, created)
    On Error Resume Next
    specObj.Alignment = 2 ' acAlignmentRight
    specObj.TextAlignmentPoint = CSA_Point3D(specRightX, shelfY + margin, 0#)
    Err.Clear
    On Error GoTo 0
    beamCreated.Add specObj
    Set circObj = space.AddCircle(CSA_Point3D(circX, shelfY, 0#), rCirc)
    TrackEntity circObj, CSA_LAYER_SYMBOL, appTag, created
    beamCreated.Add circObj
    Set markObj = DrawSecTextAt(space, circX, shelfY, dimTextH * 0.9, markText, _
                                CSA_LAYER_SYMBOL, False, arialStyle, appTag, created)
    CenterObjectAt markObj, circX, shelfY
    beamCreated.Add markObj
    DrawBeamDetailNote = circX - rCirc
End Function

Private Sub DrawBeamCrossSection(ByVal space As Object, ByVal doc As Object, ByRef bd As CSASecBeamDetail, _
                                 ByVal bx As Double, ByVal by As Double, _
                                 ByVal dimStyleUse As String, ByVal hasDimStyle As Boolean, _
                                 ByVal hasCaoDo As Boolean, ByVal hasBarNote As Boolean, ByVal hasDotBlock As Boolean, _
                                 ByVal arialStyle As String, ByVal dimTextH As Double, ByVal tickSize As Double, _
                                 ByVal appTag As String, ByVal created As Collection)
    ' Draws a standard stair-beam cross-section detail DT1..DT4 (image_7):
    ' - Concrete section [bx, bx+b] x [by, by+h] on 21-CSA-BD
    ' - Rounded stirrup on 19-CSA-Tie + 4 corner bars (2T16 top / 2T16 bot) on 18-CSA-Reinf
    ' - Top/bottom/stirrup callouts (1, 5, 2) vertically aligned at targetBubbleCx
    ' - Width/height dims with extension legs touching concrete beam edges + Cao do + title + Defpoints frame.
    Dim b As Double, h As Double, c As Double, rTie As Double, scMult As Double
    Dim boxCoords(0 To 7) As Double, tieCoords(0 To 15) As Double
    Dim pl As Object, ln As Object, dotRec As CSASecDot, dimRec As CSASecDim, dObj As Object
    Dim dX1 As Double, dX2 As Double, dYBot As Double, dYTop As Double
    Dim topShelfY As Double, midShelfY As Double, botShelfY As Double, targetBubbleCx As Double, farX As Double
    Dim p0 As CSAPt2D, p1 As CSAPt2D, p2 As CSAPt2D, ldr As Object
    Dim blkObj As Object, mtxt As Object, titleStr As String, scaleStr As String, mtxtStr As String
    Dim bCm As Long, hCm As Long, beamCreated As Collection
    Dim fMinX As Double, fMinY As Double, fMaxX As Double, fMaxY As Double

    b = bd.widthMm: h = bd.heightMm: c = bd.coverMm
    If b < 50# Or h < 50# Then Exit Sub
    If c < 15# Then c = 25#
    If 2# * c >= b - 24# Then c = (b - 24#) * 0.5
    If 2# * c >= h - 24# Then c = (h - 24#) * 0.5
    scMult = CSA_ParseScaleDenom(bd.scaleText) / 25#
    If scMult < 0.5 Then scMult = 1#
    ' Fillet radius rTie = 18 mm wraps concentrically around CHAM THEP @ 0.85 scale (dot R ~ 12.5 mm + tie clearance)
    rTie = 18#
    If rTie > (b - 2# * c) * 0.35 Then rTie = (b - 2# * c) * 0.35
    If rTie > (h - 2# * c) * 0.35 Then rTie = (h - 2# * c) * 0.35
    If rTie < 6# Then rTie = 6#
    Set beamCreated = New Collection

    ' 1. Concrete rectangle on 21-CSA-BD
    boxCoords(0) = bx: boxCoords(1) = by
    boxCoords(2) = bx + b: boxCoords(3) = by
    boxCoords(4) = bx + b: boxCoords(5) = by + h
    boxCoords(6) = bx: boxCoords(7) = by + h
    Set pl = space.AddLightWeightPolyline(boxCoords)
    pl.Closed = True
    TrackEntity pl, CSA_LAYER_CONCRETE, appTag, created
    beamCreated.Add pl

    ' 2. Rounded stirrup on 19-CSA-Tie (8-vertex CCW with concentric quarter-circle bulges around 0.85 dots)
    tieCoords(0) = bx + c + rTie: tieCoords(1) = by + c
    tieCoords(2) = bx + b - c - rTie: tieCoords(3) = by + c
    tieCoords(4) = bx + b - c: tieCoords(5) = by + c + rTie
    tieCoords(6) = bx + b - c: tieCoords(7) = by + h - c - rTie
    tieCoords(8) = bx + b - c - rTie: tieCoords(9) = by + h - c
    tieCoords(10) = bx + c + rTie: tieCoords(11) = by + h - c
    tieCoords(12) = bx + c: tieCoords(13) = by + h - c - rTie
    tieCoords(14) = bx + c: tieCoords(15) = by + c + rTie
    Set pl = space.AddLightWeightPolyline(tieCoords)
    pl.Closed = True
    pl.SetBulge 1, 0.414213562373095
    pl.SetBulge 3, 0.414213562373095
    pl.SetBulge 5, 0.414213562373095
    pl.SetBulge 7, 0.414213562373095
    TrackEntity pl, CSA_LAYER_TIE, appTag, created
    beamCreated.Add pl

    ' 3. 4 corner longitudinal bars (2T16 top + 2T16 bottom) using CHAM THEP @ 0.85 scale centered at fillet arcs
    dX1 = bx + c + rTie: dX2 = bx + b - c - rTie
    dYBot = by + c + rTie: dYTop = by + h - c - rTie
    dotRec.trueDiamMm = 16#: dotRec.layerName = CSA_LAYER_REBAR
    dotRec.cx = dX1: dotRec.cy = dYBot: DrawSolidRebarDot space, dotRec, CSA_LAYER_REBAR, hasDotBlock, appTag, created, CSA_BEAM_DOT_BLOCK_SCALE
    dotRec.cx = dX2: dotRec.cy = dYBot: DrawSolidRebarDot space, dotRec, CSA_LAYER_REBAR, hasDotBlock, appTag, created, CSA_BEAM_DOT_BLOCK_SCALE
    dotRec.cx = dX2: dotRec.cy = dYTop: DrawSolidRebarDot space, dotRec, CSA_LAYER_REBAR, hasDotBlock, appTag, created, CSA_BEAM_DOT_BLOCK_SCALE
    dotRec.cx = dX1: dotRec.cy = dYTop: DrawSolidRebarDot space, dotRec, CSA_LAYER_REBAR, hasDotBlock, appTag, created, CSA_BEAM_DOT_BLOCK_SCALE

    ' 4. Rebar callouts on RIGHT side: (1) Top 2T16, (5) Stirrup T8-100, (2) Bottom 2T16
    '    All 3 mark bubbles vertically aligned at exact X = targetBubbleCx.
    targetBubbleCx = bx + b + 480# * scMult
    topShelfY = by + h + 130#
    midShelfY = by + h * 0.5
    botShelfY = by - 130#

    ' Top bars (1)
    farX = DrawBeamDetailNote(space, targetBubbleCx, topShelfY, "1", bd.topBarSpec, hasBarNote, arialStyle, dimTextH, appTag, created, beamCreated)
    Set ln = space.AddLine(CSA_Point3D(dX1, dYTop, 0#), CSA_Point3D(dX1, topShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln
    Set ln = space.AddLine(CSA_Point3D(dX2, dYTop, 0#), CSA_Point3D(dX2, topShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln
    Set ln = space.AddLine(CSA_Point3D(dX1, topShelfY, 0#), CSA_Point3D(farX, topShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln

    ' Stirrup (5) - pure horizontal 2-point leader with Architectural tick on right stirrup leg
    farX = DrawBeamDetailNote(space, targetBubbleCx, midShelfY, "5", bd.tieSpec, hasBarNote, arialStyle, dimTextH, appTag, created, beamCreated)
    p0 = CSA_Pt(bx + b - c, midShelfY): p1 = p0: p2 = CSA_Pt(farX, midShelfY)
    Set ldr = TryAddCalloutLeader(space, p0, p1, p2, False, CSA_LAYER_DIM, dimStyleUse, hasDimStyle, tickSize, appTag, created)
    If Not ldr Is Nothing Then
        beamCreated.Add ldr
    Else
        Set ln = space.AddLine(CSA_Point3D(p0.X, p0.Y, 0#), CSA_Point3D(p2.X, p2.Y, 0#))
        TrackEntity ln, CSA_LAYER_DIM, appTag, created
        beamCreated.Add ln
    End If

    ' Bottom bars (2)
    farX = DrawBeamDetailNote(space, targetBubbleCx, botShelfY, "2", bd.botBarSpec, hasBarNote, arialStyle, dimTextH, appTag, created, beamCreated)
    Set ln = space.AddLine(CSA_Point3D(dX1, dYBot, 0#), CSA_Point3D(dX1, botShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln
    Set ln = space.AddLine(CSA_Point3D(dX2, dYBot, 0#), CSA_Point3D(dX2, botShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln
    Set ln = space.AddLine(CSA_Point3D(dX1, botShelfY, 0#), CSA_Point3D(farX, botShelfY, 0#)): TrackEntity ln, CSA_LAYER_DIM, appTag, created: beamCreated.Add ln

    ' 5. Width & Height dimensions with extension legs touching concrete beam edges
    dimRec.specName = bd.nameText & "_w": dimRec.kind = "H"
    dimRec.x1 = bx: dimRec.y1 = by + h: dimRec.x2 = bx + b: dimRec.y2 = by + h
    dimRec.locX = bx + b * 0.5: dimRec.locY = by + h + 260#: dimRec.overrideText = "": dimRec.layerName = CSA_LAYER_DIM
    Set dObj = DrawSecDim(space, dimRec, CSA_LAYER_DIM, dimStyleUse, hasDimStyle, appTag, created)
    If Not dObj Is Nothing Then
        On Error Resume Next
        dObj.ExtLine1Suppress = False
        dObj.ExtLine2Suppress = False
        dObj.ExtensionLineOffset = 0#
        dObj.Update
        Err.Clear
        On Error GoTo 0
        beamCreated.Add dObj
    End If

    dimRec.specName = bd.nameText & "_h": dimRec.kind = "V"
    dimRec.x1 = bx: dimRec.y1 = by: dimRec.x2 = bx: dimRec.y2 = by + h
    dimRec.locX = bx - 220#: dimRec.locY = by + h * 0.5: dimRec.overrideText = "": dimRec.layerName = CSA_LAYER_DIM
    Set dObj = DrawSecDim(space, dimRec, CSA_LAYER_DIM, dimStyleUse, hasDimStyle, appTag, created)
    If Not dObj Is Nothing Then
        On Error Resume Next
        dObj.ExtLine1Suppress = False
        dObj.ExtLine2Suppress = False
        dObj.ExtensionLineOffset = 0#
        dObj.Update
        Err.Clear
        On Error GoTo 0
        beamCreated.Add dObj
    End If

    ' 6. Top-left elevation mark (Cao do)
    If hasCaoDo Then
        Set blkObj = TryInsertSectionBlock(space, "Cao do", CSA_LAYER_LEVEL, CSA_Point3D(bx - 120#, by + h, 0#), _
                                           0.25, Array("%%P0.000"), Array(CSA_FormatElevation(bd.topElevM)), appTag, created)
        If Not blkObj Is Nothing Then beamCreated.Add blkObj
    End If

    ' 7. Underlined MText title DT1(20x40) + RED scale line at exact printed rebar height (2.5 * scaleDenom mm)
    bCm = CLng(Round(b / 10#, 0))
    hCm = CLng(Round(h / 10#, 0))
    titleStr = bd.nameText & "(" & CStr(bCm) & "x" & CStr(hCm) & ")"
    scaleStr = CSA_Tr("CAD_SCALE_PREFIX") & bd.scaleText
    mtxtStr = CSA_BuildTitleScaleMText(titleStr, scaleStr, bd.scaleText)
    Set mtxt = space.AddMText(CSA_Point3D(bx + b * 0.5 + 160#, by - 360#, 0#), 0#, mtxtStr)
    On Error Resume Next
    mtxt.AttachmentPoint = 2 ' acAttachmentPointTopCenter
    mtxt.InsertionPoint = CSA_Point3D(bx + b * 0.5 + 160#, by - 360#, 0#)
    mtxt.Height = 125# * scMult
    If Len(arialStyle) > 0 Then mtxt.StyleName = arialStyle
    Err.Clear
    On Error GoTo 0
    TrackEntity mtxt, CSA_LAYER_TEXT, appTag, created
    mtxt.Update
    beamCreated.Add mtxt

    ' 8. Surrounding Defpoints frame around this beam cross-section detail
    If ComputeCollectionBBox(beamCreated, fMinX, fMinY, fMaxX, fMaxY) Then
        DrawDefpointsFrame space, doc, fMinX, fMinY, fMaxX, fMaxY, 180#, appTag, created
    End If
End Sub
