Attribute VB_Name = "modCSAStairSectionGeom"
Option Explicit

' Complete pure-geometry Section Concrete Details & Rebar v5.6 engine.
' Zero ActiveX dependency; 1:1 parity with CSA_StairConcreteDetails.lsp and
' CSA_StairRebar.lsp (v5.6) for the 24-point Excel contract, plus full
' parametric single/two/three-flight structural section detailing.

Public Type CSABeamBox
    exists As Boolean
    leftX As Double
    rightX As Double
    bottomY As Double
    slabY As Double
End Type

Public Type CSANeckBox
    leftX As Double
    bottomY As Double
    rightX As Double
    topY As Double
End Type

Public Type CSASecPoly
    xs(0 To 127) As Double
    ys(0 To 127) As Double
    bulges(0 To 127) As Double
    ptCount As Long
    closed As Boolean
    layerName As String
End Type

Public Type CSASecLine
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    layerName As String
End Type

Public Type CSASecDot
    cx As Double
    cy As Double
    trueDiamMm As Double
    layerName As String
End Type

Public Type CSASecDim
    specName As String
    kind As String          ' "H", "V", "A"
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    locX As Double
    locY As Double
    overrideText As String
    layerName As String
End Type

Public Type CSASecLevel
    xLeft As Double
    xRight As Double
    y As Double
    elevText As String
    guideLayer As String
    blockLayer As String
End Type

Public Type CSASecCallout
    targetX As Double
    targetY As Double
    shelfX As Double
    shelfY As Double
    markText As String
    barSpecText As String
    isDot As Boolean
    isRight As Boolean
    layerName As String
End Type

Public Type CSASecText
    x As Double
    y As Double
    height As Double
    caption As String
    layerName As String
    centered As Boolean
End Type

Public Type CSASecCaption
    enabled As Boolean
    minX As Double
    maxX As Double
    minY As Double
    titleText As String
    sectionMark As String
    titleHeight As Double
    dimGap As Double
    showSymbol As Boolean
End Type

Public Type CSASectionModel
    polys() As CSASecPoly
    polyCount As Long
    lines() As CSASecLine
    lineCount As Long
    dots() As CSASecDot
    dotCount As Long
    dims() As CSASecDim
    dimCount As Long
    levels() As CSASecLevel
    levelCount As Long
    callouts() As CSASecCallout
    calloutCount As Long
    texts() As CSASecText
    textCount As Long
    caption As CSASecCaption
    minX As Double
    minY As Double
    maxX As Double
    maxY As Double
End Type

Private Const COS_30 As Double = 0.866025403784439
Private Const SIN_30 As Double = 0.5
Private Const QUARTER_BULGE As Double = 0.414213562373095
Private Const FOOT_LIMIT As Double = 200#

' =============================================================================
' PUBLIC ENTRY POINTS & PREFLIGHT VALIDATION (1:1 WITH LISP v5.6)
' =============================================================================

Public Function CSA_SupportLabel(ByRef v As CSAStairInput) As String
    Dim raw(0 To 23) As CSAPt2D, lowB As CSABeamBox, upB As CSABeamBox
    If Not v.HasExcelCoords Or v.ExcelPointCount <> 24 Then
        CSA_SupportLabel = "Beam supports: Parametric mode"
        Exit Function
    End If
    LoadRawPts v, 0#, 0#, raw
    lowB = SupportBeam(raw, False)
    upB = SupportBeam(raw, True)
    If lowB.exists And upB.exists Then
        CSA_SupportLabel = "Beam supports (Excel): Lower + Upper"
    ElseIf lowB.exists Then
        CSA_SupportLabel = "Beam supports (Excel): Lower only"
    ElseIf upB.exists Then
        CSA_SupportLabel = "Beam supports (Excel): Upper only"
    Else
        CSA_SupportLabel = "Beam supports (Excel): None"
    End If
End Function

Public Function CSA_ValidateConcreteDetails(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Exact 1:1 port of csad:detail-error.
    Dim raw(0 To 23) As CSAPt2D, p As CSAPt2D, q As CSAPt2D
    Dim actual(0 To 7) As Double, expected(0 To 7) As Double, i As Long
    issue = ""
    If Not v.HasExcelCoords Or v.ExcelPointCount <> 24 Then
        issue = "Reload Excel: concrete details require the 24-row coordinate contract and 8 parameters."
        Exit Function
    End If
    expected(0) = v.ExcelH19: expected(1) = v.ExcelZ19: expected(2) = v.ExcelBA19
    expected(3) = v.ExcelD31: expected(4) = v.ExcelD33: expected(5) = v.ExcelBU21
    expected(6) = v.ExcelBU22: expected(7) = v.ExcelAO27
    For i = 0 To 7
        If expected(i) < 0# Then
            issue = "Invalid concrete parameter in H19/Z19/BA19/D31/D33/BU21/BU22/AO27."
            Exit Function
        End If
    Next i
    LoadRawPts v, 0#, 0#, raw
    p = CSA_Mid2D(raw(2), raw(3))
    If Not CSA_ProjectPt(p, raw(13), raw(14), q) Or v.ExcelAO27 <= 0# Or _
       Not CSA_IsParallel(raw(2), raw(3), raw(13), raw(14)) Then
        issue = "Inclined slab thickness/underside geometry is invalid."
        Exit Function
    End If
    actual(0) = raw(1).X - raw(0).X
    actual(1) = raw(3).X - raw(1).X
    actual(2) = raw(5).X - raw(3).X
    actual(3) = raw(0).Y - raw(20).Y
    actual(4) = raw(20).Y - raw(22).Y
    actual(5) = raw(4).Y - raw(8).Y
    actual(6) = raw(8).Y - raw(6).Y
    actual(7) = CSA_Dist2D(p, q)
    For i = 0 To 7
        If Abs(actual(i) - expected(i)) > 0.5 Then
            issue = "Concrete parameters do not match coordinates. Recalculate Excel and reload; no dimensions were guessed."
            Exit Function
        End If
    Next i
    CSA_ValidateConcreteDetails = True
End Function

Public Function CSA_ValidateStepOptions(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Exact 1:1 port of csad:steps-error.
    issue = ""
    If Not v.HasExcelCoords Or v.ExcelPointCount <> 24 Then
        issue = "Reload Excel for U28/AI23/AV21 step parameters."
        Exit Function
    End If
    If v.ExcelLowerSteps < 0 Or v.ExcelFlightSteps <= 0 Or v.ExcelRiserInput <= 0# Then
        issue = "Step counts must be integers (U28 >= 0, AI23 > 0) and AV21 must be positive."
        Exit Function
    End If
    CSA_ValidateStepOptions = True
End Function

Public Function CSA_ValidateRebarPreflight(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Exact 1:1 port of csar:error (never shortens anchors to force a fit).
    Dim raw(0 To 23) As CSAPt2D, rawPath As CSAPath2D, poly As CSAPath2D
    Dim fBotD As Double, fBotSp As Double, fTopD As Double, fTopSp As Double
    Dim lLowD As Double, lLowSp As Double, lUpD As Double, lUpSp As Double
    Dim distD As Double, distSp As Double, tmpClean As String
    Dim cover As Double, ancMult As Double, layers As Long
    Dim layerIdx As Long, isTop As Boolean, sideIdx As Long, isUpper As Boolean
    Dim barD As Double, ancLen As Double, lPath As CSAPath2D, okPath As Boolean
    Dim axBot As CSASeg2D, axTop As CSASeg2D, pBot As CSAPath2D, pTop As CSAPath2D
    Dim dispD As Double, dotRad As Double, dLine As CSASeg2D, dLineOther As CSASeg2D
    Dim pLine As CSAPath2D, pLineOther As CSAPath2D, span As Double
    Dim regNames As Variant, rIdx As Long, regEnabled As Boolean
    Dim tBar As CSAPt2D, tDot As CSAPt2D

    issue = ""
    If Not CSA_ValidateConcreteDetails(v, issue) Then Exit Function
    LoadRawPts v, 0#, 0#, raw
    If raw(3).Y - raw(2).Y <= 0.000001 Then
        issue = "Crossed joints require a positive inclined rise between STT 3 and 4."
        Exit Function
    End If

    cover = v.CoverMm: ancMult = v.AnchorFactor: layers = v.RebarLayers
    If cover <= 0# Or v.FlightWidthMm <= 0# Or v.LandingWidthMm <= 0# Or _
       v.StartBarMark <= 0 Or v.MemberCount <= 0 Then
        issue = "Cover, widths, first mark and member count must be positive."
        Exit Function
    End If
    If ancMult <= 0# Then
        issue = "BJ38 anchor multiplier must be a positive number (for example 30 for 30d)."
        Exit Function
    End If
    If layers <> 1 And layers <> 2 Then
        issue = "BJ37 must specify 1 or 2 reinforcement layers."
        Exit Function
    End If
    If Not CSA_ParseBar(v.LowerLandingBar, lLowD, lLowSp, tmpClean) Or _
       Not CSA_ParseBar(v.UpperLandingBar, lUpD, lUpSp, tmpClean) Or _
       Not CSA_ParseBar(v.FlightBotBar, fBotD, fBotSp, tmpClean) Or _
       Not CSA_ParseBar(v.FlightTopBar, fTopD, fTopSp, tmpClean) Or _
       Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then
        issue = "Use diameter/spacing such as 12a150 in BJ32:BJ36."
        Exit Function
    End If

    BuildRawPath raw, rawPath
    CSA_CleanPath rawPath, poly

    ' 1. Flight anchorage fit checks (never shorten anchors)
    For layerIdx = 0 To layers - 1
        isTop = (layerIdx = 1)
        barD = IIf(isTop, fTopD, fBotD)
        ancLen = ancMult * barD
        issue = FlightFitError(raw, poly, cover, barD, ancLen, isTop)
        If Len(issue) > 0 Then Exit Function
    Next layerIdx

    ' 2. Flight 2-layer body axis overlap check
    If layers = 2 Then
        axBot = FlightAxis(raw, cover, False)
        axTop = FlightAxis(raw, cover, True)
        SegToPath axBot, pBot: SegToPath axTop, pTop
        If CSA_PathDistance(pBot, pTop) < (fBotD + fTopD) * 0.5 Then
            issue = "Top and bottom flight body axes overlap. Check cover, diameters and support dimensions."
            Exit Function
        End If
    End If

    ' 3. Landing bars fit & overlap checks
    For sideIdx = 0 To 1
        isUpper = (sideIdx = 1)
        If IIf(isUpper, v.HasUpperLandingBars, v.HasLowerLandingBars) Then
            barD = IIf(isUpper, lUpD, lLowD)
            ancLen = ancMult * barD
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                okPath = BuildLandingPath(raw, poly, cover, barD, ancLen, isUpper, isTop, lPath)
                If Not okPath Or CSA_PathClearance(lPath, poly) < (cover - 0.01) Then
                    issue = IIf(isUpper, "Upper", "Lower") & " Landing " & _
                            IIf(isTop, "top", "bottom") & ": BJ38 x d = " & _
                            Replace(Format$(ancLen, "0.0"), ",", ".") & _
                            " mm plus 2d hook does not fit concrete/cover. Length was not shortened."
                    Exit Function
                End If
            Next layerIdx
            If layers = 2 Then
                axBot = LandingLine(raw, cover, isUpper, False)
                axTop = LandingLine(raw, cover, isUpper, True)
                SegToPath axBot, pBot: SegToPath axTop, pTop
                If CSA_PathDistance(pBot, pTop) < barD Then
                    issue = "Landing reinforcement layers overlap; check cover and diameter."
                    Exit Function
                End If
            End If
        End If
    Next sideIdx

    ' 4. Transverse distribution lines clearance, dot count <= 2000, and top/bottom overlap
    dispD = 1.5 * distD
    dotRad = cover + dispD * 0.5
    regNames = Array("FLIGHT", "LOWER", "UPPER")
    For rIdx = 0 To 2
        If rIdx = 0 Then
            regEnabled = True
        ElseIf rIdx = 1 Then
            regEnabled = v.HasLowerLandingDots
        Else
            regEnabled = v.HasUpperLandingDots
        End If
        If regEnabled Then
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                dLine = RegionDistLine(raw, cover, distD, CStr(regNames(rIdx)), isTop)
                span = CSA_Dist2D(dLine.A, dLine.B)
                SegToPath dLine, pLine
                If span <= 0.001 Or (span / distSp) > 2000# Or _
                   CSA_PathClearance(pLine, poly) < (dotRad - 0.01) Then
                    issue = "Transverse bars do not fit cover, or exceed 2000 dots per region/layer. Check BJ36 and slab geometry."
                    Exit Function
                End If
            Next layerIdx
            If layers = 2 Then
                dLine = RegionDistLine(raw, cover, distD, CStr(regNames(rIdx)), False)
                dLineOther = RegionDistLine(raw, cover, distD, CStr(regNames(rIdx)), True)
                SegToPath dLine, pLine: SegToPath dLineOther, pLineOther
                If CSA_PathDistance(pLine, pLineOther) < dispD Then
                    issue = "Top/bottom transverse bars overlap; check cover, diameters and slab thickness."
                    Exit Function
                End If
            End If
        End If
    Next rIdx

    ' 5. Unsupported neck tie & 4d8 fit check
    issue = NeckError(raw, poly, cover)
    If Len(issue) > 0 Then Exit Function

    ' 6. Callout paired targets check (50 mm horizontal separation on real bar & dot)
    For rIdx = 0 To 2
        If rIdx = 0 Then
            regEnabled = True
        ElseIf rIdx = 1 Then
            regEnabled = (v.HasLowerLandingBars Or v.HasLowerLandingDots)
        Else
            regEnabled = (v.HasUpperLandingBars Or v.HasUpperLandingDots)
        End If
        If regEnabled Then
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                If Not FindCalloutTargets(raw, poly, v, CStr(regNames(rIdx)), isTop, tBar, tDot) Then
                    issue = "Cannot place leader targets 50 mm apart on the bar and a real dot in " & _
                            CStr(regNames(rIdx)) & ". Check the region length and spacing."
                    Exit Function
                End If
            Next layerIdx
        End If
    Next rIdx

    CSA_ValidateRebarPreflight = True
End Function

Public Function CSA_ValidateSectionPreflight(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    Dim raw(0 To 23) As CSAPt2D, rawPath As CSAPath2D, cleanPath As CSAPath2D
    Dim i As Long, maxY As Double, firstY As Double
    issue = ""
    If v.TitleHeightMm <= 0# Or v.DimSpacingMm <= 0# Then
        issue = "Title height and dimension spacing must be positive numbers."
        Exit Function
    End If
    If v.PreviewRebar Then
        If v.DotBlankSizeMm <= 0# Or v.TickSizeMm <= 0# Then
            issue = "Dot blank and Tick sizes must be positive model-space millimetres."
            Exit Function
        End If
        If UCase$(Trim$(v.BarSymbol)) <> "%%C" And UCase$(Trim$(v.BarSymbol)) <> "T" Then
            issue = "Select a rebar symbol: %%C or T."
            Exit Function
        End If
    End If
    If v.TopElevation <= v.BottomElevation Then
        issue = "Enter valid elevations with top above bottom."
        Exit Function
    End If

    If v.HasExcelCoords And v.ExcelPointCount = 24 Then
        LoadRawPts v, 0#, 0#, raw
        BuildRawPath raw, rawPath
        CSA_CleanPath rawPath, cleanPath
        firstY = cleanPath.pts(0).Y: maxY = firstY
        For i = 0 To cleanPath.count - 1
            If cleanPath.pts(i).Y > maxY Then maxY = cleanPath.pts(i).Y
        Next i
        If Abs(1000# * (v.TopElevation - v.BottomElevation) - (maxY - firstY)) > 0.5 Then
            issue = "Elevation difference must match the loaded section height (within 0.5 mm)."
            Exit Function
        End If
        If v.DrawDimensions And v.DrawConcreteDetails Then
            If Not CSA_ValidateConcreteDetails(v, issue) Then Exit Function
        End If
        If v.DrawDimensions And v.DrawStepCounts Then
            If Not CSA_ValidateStepOptions(v, issue) Then Exit Function
        End If
        If v.PreviewRebar Then
            If Not CSA_ValidateRebarPreflight(v, issue) Then Exit Function
        End If
        CSA_ValidateSectionPreflight = True
    Else
        CSA_ValidateSectionPreflight = CSA_ValidateInput(v, issue)
    End If
End Function

Public Sub CSA_BuildSectionModel(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    ResetSecModel m
    If v.HasExcelCoords And v.ExcelPointCount = 24 Then
        BuildExcel24Section v, m
    ElseIf v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
        BuildParametricSingleSection v, m
    Else
        BuildParametricFoldedSection v, m
    End If
End Sub

' =============================================================================
' MODE A: EXACT 1:1 PORT OF LISP v5.6 24-POINT EXCEL SECTION
' =============================================================================
Private Sub BuildExcel24Section(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    Dim raw(0 To 23) As CSAPt2D, rawPath As CSAPath2D, cleanPoly As CSAPath2D
    Dim i As Long, minX As Double, maxX As Double, minY As Double, maxY As Double
    Dim gap As Double, titleH As Double, symMark As String
    Dim runSpan As Double, stepText As String
    Dim cover As Double, ancMult As Double, layers As Long, markNo As Long
    Dim fBotD As Double, fBotSp As Double, fTopD As Double, fTopSp As Double
    Dim lLowD As Double, lLowSp As Double, lUpD As Double, lUpSp As Double
    Dim distD As Double, distSp As Double, tmpClean As String
    Dim layerIdx As Long, isTop As Boolean, sideIdx As Long, isUpper As Boolean
    Dim barD As Double, barSpec As String, path2 As CSAPath2D, okPath As Boolean
    Dim tBar As CSAPt2D, tDot As CSAPt2D, shelfPt As CSAPt2D, regName As String
    Dim regNames As Variant, rIdx As Long, regEnabled As Boolean
    Dim dLine As CSASeg2D, dotsPath As CSAPath2D, k As Long
    Dim nBox As CSANeckBox, rBox As CSAPath2D, nDots(0 To 3) As CSAPt2D
    Dim nTarget As CSAPt2D, nShelf As CSAPt2D, draftText As String

    LoadRawPts v, v.InsertX, v.InsertY, raw
    BuildRawPath raw, rawPath
    CSA_CleanPath rawPath, cleanPoly

    minX = cleanPoly.pts(0).X: maxX = minX
    minY = cleanPoly.pts(0).Y: maxY = minY
    For i = 0 To cleanPoly.count - 1
        If cleanPoly.pts(i).X < minX Then minX = cleanPoly.pts(i).X
        If cleanPoly.pts(i).X > maxX Then maxX = cleanPoly.pts(i).X
        If cleanPoly.pts(i).Y < minY Then minY = cleanPoly.pts(i).Y
        If cleanPoly.pts(i).Y > maxY Then maxY = cleanPoly.pts(i).Y
    Next i
    m.minX = minX: m.minY = minY: m.maxX = maxX: m.maxY = maxY

    gap = IIf(v.DimSpacingMm > 0#, v.DimSpacingMm, 400#)
    titleH = IIf(v.TitleHeightMm > 0#, v.TitleHeightMm, 200#)
    symMark = Trim$(v.SectionMark)
    If Len(symMark) = 0 Then symMark = "1-1"

    ' 1. Closed concrete outline on 21-CSA-BD
    AddPathPoly m, cleanPoly, CSA_LAYER_CONCRETE, True

    ' 2. Centered Title + MAT CAT + Daucat block (csad:caption)
    m.caption.enabled = True
    m.caption.minX = minX: m.caption.maxX = maxX: m.caption.minY = minY
    m.caption.titleText = Trim$(v.StairName)
    m.caption.sectionMark = symMark
    m.caption.titleHeight = titleH
    m.caption.dimGap = gap
    m.caption.showSymbol = v.DrawSectionSymbol

    ' 3. Dimensions (Overall width + 15 Concrete detail dims + step count text)
    If v.DrawDimensions Then
        If v.DrawOverallWidth Then
            AddSecDim m, "overall_width", "H", minX, minY, maxX, minY, _
                      (minX + maxX) * 0.5, minY - 2# * gap, ""
        End If
        stepText = ""
        If v.DrawStepCounts And v.ExcelFlightSteps > 0 Then
            runSpan = raw(3).X - raw(1).X
            stepText = CStr(v.ExcelFlightSteps) & " x " & _
                       Replace(Format$(runSpan / CDbl(v.ExcelFlightSteps), "0.00"), ",", ".") & " = <>"
        End If
        If v.DrawConcreteDetails Then
            AddExcel15DetailDims m, raw, minX, maxX, minY, maxY, gap, stepText
        ElseIf v.DrawStepCounts And Len(stepText) > 0 Then
            AddSecDim m, "flight_run", "H", raw(1).X, raw(1).Y, raw(3).X, raw(3).Y, _
                      minX, maxY + 775#, stepText
        End If
    End If

    ' 4. Elevation horizontal guides (01-CSA-Grid) + Cao do blocks (11-CSA-Cao Do, scale 0.25)
    If v.DrawElevations Then
        AddLevelGuide m, raw(0).X - 500#, raw(5).X + 500#, raw(0).Y, v.BottomElevation
        AddLevelGuide m, raw(0).X - 500#, raw(5).X + 500#, raw(4).Y, v.TopElevation
    End If

    ' 5. Complete v5.6 Rebar detailing (exact 1:1 port of csar:render)
    If v.PreviewRebar Then
        cover = v.CoverMm
        ancMult = v.AnchorFactor
        layers = IIf(v.RebarLayers = 1, 1, 2)
        markNo = IIf(v.StartBarMark > 0, v.StartBarMark, 1)
        CSA_ParseBar v.FlightBotBar, fBotD, fBotSp, tmpClean
        CSA_ParseBar v.FlightTopBar, fTopD, fTopSp, tmpClean
        CSA_ParseBar v.LowerLandingBar, lLowD, lLowSp, tmpClean
        CSA_ParseBar v.UpperLandingBar, lUpD, lUpSp, tmpClean
        CSA_ParseBar v.DistBar, distD, distSp, tmpClean

        ' 5a. Flight longitudinal bars (bottom first, then top if 2 layers)
        For layerIdx = 0 To layers - 1
            isTop = (layerIdx = 1)
            barD = IIf(isTop, fTopD, fBotD)
            barSpec = IIf(isTop, v.FlightTopBar, v.FlightBotBar)
            If BuildMainPath(raw, cleanPoly, cover, barD, ancMult * barD, isTop, path2) Then
                AddPathPoly m, path2, CSA_LAYER_REBAR, False
                If FindCalloutTargets(raw, cleanPoly, v, "FLIGHT", isTop, tBar, tDot) Then
                    shelfPt = CalcNotePosition(tBar, tDot, isTop, False, Not isTop)
                    AddCallout m, tBar.X, tBar.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                               CSA_FormatBarNotation(barSpec, v.BarSymbol), False, Not isTop
                End If
                markNo = markNo + 1
            End If
        Next layerIdx

        ' 5b. Landing longitudinal bars (LOWER then UPPER; bottom then top)
        For sideIdx = 0 To 1
            isUpper = (sideIdx = 1)
            If IIf(isUpper, v.HasUpperLandingBars, v.HasLowerLandingBars) Then
                barD = IIf(isUpper, lUpD, lLowD)
                barSpec = IIf(isUpper, v.UpperLandingBar, v.LowerLandingBar)
                regName = IIf(isUpper, "UPPER", "LOWER")
                For layerIdx = 0 To layers - 1
                    isTop = (layerIdx = 1)
                    okPath = BuildLandingPath(raw, cleanPoly, cover, barD, ancMult * barD, isUpper, isTop, path2)
                    If okPath Then
                        AddPathPoly m, path2, CSA_LAYER_REBAR, False
                        If FindCalloutTargets(raw, cleanPoly, v, regName, isTop, tBar, tDot) Then
                            shelfPt = CalcNotePosition(tBar, tDot, isTop, False, Not isTop)
                            AddCallout m, tBar.X, tBar.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                                       CSA_FormatBarNotation(barSpec, v.BarSymbol), False, Not isTop
                        End If
                        markNo = markNo + 1
                    End If
                Next layerIdx
            End If
        Next sideIdx

        ' 5c. Transverse distribution dots (1.5x display diameter, exact csar:stations)
        '     Order matches csar:distribution-specs: for each layer (bot, top) -> FLIGHT, LOWER, UPPER
        regNames = Array("FLIGHT", "LOWER", "UPPER")
        For layerIdx = 0 To layers - 1
            isTop = (layerIdx = 1)
            For rIdx = 0 To 2
                regName = CStr(regNames(rIdx))
                If rIdx = 0 Then
                    regEnabled = True
                ElseIf rIdx = 1 Then
                    regEnabled = v.HasLowerLandingDots
                Else
                    regEnabled = v.HasUpperLandingDots
                End If
                If regEnabled Then
                    dLine = RegionDistLine(raw, cover, distD, regName, isTop)
                    BuildStations dLine.A, dLine.B, distSp, dotsPath
                    For k = 0 To dotsPath.count - 1
                        AddSecDot m, dotsPath.pts(k).X, dotsPath.pts(k).Y, distD, CSA_LAYER_REBAR
                    Next k
                    If FindCalloutTargets(raw, cleanPoly, v, regName, isTop, tBar, tDot) Then
                        shelfPt = CalcNotePosition(tBar, tDot, isTop, True, Not isTop)
                        AddCallout m, tDot.X, tDot.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                                   CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, Not isTop
                    End If
                    markNo = markNo + 1
                End If
            Next rIdx
        Next layerIdx

        ' 5d. Unsupported neck stirrups (R4 rounded closed polyline + 4d8 corner dots + 2 callouts)
        For sideIdx = 0 To 1
            isUpper = (sideIdx = 1)
            If NeckEnabled(raw, isUpper) Then
                nBox = CalcNeckBox(raw, cover, isUpper)
                BuildRoundedBox nBox, 4#, rBox
                AddRoundedRectPoly m, rBox, CSA_LAYER_REBAR
                CalcNeckDots nBox, nDots
                For k = 0 To 3
                    AddSecDot m, nDots(k).X, nDots(k).Y, 8#, CSA_LAYER_REBAR
                Next k
                nTarget = CSA_Pt((nBox.leftX + nBox.rightX) * 0.5, nBox.bottomY)
                nShelf = CSA_Pt(IIf(isUpper, nBox.rightX + 100#, nBox.leftX - 100#), nBox.bottomY - 200#)
                AddCallout m, nTarget.X, nTarget.Y, nShelf.X, nShelf.Y, CStr(markNo), _
                           CSA_FormatBarNotation("8a200", v.BarSymbol), False, isUpper
                markNo = markNo + 1
                nTarget = nDots(IIf(isUpper, 1, 0))
                nShelf = CSA_Pt(nShelf.X, nShelf.Y - 200#)
                AddCallout m, nTarget.X, nTarget.Y, nShelf.X, nShelf.Y, CStr(markNo), _
                           CSA_FormatBarNotation("8a200", v.BarSymbol, 4), True, isUpper
                markNo = markNo + 1
            End If
        Next sideIdx

        ' 5e. Rebar draft footer notes (matching csar:render lines 873-879)
        draftText = "REBAR DRAFT / COVER=" & CSA_TrimZero(cover) & _
                    " / ANCHORS=" & Replace(Format$(ancMult, "0.0"), ",", ".") & _
                    "d / FLIGHT TAILS: TOP=+10, BOTTOM=0 FROM LOWER LANDING / HOOK=30 deg, 2d"
        AddSecText m, minX, minY - 5# * gap, 62.5, draftText, CSA_LAYER_NOTE, False
        AddSecText m, minX, minY - 5# * gap - 125#, 62.5, _
                   "JOINT DETAIL DRAFT / BEND RADII AND FABRICATION SCHEDULE NOT GENERATED", _
                   CSA_LAYER_NOTE, False
    End If
End Sub

Private Sub AddExcel15DetailDims(ByRef m As CSASectionModel, ByRef raw() As CSAPt2D, _
                                 ByVal minX As Double, ByVal maxX As Double, _
                                 ByVal minY As Double, ByVal maxY As Double, _
                                 ByVal gap As Double, ByVal stepText As String)
    Dim upperY As Double, p As CSAPt2D, q As CSAPt2D, midPt As CSAPt2D
    AddSecDim m, "lower_landing", "H", raw(0).X, raw(0).Y, raw(1).X, raw(1).Y, minX, maxY + 775#, ""
    AddSecDim m, "flight_run", "H", raw(1).X, raw(1).Y, raw(3).X, raw(3).Y, minX, maxY + 775#, stepText
    AddSecDim m, "upper_landing", "H", raw(3).X, raw(3).Y, raw(5).X, raw(5).Y, minX, maxY + 775#, ""
    AddSecDim m, "floor_rise", "V", raw(0).X, raw(0).Y, raw(4).X, raw(4).Y, minX - 3# * gap, maxY, ""
    AddSecDim m, "lower_slab", "V", raw(20).X, raw(20).Y, raw(0).X, raw(0).Y, minX - gap, minY, ""
    AddSecDim m, "lower_downstand", "V", raw(22).X, raw(22).Y, raw(20).X, raw(20).Y, minX - gap, minY, ""
    AddSecDim m, "lower_first_beam_width", "H", raw(22).X, raw(22).Y, raw(21).X, raw(21).Y, minX, minY - gap, ""
    AddSecDim m, "lower_last_beam_width", "H", raw(18).X, raw(18).Y, raw(17).X, raw(17).Y, minX, minY - gap, ""
    AddSecDim m, "upper_slab", "V", raw(8).X, raw(8).Y, raw(4).X, raw(4).Y, maxX + gap, maxY, ""
    AddSecDim m, "upper_downstand", "V", raw(6).X, raw(6).Y, raw(8).X, raw(8).Y, maxX + gap, maxY, ""
    upperY = IIf(raw(6).Y < raw(11).Y, raw(6).Y, raw(11).Y) - gap
    AddSecDim m, "upper_first_beam_width", "H", raw(11).X, raw(11).Y, raw(10).X, raw(10).Y, maxX, upperY, ""
    AddSecDim m, "upper_last_beam_width", "H", raw(7).X, raw(7).Y, raw(6).X, raw(6).Y, maxX, upperY, ""
    AddSecDim m, "lower_step_rise", "V", raw(1).X, raw(1).Y, raw(2).X, raw(2).Y, raw(1).X - gap, raw(2).Y, ""
    AddSecDim m, "upper_step_rise", "V", raw(3).X, raw(3).Y, raw(4).X, raw(4).Y, raw(3).X - gap, raw(4).Y, ""
    p = CSA_Pt(raw(2).X + (raw(3).X - raw(2).X) / 3#, raw(2).Y + (raw(3).Y - raw(2).Y) / 3#)
    If CSA_ProjectPt(p, raw(13), raw(14), q) Then
        midPt = CSA_Mid2D(p, q)
        AddSecDim m, "inclined_slab_normal", "A", q.X, q.Y, p.X, p.Y, midPt.X, midPt.Y, ""
    End If
End Sub

' =============================================================================
' EXACT LISP v5.6 REBAR MATH HELPERS (csar:*)
' =============================================================================

Private Sub LoadRawPts(ByRef v As CSAStairInput, ByVal ox As Double, ByVal oy As Double, _
                       ByRef raw() As CSAPt2D)
    Dim i As Long
    For i = 0 To 23
        raw(i) = CSA_Pt(ox + v.ExcelRawX(i), oy + v.ExcelRawY(i))
    Next i
End Sub

Private Sub BuildRawPath(ByRef raw() As CSAPt2D, ByRef outPath As CSAPath2D)
    Dim i As Long
    CSA_PathReset outPath
    For i = 0 To 23
        CSA_PathPush outPath, raw(i)
    Next i
End Sub

Private Sub SegToPath(ByRef seg As CSASeg2D, ByRef outPath As CSAPath2D)
    CSA_PathReset outPath
    CSA_PathPush outPath, seg.A
    CSA_PathPush outPath, seg.B
End Sub

Private Function SupportBeam(ByRef raw() As CSAPt2D, ByVal upper As Boolean) As CSABeamBox
    Dim b As CSABeamBox
    If upper Then
        b.leftX = raw(11).X: b.rightX = raw(10).X
        b.bottomY = raw(10).Y: b.slabY = raw(9).Y
    Else
        b.leftX = raw(18).X: b.rightX = raw(17).X
        b.bottomY = raw(18).Y: b.slabY = raw(19).Y
    End If
    b.exists = ((b.rightX - b.leftX > 0.5) And (b.slabY - b.bottomY > 0.5))
    SupportBeam = b
End Function

Private Function FlightAxis(ByRef raw() As CSAPt2D, ByVal cover As Double, ByVal isTop As Boolean) As CSASeg2D
    If isTop Then
        FlightAxis = CSA_OffsetSeg(raw(2), raw(3), -cover)
    Else
        FlightAxis = CSA_OffsetSeg(raw(14), raw(13), cover)
    End If
End Function

Private Function LandingLine(ByRef raw() As CSAPt2D, ByVal cover As Double, _
                             ByVal upper As Boolean, ByVal isTop As Boolean) As CSASeg2D
    Dim res As CSASeg2D, lx As Double, rx As Double, y As Double
    If upper Then
        lx = raw(4).X + cover
        rx = raw(5).X - cover
        y = IIf(isTop, raw(4).Y - cover, raw(8).Y + cover)
    Else
        lx = raw(0).X + cover
        rx = raw(IIf(isTop, 1, 15)).X - cover
        y = IIf(isTop, raw(0).Y - cover, raw(20).Y + cover)
    End If
    res.A = CSA_Pt(lx, y)
    res.B = CSA_Pt(rx, y)
    LandingLine = res
End Function

Private Sub BuildLandingEnd(ByRef raw() As CSAPt2D, ByVal cover As Double, _
                            ByVal upper As Boolean, ByVal isTop As Boolean, _
                            ByRef outPath As CSAPath2D)
    ' Exact port of csar:landing-end (top returns to lower axis; bottom stops 20 mm inward).
    Dim body As CSASeg2D, edge As CSAPt2D, botBody As CSASeg2D
    CSA_PathReset outPath
    body = LandingLine(raw, cover, upper, isTop)
    If upper Then edge = body.B Else edge = body.A
    If isTop Then
        botBody = LandingLine(raw, cover, upper, False)
        CSA_PathPush outPath, CSA_Pt(edge.X, botBody.A.Y)
        CSA_PathPush outPath, edge
    Else
        CSA_PathPush outPath, CSA_Pt(edge.X + IIf(upper, -20#, 20#), edge.Y)
    End If
End Sub

Private Function HookPoint(ByRef prevPt As CSAPt2D, ByRef tipPt As CSAPt2D, _
                           ByVal diamMm As Double, ByRef poly As CSAPath2D) As CSAPt2D
    ' Exact port of csar:hookpoint (chooses inward-facing 30 deg / 2d return).
    Dim span As Double, dx As Double, dy As Double, leg As Double
    Dim firstPt As CSAPt2D, secondPt As CSAPt2D, p1 As CSAPath2D, p2 As CSAPath2D
    span = CSA_Dist2D(prevPt, tipPt)
    If span < 0.000001 Then
        HookPoint = tipPt
        Exit Function
    End If
    dx = (tipPt.X - prevPt.X) / span
    dy = (tipPt.Y - prevPt.Y) / span
    leg = 2# * diamMm
    firstPt = CSA_Pt(tipPt.X + leg * (-COS_30 * dx - SIN_30 * dy), _
                     tipPt.Y + leg * (-COS_30 * dy + SIN_30 * dx))
    secondPt = CSA_Pt(tipPt.X + leg * (-COS_30 * dx + SIN_30 * dy), _
                      tipPt.Y + leg * (-COS_30 * dy - SIN_30 * dx))
    CSA_PathReset p1: CSA_PathPush p1, tipPt: CSA_PathPush p1, firstPt
    CSA_PathReset p2: CSA_PathPush p2, tipPt: CSA_PathPush p2, secondPt
    If CSA_PathClearance(p2, poly) > CSA_PathClearance(p1, poly) Then
        HookPoint = secondPt
    Else
        HookPoint = firstPt
    End If
End Function

Private Sub JointTurnAt(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                        ByVal cover As Double, ByVal upper As Boolean, _
                        ByVal flightTop As Boolean, ByRef axis As CSASeg2D, _
                        ByVal targetY As Double, ByRef outA As CSAPt2D, ByRef outB As CSAPt2D)
    Dim directPt As CSAPt2D, midPt As CSAPt2D, chkPath As CSAPath2D, xVal As Double
    If Not CSA_AtY(axis.A, axis.B, targetY, directPt) Then directPt = axis.A
    midPt = CSA_Mid2D(axis.A, axis.B)
    CSA_PathReset chkPath: CSA_PathPush chkPath, directPt: CSA_PathPush chkPath, midPt
    If CSA_PathClearance(chkPath, poly) >= (cover - 0.01) Then
        outA = directPt: outB = directPt
    Else
        If upper Then
            xVal = IIf(flightTop, raw(4).X + cover, raw(10).X - cover)
        Else
            xVal = IIf(flightTop, raw(1).X + cover, raw(15).X - cover)
        End If
        outA = CSA_Pt(xVal, targetY)
        If Not CSA_AtX(axis.A, axis.B, xVal, outB) Then outB = outA
    End If
End Sub

Private Sub JointTurn(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                      ByVal cover As Double, ByVal upper As Boolean, _
                      ByVal flightTop As Boolean, ByRef outA As CSAPt2D, ByRef outB As CSAPt2D)
    Dim axis As CSASeg2D, landing As CSASeg2D, yVal As Double
    axis = FlightAxis(raw, cover, flightTop)
    landing = LandingLine(raw, cover, upper, False)
    yVal = landing.A.Y + IIf(flightTop, 10#, 0#)
    JointTurnAt raw, poly, cover, upper, flightTop, axis, yVal, outA, outB
End Sub

Private Function BeamEntry(ByRef raw() As CSAPt2D, ByRef beam As CSABeamBox, _
                           ByRef axis As CSASeg2D, ByRef bend As CSAPt2D, _
                           ByVal upper As Boolean) As CSAPt2D
    Dim ceilY As Double, floorY As Double, pt As CSAPt2D, faceX As Double, ok As Boolean
    ceilY = raw(IIf(upper, 4, 0)).Y
    floorY = beam.bottomY
    faceX = IIf(upper, beam.leftX, beam.rightX)
    ok = CSA_AtX(axis.A, axis.B, faceX, pt)
    If ok Then
        If pt.Y > ceilY Then
            CSA_AtY axis.A, axis.B, ceilY, pt
        ElseIf pt.Y < floorY Then
            CSA_AtY axis.A, axis.B, floorY, pt
        End If
        If pt.X >= beam.leftX And pt.X <= beam.rightX And _
           IIf(upper, pt.X <= bend.X, pt.X >= bend.X) Then
            BeamEntry = pt
            Exit Function
        End If
    End If
    BeamEntry = CSA_Pt(bend.X, IIf(upper, floorY, ceilY))
End Function

Private Function BuildBeamLeg(ByRef entryPt As CSAPt2D, ByRef bendPt As CSAPt2D, _
                              ByVal embedMm As Double, ByVal diamMm As Double, _
                              ByVal dirSign As Double, ByRef poly As CSAPath2D, _
                              ByRef outPath As CSAPath2D) As Boolean
    Dim remaining As Double, tipPt As CSAPt2D
    CSA_PathReset outPath
    If Abs(entryPt.X - bendPt.X) < 0.000001 And (dirSign * (entryPt.Y - bendPt.Y) > 0#) Then
        remaining = embedMm + CSA_Dist2D(entryPt, bendPt)
    Else
        remaining = embedMm - CSA_Dist2D(entryPt, bendPt)
    End If
    If remaining > 0.001 Then
        tipPt = CSA_Pt(bendPt.X, bendPt.Y + dirSign * remaining)
        CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
        CSA_PathPush outPath, tipPt
        CSA_PathPush outPath, bendPt
        BuildBeamLeg = True
    End If
End Function

Private Function BuildBeamFlightEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                    ByVal cover As Double, ByVal diamMm As Double, _
                                    ByVal embedMm As Double, ByVal upper As Boolean, _
                                    ByVal isTop As Boolean, ByRef outPath As CSAPath2D) As Boolean
    Dim beam As CSABeamBox, axis As CSASeg2D, entryPt As CSAPt2D, bendPt As CSAPt2D
    Dim nearPt As CSAPt2D, chkPath As CSAPath2D, ok As Boolean
    beam = SupportBeam(raw, upper)
    axis = FlightAxis(raw, cover, isTop)
    CSA_AtX axis.A, axis.B, IIf(upper, beam.rightX - cover, beam.leftX + cover), bendPt
    entryPt = BeamEntry(raw, beam, axis, bendPt, upper)
    ok = BuildBeamLeg(entryPt, bendPt, embedMm, diamMm, IIf(upper, 1#, -1#), poly, outPath)
    If Not upper Then
        Dim needNear As Boolean
        needNear = Not ok
        If ok Then
            CSA_PathReset chkPath
            CSA_PathAppend chkPath, outPath
            CSA_PathPush chkPath, CSA_Mid2D(axis.A, axis.B)
            If CSA_PathClearance(chkPath, poly) < (cover - 0.01) Then needNear = True
        End If
        If needNear Then
            CSA_AtX axis.A, axis.B, beam.rightX - cover, nearPt
            entryPt = BeamEntry(raw, beam, axis, nearPt, False)
            ok = BuildBeamLeg(entryPt, nearPt, embedMm, diamMm, -1#, poly, outPath)
        End If
    End If
    BuildBeamFlightEnd = ok
End Function

Private Function BuildUpperBeamFlightEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                         ByVal cover As Double, ByVal diamMm As Double, _
                                         ByVal ancLen As Double, ByVal isTop As Boolean, _
                                         ByRef outPath As CSAPath2D) As Boolean
    ' v5.6 confirmed upper support detail:
    ' Bar 1 (bottom) bends DOWN at far cover face; Bar 2 (top) enters upper landing top axis - 10 mm.
    Dim beam As CSABeamBox, axis As CSASeg2D, bendPt As CSAPt2D, tipPt As CSAPt2D, yVal As Double
    CSA_PathReset outPath
    beam = SupportBeam(raw, True)
    axis = FlightAxis(raw, cover, isTop)
    If isTop Then
        yVal = LandingLine(raw, cover, True, True).A.Y - 10#
        If Not CSA_AtY(axis.A, axis.B, yVal, bendPt) Then Exit Function
        tipPt = CSA_Pt(bendPt.X + ancLen, yVal)
    Else
        If Not CSA_AtX(axis.A, axis.B, beam.rightX - cover, bendPt) Then Exit Function
        tipPt = CSA_Pt(bendPt.X, bendPt.Y - ancLen)
    End If
    CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
    CSA_PathPush outPath, tipPt
    CSA_PathPush outPath, bendPt
    BuildUpperBeamFlightEnd = True
End Function

Private Function BuildUpperBeamLandingEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                          ByVal cover As Double, ByVal diamMm As Double, _
                                          ByVal ancLen As Double, ByVal isTop As Boolean, _
                                          ByVal yVal As Double, ByRef outPath As CSAPath2D) As Boolean
    ' v5.6 confirmed upper support detail:
    ' Bar 3 (top) returns DOWN at final-riser cover face; Bar 4 (bottom) follows flight top axis - 10 mm.
    Dim axis As CSASeg2D, bendPt As CSAPt2D, tipPt As CSAPt2D
    CSA_PathReset outPath
    If isTop Then
        bendPt = CSA_Pt(raw(4).X + cover, yVal)
        tipPt = CSA_Pt(bendPt.X, yVal - ancLen)
    Else
        axis = FlightAxis(raw, cover + 10#, True)
        If Not CSA_AtY(axis.A, axis.B, yVal, bendPt) Then Exit Function
        tipPt = CSA_AdvancePt(bendPt, axis.A, ancLen)
    End If
    CSA_PathPush outPath, bendPt
    CSA_PathPush outPath, tipPt
    CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
    BuildUpperBeamLandingEnd = True
End Function

Private Function BuildMainEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                              ByVal cover As Double, ByVal diamMm As Double, _
                              ByVal ancLen As Double, ByVal upper As Boolean, _
                              ByVal isTop As Boolean, ByRef outPath As CSAPath2D) As Boolean
    Dim beam As CSABeamBox, jA As CSAPt2D, jB As CSAPt2D, tipPt As CSAPt2D
    beam = SupportBeam(raw, upper)
    If beam.exists Then
        If upper Then
            BuildMainEnd = BuildUpperBeamFlightEnd(raw, poly, cover, diamMm, ancLen, isTop, outPath)
        Else
            BuildMainEnd = BuildBeamFlightEnd(raw, poly, cover, diamMm, ancLen, False, isTop, outPath)
        End If
    Else
        CSA_PathReset outPath
        JointTurn raw, poly, cover, upper, isTop, jA, jB
        tipPt = CSA_Pt(jA.X + IIf(upper, 1#, -1#) * ancLen, jA.Y)
        CSA_PathPush outPath, HookPoint(jA, tipPt, diamMm, poly)
        CSA_PathPush outPath, tipPt
        CSA_PathPush outPath, jA
        CSA_PathPush outPath, jB
        BuildMainEnd = True
    End If
End Function

Private Function FlightFitError(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                ByVal cover As Double, ByVal diamMm As Double, _
                                ByVal embedMm As Double, ByVal isTop As Boolean) As String
    Dim axis As CSASeg2D, sideIdx As Long, isUpper As Boolean
    Dim endPath As CSAPath2D, chkPath As CSAPath2D, ok As Boolean, beam As CSABeamBox
    axis = FlightAxis(raw, cover, isTop)
    For sideIdx = 0 To 1
        isUpper = (sideIdx = 1)
        ok = BuildMainEnd(raw, poly, cover, diamMm, embedMm, isUpper, isTop, endPath)
        CSA_PathReset chkPath
        If ok Then
            CSA_PathAppend chkPath, endPath
            CSA_PathPush chkPath, CSA_Mid2D(axis.A, axis.B)
        End If
        If Not ok Or CSA_PathClearance(chkPath, poly) < (cover - 0.01) Then
            beam = SupportBeam(raw, isUpper)
            FlightFitError = IIf(isUpper, "Upper", "Lower") & _
                IIf(beam.exists, " beam", " plate joint") & _
                " / flight " & IIf(isTop, "top", "bottom") & ": anchor " & _
                Replace(Format$(embedMm, "0.0"), ",", ".") & _
                IIf(isUpper And beam.exists, " mm from bend (BJ38 x d)", " mm (BJ38 x d)") & _
                ", plus 2d hook, does not fit cover. Check actual support size and BJ38; length was not shortened."
            Exit Function
        End If
    Next sideIdx
End Function

Private Function BuildMainPath(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                               ByVal cover As Double, ByVal diamMm As Double, _
                               ByVal ancLen As Double, ByVal isTop As Boolean, _
                               ByRef outPath As CSAPath2D) As Boolean
    Dim lowP As CSAPath2D, upP As CSAPath2D, joined As CSAPath2D
    If Not BuildMainEnd(raw, poly, cover, diamMm, ancLen, False, isTop, lowP) Then Exit Function
    If Not BuildMainEnd(raw, poly, cover, diamMm, ancLen, True, isTop, upP) Then Exit Function
    CSA_PathReset joined
    CSA_PathAppend joined, lowP, False
    CSA_PathAppend joined, upP, True
    CSA_CleanPath joined, outPath
    BuildMainPath = (outPath.count >= 2)
End Function

Private Function BuildLandingPath(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                  ByVal cover As Double, ByVal diamMm As Double, _
                                  ByVal ancLen As Double, ByVal upper As Boolean, _
                                  ByVal isTop As Boolean, ByRef outPath As CSAPath2D) As Boolean
    Dim ending As CSAPath2D, edge As CSAPt2D, beam As CSABeamBox, joined As CSAPath2D
    Dim tailP As CSAPath2D, entryPt As CSAPt2D, bendPt As CSAPt2D
    Dim axis As CSASeg2D, jA As CSAPt2D, knee As CSAPt2D, tipPt As CSAPt2D
    BuildLandingEnd raw, cover, upper, isTop, ending
    edge = ending.pts(ending.count - 1)
    beam = SupportBeam(raw, upper)
    CSA_PathReset joined
    CSA_PathAppend joined, ending, False

    If upper And beam.exists Then
        If Not BuildUpperBeamLandingEnd(raw, poly, cover, diamMm, ancLen, isTop, edge.Y, tailP) Then Exit Function
        CSA_PathAppend joined, tailP, False
    ElseIf Not isTop And beam.exists Then
        entryPt = CSA_Pt(IIf(upper, beam.rightX, beam.leftX), edge.Y)
        bendPt = CSA_Pt(IIf(upper, beam.leftX + cover, beam.rightX - cover), edge.Y)
        If Not BuildBeamLeg(entryPt, bendPt, ancLen, diamMm, -1#, poly, tailP) Then Exit Function
        CSA_PathAppend joined, tailP, True
    Else
        axis = FlightAxis(raw, cover + IIf(isTop, 10#, 0#), False)
        JointTurnAt raw, poly, cover, upper, False, axis, edge.Y, jA, knee
        tipPt = CSA_AdvancePt(knee, CSA_Mid2D(axis.A, axis.B), ancLen)
        CSA_PathPush joined, jA
        CSA_PathPush joined, knee
        CSA_PathPush joined, tipPt
        CSA_PathPush joined, HookPoint(knee, tipPt, diamMm, poly)
    End If
    CSA_CleanPath joined, outPath
    BuildLandingPath = (outPath.count >= 2)
End Function

Private Function NeckHeight(ByRef raw() As CSAPt2D, ByVal upper As Boolean) As Double
    If upper Then NeckHeight = raw(4).Y - raw(3).Y Else NeckHeight = raw(2).Y - raw(1).Y
End Function

Private Function NeckEnabled(ByRef raw() As CSAPt2D, ByVal upper As Boolean) As Boolean
    Dim b As CSABeamBox
    b = SupportBeam(raw, upper)
    NeckEnabled = (NeckHeight(raw, upper) > 100# And Not b.exists)
End Function

Private Function CalcNeckBox(ByRef raw() As CSAPt2D, ByVal cover As Double, _
                             ByVal upper As Boolean) As CSANeckBox
    ' Exact port of csar:neck-box (d8 centerline offset = cover + 4 mm).
    Dim b As CSANeckBox, inset As Double
    inset = cover + 4#
    If upper Then
        b.leftX = raw(3).X + inset: b.bottomY = raw(13).Y + inset
        b.rightX = raw(9).X - inset: b.topY = raw(4).Y - inset
    Else
        b.leftX = raw(1).X + inset: b.bottomY = raw(20).Y + inset
        b.rightX = raw(14).X - inset: b.topY = raw(2).Y - inset
    End If
    CalcNeckBox = b
End Function

Private Sub BuildBoxPath(ByRef b As CSANeckBox, ByRef outPath As CSAPath2D)
    CSA_PathReset outPath
    CSA_PathPush outPath, CSA_Pt(b.leftX, b.bottomY)
    CSA_PathPush outPath, CSA_Pt(b.rightX, b.bottomY)
    CSA_PathPush outPath, CSA_Pt(b.rightX, b.topY)
    CSA_PathPush outPath, CSA_Pt(b.leftX, b.topY)
    CSA_PathPush outPath, CSA_Pt(b.leftX, b.bottomY)
End Sub

Private Sub BuildRoundedBox(ByRef b As CSANeckBox, ByVal r As Double, ByRef outPath As CSAPath2D)
    ' Exact port of csar:rounded-box (8 CCW vertices; indices 1,3,5,7 take bulge tan(pi/8)).
    CSA_PathReset outPath
    CSA_PathPush outPath, CSA_Pt(b.leftX + r, b.bottomY)
    CSA_PathPush outPath, CSA_Pt(b.rightX - r, b.bottomY)
    CSA_PathPush outPath, CSA_Pt(b.rightX, b.bottomY + r)
    CSA_PathPush outPath, CSA_Pt(b.rightX, b.topY - r)
    CSA_PathPush outPath, CSA_Pt(b.rightX - r, b.topY)
    CSA_PathPush outPath, CSA_Pt(b.leftX + r, b.topY)
    CSA_PathPush outPath, CSA_Pt(b.leftX, b.topY - r)
    CSA_PathPush outPath, CSA_Pt(b.leftX, b.bottomY + r)
End Sub

Private Sub CalcNeckDots(ByRef b As CSANeckBox, ByRef outDots() As CSAPt2D)
    Dim r As Double
    r = 1.5 * 8# * 0.5 ' 6 mm display radius for d8
    outDots(0) = CSA_Pt(b.leftX + r, b.bottomY + r)
    outDots(1) = CSA_Pt(b.rightX - r, b.bottomY + r)
    outDots(2) = CSA_Pt(b.rightX - r, b.topY - r)
    outDots(3) = CSA_Pt(b.leftX + r, b.topY - r)
End Sub

Private Function NeckError(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                           ByVal cover As Double) As String
    Dim sideIdx As Long, isUpper As Boolean, b As CSANeckBox, bp As CSAPath2D
    For sideIdx = 0 To 1
        isUpper = (sideIdx = 1)
        If NeckEnabled(raw, isUpper) Then
            b = CalcNeckBox(raw, cover, isUpper)
            BuildBoxPath b, bp
            If (b.rightX - b.leftX) < 24# Or (b.topY - b.bottomY) < 24# Or _
               CSA_PathClearance(bp, poly) < (cover + 4# - 0.01) Then
                NeckError = IIf(isUpper, "Upper", "Lower") & _
                    " neck: d8 tie / four d8 corners do not fit actual neck width, height and cover."
                Exit Function
            End If
        End If
    Next sideIdx
End Function

Private Function RegionDistLine(ByRef raw() As CSAPt2D, ByVal cover As Double, _
                                ByVal distDiam As Double, ByVal region As String, _
                                ByVal isTop As Boolean) As CSASeg2D
    Dim rad As Double, seg As CSASeg2D, span As Double, dx As Double, dy As Double, res As CSASeg2D
    rad = cover + (1.5 * distDiam) * 0.5
    If region = "FLIGHT" Then
        If isTop Then
            seg = CSA_OffsetSeg(raw(2), raw(3), -rad)
        Else
            seg = CSA_OffsetSeg(raw(14), raw(13), rad)
        End If
        span = CSA_Dist2D(seg.A, seg.B)
        If span > 0.000001 Then
            dx = (seg.B.X - seg.A.X) / span: dy = (seg.B.Y - seg.A.Y) / span
            res.A = CSA_Pt(seg.A.X + rad * dx, seg.A.Y + rad * dy)
            res.B = CSA_Pt(seg.B.X - rad * dx, seg.B.Y - rad * dy)
        Else
            res = seg
        End If
        RegionDistLine = res
    Else
        RegionDistLine = LandingLine(raw, rad, (region = "UPPER"), isTop)
    End If
End Function

Private Sub BuildStations(ByRef a As CSAPt2D, ByRef b As CSAPt2D, ByVal spacing As Double, _
                          ByRef outPts As CSAPath2D)
    ' Exact port of csar:stations (centered exact-spacing grid with equal end margins).
    Dim span As Double, count As Long, margin As Double, i As Long, fac As Double
    CSA_PathReset outPts
    span = CSA_Dist2D(a, b)
    If span <= 0.000001 Or spacing <= 0# Then Exit Sub
    count = CLng(Int(span / spacing))
    margin = (span - CDbl(count) * spacing) * 0.5
    For i = 0 To count
        fac = (margin + CDbl(i) * spacing) / span
        CSA_PathPush outPts, CSA_Pt(a.X + fac * (b.X - a.X), a.Y + fac * (b.Y - a.Y))
    Next i
End Sub

Private Function FindCalloutTargets(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                    ByRef v As CSAStairInput, ByVal region As String, _
                                    ByVal isTop As Boolean, ByRef outBarPt As CSAPt2D, _
                                    ByRef outDotPt As CSAPt2D) As Boolean
    ' Exact port of csar:callout-targets (real dot + real bar 50 mm horizontally apart;
    ' v5.6: lower-layer longitudinal stem sits 50 mm to the RIGHT of dot stem).
    Dim cover As Double, mainD As Double, mainSp As Double, distD As Double, distSp As Double
    Dim tmpClean As String, axis As CSASeg2D, dLine As CSASeg2D, barPath As CSAPath2D
    Dim dots As CSAPath2D, dotIdx As Long, pickFrac As Double
    Dim firstCand As CSAPt2D, secondCand As CSAPt2D, tmpPt As CSAPt2D
    Dim okFirst As Boolean, okSecond As Boolean, span As Double

    cover = v.CoverMm
    If Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then Exit Function
    If region = "FLIGHT" Then
        If Not CSA_ParseBar(IIf(isTop, v.FlightTopBar, v.FlightBotBar), mainD, mainSp, tmpClean) Then Exit Function
        axis = FlightAxis(raw, cover, isTop)
        dLine = RegionDistLine(raw, cover, distD, "FLIGHT", isTop)
        If Not BuildMainPath(raw, poly, cover, mainD, v.AnchorFactor * mainD, isTop, barPath) Then Exit Function
        pickFrac = IIf(isTop, 0.7, 0.5)
    Else
        If Not CSA_ParseBar(IIf(region = "UPPER", v.UpperLandingBar, v.LowerLandingBar), mainD, mainSp, tmpClean) Then Exit Function
        axis = LandingLine(raw, cover, (region = "UPPER"), isTop)
        dLine = RegionDistLine(raw, cover, distD, region, isTop)
        If Not BuildLandingPath(raw, poly, cover, mainD, v.AnchorFactor * mainD, (region = "UPPER"), isTop, barPath) Then Exit Function
        pickFrac = IIf(region = "UPPER", 0.3, 0.65)
    End If

    span = CSA_Dist2D(dLine.A, dLine.B)
    If span <= 0.001 Or (span / distSp) > 2000# Then Exit Function
    BuildStations dLine.A, dLine.B, distSp, dots
    If dots.count < 1 Then Exit Function
    dotIdx = CLng(Int(pickFrac * CDbl(dots.count - 1)))
    outDotPt = dots.pts(dotIdx)

    okFirst = CSA_AtX(axis.A, axis.B, outDotPt.X - 50#, firstCand)
    okSecond = CSA_AtX(axis.A, axis.B, outDotPt.X + 50#, secondCand)
    If Not isTop Then
        tmpPt = firstCand: firstCand = secondCand: secondCand = tmpPt
        Dim tmpB As Boolean
        tmpB = okFirst: okFirst = okSecond: okSecond = tmpB
    End If
    If okFirst Then
        If CSA_PointSegDist(firstCand, axis.A, axis.B) < 0.01 And _
           CSA_PointPathDist(firstCand, barPath) < 0.01 Then
            outBarPt = firstCand
            FindCalloutTargets = True
            Exit Function
        End If
    End If
    If okSecond Then
        If CSA_PointSegDist(secondCand, axis.A, axis.B) < 0.01 And _
           CSA_PointPathDist(secondCand, barPath) < 0.01 Then
            outBarPt = secondCand
            FindCalloutTargets = True
            Exit Function
        End If
    End If
End Function

Private Function CalcNotePosition(ByRef barPt As CSAPt2D, ByRef dotPt As CSAPt2D, _
                                  ByVal isTop As Boolean, ByVal isDotted As Boolean, _
                                  ByVal isRight As Boolean) As CSAPt2D
    ' Exact port of csar:note-position: 100 mm clear horizontally, 200/400 mm shelves.
    Dim xVal As Double, yVal As Double
    If isRight Then
        xVal = IIf(barPt.X > dotPt.X, barPt.X, dotPt.X) + 100#
    Else
        xVal = IIf(barPt.X < dotPt.X, barPt.X, dotPt.X) - 100#
    End If
    yVal = barPt.Y + IIf(isTop, 1#, -1#) * IIf(isDotted, 400#, 200#)
    CalcNotePosition = CSA_Pt(xVal, yVal)
End Function

' =============================================================================
' MODE B: PARAMETRIC SINGLE & FOLDED TWO/THREE-FLIGHT STRUCTURAL SECTIONS
' (Uses identical v5.6 dots, callouts, short feet, levels, caption & collision)
' =============================================================================
Private Sub BuildParametricFoldedSection(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    Dim x0 As Double, y0 As Double, supW As Double, uLand As Double, landW As Double, downH As Double
    Dim n1 As Long, n2 As Long, run1 As Double, run2 As Double, maxRun As Double
    Dim midRise As Double, topRise As Double, slabT As Double, dimGap As Double, titleH As Double
    Dim span1 As Double, ux1 As Double, uy1 As Double, nx1 As Double, ny1 As Double, soffitDy1 As Double
    Dim span2 As Double, ux2 As Double, uy2 As Double, nx2 As Double, ny2 As Double, soffitDy2 As Double
    Dim xW0 As Double, xU0 As Double, xF0 As Double, xF1 As Double, xR0 As Double, xR1 As Double
    Dim yBot As Double, yMid As Double, yTop As Double
    Dim xKnee1Bot As Double, xKnee1Top As Double, xF2Start As Double, xKnee2Bot As Double, xKnee2Top As Double
    Dim p As CSASecPoly, i As Long, symMark As String
    Dim cover As Double, mainD As Double, mainSp As Double, distD As Double, distSp As Double
    Dim tmpClean As String, ancLen As Double, markNo As Long, layers As Long
    Dim dots As CSAPath2D, k As Long, barPt As CSAPt2D, dotPt As CSAPt2D, shelfPt As CSAPt2D

    x0 = v.InsertX: y0 = v.InsertY
    supW = IIf(v.SupportWidth > 0#, v.SupportWidth, 200#)
    landW = IIf(v.Landing > 0#, v.Landing, 1500#)
    uLand = IIf(v.UpperLanding > 0#, v.UpperLanding, 1500#)
    downH = IIf(v.BeamDownstand > 0#, v.BeamDownstand, 250#)
    slabT = v.Slab
    n1 = v.Flight1Risers
    n2 = IIf(v.StairType = CSA_TYPE_THREE_FLIGHT, v.Flight2Risers + v.Flight3Risers, v.Flight2Risers)
    If n2 < 1 Then n2 = n1
    run1 = n1 * v.Tread: run2 = n2 * v.Tread
    maxRun = IIf(run1 >= run2, run1, run2)
    midRise = n1 * v.Riser: topRise = v.FloorHeight
    dimGap = IIf(v.DimSpacingMm > 0#, v.DimSpacingMm, 400#)
    titleH = IIf(v.TitleHeightMm > 0#, v.TitleHeightMm, 200#)

    xW0 = x0: xU0 = xW0 + supW: xF0 = xU0 + uLand
    xF1 = xF0 + maxRun: xR0 = xF1 + landW: xR1 = xR0 + supW
    yBot = y0: yMid = y0 + midRise: yTop = y0 + topRise
    m.minX = xW0: m.maxX = xR1: m.minY = yBot - slabT - downH: m.maxY = yTop + 400#

    span1 = Sqr(run1 * run1 + midRise * midRise)
    ux1 = run1 / span1: uy1 = midRise / span1: nx1 = -uy1: ny1 = ux1
    soffitDy1 = slabT / (run1 / span1)
    span2 = Sqr(run2 * run2 + (topRise - midRise) * (topRise - midRise))
    ux2 = -run2 / span2: uy2 = (topRise - midRise) / span2: nx2 = uy2: ny2 = -ux2
    soffitDy2 = slabT / (run2 / span2)

    AddHatchedRect m, xW0, yBot - slabT - downH, xU0, yBot + 400#, CSA_LAYER_CONCRETE
    AddHatchedRect m, xW0, yTop - slabT - downH, xU0, yTop + 400#, CSA_LAYER_CONCRETE
    AddHatchedRect m, xR0, yBot - slabT - downH, xR1, yMid + 150#, CSA_LAYER_CONCRETE

    ' Flight 1 + Lower & Mid landings
    InitPoly p, CSA_LAYER_CONCRETE, True
    AddPolyPt p, xU0, yBot: AddPolyPt p, xF0, yBot
    For i = 0 To n1 - 1
        AddPolyPt p, xF0 + i * v.Tread, yBot + (i + 1) * v.Riser
        AddPolyPt p, xF0 + (i + 1) * v.Tread, yBot + (i + 1) * v.Riser
    Next i
    AddPolyPt p, xR0, yMid: AddPolyPt p, xR0, yMid - slabT
    xKnee1Top = xF0 + run1 + (soffitDy1 - slabT) * (run1 / midRise)
    If xKnee1Top > xR0 - 50# Then xKnee1Top = xF0 + run1
    xKnee1Bot = xF0 + (soffitDy1 - slabT) * (run1 / midRise)
    AddPolyPt p, xKnee1Top, yMid - slabT
    AddPolyPt p, xKnee1Bot, yBot - slabT
    AddPolyPt p, xU0, yBot - slabT
    CommitPoly m, p

    ' Flight 2 + Upper landing
    xF2Start = xF0 + run2
    InitPoly p, CSA_LAYER_CONCRETE, True
    AddPolyPt p, xU0, yTop: AddPolyPt p, xF0, yTop
    For i = n2 - 1 To 0 Step -1
        AddPolyPt p, xF0 + (n2 - i) * v.Tread, yMid + (i + 1) * v.Riser
        If i > 0 Then AddPolyPt p, xF0 + (n2 - i) * v.Tread, yMid + i * v.Riser
    Next i
    AddPolyPt p, xF2Start, yMid: AddPolyPt p, xF2Start, yMid - slabT
    xKnee2Bot = xF2Start - (soffitDy2 - slabT) * (run2 / (topRise - midRise))
    xKnee2Top = xF0 - (soffitDy2 - slabT) * (run2 / (topRise - midRise))
    If xKnee2Top < xU0 + 50# Then xKnee2Top = xF0
    AddPolyPt p, xKnee2Bot, yMid - slabT
    AddPolyPt p, xKnee2Top, yTop - slabT
    AddPolyPt p, xU0, yTop - slabT
    CommitPoly m, p

    If v.PreviewRebar Then
        cover = IIf(v.CoverMm > 0#, v.CoverMm, 25#)
        layers = IIf(v.RebarLayers = 1, 1, 2)
        If Not CSA_ParseBar(v.FlightBotBar, mainD, mainSp, tmpClean) Then mainD = 12#: mainSp = 150#
        If Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then distD = 10#: distSp = 200#
        ancLen = IIf(v.AnchorFactor > 0#, v.AnchorFactor * mainD, 30# * mainD)
        markNo = IIf(v.StartBarMark > 0, v.StartBarMark, 1)

        Dim f1Bot1 As CSAPt2D, f1Bot2 As CSAPt2D, f1Top1 As CSAPt2D, f1Top2 As CSAPt2D
        Dim b1K As CSAPt2D, b1T As CSAPt2D, b1EndX As Double
        f1Bot1 = CSA_Pt(xKnee1Bot + cover * nx1, (yBot - slabT) + cover * ny1)
        f1Bot2 = CSA_Pt(xKnee1Top + cover * nx1, (yMid - slabT) + cover * ny1)
        f1Top1 = CSA_Pt(xF0 - cover * nx1, yBot - cover * ny1)
        f1Top2 = CSA_Pt(xF0 + run1 - cover * nx1, yMid - cover * ny1)
        CSA_AtY f1Bot1, f1Bot2, yBot - slabT + cover, b1K
        CSA_AtY f1Bot1, f1Bot2, yMid - slabT + cover, b1T
        b1EndX = IIf(b1T.X + ancLen < xR1 - cover - 20#, b1T.X + ancLen, xR1 - cover - 20#)

        InitPoly p, CSA_LAYER_REBAR, False
        AddPolyPt p, xW0 + cover + 20#, yBot - slabT + cover
        AddPolyPt p, b1K.X, b1K.Y: AddPolyPt p, b1T.X, b1T.Y
        AddPolyPt p, b1EndX, b1T.Y
        CommitPoly m, p

        Dim dotOff As Double
        dotOff = cover + 0.75 * distD
        BuildStations CSA_Pt(xKnee1Bot + dotOff * nx1 + 80# * ux1, (yBot - slabT) + dotOff * ny1 + 80# * uy1), _
                      CSA_Pt(xKnee1Top + dotOff * nx1 - 80# * ux1, (yMid - slabT) + dotOff * ny1 - 80# * uy1), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
        dotPt = dots.pts(dots.count \ 2)
        CSA_AtX f1Bot1, f1Bot2, dotPt.X + 50#, barPt
        shelfPt = CalcNotePosition(barPt, dotPt, False, False, True)
        AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightBotBar, v.BarSymbol), False, True
        markNo = markNo + 1
        shelfPt = CalcNotePosition(barPt, dotPt, False, True, True)
        AddCallout m, dotPt.X, dotPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, True
        markNo = markNo + 1

        If layers = 2 Then
            Dim t1K As CSAPt2D, t1T As CSAPt2D, t1EndX As Double
            CSA_AtY f1Top1, f1Top2, yBot - cover, t1K
            CSA_AtY f1Top1, f1Top2, yMid - cover, t1T
            t1EndX = IIf(t1T.X + ancLen < xR1 - cover, t1T.X + ancLen, xR1 - cover)
            InitPoly p, CSA_LAYER_REBAR, False
            AddPolyPt p, xW0 + cover, yBot - slabT + cover
            AddPolyPt p, xW0 + cover, yBot - cover
            AddPolyPt p, t1K.X, t1K.Y: AddPolyPt p, t1T.X, t1T.Y
            AddPolyPt p, t1EndX, t1T.Y: AddPolyPt p, t1EndX, yMid - slabT + cover
            CommitPoly m, p

            BuildStations CSA_Pt(xF0 - dotOff * nx1 + 80# * ux1, yBot - dotOff * ny1 + 80# * uy1), _
                          CSA_Pt(xF0 + run1 - dotOff * nx1 - 80# * ux1, yMid - dotOff * ny1 - 80# * uy1), distSp, dots
            For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
            dotPt = dots.pts(CLng(Int(0.65 * CDbl(dots.count - 1))))
            CSA_AtX f1Top1, f1Top2, dotPt.X - 50#, barPt
            shelfPt = CalcNotePosition(barPt, dotPt, True, False, False)
            AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightTopBar, v.BarSymbol), False, False
            markNo = markNo + 1
            shelfPt = CalcNotePosition(barPt, dotPt, True, True, False)
            AddCallout m, dotPt.X, dotPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, False
            markNo = markNo + 1
        End If

        ' Flight 2 bars + dots
        Dim f2Bot1 As CSAPt2D, f2Bot2 As CSAPt2D, f2Top1 As CSAPt2D, f2Top2 As CSAPt2D
        Dim b2B As CSAPt2D, b2T As CSAPt2D, t2B As CSAPt2D, t2T As CSAPt2D
        f2Bot1 = CSA_Pt(xKnee2Bot + cover * nx2, (yMid - slabT) + cover * ny2)
        f2Bot2 = CSA_Pt(xKnee2Top + cover * nx2, (yTop - slabT) + cover * ny2)
        f2Top1 = CSA_Pt(xF2Start - cover * nx2, yMid - cover * ny2)
        f2Top2 = CSA_Pt(xF0 - cover * nx2, yTop - cover * ny2)
        CSA_AtY f2Bot1, f2Bot2, yMid - slabT + cover + 10#, b2B
        CSA_AtY f2Bot1, f2Bot2, yTop - slabT + cover, b2T
        InitPoly p, CSA_LAYER_REBAR, False
        AddPolyPt p, xR1 - cover - 20#, b2B.Y: AddPolyPt p, b2B.X, b2B.Y
        AddPolyPt p, b2T.X, b2T.Y: AddPolyPt p, xW0 + cover + 20#, b2T.Y
        CommitPoly m, p

        BuildStations CSA_Pt(xKnee2Bot + dotOff * nx2 + 80# * ux2, (yMid - slabT) + dotOff * ny2 + 80# * uy2), _
                      CSA_Pt(xKnee2Top + dotOff * nx2 - 80# * ux2, (yTop - slabT) + dotOff * ny2 - 80# * uy2), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
        dotPt = dots.pts(dots.count \ 2)
        CSA_AtX f2Bot1, f2Bot2, dotPt.X + 50#, barPt
        shelfPt = CalcNotePosition(barPt, dotPt, False, False, True)
        AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightBotBar, v.BarSymbol), False, True
        markNo = markNo + 1

        If layers = 2 Then
            CSA_AtY f2Top1, f2Top2, yMid - cover - 10#, t2B
            CSA_AtY f2Top1, f2Top2, yTop - cover, t2T
            InitPoly p, CSA_LAYER_REBAR, False
            AddPolyPt p, xR1 - cover, yMid - slabT + cover
            AddPolyPt p, xR1 - cover, t2B.Y: AddPolyPt p, t2B.X, t2B.Y
            AddPolyPt p, t2T.X, t2T.Y: AddPolyPt p, xW0 + cover, t2T.Y
            AddPolyPt p, xW0 + cover, yTop - slabT + cover
            CommitPoly m, p
            BuildStations CSA_Pt(xF2Start - dotOff * nx2 + 80# * ux2, yMid - dotOff * ny2 + 80# * uy2), _
                          CSA_Pt(xF0 - dotOff * nx2 - 80# * ux2, yTop - dotOff * ny2 - 80# * uy2), distSp, dots
            For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
            dotPt = dots.pts(CLng(Int(0.35 * CDbl(dots.count - 1))))
            CSA_AtX f2Top1, f2Top2, dotPt.X - 50#, barPt
            shelfPt = CalcNotePosition(barPt, dotPt, True, False, False)
            AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightTopBar, v.BarSymbol), False, False
            markNo = markNo + 1
        End If

        ' Landing dots
        BuildStations CSA_Pt(xU0 + 80#, yBot - slabT + dotOff), CSA_Pt(b1K.X - 60#, yBot - slabT + dotOff), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
        BuildStations CSA_Pt(b1T.X + 60#, yMid - slabT + dotOff), CSA_Pt(xR0 - 80#, yMid - slabT + dotOff), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
        BuildStations CSA_Pt(xU0 + 80#, yTop - slabT + dotOff), CSA_Pt(b2T.X - 60#, yTop - slabT + dotOff), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
    End If

    If v.DrawElevations Then
        AddLevelGuide m, xW0 - 500#, xR1 + 500#, yBot, v.BottomElevation
        AddLevelGuide m, xW0 - 500#, xR1 + 500#, yMid, v.BottomElevation + midRise / 1000#
        AddLevelGuide m, xW0 - 500#, xR1 + 500#, yTop, v.TopElevation
    End If

    If v.DrawDimensions Then
        Dim dimBot1 As Double, dimBot2 As Double, dimRight1 As Double, dimRight2 As Double
        dimBot1 = yBot - slabT - downH - dimGap: dimBot2 = dimBot1 - dimGap
        dimRight1 = xR1 + 650#: dimRight2 = dimRight1 + dimGap
        If v.DrawConcreteDetails Then
            AddSecDim m, "lower_landing", "H", xU0, yBot - slabT, xF0, yBot - slabT, xF0, dimBot1, ""
            AddSecDim m, "flight_run", "H", xF0, yBot - slabT, xF1, yBot - slabT, xF0, dimBot1, _
                      IIf(v.DrawStepCounts, CStr(n1) & " x " & CSA_TrimZero(v.Tread) & " = <>", "")
            AddSecDim m, "mid_landing", "H", xF1, yMid - slabT, xR0, yMid - slabT, xF1, dimBot1, ""
            AddSecDim m, "mid_rise", "V", xR1, yBot, xR1, yMid, dimRight1, yMid, ""
            AddSecDim m, "upper_rise", "V", xR1, yMid, xR1, yTop, dimRight1, yTop, ""
            AddSecDim m, "floor_rise", "V", xR1, yBot, xR1, yTop, dimRight2, yTop, ""
            AddSecDim m, "lower_slab", "V", xU0, yBot - slabT, xU0, yBot, xW0 - dimGap, yBot, ""
            Dim pt1X As Double, pt1Y As Double, q1X As Double, q1Y As Double
            pt1X = xF0 + run1 / 3#: pt1Y = yBot + midRise / 3#
            q1X = pt1X - slabT * nx1: q1Y = pt1Y - slabT * ny1
            AddSecDim m, "inclined_slab_normal", "A", q1X, q1Y, pt1X, pt1Y, (pt1X + q1X) * 0.5, (pt1Y + q1Y) * 0.5, ""
        End If
        If v.DrawOverallWidth Then
            AddSecDim m, "overall_width", "H", xU0, yBot - slabT, xR0, yBot - slabT, (xU0 + xR0) * 0.5, dimBot2, ""
        End If
    End If

    symMark = Trim$(v.SectionMark)
    If Len(symMark) = 0 Then symMark = "1-1"
    m.caption.enabled = True
    m.caption.minX = xW0: m.caption.maxX = xR1: m.caption.minY = yBot - slabT - downH
    m.caption.titleText = Trim$(v.StairName)
    m.caption.sectionMark = symMark
    m.caption.titleHeight = titleH
    m.caption.dimGap = dimGap
    m.caption.showSymbol = v.DrawSectionSymbol
End Sub

Private Sub BuildParametricSingleSection(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    Dim x0 As Double, y0 As Double, supW As Double, landW As Double, uLand As Double, downH As Double
    Dim n1 As Long, run1 As Double, rise1 As Double, slabT As Double, dimGap As Double, titleH As Double
    Dim span1 As Double, ux1 As Double, uy1 As Double, nx1 As Double, ny1 As Double, soffitDy As Double
    Dim xW0 As Double, xL0 As Double, xF0 As Double, xF1 As Double, xU1 As Double, xW1 As Double
    Dim xKneeBot As Double, xKneeTop As Double, p As CSASecPoly, i As Long, symMark As String
    Dim cover As Double, mainD As Double, mainSp As Double, distD As Double, distSp As Double
    Dim tmpClean As String, markNo As Long, layers As Long
    Dim dots As CSAPath2D, k As Long, barPt As CSAPt2D, dotPt As CSAPt2D, shelfPt As CSAPt2D

    x0 = v.InsertX: y0 = v.InsertY
    supW = IIf(v.SupportWidth > 0#, v.SupportWidth, 200#)
    landW = IIf(v.Landing > 0#, v.Landing, 1200#)
    uLand = IIf(v.UpperLanding > 0#, v.UpperLanding, 1200#)
    downH = IIf(v.BeamDownstand > 0#, v.BeamDownstand, 250#)
    slabT = v.Slab: n1 = v.Flight1Risers: run1 = n1 * v.Tread: rise1 = v.FloorHeight
    dimGap = IIf(v.DimSpacingMm > 0#, v.DimSpacingMm, 400#)
    titleH = IIf(v.TitleHeightMm > 0#, v.TitleHeightMm, 200#)

    xW0 = x0: xL0 = xW0 + supW: xF0 = xL0 + landW: xF1 = xF0 + run1: xU1 = xF1 + uLand: xW1 = xU1 + supW
    m.minX = xW0: m.maxX = xW1: m.minY = y0 - slabT - downH: m.maxY = y0 + rise1 + 250#

    span1 = Sqr(run1 * run1 + rise1 * rise1)
    ux1 = run1 / span1: uy1 = rise1 / span1: nx1 = -uy1: ny1 = ux1
    soffitDy = slabT / (run1 / span1)
    xKneeBot = xF0 + (soffitDy - slabT) * (run1 / rise1)
    xKneeTop = xF1 + (soffitDy - slabT) * (run1 / rise1)
    If xKneeTop > xU1 - 40# Then xKneeTop = xF1

    AddHatchedRect m, xW0, y0 - slabT - downH, xL0, y0 + 250#, CSA_LAYER_CONCRETE
    AddHatchedRect m, xU1, y0 + rise1 - slabT - downH, xW1, y0 + rise1 + 250#, CSA_LAYER_CONCRETE

    InitPoly p, CSA_LAYER_CONCRETE, True
    AddPolyPt p, xL0, y0: AddPolyPt p, xF0, y0
    For i = 0 To n1 - 1
        AddPolyPt p, xF0 + i * v.Tread, y0 + (i + 1) * v.Riser
        AddPolyPt p, xF0 + (i + 1) * v.Tread, y0 + (i + 1) * v.Riser
    Next i
    AddPolyPt p, xU1, y0 + rise1: AddPolyPt p, xU1, y0 + rise1 - slabT
    AddPolyPt p, xKneeTop, y0 + rise1 - slabT: AddPolyPt p, xKneeBot, y0 - slabT
    AddPolyPt p, xL0, y0 - slabT
    CommitPoly m, p

    If v.PreviewRebar Then
        cover = IIf(v.CoverMm > 0#, v.CoverMm, 25#)
        layers = IIf(v.RebarLayers = 1, 1, 2)
        If Not CSA_ParseBar(v.FlightBotBar, mainD, mainSp, tmpClean) Then mainD = 12#: mainSp = 150#
        If Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then distD = 10#: distSp = 200#
        markNo = IIf(v.StartBarMark > 0, v.StartBarMark, 1)

        Dim fBot1 As CSAPt2D, fBot2 As CSAPt2D, fTop1 As CSAPt2D, fTop2 As CSAPt2D
        Dim bK1 As CSAPt2D, bK2 As CSAPt2D, tK1 As CSAPt2D, tK2 As CSAPt2D, dotOff As Double
        fBot1 = CSA_Pt(xKneeBot + cover * nx1, (y0 - slabT) + cover * ny1)
        fBot2 = CSA_Pt(xKneeTop + cover * nx1, (y0 + rise1 - slabT) + cover * ny1)
        fTop1 = CSA_Pt(xF0 - cover * nx1, y0 - cover * ny1)
        fTop2 = CSA_Pt(xF1 - cover * nx1, y0 + rise1 - cover * ny1)
        CSA_AtY fBot1, fBot2, y0 - slabT + cover, bK1
        CSA_AtY fBot1, fBot2, y0 + rise1 - slabT + cover, bK2
        InitPoly p, CSA_LAYER_REBAR, False
        AddPolyPt p, xW0 + cover + 20#, bK1.Y: AddPolyPt p, bK1.X, bK1.Y
        AddPolyPt p, bK2.X, bK2.Y: AddPolyPt p, xW1 - cover - 20#, bK2.Y
        CommitPoly m, p

        dotOff = cover + 0.75 * distD
        BuildStations CSA_Pt(xKneeBot + dotOff * nx1 + 80# * ux1, (y0 - slabT) + dotOff * ny1 + 80# * uy1), _
                      CSA_Pt(xKneeTop + dotOff * nx1 - 80# * ux1, (y0 + rise1 - slabT) + dotOff * ny1 - 80# * uy1), distSp, dots
        For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
        dotPt = dots.pts(dots.count \ 2)
        CSA_AtX fBot1, fBot2, dotPt.X + 50#, barPt
        shelfPt = CalcNotePosition(barPt, dotPt, False, False, True)
        AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightBotBar, v.BarSymbol), False, True
        markNo = markNo + 1
        shelfPt = CalcNotePosition(barPt, dotPt, False, True, True)
        AddCallout m, dotPt.X, dotPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, True
        markNo = markNo + 1

        If layers = 2 Then
            CSA_AtY fTop1, fTop2, y0 - cover, tK1
            CSA_AtY fTop1, fTop2, y0 + rise1 - cover, tK2
            InitPoly p, CSA_LAYER_REBAR, False
            AddPolyPt p, xW0 + cover, y0 - slabT + cover: AddPolyPt p, xW0 + cover, tK1.Y
            AddPolyPt p, tK1.X, tK1.Y: AddPolyPt p, tK2.X, tK2.Y
            AddPolyPt p, xW1 - cover, tK2.Y: AddPolyPt p, xW1 - cover, y0 + rise1 - slabT + cover
            CommitPoly m, p
            BuildStations CSA_Pt(xF0 - dotOff * nx1 + 80# * ux1, y0 - dotOff * ny1 + 80# * uy1), _
                          CSA_Pt(xF1 - dotOff * nx1 - 80# * ux1, y0 + rise1 - dotOff * ny1 - 80# * uy1), distSp, dots
            For k = 0 To dots.count - 1: AddSecDot m, dots.pts(k).X, dots.pts(k).Y, distD, CSA_LAYER_REBAR: Next k
            dotPt = dots.pts(CLng(Int(0.7 * CDbl(dots.count - 1))))
            CSA_AtX fTop1, fTop2, dotPt.X - 50#, barPt
            shelfPt = CalcNotePosition(barPt, dotPt, True, False, False)
            AddCallout m, barPt.X, barPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.FlightTopBar, v.BarSymbol), False, False
            markNo = markNo + 1
            shelfPt = CalcNotePosition(barPt, dotPt, True, True, False)
            AddCallout m, dotPt.X, dotPt.Y, shelfPt.X, shelfPt.Y, CStr(markNo), CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, False
        End If
    End If

    If v.DrawElevations Then
        AddLevelGuide m, xW0 - 500#, xW1 + 500#, y0, v.BottomElevation
        AddLevelGuide m, xW0 - 500#, xW1 + 500#, y0 + rise1, v.TopElevation
    End If

    If v.DrawDimensions Then
        If v.DrawConcreteDetails Then
            AddSecDim m, "lower_landing", "H", xL0, y0 + rise1, xF0, y0 + rise1, xL0, y0 + rise1 + 775#, ""
            AddSecDim m, "flight_run", "H", xF0, y0 + rise1, xF1, y0 + rise1, xF0, y0 + rise1 + 775#, _
                      IIf(v.DrawStepCounts, CStr(n1) & " x " & CSA_TrimZero(v.Tread) & " = <>", "")
            AddSecDim m, "upper_landing", "H", xF1, y0 + rise1, xU1, y0 + rise1, xF1, y0 + rise1 + 775#, ""
            AddSecDim m, "floor_rise", "V", xW0, y0, xW0, y0 + rise1, xW0 - 3# * dimGap, y0 + rise1, ""
            Dim p1X As Double, p1Y As Double, q1X As Double, q1Y As Double
            p1X = xF0 + run1 / 3#: p1Y = y0 + rise1 / 3#
            q1X = p1X - slabT * nx1: q1Y = p1Y - slabT * ny1
            AddSecDim m, "inclined_slab_normal", "A", q1X, q1Y, p1X, p1Y, (p1X + q1X) * 0.5, (p1Y + q1Y) * 0.5, ""
        End If
        If v.DrawOverallWidth Then
            AddSecDim m, "overall_width", "H", xW0, y0 - slabT - downH, xW1, y0 - slabT - downH, _
                      (xW0 + xW1) * 0.5, y0 - slabT - downH - 2# * dimGap, ""
        End If
    End If

    symMark = Trim$(v.SectionMark)
    If Len(symMark) = 0 Then symMark = "1-1"
    m.caption.enabled = True
    m.caption.minX = xW0: m.caption.maxX = xW1: m.caption.minY = y0 - slabT - downH
    m.caption.titleText = Trim$(v.StairName)
    m.caption.sectionMark = symMark
    m.caption.titleHeight = titleH
    m.caption.dimGap = dimGap
    m.caption.showSymbol = v.DrawSectionSymbol
End Sub

' =============================================================================
' MODEL ARRAY BUILDER HELPERS
' =============================================================================
Private Sub ResetSecModel(ByRef m As CSASectionModel)
    m.polyCount = 0: m.lineCount = 0: m.dotCount = 0
    m.dimCount = 0: m.levelCount = 0: m.calloutCount = 0: m.textCount = 0
    m.caption.enabled = False
    Erase m.polys: Erase m.lines: Erase m.dots
    Erase m.dims: Erase m.levels: Erase m.callouts: Erase m.texts
End Sub

Private Sub InitPoly(ByRef p As CSASecPoly, ByVal layerName As String, ByVal isClosed As Boolean)
    Dim i As Long
    p.ptCount = 0: p.layerName = layerName: p.closed = isClosed
    For i = 0 To 127: p.bulges(i) = 0#: Next i
End Sub

Private Sub AddPolyPt(ByRef p As CSASecPoly, ByVal x As Double, ByVal y As Double, _
                      Optional ByVal bulge As Double = 0#)
    If p.ptCount > 127 Then Exit Sub
    p.xs(p.ptCount) = x: p.ys(p.ptCount) = y: p.bulges(p.ptCount) = bulge
    p.ptCount = p.ptCount + 1
End Sub

Private Sub CommitPoly(ByRef m As CSASectionModel, ByRef p As CSASecPoly)
    If p.ptCount < 2 Then Exit Sub
    If m.polyCount = 0 Then
        ReDim m.polys(0 To 0)
    Else
        ReDim Preserve m.polys(0 To m.polyCount)
    End If
    m.polys(m.polyCount) = p
    m.polyCount = m.polyCount + 1
End Sub

Private Sub AddPathPoly(ByRef m As CSASectionModel, ByRef path As CSAPath2D, _
                        ByVal layerName As String, ByVal isClosed As Boolean)
    Dim p As CSASecPoly, i As Long
    InitPoly p, layerName, isClosed
    For i = 0 To path.count - 1
        AddPolyPt p, path.pts(i).X, path.pts(i).Y
    Next i
    CommitPoly m, p
End Sub

Private Sub AddRoundedRectPoly(ByRef m As CSASectionModel, ByRef rBox As CSAPath2D, _
                               ByVal layerName As String)
    Dim p As CSASecPoly, i As Long, b As Double
    InitPoly p, layerName, True
    For i = 0 To rBox.count - 1
        b = IIf(i = 1 Or i = 3 Or i = 5 Or i = 7, QUARTER_BULGE, 0#)
        AddPolyPt p, rBox.pts(i).X, rBox.pts(i).Y, b
    Next i
    CommitPoly m, p
End Sub

Private Sub AddSecLine(ByRef m As CSASectionModel, ByVal x1 As Double, ByVal y1 As Double, _
                       ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String)
    If m.lineCount = 0 Then ReDim m.lines(0 To 0) Else ReDim Preserve m.lines(0 To m.lineCount)
    m.lines(m.lineCount).x1 = x1: m.lines(m.lineCount).y1 = y1
    m.lines(m.lineCount).x2 = x2: m.lines(m.lineCount).y2 = y2
    m.lines(m.lineCount).layerName = layerName
    m.lineCount = m.lineCount + 1
End Sub

Private Sub AddSecDot(ByRef m As CSASectionModel, ByVal cx As Double, ByVal cy As Double, _
                      ByVal trueDiamMm As Double, ByVal layerName As String)
    If m.dotCount = 0 Then ReDim m.dots(0 To 0) Else ReDim Preserve m.dots(0 To m.dotCount)
    m.dots(m.dotCount).cx = cx: m.dots(m.dotCount).cy = cy
    m.dots(m.dotCount).trueDiamMm = trueDiamMm
    m.dots(m.dotCount).layerName = layerName
    m.dotCount = m.dotCount + 1
End Sub

Private Sub AddHatchedRect(ByRef m As CSASectionModel, ByVal x1 As Double, ByVal y1 As Double, _
                           ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String)
    Dim p As CSASecPoly, w As Double, h As Double, spacing As Double, d As Double
    Dim sx1 As Double, sy1 As Double, sx2 As Double, sy2 As Double
    InitPoly p, layerName, True
    AddPolyPt p, x1, y1: AddPolyPt p, x2, y1: AddPolyPt p, x2, y2: AddPolyPt p, x1, y2
    CommitPoly m, p
    w = x2 - x1: h = y2 - y1: spacing = 110#
    If w > 0# And h > 0# Then
        d = spacing
        Do While d < w + h
            sx1 = x1 + IIf(d <= h, 0#, d - h)
            sy1 = y1 + IIf(d <= h, d, h)
            sx2 = x1 + IIf(d <= w, d, w)
            sy2 = y1 + IIf(d <= w, 0#, d - w)
            AddSecLine m, sx1, sy1, sx2, sy2, CSA_LAYER_HATCH
            d = d + spacing
        Loop
    End If
End Sub

Private Sub AddCallout(ByRef m As CSASectionModel, ByVal tx As Double, ByVal ty As Double, _
                       ByVal sx As Double, ByVal sy As Double, ByVal markText As String, _
                       ByVal barSpecText As String, ByVal isDot As Boolean, ByVal isRight As Boolean)
    If m.calloutCount = 0 Then ReDim m.callouts(0 To 0) Else ReDim Preserve m.callouts(0 To m.calloutCount)
    m.callouts(m.calloutCount).targetX = tx: m.callouts(m.calloutCount).targetY = ty
    m.callouts(m.calloutCount).shelfX = sx: m.callouts(m.calloutCount).shelfY = sy
    m.callouts(m.calloutCount).markText = markText
    m.callouts(m.calloutCount).barSpecText = barSpecText
    m.callouts(m.calloutCount).isDot = isDot
    m.callouts(m.calloutCount).isRight = isRight
    m.callouts(m.calloutCount).layerName = CSA_LAYER_NOTE
    m.calloutCount = m.calloutCount + 1
End Sub

Private Sub AddLevelGuide(ByRef m As CSASectionModel, ByVal xLeft As Double, ByVal xRight As Double, _
                          ByVal y As Double, ByVal elevM As Double)
    If m.levelCount = 0 Then ReDim m.levels(0 To 0) Else ReDim Preserve m.levels(0 To m.levelCount)
    m.levels(m.levelCount).xLeft = xLeft
    m.levels(m.levelCount).xRight = xRight
    m.levels(m.levelCount).y = y
    m.levels(m.levelCount).elevText = CSA_FormatElevation(elevM)
    m.levels(m.levelCount).guideLayer = CSA_LAYER_GRID
    m.levels(m.levelCount).blockLayer = CSA_LAYER_LEVEL
    m.levelCount = m.levelCount + 1
End Sub

Private Sub AddSecDim(ByRef m As CSASectionModel, ByVal specName As String, ByVal kind As String, _
                      ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                      ByVal locX As Double, ByVal locY As Double, ByVal overrideText As String)
    Dim meas As Double
    If kind = "H" Then
        meas = Abs(x2 - x1)
    ElseIf kind = "V" Then
        meas = Abs(y2 - y1)
    Else
        meas = CSA_Dist2D(CSA_Pt(x1, y1), CSA_Pt(x2, y2))
    End If
    If meas <= 0.000001 Then Exit Sub
    If m.dimCount = 0 Then ReDim m.dims(0 To 0) Else ReDim Preserve m.dims(0 To m.dimCount)
    m.dims(m.dimCount).specName = specName
    m.dims(m.dimCount).kind = kind
    m.dims(m.dimCount).x1 = x1: m.dims(m.dimCount).y1 = y1
    m.dims(m.dimCount).x2 = x2: m.dims(m.dimCount).y2 = y2
    m.dims(m.dimCount).locX = locX: m.dims(m.dimCount).locY = locY
    m.dims(m.dimCount).overrideText = overrideText
    m.dims(m.dimCount).layerName = CSA_LAYER_DIM
    m.dimCount = m.dimCount + 1
    AddShortFeet m, kind, x1, y1, x2, y2, locX, locY
End Sub

Private Sub AddShortFeet(ByRef m As CSASectionModel, ByVal kind As String, _
                         ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, _
                         ByVal locX As Double, ByVal locY As Double)
    ' Exact port of csad:short-feet (up to 200 mm toward measurement point).
    Dim ax As Double, ay As Double, nx As Double, ny As Double, span As Double
    Dim i As Long, p As CSAPt2D, foot As CSAPt2D, tail As CSAPt2D, amt As Double, lim As Double
    If kind = "H" Then
        ax = 1#: ay = 0#
    ElseIf kind = "V" Then
        ax = 0#: ay = 1#
    Else
        span = CSA_Dist2D(CSA_Pt(x1, y1), CSA_Pt(x2, y2))
        If span < 0.000001 Then Exit Sub
        ax = (x2 - x1) / span: ay = (y2 - y1) / span
    End If
    nx = -ay: ny = ax
    For i = 0 To 1
        If i = 0 Then p = CSA_Pt(x1, y1) Else p = CSA_Pt(x2, y2)
        amt = (locX - p.X) * nx + (locY - p.Y) * ny
        If Abs(amt) > 0.001 Then
            foot = CSA_Pt(p.X + amt * nx, p.Y + amt * ny)
            lim = IIf(Abs(amt) < FOOT_LIMIT, Abs(amt), FOOT_LIMIT)
            tail = CSA_AdvancePt(foot, p, lim)
            AddSecLine m, foot.X, foot.Y, tail.X, tail.Y, CSA_LAYER_DIM
        End If
    Next i
End Sub

Private Sub AddSecText(ByRef m As CSASectionModel, ByVal x As Double, ByVal y As Double, _
                       ByVal height As Double, ByVal caption As String, _
                       ByVal layerName As String, ByVal centered As Boolean)
    If m.textCount = 0 Then ReDim m.texts(0 To 0) Else ReDim Preserve m.texts(0 To m.textCount)
    m.texts(m.textCount).x = x: m.texts(m.textCount).y = y
    m.texts(m.textCount).height = height: m.texts(m.textCount).caption = caption
    m.texts(m.textCount).layerName = layerName: m.texts(m.textCount).centered = centered
    m.textCount = m.textCount + 1
End Sub
