Attribute VB_Name = "modCSAStairPlanGeom"
Option Explicit

' Pure 2D Plan View v2 geometry builder (zero ActiveX dependency).
' Synchronized 1:1 with DST Section parameters for 1-Flight, 2-Flight (U-stair),
' and 3-Flight stairs:
' - Beams DT1..DT4 on 09-CSA-Beam (DASHED) + ANSI32 hatch (05-CSA-Hatch, 10x section hatch scale, 30% dimmed)
'   with beam labels placed ABOVE beam rectangles clear of hatch
' - Native Cao do elevation blocks @ 1.4x section scale at exact Section landing elevations (Bottom / Top)
' - Angled double breakline + central zig-zag on 22-CSA-NC with exact gap-trimmed solid & dashed treads
' - Walking arrow stopping strictly before the breakline with filled 20-degree apex arrowhead
' - Step numbering (ALL / ODD / OFF) synced 1:1 with Section FlightSteps per flight
' - Single dynamic MATCATSAN1 section cut block @ 1.4x scale (att A = StairName, att S-111 = SectionMark)
' - Native KH grid bubble blocks (TRUC att @ 3.5mm printed height) + CAD grid-tied Dim chains

Public Type CSAPlanLine
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    layerName As String
    linetypeName As String
    ltScale As Double
End Type

Public Type CSAPlanRect
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    layerName As String
    hatched As Boolean
    linetypeName As String
    hatchPattern As String
    hatchScale As Double
    transparencyPct As Long
End Type

Public Type CSAPlanCircle
    cx As Double
    cy As Double
    radius As Double
    layerName As String
    filled As Boolean
End Type

Public Type CSAPlanArrow
    tipX As Double
    tipY As Double
    p1X As Double
    p1Y As Double
    p2X As Double
    p2Y As Double
    layerName As String
End Type

Public Type CSAPlanLevel
    x As Double
    y As Double
    elevText As String
    blkScale As Double
    layerName As String
End Type

Public Type CSAPlanText
    x As Double
    y As Double
    height As Double
    caption As String
    layerName As String
    centered As Boolean
    rotationRad As Double
    colorIndex As Integer
End Type

Public Type CSAPlanDim
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    locX As Double
    locY As Double
    angleRad As Double
    layerName As String
    overrideText As String
End Type

Public Type CSAPlanCutSym
    x As Double
    y As Double
    x2 As Double
    y2 As Double
    mark As String
    stairName As String
    lookDir As String     ' "L", "R", "U", "D"
    blkScale As Double
    layerName As String
End Type

Public Type CSAPlanGrid
    isVertical As Boolean
    coord As Double
    spanStart As Double
    spanEnd As Double
    label As String
    bubbleAtStart As Boolean
    layerName As String
End Type

Public Type CSAPlanModel
    lines() As CSAPlanLine
    lineCount As Long
    rects() As CSAPlanRect
    rectCount As Long
    circles() As CSAPlanCircle
    circleCount As Long
    arrows() As CSAPlanArrow
    arrowCount As Long
    levels() As CSAPlanLevel
    levelCount As Long
    texts() As CSAPlanText
    textCount As Long
    dims() As CSAPlanDim
    dimCount As Long
    cutSyms() As CSAPlanCutSym
    cutSymCount As Long
    grids() As CSAPlanGrid
    gridCount As Long
    hasTitle As Boolean
    titleX As Double
    titleY As Double
    titleHeight As Double
    titleText As String
    titleScaleText As String
    scaleText As String
    scaleDenom As Double
    titleLayer As String
    stairMinX As Double
    stairMinY As Double
    stairMaxX As Double
    stairMaxY As Double
    minX As Double
    minY As Double
    maxX As Double
    maxY As Double
End Type

' Optional CAD grid axes supplied by modCSAStairPlanDraw before CSA_BuildPlanModel
Public gCSAPlanPickedX() As CSAGridRef
Public gCSAPlanPickedXCount As Long
Public gCSAPlanPickedY() As CSAGridRef
Public gCSAPlanPickedYCount As Long

Private Const PI_HALF As Double = 1.5707963267949
Private Const PI_VAL As Double = 3.14159265358979
Private Const ARROW_HALF_RAD As Double = 0.174532925199433 ' 10 deg -> 20 deg total apex angle
Private Const BREAK_GAP As Double = 32#

Public Sub CSA_ClearPlanPickedGrids()
    gCSAPlanPickedXCount = 0
    gCSAPlanPickedYCount = 0
    Erase gCSAPlanPickedX
    Erase gCSAPlanPickedY
End Sub

Public Sub CSA_SetPlanPickedGrids(ByRef gx() As CSAGridRef, ByVal gxCnt As Long, _
                                  ByRef gy() As CSAGridRef, ByVal gyCnt As Long)
    Dim i As Long
    CSA_ClearPlanPickedGrids
    If gxCnt > 0 Then
        ReDim gCSAPlanPickedX(0 To gxCnt - 1)
        For i = 0 To gxCnt - 1
            gCSAPlanPickedX(i) = gx(i)
        Next i
        gCSAPlanPickedXCount = gxCnt
    End If
    If gyCnt > 0 Then
        ReDim gCSAPlanPickedY(0 To gyCnt - 1)
        For i = 0 To gyCnt - 1
            gCSAPlanPickedY(i) = gy(i)
        Next i
        gCSAPlanPickedYCount = gyCnt
    End If
End Sub

Public Sub CSA_BuildPlanModel(ByRef v As CSAStairInput, ByRef m As CSAPlanModel)
    Dim scDenom As Double, scMult As Double, gridScale As Double, symScale As Double
    Dim beamHatchSc As Double, titleText As String, mark As String, stCode As String

    ResetModel m
    scDenom = CSA_ParseScaleDenom(v.ScaleText)
    scMult = scDenom / 25#
    If scMult < 0.5 Then scMult = 1#
    gridScale = scDenom / 100#
    symScale = gridScale * CSA_PLAN_SYM_SCALE_MULT ' 1.4x section symbol scale (0.35 @ 1/25, 0.70 @ 1/50)
    beamHatchSc = IIf(v.HatchScale > 0#, v.HatchScale, scDenom / 2#) * 10#

    m.scaleDenom = scDenom
    m.scaleText = CSA_FormatScaleSlash(v.ScaleText)

    mark = Trim$(v.SectionMark)
    If Len(mark) = 0 Then mark = "1-1"
    stCode = Trim$(v.StairName)
    If Len(stCode) = 0 Then stCode = "ST01"

    If v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
        BuildSingleFlightPlan v, m, stCode, mark, scMult, gridScale, symScale, beamHatchSc
    ElseIf v.StairType = CSA_TYPE_THREE_FLIGHT Then
        BuildThreeFlightPlan v, m, stCode, mark, scMult, gridScale, symScale, beamHatchSc
    Else
        BuildTwoFlightPlan v, m, stCode, mark, scMult, gridScale, symScale, beamHatchSc
    End If

    ' Underlined Plan Title + RED scale line below
    titleText = Trim$(v.StairName)
    If Len(titleText) = 0 Then titleText = "1"
    If CSA_CurrentLang() = CSA_LANG_VI Then
        If StrComp(Left$(titleText, 6), "THANG ", vbTextCompare) = 0 Then
            titleText = Trim$(Mid$(titleText, 7))
            If Len(titleText) = 0 Then titleText = Trim$(v.StairName)
        End If
    End If
    m.hasTitle = True
    m.titleHeight = IIf(v.TitleHeightMm > 0#, v.TitleHeightMm, 180#)
    m.titleText = CSA_Tr("CAD_TITLE_PLAN") & titleText
    m.titleScaleText = CSA_Tr("CAD_SCALE_PREFIX") & m.scaleText
    m.titleLayer = CSA_LAYER_TEXT

    If v.PlanRotate90 Then
        RotatePlanModel90 m, v.InsertX, v.InsertY, (v.StairType = CSA_TYPE_TWO_FLIGHT)
    End If
End Sub

' =============================================================================
' EXAMPLE 1: TWO-FLIGHT U-STAIR PLAN (VERTICAL ORIENTATION MATCHING ST-01)
' =============================================================================
Private Sub BuildTwoFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                               ByVal stCode As String, ByVal mark As String, _
                               ByVal scMult As Double, ByVal gridScale As Double, _
                               ByVal symScale As Double, ByVal beamHatchSc As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, gap As Double, innerW As Double, wallT As Double, wallL As Double, wallR As Double
    Dim l1 As Double, l2 As Double, l3 As Double, totalL As Double
    Dim n1 As Long, n2 As Long, n2Loop As Long, tread As Double
    Dim xF1L As Double, xF1R As Double, xF2L As Double, xF2R As Double
    Dim yL1 As Double, yL2 As Double, yTop As Double
    Dim cutMid As Double, cutYL As Double, cutYR As Double, cutDx As Double, cutDy As Double, cutLen As Double, nyCut As Double
    Dim yShift As Double, yVisL As Double, yVisR As Double, yHidL As Double, yHidR As Double
    Dim yPos As Double, yMid As Double, xVisSplit As Double, xHidSplit As Double
    Dim i As Long, stepNo As Long, stepModeU As String, showHidden As Boolean, isAbove As Boolean
    Dim wX1 As Double, wX2 As Double, wYLand As Double, wYEnd As Double
    Dim cutX As Double, bW As Double, bH As Double, lblOffY As Double
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long
    Dim xDim1 As Double, xDim2 As Double, yDim1 As Double, yDim2 As Double, yDimOrigin As Double, stepOv As String

    x0 = v.InsertX: y0 = v.InsertY
    wFlight = IIf(v.FlightWidthMm > 200#, v.FlightWidthMm, IIf(v.Width > 200#, v.Width, 1200#))
    gap = IIf(v.WellGap >= 0#, v.WellGap, 200#)
    innerW = 2# * wFlight + gap
    wallT = IIf(v.PlanWallThicknessMm > 0#, v.PlanWallThicknessMm, 0#)
    wallL = IIf(v.PlanWallLeft And wallT > 1#, wallT, 0#)
    wallR = IIf(v.PlanWallRight And wallT > 1#, wallT, 0#)

    n1 = IIf(v.Flight1Risers > 0, v.Flight1Risers, IIf(v.LowerSteps + v.FlightSteps > 0, v.LowerSteps + v.FlightSteps, 12))
    n2 = IIf(v.Flight2Risers > 0, v.Flight2Risers, n1)
    If v.Tread > 50# Then
        tread = v.Tread
    ElseIf v.FlightRunLen > 100# And v.FlightSteps > 0 Then
        tread = v.FlightRunLen / CDbl(v.FlightSteps)
    Else
        tread = 280#
    End If
    l1 = IIf(v.LowerLandingLen > 0#, v.LowerLandingLen, IIf(v.UpperLanding > 0#, v.UpperLanding, 1500#))
    l2 = CDbl(n1) * tread
    l3 = IIf(v.UpperLandingLen > 0#, v.UpperLandingLen, IIf(v.Landing > 0#, v.Landing, 1500#))
    totalL = l1 + l2 + l3

    xF1L = x0: xF1R = x0 + wFlight
    xF2L = xF1R + gap: xF2R = x0 + innerW
    yL1 = y0 + l1: yL2 = yL1 + l2: yTop = y0 + totalL

    stepModeU = NormalizeStepNumMode(v.PlanStepNumMode)
    showHidden = v.PlanShowHiddenSteps
    lblOffY = 75# * scMult

    ' 1. Resolve CAD grid axes (picked from CAD or auto-aligned to outer beams / active side walls)
    ResolvePlanGrids gx, gxN, gy, gyN, _
                     x0 - wallL * 0.5, x0 + innerW + wallR * 0.5, _
                     y0 + IIf(v.LowOuterBeamW > 0.5, v.LowOuterBeamW * 0.5, 0#), _
                     yTop - IIf(v.UpOuterBeamW > 0.5, v.UpOuterBeamW * 0.5, 0#), _
                     "1", "2", "A", "B"

    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - 700#, yTop + 1320#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, x0 - wallL - 1550#, x0 + innerW + wallR + 700#, gy(i).label, True
    Next i

    ' 2. Optional left / right side walls with 45-deg concrete hatch (05-CSA-Hatch)
    If wallL > 1# Then
        AddRect m, x0 - wallL, y0, x0, yTop, CSA_LAYER_PLAN, True, ""
    End If
    If wallR > 1# Then
        AddRect m, x0 + innerW, y0, x0 + innerW + wallR, yTop, CSA_LAYER_PLAN, True, ""
    End If

    ' 3. Beams DT1..DT4 synchronized 1:1 with Section: DASHED 09-CSA-Beam + ANSI32 hatch (10x, 30% dimmed)
    '    Labels moved ABOVE each beam rectangle so they never overlap the ANSI32 hatch.
    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowOuterBeamW > 0.5 Then
        bW = v.LowOuterBeamW
        AddRect m, x0, y0, x0 + innerW, y0 + bW, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, x0 + innerW * 0.5, y0 + bW + lblOffY, 90# * scMult, FormatBeamLabel("DT1", bW, bH), CSA_LAYER_TEXT, True
    End If
    If v.LowInnerBeamW > 0.5 Then
        bW = v.LowInnerBeamW
        AddRect m, x0, yL1 - bW, x0 + innerW, yL1, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xF2L + wFlight * 0.5, yL1 - bW - lblOffY, 90# * scMult, FormatBeamLabel("DT2", bW, bH), CSA_LAYER_TEXT, True
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpInnerBeamW > 0.5 Then
        bW = v.UpInnerBeamW
        AddRect m, x0, yL2, x0 + innerW, yL2 + bW, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, x0 + innerW * 0.5, yL2 + bW + lblOffY, 90# * scMult, FormatBeamLabel("DT3", bW, bH), CSA_LAYER_TEXT, True
    End If
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, x0, yTop - bW, x0 + innerW, yTop, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, x0 + innerW * 0.5, yTop + lblOffY, 90# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True
    End If

    ' 4. Stairwell outer outline & stairwell gap with opening X-cross on 05-CSA-Hatch
    AddRect m, x0, y0, x0 + innerW, yTop, CSA_LAYER_PLAN, False, ""
    If gap > 1# Then
        AddRect m, xF1R, yL1, xF2L, yL2, CSA_LAYER_PLAN, False, ""
        AddLine m, xF1R, yL1, xF2L, yL2, CSA_LAYER_HATCH
        AddLine m, xF1R, yL2, xF2L, yL1, CSA_LAYER_HATCH
    End If

    ' 5. Flight 1 treads (left, going UP +Y, all solid) + step numbers 1..n1
    For i = 0 To n1
        yPos = yL1 + CDbl(i) * tread
        AddLine m, xF1L, yPos, xF1R, yPos, CSA_LAYER_PLAN
        If i < n1 And ShouldLabelStep(i + 1, stepModeU) Then
            AddText m, xF1L + 150#, yPos + tread * 0.5, 90# * scMult, CStr(i + 1), CSA_LAYER_TEXT, True
        End If
    Next i

    ' 6. Flight 2 treads (right, rising from mid-landing to upper floor) with double-breakline gap trim.
    '    When PlanShowHiddenSteps = True, always draw the dashed upper-flight treads below the breakline
    '    spanning full flight run (Max(n2, n1)) so the upper flight continuation is clearly visible.
    If n2 >= 1 And n2 <= 4 Then
        cutMid = CDbl(n2) + 0.15
    Else
        cutMid = 1.8
    End If
    cutYL = yL2 - (cutMid + 0.65) * tread
    cutYR = yL2 - (cutMid - 0.65) * tread
    If cutYR > yL2 - 0.35 * tread Then cutYR = yL2 - 0.35 * tread
    If cutYL < yL1 + 0.5 * tread Then cutYL = yL1 + 0.5 * tread
    If cutYL >= cutYR - 0.3 * tread Then cutYL = cutYR - 0.8 * tread
    If cutYL < yL1 + 0.35 * tread Then cutYL = yL1 + 0.35 * tread
    cutDx = xF2R - xF2L
    cutDy = cutYR - cutYL
    cutLen = Sqr(cutDx * cutDx + cutDy * cutDy)
    nyCut = IIf(cutLen > 1#, cutDx / cutLen, 1#)
    yShift = (BREAK_GAP * 0.5) / nyCut
    yVisL = cutYL + yShift: yVisR = cutYR + yShift ' Upper breakline (visible solid boundary)
    yHidL = cutYL - yShift: yHidR = cutYR - yShift ' Lower breakline (hidden dashed boundary)

    n2Loop = IIf(showHidden And n2 < n1, n1, n2)
    For i = 0 To n2Loop
        yPos = yL2 - CDbl(i) * tread
        If yPos < yL1 - 1# Then Exit For

        ' Visible solid segment (strictly ABOVE upper breakline yVis)
        If i <= n2 Then
            If yPos >= yVisR - 0.5 Then
                AddLine m, xF2L, yPos, xF2R, yPos, CSA_LAYER_PLAN
            ElseIf yPos > yVisL + 0.5 Then
                xVisSplit = xF2L + ((yPos - yVisL) / (yVisR - yVisL)) * cutDx
                If xVisSplit > xF2L + 4# Then
                    AddLine m, xF2L, yPos, xVisSplit, yPos, CSA_LAYER_PLAN
                End If
            End If
        End If

        ' Hidden dashed segment (strictly BELOW lower breakline yHid -> upper flight to next floor)
        If showHidden Then
            If yPos <= yHidL + 0.5 Then
                AddLine m, xF2L, yPos, xF2R, yPos, CSA_LAYER_PLAN, "DASHED", gridScale
            ElseIf yPos < yHidR - 0.5 Then
                xHidSplit = xF2L + ((yPos - yHidL) / (yHidR - yHidL)) * cutDx
                If xHidSplit < xF2R - 4# Then
                    AddLine m, xHidSplit, yPos, xF2R, yPos, CSA_LAYER_PLAN, "DASHED", gridScale
                End If
            End If
        End If

        ' Step number on Flight 2
        If i < n2Loop Then
            stepNo = n1 + i + 1
            yMid = yPos - tread * 0.5
            If yMid >= yL1 Then
                isAbove = (yMid < cutYL + (150# / wFlight) * cutDy)
                If ((Not isAbove And i < n2) Or showHidden) And ShouldLabelStep(stepNo, stepModeU) Then
                    AddText m, xF2L + 150#, yMid, 90# * scMult, CStr(stepNo), CSA_LAYER_TEXT, True
                End If
            End If
        End If
    Next i

    ' Angled double breakline with central zig-zag on Flight 2 (22-CSA-NC)
    AddAngledBreakline m, xF2L, cutYL, xF2R, cutYR, CSA_LAYER_CUT

    ' 7. Walking path arrow: stops STRICTLY BEFORE the breakline (visible steps only) + filled 20-deg arrowhead
    wX1 = xF1L + wFlight * 0.5
    wX2 = xF2L + wFlight * 0.5
    wYLand = yL2 + l3 * 0.56
    wYEnd = yVisL + ((wX2 - xF2L) / cutDx) * (yVisR - yVisL)
    If wYEnd > yL2 - 80# Then wYEnd = yL2 - 80#
    AddCircle m, wX1, yL1 + tread * 0.5, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, wX1, yL1 + tread * 0.5, wX1, wYLand, CSA_LAYER_SYMBOL
    AddLine m, wX1, wYLand, wX2, wYLand, CSA_LAYER_SYMBOL
    AddLine m, wX2, wYLand, wX2, wYEnd, CSA_LAYER_SYMBOL
    AddFilledArrowHead m, wX2, wYEnd, -PI_HALF, 155#

    ' 8. Native Cao do elevation blocks (1.4x section scale) at EXACT Section landing elevations (no stair name / FFL text)
    AddPlanLevel m, x0 + innerW * 0.5, y0 + l1 * 0.48, CSA_FormatElevation(v.BottomElevation), symScale
    AddPlanLevel m, x0 + innerW * 0.5, yL2 + l3 * 0.5, CSA_FormatElevation(v.TopElevation), symScale

    ' 9. Single dynamic MATCATSAN1 section cut (vertical along Flight 1, scale = 1.4x, att A = StairName, S-111 = Mark)
    cutX = xF1L + wFlight * 0.65
    AddSectionCut m, cutX, y0 - 380#, cutX, yTop + 380#, stCode, mark, "L", symScale

    ' 10. Auto-tied Plan Dimensions (04-CSA-Dim) with shortened top dim legs clear of DT4 beam text
    If v.DrawDimensions Then
        xDim1 = x0 - wallL - 500#
        xDim2 = x0 - wallL - 950#
        yDimOrigin = IIf(v.UpOuterBeamW > 0.5, yTop + lblOffY + 135# * scMult, yTop)
        yDim1 = yTop + 560#
        yDim2 = yTop + 980#
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(n1) & " " & CSA_Tr("CAD_STEPS_UNIT")

        If gyN >= 1 And Abs(gy(0).coord - y0) > 1# Then
            AddDimV m, xDim1, gy(0).coord, y0, x0 - wallL, ""
        End If
        AddDimV m, xDim1, y0, yL1, x0 - wallL, ""
        AddDimV m, xDim1, yL1, yL2, x0 - wallL, stepOv
        AddDimV m, xDim1, yL2, yTop, x0 - wallL, ""
        If gyN >= 2 And Abs(yTop - gy(gyN - 1).coord) > 1# Then
            AddDimV m, xDim1, yTop, gy(gyN - 1).coord, x0 - wallL, ""
        End If
        If gyN >= 2 Then
            For i = 0 To gyN - 2
                AddDimV m, xDim2, gy(i).coord, gy(i + 1).coord, x0 - wallL, ""
            Next i
        Else
            AddDimV m, xDim2, y0, yTop, x0 - wallL, ""
        End If

        If gxN >= 1 And Abs(gx(0).coord - x0) > 1# Then
            AddDimH m, gx(0).coord, x0, yDim1, yDimOrigin, ""
        End If
        AddDimH m, xF1L, xF1R, yDim1, yDimOrigin, ""
        If gap > 1# Then AddDimH m, xF1R, xF2L, yDim1, yDimOrigin, ""
        AddDimH m, xF2L, xF2R, yDim1, yDimOrigin, ""
        If gxN >= 2 And Abs(xF2R - gx(gxN - 1).coord) > 1# Then
            AddDimH m, xF2R, gx(gxN - 1).coord, yDim1, yDimOrigin, ""
        End If
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yDim2, yDimOrigin, ""
            Next i
        Else
            AddDimH m, x0, x0 + innerW, yDim2, yDimOrigin, ""
        End If
    End If

    m.titleX = x0 + innerW * 0.5
    m.titleY = y0 - 920#
    m.stairMinX = x0 - wallL: m.stairMaxX = x0 + innerW + wallR
    m.stairMinY = y0 - 450#: m.stairMaxY = yTop + 450#
    m.minX = x0 - wallL - 1800#: m.maxX = x0 + innerW + wallR + 700#
    m.minY = y0 - 1350#: m.maxY = yTop + 1620#
End Sub

' =============================================================================
' EXAMPLE 2: SINGLE-FLIGHT STRAIGHT PLAN (HORIZONTAL ORIENTATION MATCHING ST-02)
' =============================================================================
Private Sub BuildSingleFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                                  ByVal stCode As String, ByVal mark As String, _
                                  ByVal scMult As Double, ByVal gridScale As Double, _
                                  ByVal symScale As Double, ByVal beamHatchSc As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, wallT As Double, wallTop As Double, wallBot As Double, slabWing As Double
    Dim nSteps As Long, tread As Double, l2 As Double, l3 As Double
    Dim xSlabL As Double, xStep0 As Double, xLand0 As Double, xEnd As Double
    Dim cutXB As Double, cutXT As Double, cutDx As Double, cutDy As Double, cutLen As Double, nxCut As Double
    Dim xShift As Double, xVisB As Double, xVisT As Double, xHidB As Double, xHidT As Double
    Dim xPos As Double, xMid As Double, yVisSplit As Double, yHidSplit As Double
    Dim i As Long, stepModeU As String, showHidden As Boolean, isAbove As Boolean
    Dim wY As Double, wXEnd As Double, cutY As Double, midY As Double
    Dim bW As Double, bH As Double, wallStartX As Double
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long
    Dim yDim1 As Double, yDim2 As Double, xDim1 As Double, xDim2 As Double, stepOv As String

    x0 = v.InsertX: y0 = v.InsertY
    wFlight = IIf(v.FlightWidthMm > 200#, v.FlightWidthMm, IIf(v.Width > 200#, v.Width, 1400#))
    wallT = IIf(v.PlanWallThicknessMm > 0#, v.PlanWallThicknessMm, 0#)
    wallTop = IIf(v.PlanWallLeft And wallT > 1#, wallT, 0#)
    wallBot = IIf(v.PlanWallRight And wallT > 1#, wallT, 0#)
    slabWing = 900#

    nSteps = IIf(v.Flight1Risers > 0, v.Flight1Risers, IIf(v.LowerSteps + v.FlightSteps > 0, v.LowerSteps + v.FlightSteps, 12))
    If v.Tread > 50# Then
        tread = v.Tread
    ElseIf v.FlightRunLen > 100# And v.FlightSteps > 0 Then
        tread = v.FlightRunLen / CDbl(v.FlightSteps)
    Else
        tread = 280#
    End If
    l2 = CDbl(nSteps) * tread
    l3 = IIf(v.UpperLandingLen > 0#, v.UpperLandingLen, IIf(v.UpperLanding > 0#, v.UpperLanding, 1500#))

    xSlabL = x0 - slabWing
    xStep0 = x0
    xLand0 = x0 + l2
    xEnd = xLand0 + l3

    stepModeU = NormalizeStepNumMode(v.PlanStepNumMode)
    showHidden = v.PlanShowHiddenSteps

    ' 1. Resolve CAD grids (vertical 1, 2 along run; horizontal A, B across width)
    ResolvePlanGrids gx, gxN, gy, gyN, _
                     xStep0 - IIf(v.LowInnerBeamW > 0.5, v.LowInnerBeamW * 0.5, 0#), _
                     xEnd - IIf(v.UpOuterBeamW > 0.5, v.UpOuterBeamW * 0.5, 0#), _
                     y0 - wallBot * 0.5, y0 + wFlight + wallTop * 0.5, _
                     "1", "2", "A", "B"

    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - wallBot - 900#, y0 + wFlight + wallTop + 1350#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, xSlabL - 1350#, xEnd + 750#, gy(i).label, True
    Next i

    ' 2. Optional top (left) & bottom (right) side walls with concrete hatch
    wallStartX = xStep0 - IIf(v.LowInnerBeamW > 0#, v.LowInnerBeamW, 200#)
    If wallTop > 1# Then
        AddRect m, wallStartX, y0 + wFlight, xEnd, y0 + wFlight + wallTop, CSA_LAYER_PLAN, True, ""
    End If
    If wallBot > 1# Then
        AddRect m, wallStartX, y0 - wallBot, xEnd, y0, CSA_LAYER_PLAN, True, ""
    End If

    ' 3. Left lower-floor slab wing + vertical zig-zag breakline
    AddLine m, xSlabL, y0, xStep0, y0, CSA_LAYER_PLAN
    AddLine m, xSlabL, y0 + wFlight, xStep0, y0 + wFlight, CSA_LAYER_PLAN
    midY = y0 + wFlight * 0.5
    AddLine m, xSlabL, y0 - 70#, xSlabL, midY - 65#, CSA_LAYER_CUT
    AddLine m, xSlabL, midY - 65#, xSlabL - 50#, midY - 18#, CSA_LAYER_CUT
    AddLine m, xSlabL - 50#, midY - 18#, xSlabL + 50#, midY + 18#, CSA_LAYER_CUT
    AddLine m, xSlabL + 50#, midY + 18#, xSlabL, midY + 65#, CSA_LAYER_CUT
    AddLine m, xSlabL, midY + 65#, xSlabL, y0 + wFlight + 70#, CSA_LAYER_CUT

    ' 4. Beams DT2, DT3, DT4: DASHED 09-CSA-Beam + ANSI32 hatch (10x, 30% dimmed)
    '    Labels rotated 90 deg (PI_HALF) parallel alongside each vertical beam, clear of hatch.
    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowInnerBeamW > 0.5 Then
        bW = v.LowInnerBeamW
        AddRect m, xStep0 - bW, y0, xStep0, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xStep0 - bW - 85# * scMult, y0 + wFlight * 0.5, 90# * scMult, FormatBeamLabel("DT2", bW, bH), CSA_LAYER_TEXT, True, PI_HALF
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpInnerBeamW > 0.5 Then
        bW = v.UpInnerBeamW
        AddRect m, xLand0, y0, xLand0 + bW, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xLand0 + bW + 85# * scMult, y0 + wFlight * 0.5, 90# * scMult, FormatBeamLabel("DT3", bW, bH), CSA_LAYER_TEXT, True, PI_HALF
    End If
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, xEnd - bW, y0, xEnd, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xEnd + 95# * scMult, y0 + wFlight * 0.5, 90# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True, PI_HALF
    End If

    ' 5. Flight & upper landing outline + treads with EXACT double-breakline gap trim
    AddRect m, xStep0, y0, xEnd, y0 + wFlight, CSA_LAYER_PLAN, False, ""
    cutXB = xStep0 + CDbl(nSteps) * 0.52 * tread
    cutXT = cutXB + 1.5 * tread
    If cutXT > xLand0 - 0.5 * tread Then cutXT = xLand0 - 0.5 * tread
    cutDx = cutXT - cutXB
    cutDy = wFlight
    cutLen = Sqr(cutDx * cutDx + cutDy * cutDy)
    nxCut = IIf(cutLen > 1#, cutDy / cutLen, 1#)
    xShift = (BREAK_GAP * 0.5) / nxCut
    xVisB = cutXB - xShift: xVisT = cutXT - xShift ' Left breakline (visible solid boundary)
    xHidB = cutXB + xShift: xHidT = cutXT + xShift ' Right breakline (hidden dashed boundary)

    For i = 0 To nSteps
        xPos = xStep0 + CDbl(i) * tread
        ' Visible solid segment (strictly LEFT of xVis)
        If xPos <= xVisB + 0.5 Then
            AddLine m, xPos, y0, xPos, y0 + wFlight, CSA_LAYER_PLAN
        ElseIf xPos < xVisT - 0.5 Then
            yVisSplit = y0 + ((xPos - xVisB) / (xVisT - xVisB)) * wFlight
            If yVisSplit < y0 + wFlight - 4# Then
                AddLine m, xPos, yVisSplit, xPos, y0 + wFlight, CSA_LAYER_PLAN
            End If
        End If
        ' Hidden dashed segment (strictly RIGHT of xHid)
        If showHidden Then
            If xPos >= xHidT - 0.5 Then
                AddLine m, xPos, y0, xPos, y0 + wFlight, CSA_LAYER_PLAN, "DASHED", gridScale
            ElseIf xPos > xHidB + 0.5 Then
                yHidSplit = y0 + ((xPos - xHidB) / (xHidT - xHidB)) * wFlight
                If yHidSplit > y0 + 4# Then
                    AddLine m, xPos, y0, xPos, yHidSplit, CSA_LAYER_PLAN, "DASHED", gridScale
                End If
            End If
        End If

        If i < nSteps And ShouldLabelStep(i + 1, stepModeU) Then
            xMid = xPos + tread * 0.5
            isAbove = (xMid > cutXB + ((wFlight - 150#) / wFlight) * cutDx)
            If Not isAbove Or showHidden Then
                AddText m, xMid, y0 + wFlight - 150#, 90# * scMult, CStr(i + 1), CSA_LAYER_TEXT, True
            End If
        End If
    Next i
    AddAngledBreakline m, cutXB, y0, cutXT, y0 + wFlight, CSA_LAYER_CUT

    ' 6. Walking path arrow stops strictly before breakline + filled 20-deg arrowhead
    wY = y0 + wFlight * 0.5
    wXEnd = xVisB + 0.5 * (xVisT - xVisB)
    AddCircle m, xStep0 + tread * 0.5, wY, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, xStep0 + tread * 0.5, wY, wXEnd, wY, CSA_LAYER_SYMBOL
    AddFilledArrowHead m, wXEnd, wY, 0#, 155#

    ' 7. Native Cao do elevation blocks (1.4x section scale) at exact Section elevations
    AddPlanLevel m, xSlabL + slabWing * 0.34, y0 + wFlight * 0.5, CSA_FormatElevation(v.BottomElevation), symScale
    If l3 > 200# Then
        AddPlanLevel m, xLand0 + l3 * 0.58, y0 + wFlight * 0.5, CSA_FormatElevation(v.TopElevation), symScale
    End If

    ' 8. Single dynamic MATCATSAN1 section cut (horizontal along flight, scale = 1.4x)
    cutY = y0 + wFlight * 0.34
    AddSectionCut m, xSlabL - 320#, cutY, xEnd + 360#, cutY, stCode, mark, "U", symScale

    ' 9. Dimensions tied to CAD grids
    If v.DrawDimensions Then
        yDim1 = y0 + wFlight + wallTop + 500#
        yDim2 = y0 + wFlight + wallTop + 950#
        xDim1 = xSlabL - 500#
        xDim2 = xSlabL - 950#
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(nSteps) & " " & CSA_Tr("CAD_STEPS_UNIT")

        If gxN >= 1 And Abs(gx(0).coord - xStep0) > 1# Then
            AddDimH m, gx(0).coord, xStep0, yDim1, y0 + wFlight + wallTop, ""
        End If
        AddDimH m, xStep0, xLand0, yDim1, y0 + wFlight + wallTop, stepOv
        If l3 > 1# Then AddDimH m, xLand0, xEnd, yDim1, y0 + wFlight + wallTop, ""
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yDim2, y0 + wFlight + wallTop, ""
            Next i
        Else
            AddDimH m, xStep0, xEnd, yDim2, y0 + wFlight + wallTop, ""
        End If

        If gyN >= 1 And Abs(gy(0).coord - y0) > 1# Then
            AddDimV m, xDim1, gy(0).coord, y0, xSlabL, ""
        End If
        AddDimV m, xDim1, y0, y0 + wFlight, xSlabL, ""
        If gyN >= 2 And Abs((y0 + wFlight) - gy(gyN - 1).coord) > 1# Then
            AddDimV m, xDim1, y0 + wFlight, gy(gyN - 1).coord, xSlabL, ""
        End If
        If gyN >= 2 Then
            For i = 0 To gyN - 2
                AddDimV m, xDim2, gy(i).coord, gy(i + 1).coord, xSlabL, ""
            Next i
        End If
    End If

    m.titleX = (xStep0 + xEnd) * 0.5
    m.titleY = y0 - wallBot - 780#
    m.stairMinX = xSlabL - 100#: m.stairMaxX = xEnd + 220#
    m.stairMinY = y0 - wallBot - 350#: m.stairMaxY = y0 + wFlight + wallTop + 350#
    m.minX = xSlabL - 1650#: m.maxX = xEnd + 750#
    m.minY = y0 - wallBot - 1220#: m.maxY = y0 + wFlight + wallTop + 1650#
End Sub

' =============================================================================
' THREE-FLIGHT U-STAIR PLAN
' =============================================================================
Private Sub BuildThreeFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                                 ByVal stCode As String, ByVal mark As String, _
                                 ByVal scMult As Double, ByVal gridScale As Double, _
                                 ByVal symScale As Double, ByVal beamHatchSc As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, gap As Double, landW As Double, uLand As Double
    Dim wallT As Double, wallTop As Double, wallBot As Double
    Dim n1 As Long, n2 As Long, n3 As Long, tread As Double
    Dim run1 As Double, run2 As Double, run3 As Double, maxRun As Double
    Dim xU As Double, xF As Double, xL As Double, xR As Double
    Dim yF2Bot As Double, yTop As Double, totalH As Double
    Dim i As Long, posX As Double, posY As Double, cutY As Double
    Dim stepModeU As String, bW As Double, bH As Double, stepOv As String
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long

    x0 = v.InsertX: y0 = v.InsertY
    wFlight = IIf(v.FlightWidthMm > 200#, v.FlightWidthMm, IIf(v.Width > 200#, v.Width, 1200#))
    wallT = IIf(v.PlanWallThicknessMm > 0#, v.PlanWallThicknessMm, 0#)
    wallTop = IIf(v.PlanWallLeft And wallT > 1#, wallT, 0#)
    wallBot = IIf(v.PlanWallRight And wallT > 1#, wallT, 0#)
    If v.Tread > 50# Then
        tread = v.Tread
    ElseIf v.FlightRunLen > 100# And v.FlightSteps > 0 Then
        tread = v.FlightRunLen / CDbl(v.FlightSteps)
    Else
        tread = 280#
    End If
    n1 = IIf(v.Flight1Risers > 0, v.Flight1Risers, IIf(v.LowerSteps + v.FlightSteps > 0, v.LowerSteps + v.FlightSteps, 8))
    n2 = IIf(v.Flight2Risers > 0, v.Flight2Risers, 4)
    n3 = IIf(v.Flight3Risers > 0, v.Flight3Risers, n1)
    run1 = CDbl(n1) * tread: run2 = CDbl(n2) * tread: run3 = CDbl(n3) * tread
    maxRun = IIf(run1 >= run3, run1, run3)
    gap = IIf(v.WellGap > run2, v.WellGap, run2)
    landW = IIf(v.UpperLandingLen > 0#, v.UpperLandingLen, IIf(v.Landing > 0#, v.Landing, 1200#))
    uLand = IIf(v.LowerLandingLen > 0#, v.LowerLandingLen, IIf(v.UpperLanding > 0#, v.UpperLanding, 0#))
    totalH = 2# * wFlight + gap
    yF2Bot = y0 + wFlight: yTop = y0 + totalH
    xU = x0: xF = xU + uLand: xL = xF + maxRun: xR = xL + landW
    stepModeU = NormalizeStepNumMode(v.PlanStepNumMode)

    ResolvePlanGrids gx, gxN, gy, gyN, _
                     xU + IIf(v.LowOuterBeamW > 0.5, v.LowOuterBeamW * 0.5, 0#), _
                     xR - IIf(v.UpOuterBeamW > 0.5, v.UpOuterBeamW * 0.5, 0#), _
                     y0 - wallBot * 0.5, yTop + wallTop * 0.5, _
                     "1", "2", "A", "B"
    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - wallBot - 700#, yTop + wallTop + 1250#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, xU - 1450#, xR + 750#, gy(i).label, True
    Next i

    If wallBot > 1# Then
        AddRect m, xU, y0 - wallBot, xR, y0, CSA_LAYER_PLAN, True, ""
    End If
    If wallTop > 1# Then
        AddRect m, xU, yTop, xR, yTop + wallTop, CSA_LAYER_PLAN, True, ""
    End If

    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowOuterBeamW > 0.5 Then
        bW = v.LowOuterBeamW
        AddRect m, xU, y0, xU + bW, yTop, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xU - 85# * scMult, y0 + totalH * 0.5, 90# * scMult, FormatBeamLabel("DT1", bW, bH), CSA_LAYER_TEXT, True, PI_HALF
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, xR - bW, y0, xR, yTop, CSA_LAYER_BEAM, False, "DASHED", "ANSI32", beamHatchSc, 30
        AddText m, xR + 95# * scMult, y0 + totalH * 0.5, 90# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True, PI_HALF
    End If

    If uLand > 0# Then AddRect m, xU, y0, xF, yTop, CSA_LAYER_PLAN, False, ""
    AddRect m, xF, y0, xL, yF2Bot, CSA_LAYER_PLAN, False, ""
    For i = 1 To n1 - 1
        posX = xF + CDbl(i) * tread
        If posX < xL Then AddLine m, posX, y0, posX, yF2Bot, CSA_LAYER_PLAN
    Next i
    For i = 0 To n1 - 1
        If ShouldLabelStep(i + 1, stepModeU) Then
            AddText m, xF + (CDbl(i) + 0.5) * tread, yF2Bot - 150#, 85# * scMult, CStr(i + 1), CSA_LAYER_TEXT, True
        End If
    Next i

    AddRect m, xL, y0, xR, yF2Bot, CSA_LAYER_PLAN, False, ""
    AddRect m, xL, yF2Bot, xR, yF2Bot + gap, CSA_LAYER_PLAN, False, ""
    For i = 1 To n2 - 1
        posY = yF2Bot + CDbl(i) * tread
        If posY < yF2Bot + gap * 0.45 Then
            AddLine m, xL, posY, xR, posY, CSA_LAYER_PLAN
        ElseIf posY > yF2Bot + gap * 0.58 And v.PlanShowHiddenSteps Then
            AddLine m, xL, posY, xR, posY, CSA_LAYER_PLAN, "DASHED", gridScale
        End If
    Next i
    For i = 0 To n2 - 1
        If ShouldLabelStep(n1 + i + 1, stepModeU) Then
            AddText m, xL + 150#, yF2Bot + (CDbl(i) + 0.5) * tread, 85# * scMult, CStr(n1 + i + 1), CSA_LAYER_TEXT, True
        End If
    Next i
    AddRect m, xL, yF2Bot + gap, xR, yTop, CSA_LAYER_PLAN, False, ""

    AddRect m, xF, yF2Bot + gap, xL, yTop, CSA_LAYER_PLAN, False, ""
    For i = 1 To n3 - 1
        posX = xL - CDbl(i) * tread
        If posX > xF And v.PlanShowHiddenSteps Then
            AddLine m, posX, yF2Bot + gap, posX, yTop, CSA_LAYER_PLAN, "DASHED", gridScale
        End If
    Next i
    For i = 0 To n3 - 1
        If v.PlanShowHiddenSteps And ShouldLabelStep(n1 + n2 + i + 1, stepModeU) Then
            AddText m, xL - (CDbl(i) + 0.5) * tread, yF2Bot + gap + 150#, 85# * scMult, CStr(n1 + n2 + i + 1), CSA_LAYER_TEXT, True
        End If
    Next i

    ' Stairwell opening X-cross on 05-CSA-Hatch
    AddLine m, xF, yF2Bot, xL, yF2Bot + gap, CSA_LAYER_HATCH
    AddLine m, xF, yF2Bot + gap, xL, yF2Bot, CSA_LAYER_HATCH
    AddAngledBreakline m, xL, yF2Bot + gap * 0.45, xR, yF2Bot + gap * 0.55, CSA_LAYER_CUT

    ' Walking path stops right before breakline on Flight 2 + filled 20-deg arrowhead
    AddCircle m, xF + tread * 0.5, y0 + wFlight * 0.5, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, xF + tread * 0.5, y0 + wFlight * 0.5, xL + landW * 0.5, y0 + wFlight * 0.5, CSA_LAYER_SYMBOL
    AddLine m, xL + landW * 0.5, y0 + wFlight * 0.5, xL + landW * 0.5, yF2Bot + gap * 0.45, CSA_LAYER_SYMBOL
    AddFilledArrowHead m, xL + landW * 0.5, yF2Bot + gap * 0.45, PI_HALF, 155#

    ' Native Cao do elevation blocks (1.4x section scale)
    AddPlanLevel m, xU + IIf(uLand > 200#, uLand * 0.5, 350#), y0 + wFlight * 0.5, CSA_FormatElevation(v.BottomElevation), symScale
    AddPlanLevel m, xL + landW * 0.5, y0 + wFlight * 0.5, CSA_FormatElevation(v.TopElevation), symScale

    cutY = y0 + wFlight * 0.5
    AddSectionCut m, xU - 360#, cutY, xR + 360#, cutY, stCode, mark, "U", symScale

    If v.DrawDimensions Then
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(n1) & " " & CSA_Tr("CAD_STEPS_UNIT")
        If uLand > 1# Then AddDimH m, xU, xF, yTop + wallTop + 480#, yTop + wallTop, ""
        AddDimH m, xF, xL, yTop + wallTop + 480#, yTop + wallTop, stepOv
        AddDimH m, xL, xR, yTop + wallTop + 480#, yTop + wallTop, ""
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yTop + wallTop + 900#, yTop + wallTop, ""
            Next i
        Else
            AddDimH m, xU, xR, yTop + wallTop + 900#, yTop + wallTop, ""
        End If
        AddDimV m, xU - 480#, y0, yF2Bot, xU, ""
        If gap > 1# Then AddDimV m, xU - 480#, yF2Bot, yF2Bot + gap, xU, ""
        AddDimV m, xU - 480#, yF2Bot + gap, yTop, xU, ""
        AddDimV m, xU - 920#, y0, yTop, xU, ""
    End If

    m.titleX = (xU + xR) * 0.5
    m.titleY = y0 - wallBot - 760#
    m.stairMinX = xU - 100#: m.stairMaxX = xR + 220#
    m.stairMinY = y0 - wallBot - 300#: m.stairMaxY = yTop + wallTop + 300#
    m.minX = xU - 1800#: m.maxX = xR + 800#
    m.minY = y0 - wallBot - 1200#: m.maxY = yTop + wallTop + 1650#
End Sub

' =============================================================================
' 90-DEGREE PLAN ROTATION TRANSFORM (KEEPS STAIR CLIMBING RIGHT OR UP)
' =============================================================================
Private Sub RotatePt90(ByVal px As Double, ByVal py As Double, _
                       ByVal cx As Double, ByVal cy As Double, ByVal isCW As Boolean, _
                       ByRef outX As Double, ByRef outY As Double)
    Dim dx As Double, dy As Double
    dx = px - cx: dy = py - cy
    If isCW Then
        outX = cx + dy
        outY = cy - dx
    Else
        outX = cx - dy
        outY = cy + dx
    End If
End Sub

Private Sub RotatePlanModel90(ByRef m As CSAPlanModel, ByVal x0 As Double, ByVal y0 As Double, _
                              ByVal isCW As Boolean)
    Dim i As Long, nx1 As Double, ny1 As Double, nx2 As Double, ny2 As Double, nx3 As Double, ny3 As Double
    Dim minXVal As Double, maxXVal As Double, minYVal As Double, maxYVal As Double
    Dim shiftX As Double, shiftY As Double, newRot As Double, bubX As Double, bubY As Double
    Dim rotDelta As Double

    rotDelta = IIf(isCW, -PI_HALF, PI_HALF)

    For i = 0 To m.lineCount - 1
        RotatePt90 m.lines(i).x1, m.lines(i).y1, x0, y0, isCW, nx1, ny1
        RotatePt90 m.lines(i).x2, m.lines(i).y2, x0, y0, isCW, nx2, ny2
        m.lines(i).x1 = nx1: m.lines(i).y1 = ny1
        m.lines(i).x2 = nx2: m.lines(i).y2 = ny2
    Next i

    For i = 0 To m.rectCount - 1
        RotatePt90 m.rects(i).x1, m.rects(i).y1, x0, y0, isCW, nx1, ny1
        RotatePt90 m.rects(i).x2, m.rects(i).y2, x0, y0, isCW, nx2, ny2
        m.rects(i).x1 = IIf(nx1 <= nx2, nx1, nx2)
        m.rects(i).x2 = IIf(nx1 >= nx2, nx1, nx2)
        m.rects(i).y1 = IIf(ny1 <= ny2, ny1, ny2)
        m.rects(i).y2 = IIf(ny1 >= ny2, ny1, ny2)
    Next i

    For i = 0 To m.circleCount - 1
        RotatePt90 m.circles(i).cx, m.circles(i).cy, x0, y0, isCW, nx1, ny1
        m.circles(i).cx = nx1: m.circles(i).cy = ny1
    Next i

    For i = 0 To m.arrowCount - 1
        RotatePt90 m.arrows(i).tipX, m.arrows(i).tipY, x0, y0, isCW, nx1, ny1
        RotatePt90 m.arrows(i).p1X, m.arrows(i).p1Y, x0, y0, isCW, nx2, ny2
        RotatePt90 m.arrows(i).p2X, m.arrows(i).p2Y, x0, y0, isCW, nx3, ny3
        m.arrows(i).tipX = nx1: m.arrows(i).tipY = ny1
        m.arrows(i).p1X = nx2: m.arrows(i).p1Y = ny2
        m.arrows(i).p2X = nx3: m.arrows(i).p2Y = ny3
    Next i

    For i = 0 To m.levelCount - 1
        RotatePt90 m.levels(i).x, m.levels(i).y, x0, y0, isCW, nx1, ny1
        m.levels(i).x = nx1: m.levels(i).y = ny1
    Next i

    For i = 0 To m.textCount - 1
        RotatePt90 m.texts(i).x, m.texts(i).y, x0, y0, isCW, nx1, ny1
        m.texts(i).x = nx1: m.texts(i).y = ny1
        If Len(Trim$(m.texts(i).caption)) <= 3 Then
            m.texts(i).rotationRad = 0#
        Else
            newRot = m.texts(i).rotationRad + rotDelta
            Do While newRot > PI_HALF + 0.01
                newRot = newRot - PI_VAL
            Loop
            Do While newRot <= -PI_HALF + 0.01
                newRot = newRot + PI_VAL
            Loop
            If Abs(newRot) < 0.01 Then newRot = 0#
            m.texts(i).rotationRad = newRot
        End If
    Next i

    For i = 0 To m.dimCount - 1
        RotatePt90 m.dims(i).x1, m.dims(i).y1, x0, y0, isCW, nx1, ny1
        RotatePt90 m.dims(i).x2, m.dims(i).y2, x0, y0, isCW, nx2, ny2
        RotatePt90 m.dims(i).locX, m.dims(i).locY, x0, y0, isCW, nx3, ny3
        m.dims(i).x1 = nx1: m.dims(i).y1 = ny1
        m.dims(i).x2 = nx2: m.dims(i).y2 = ny2
        m.dims(i).locX = nx3: m.dims(i).locY = ny3
        m.dims(i).angleRad = IIf(Abs(m.dims(i).angleRad) < 0.1, PI_HALF, 0#)
    Next i

    For i = 0 To m.gridCount - 1
        If m.grids(i).isVertical Then
            RotatePt90 m.grids(i).coord, m.grids(i).spanStart, x0, y0, isCW, nx1, ny1
            RotatePt90 m.grids(i).coord, m.grids(i).spanEnd, x0, y0, isCW, nx2, ny2
            bubX = IIf(m.grids(i).bubbleAtStart, nx1, nx2)
            m.grids(i).isVertical = False
            m.grids(i).coord = ny1
            m.grids(i).spanStart = IIf(nx1 <= nx2, nx1, nx2)
            m.grids(i).spanEnd = IIf(nx1 >= nx2, nx1, nx2)
            m.grids(i).bubbleAtStart = (Abs(bubX - m.grids(i).spanStart) < Abs(bubX - m.grids(i).spanEnd))
        Else
            RotatePt90 m.grids(i).spanStart, m.grids(i).coord, x0, y0, isCW, nx1, ny1
            RotatePt90 m.grids(i).spanEnd, m.grids(i).coord, x0, y0, isCW, nx2, ny2
            bubY = IIf(m.grids(i).bubbleAtStart, ny1, ny2)
            m.grids(i).isVertical = True
            m.grids(i).coord = nx1
            m.grids(i).spanStart = IIf(ny1 <= ny2, ny1, ny2)
            m.grids(i).spanEnd = IIf(ny1 >= ny2, ny1, ny2)
            m.grids(i).bubbleAtStart = (Abs(bubY - m.grids(i).spanStart) < Abs(bubY - m.grids(i).spanEnd))
        End If
    Next i

    For i = 0 To m.cutSymCount - 1
        RotatePt90 m.cutSyms(i).x, m.cutSyms(i).y, x0, y0, isCW, nx1, ny1
        RotatePt90 m.cutSyms(i).x2, m.cutSyms(i).y2, x0, y0, isCW, nx2, ny2
        m.cutSyms(i).x = nx1: m.cutSyms(i).y = ny1
        m.cutSyms(i).x2 = nx2: m.cutSyms(i).y2 = ny2
        m.cutSyms(i).lookDir = IIf(Abs(ny2 - ny1) >= Abs(nx2 - nx1), "L", "U")
    Next i

    ' Transform bounds and anchor rotated stair bottom-left neatly near (x0, y0)
    RotatePt90 m.stairMinX, m.stairMinY, x0, y0, isCW, nx1, ny1
    RotatePt90 m.stairMaxX, m.stairMaxY, x0, y0, isCW, nx2, ny2
    minXVal = IIf(nx1 <= nx2, nx1, nx2): maxXVal = IIf(nx1 >= nx2, nx1, nx2)
    minYVal = IIf(ny1 <= ny2, ny1, ny2): maxYVal = IIf(ny1 >= ny2, ny1, ny2)
    shiftX = x0 - minXVal
    shiftY = y0 - minYVal

    m.stairMinX = minXVal + shiftX: m.stairMaxX = maxXVal + shiftX
    m.stairMinY = minYVal + shiftY: m.stairMaxY = maxYVal + shiftY

    RotatePt90 m.minX, m.minY, x0, y0, isCW, nx1, ny1
    RotatePt90 m.maxX, m.maxY, x0, y0, isCW, nx2, ny2
    m.minX = IIf(nx1 <= nx2, nx1, nx2) + shiftX
    m.maxX = IIf(nx1 >= nx2, nx1, nx2) + shiftX
    m.minY = IIf(ny1 <= ny2, ny1, ny2) + shiftY
    m.maxY = IIf(ny1 >= ny2, ny1, ny2) + shiftY

    If Abs(shiftX) > 0.01 Or Abs(shiftY) > 0.01 Then
        For i = 0 To m.lineCount - 1
            m.lines(i).x1 = m.lines(i).x1 + shiftX: m.lines(i).y1 = m.lines(i).y1 + shiftY
            m.lines(i).x2 = m.lines(i).x2 + shiftX: m.lines(i).y2 = m.lines(i).y2 + shiftY
        Next i
        For i = 0 To m.rectCount - 1
            m.rects(i).x1 = m.rects(i).x1 + shiftX: m.rects(i).y1 = m.rects(i).y1 + shiftY
            m.rects(i).x2 = m.rects(i).x2 + shiftX: m.rects(i).y2 = m.rects(i).y2 + shiftY
        Next i
        For i = 0 To m.circleCount - 1
            m.circles(i).cx = m.circles(i).cx + shiftX: m.circles(i).cy = m.circles(i).cy + shiftY
        Next i
        For i = 0 To m.arrowCount - 1
            m.arrows(i).tipX = m.arrows(i).tipX + shiftX: m.arrows(i).tipY = m.arrows(i).tipY + shiftY
            m.arrows(i).p1X = m.arrows(i).p1X + shiftX: m.arrows(i).p1Y = m.arrows(i).p1Y + shiftY
            m.arrows(i).p2X = m.arrows(i).p2X + shiftX: m.arrows(i).p2Y = m.arrows(i).p2Y + shiftY
        Next i
        For i = 0 To m.levelCount - 1
            m.levels(i).x = m.levels(i).x + shiftX: m.levels(i).y = m.levels(i).y + shiftY
        Next i
        For i = 0 To m.textCount - 1
            m.texts(i).x = m.texts(i).x + shiftX: m.texts(i).y = m.texts(i).y + shiftY
        Next i
        For i = 0 To m.dimCount - 1
            m.dims(i).x1 = m.dims(i).x1 + shiftX: m.dims(i).y1 = m.dims(i).y1 + shiftY
            m.dims(i).x2 = m.dims(i).x2 + shiftX: m.dims(i).y2 = m.dims(i).y2 + shiftY
            m.dims(i).locX = m.dims(i).locX + shiftX: m.dims(i).locY = m.dims(i).locY + shiftY
        Next i
        For i = 0 To m.gridCount - 1
            If m.grids(i).isVertical Then
                m.grids(i).coord = m.grids(i).coord + shiftX
                m.grids(i).spanStart = m.grids(i).spanStart + shiftY
                m.grids(i).spanEnd = m.grids(i).spanEnd + shiftY
            Else
                m.grids(i).coord = m.grids(i).coord + shiftY
                m.grids(i).spanStart = m.grids(i).spanStart + shiftX
                m.grids(i).spanEnd = m.grids(i).spanEnd + shiftX
            End If
        Next i
        For i = 0 To m.cutSymCount - 1
            m.cutSyms(i).x = m.cutSyms(i).x + shiftX: m.cutSyms(i).y = m.cutSyms(i).y + shiftY
            m.cutSyms(i).x2 = m.cutSyms(i).x2 + shiftX: m.cutSyms(i).y2 = m.cutSyms(i).y2 + shiftY
        Next i
    End If

    ' Keep title centered upright below rotated plan
    m.titleX = (m.stairMinX + m.stairMaxX) * 0.5
    m.titleY = m.minY - 120#
    m.minY = m.titleY - 450#
End Sub

' =============================================================================
' GRID RESOLUTION & FORMATTING HELPERS
' =============================================================================
Private Sub ResolvePlanGrids(ByRef outX() As CSAGridRef, ByRef outXN As Long, _
                             ByRef outY() As CSAGridRef, ByRef outYN As Long, _
                             ByVal defX1 As Double, ByVal defX2 As Double, _
                             ByVal defY1 As Double, ByVal defY2 As Double, _
                             ByVal lblX1 As String, ByVal lblX2 As String, _
                             ByVal lblY1 As String, ByVal lblY2 As String)
    Dim i As Long
    If gCSAPlanPickedXCount >= 1 Then
        ReDim outX(0 To gCSAPlanPickedXCount - 1)
        For i = 0 To gCSAPlanPickedXCount - 1
            outX(i) = gCSAPlanPickedX(i)
        Next i
        outXN = gCSAPlanPickedXCount
    Else
        ReDim outX(0 To 1)
        outX(0).coord = defX1: outX(0).label = lblX1
        outX(1).coord = defX2: outX(1).label = lblX2
        outXN = 2
    End If

    If gCSAPlanPickedYCount >= 1 Then
        ReDim outY(0 To gCSAPlanPickedYCount - 1)
        For i = 0 To gCSAPlanPickedYCount - 1
            outY(i) = gCSAPlanPickedY(i)
        Next i
        outYN = gCSAPlanPickedYCount
    Else
        ReDim outY(0 To 1)
        outY(0).coord = defY1: outY(0).label = lblY1
        outY(1).coord = defY2: outY(1).label = lblY2
        outYN = 2
    End If
End Sub

Private Function NormalizeStepNumMode(ByVal modeText As String) As String
    Dim u As String
    u = UCase$(Trim$(modeText))
    If u = "ODD" Or u = "OFF" Then
        NormalizeStepNumMode = u
    Else
        NormalizeStepNumMode = "ALL"
    End If
End Function

Private Function ShouldLabelStep(ByVal stepNo As Long, ByVal modeU As String) As Boolean
    If modeU = "OFF" Then
        ShouldLabelStep = False
    ElseIf modeU = "ODD" Then
        ShouldLabelStep = ((stepNo Mod 2) = 1)
    Else
        ShouldLabelStep = True
    End If
End Function

Private Function FormatBeamLabel(ByVal nameText As String, ByVal bMm As Double, ByVal hMm As Double) As String
    FormatBeamLabel = nameText & "(" & CStr(CLng(Round(bMm, 0))) & "x" & CStr(CLng(Round(hMm, 0))) & ")"
End Function

' =============================================================================
' MODEL PRIMITIVE BUILDERS
' =============================================================================
Private Sub ResetModel(ByRef m As CSAPlanModel)
    m.lineCount = 0
    m.rectCount = 0
    m.circleCount = 0
    m.arrowCount = 0
    m.levelCount = 0
    m.textCount = 0
    m.dimCount = 0
    m.cutSymCount = 0
    m.gridCount = 0
    m.hasTitle = False
    m.titleText = ""
    m.titleScaleText = ""
    m.scaleText = "1/25"
    m.scaleDenom = 25#
    m.titleLayer = CSA_LAYER_TEXT
    Erase m.lines
    Erase m.rects
    Erase m.circles
    Erase m.arrows
    Erase m.levels
    Erase m.texts
    Erase m.dims
    Erase m.cutSyms
    Erase m.grids
End Sub

Private Sub AddLine(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal y1 As Double, _
                    ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String, _
                    Optional ByVal linetypeName As String = "", Optional ByVal ltScale As Double = 0#)
    If m.lineCount = 0 Then ReDim m.lines(0 To 0) Else ReDim Preserve m.lines(0 To m.lineCount)
    m.lines(m.lineCount).x1 = x1
    m.lines(m.lineCount).y1 = y1
    m.lines(m.lineCount).x2 = x2
    m.lines(m.lineCount).y2 = y2
    m.lines(m.lineCount).layerName = layerName
    m.lines(m.lineCount).linetypeName = linetypeName
    m.lines(m.lineCount).ltScale = ltScale
    m.lineCount = m.lineCount + 1
End Sub

Private Sub AddRect(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal y1 As Double, _
                    ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String, _
                    ByVal hatched As Boolean, Optional ByVal linetypeName As String = "", _
                    Optional ByVal hatchPattern As String = "", Optional ByVal hatchScale As Double = 0#, _
                    Optional ByVal transparencyPct As Long = 0)
    Dim spacing As Double, d As Double, w As Double, h As Double
    Dim sx1 As Double, sy1 As Double, sx2 As Double, sy2 As Double
    If m.rectCount = 0 Then ReDim m.rects(0 To 0) Else ReDim Preserve m.rects(0 To m.rectCount)
    m.rects(m.rectCount).x1 = x1
    m.rects(m.rectCount).y1 = y1
    m.rects(m.rectCount).x2 = x2
    m.rects(m.rectCount).y2 = y2
    m.rects(m.rectCount).layerName = layerName
    m.rects(m.rectCount).hatched = hatched
    m.rects(m.rectCount).linetypeName = linetypeName
    m.rects(m.rectCount).hatchPattern = hatchPattern
    m.rects(m.rectCount).hatchScale = hatchScale
    m.rects(m.rectCount).transparencyPct = transparencyPct
    m.rectCount = m.rectCount + 1

    If hatched Then
        w = Abs(x2 - x1): h = Abs(y2 - y1)
        spacing = 110#
        If w > 0# And h > 0# Then
            d = spacing
            Do While d < w + h
                sx1 = IIf(x1 < x2, x1, x2) + IIf(d <= h, 0#, d - h)
                sy1 = IIf(y1 < y2, y1, y2) + IIf(d <= h, d, h)
                sx2 = IIf(x1 < x2, x1, x2) + IIf(d <= w, d, w)
                sy2 = IIf(y1 < y2, y1, y2) + IIf(d <= w, 0#, d - w)
                AddLine m, sx1, sy1, sx2, sy2, CSA_LAYER_HATCH
                d = d + spacing
            Loop
        End If
    End If
End Sub

Private Sub AddCircle(ByRef m As CSAPlanModel, ByVal cx As Double, ByVal cy As Double, _
                      ByVal radius As Double, ByVal layerName As String, _
                      Optional ByVal isFilled As Boolean = False)
    If m.circleCount = 0 Then ReDim m.circles(0 To 0) Else ReDim Preserve m.circles(0 To m.circleCount)
    m.circles(m.circleCount).cx = cx
    m.circles(m.circleCount).cy = cy
    m.circles(m.circleCount).radius = radius
    m.circles(m.circleCount).layerName = layerName
    m.circles(m.circleCount).filled = isFilled
    m.circleCount = m.circleCount + 1
End Sub

Private Sub AddFilledArrowHead(ByRef m As CSAPlanModel, ByVal x As Double, ByVal y As Double, _
                               ByVal angleRad As Double, ByVal headSize As Double)
    ' Closed 20-degree total apex arrowhead (halfAngle = 10 deg) filled with SOLID hatch in PlanDraw
    If m.arrowCount = 0 Then ReDim m.arrows(0 To 0) Else ReDim Preserve m.arrows(0 To m.arrowCount)
    m.arrows(m.arrowCount).tipX = x
    m.arrows(m.arrowCount).tipY = y
    m.arrows(m.arrowCount).p1X = x - headSize * Cos(angleRad - ARROW_HALF_RAD)
    m.arrows(m.arrowCount).p1Y = y - headSize * Sin(angleRad - ARROW_HALF_RAD)
    m.arrows(m.arrowCount).p2X = x - headSize * Cos(angleRad + ARROW_HALF_RAD)
    m.arrows(m.arrowCount).p2Y = y - headSize * Sin(angleRad + ARROW_HALF_RAD)
    m.arrows(m.arrowCount).layerName = CSA_LAYER_SYMBOL
    m.arrowCount = m.arrowCount + 1
End Sub

Private Sub AddPlanLevel(ByRef m As CSAPlanModel, ByVal x As Double, ByVal y As Double, _
                         ByVal elevText As String, ByVal blkScale As Double)
    If m.levelCount = 0 Then ReDim m.levels(0 To 0) Else ReDim Preserve m.levels(0 To m.levelCount)
    m.levels(m.levelCount).x = x
    m.levels(m.levelCount).y = y
    m.levels(m.levelCount).elevText = elevText
    m.levels(m.levelCount).blkScale = blkScale
    m.levels(m.levelCount).layerName = CSA_LAYER_LEVEL
    m.levelCount = m.levelCount + 1
End Sub

Private Sub AddText(ByRef m As CSAPlanModel, ByVal x As Double, ByVal y As Double, _
                    ByVal height As Double, ByVal caption As String, _
                    ByVal layerName As String, ByVal centered As Boolean, _
                    Optional ByVal rotRad As Double = 0#, Optional ByVal clrIdx As Integer = 0)
    If m.textCount = 0 Then ReDim m.texts(0 To 0) Else ReDim Preserve m.texts(0 To m.textCount)
    m.texts(m.textCount).x = x
    m.texts(m.textCount).y = y
    m.texts(m.textCount).height = height
    m.texts(m.textCount).caption = caption
    m.texts(m.textCount).layerName = layerName
    m.texts(m.textCount).centered = centered
    m.texts(m.textCount).rotationRad = rotRad
    m.texts(m.textCount).colorIndex = clrIdx
    m.textCount = m.textCount + 1
End Sub

Private Sub AddDimH(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal x2 As Double, _
                    ByVal locY As Double, ByVal originY As Double, ByVal overrideText As String)
    If Abs(x2 - x1) < 1# Then Exit Sub
    If m.dimCount = 0 Then ReDim m.dims(0 To 0) Else ReDim Preserve m.dims(0 To m.dimCount)
    m.dims(m.dimCount).x1 = x1: m.dims(m.dimCount).y1 = originY
    m.dims(m.dimCount).x2 = x2: m.dims(m.dimCount).y2 = originY
    m.dims(m.dimCount).locX = (x1 + x2) * 0.5: m.dims(m.dimCount).locY = locY
    m.dims(m.dimCount).angleRad = 0#
    m.dims(m.dimCount).layerName = CSA_LAYER_DIM
    m.dims(m.dimCount).overrideText = overrideText
    m.dimCount = m.dimCount + 1
End Sub

Private Sub AddDimV(ByRef m As CSAPlanModel, ByVal locX As Double, ByVal y1 As Double, ByVal y2 As Double, _
                    ByVal originX As Double, ByVal overrideText As String)
    If Abs(y2 - y1) < 1# Then Exit Sub
    If m.dimCount = 0 Then ReDim m.dims(0 To 0) Else ReDim Preserve m.dims(0 To m.dimCount)
    m.dims(m.dimCount).x1 = originX: m.dims(m.dimCount).y1 = y1
    m.dims(m.dimCount).x2 = originX: m.dims(m.dimCount).y2 = y2
    m.dims(m.dimCount).locX = locX: m.dims(m.dimCount).locY = (y1 + y2) * 0.5
    m.dims(m.dimCount).angleRad = PI_HALF
    m.dims(m.dimCount).layerName = CSA_LAYER_DIM
    m.dims(m.dimCount).overrideText = overrideText
    m.dimCount = m.dimCount + 1
End Sub

Private Sub AddPlanGrid(ByRef m As CSAPlanModel, ByVal isVertical As Boolean, ByVal coord As Double, _
                        ByVal spanStart As Double, ByVal spanEnd As Double, _
                        ByVal labelText As String, ByVal bubbleAtStart As Boolean)
    If m.gridCount = 0 Then ReDim m.grids(0 To 0) Else ReDim Preserve m.grids(0 To m.gridCount)
    m.grids(m.gridCount).isVertical = isVertical
    m.grids(m.gridCount).coord = coord
    m.grids(m.gridCount).spanStart = spanStart
    m.grids(m.gridCount).spanEnd = spanEnd
    m.grids(m.gridCount).label = labelText
    m.grids(m.gridCount).bubbleAtStart = bubbleAtStart
    m.grids(m.gridCount).layerName = CSA_LAYER_GRID
    m.gridCount = m.gridCount + 1
End Sub

Private Sub AddAngledBreakline(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal y1 As Double, _
                               ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String)
    Dim dx As Double, dy As Double, segLen As Double, ux As Double, uy As Double, nx As Double, ny As Double
    Dim zigHalf As Double, zigAmp As Double, mx As Double, my As Double
    Dim side As Long, sideSign As Double, ox As Double, oy As Double
    Dim p0x As Double, p0y As Double, p1x As Double, p1y As Double, p2x As Double, p2y As Double
    Dim p3x As Double, p3y As Double, p4x As Double, p4y As Double, p5x As Double, p5y As Double

    dx = x2 - x1: dy = y2 - y1
    segLen = Sqr(dx * dx + dy * dy)
    If segLen < 10# Then Exit Sub
    ux = dx / segLen: uy = dy / segLen
    nx = -uy: ny = ux
    zigHalf = 60#: zigAmp = 45#
    mx = (x1 + x2) * 0.5: my = (y1 + y2) * 0.5

    For side = 0 To 1
        sideSign = IIf(side = 0, -0.5, 0.5)
        ox = nx * BREAK_GAP * sideSign: oy = ny * BREAK_GAP * sideSign
        p0x = x1 + ox - ux * 55#: p0y = y1 + oy - uy * 55#
        p1x = mx + ox - ux * zigHalf: p1y = my + oy - uy * zigHalf
        p2x = mx + ox - ux * (zigHalf * 0.25) + nx * zigAmp: p2y = my + oy - uy * (zigHalf * 0.25) + ny * zigAmp
        p3x = mx + ox + ux * (zigHalf * 0.25) - nx * zigAmp: p3y = my + oy + uy * (zigHalf * 0.25) - ny * zigAmp
        p4x = mx + ox + ux * zigHalf: p4y = my + oy + uy * zigHalf
        p5x = x2 + ox + ux * 55#: p5y = y2 + oy + uy * 55#
        AddLine m, p0x, p0y, p1x, p1y, layerName
        AddLine m, p1x, p1y, p2x, p2y, layerName
        AddLine m, p2x, p2y, p3x, p3y, layerName
        AddLine m, p3x, p3y, p4x, p4y, layerName
        AddLine m, p4x, p4y, p5x, p5y, layerName
    Next side
End Sub

Private Sub AddSectionCut(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal y1 As Double, _
                          ByVal x2 As Double, ByVal y2 As Double, ByVal stairName As String, _
                          ByVal mark As String, ByVal lookDir As String, ByVal blkScale As Double)
    ' MATCATSAN1 is a single complete dynamic block containing both head & shaft;
    ' PlanDraw renders the shaft line only in vector fallback (when MATCATSAN1 is absent).
    If m.cutSymCount = 0 Then ReDim m.cutSyms(0 To 0) Else ReDim Preserve m.cutSyms(0 To m.cutSymCount)
    m.cutSyms(m.cutSymCount).x = x1
    m.cutSyms(m.cutSymCount).y = y1
    m.cutSyms(m.cutSymCount).x2 = x2
    m.cutSyms(m.cutSymCount).y2 = y2
    m.cutSyms(m.cutSymCount).stairName = stairName
    m.cutSyms(m.cutSymCount).mark = mark
    m.cutSyms(m.cutSymCount).lookDir = lookDir
    m.cutSyms(m.cutSymCount).blkScale = blkScale
    m.cutSyms(m.cutSymCount).layerName = CSA_LAYER_SYMBOL
    m.cutSymCount = m.cutSymCount + 1
End Sub
