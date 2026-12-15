Attribute VB_Name = "modCSAStairPlanGeom"
Option Explicit

' Pure 2D Plan View v2 geometry builder (zero ActiveX dependency).
' Synchronized 1:1 with DST Section parameters for 1-Flight, 2-Flight (U-stair),
' and 3-Flight stairs:
' - Beams DT1..DT4 on 09-CSA-Beam (DASHED) matching section widths & heights
' - Optional side walls with 45-deg hatch on 05-CSA-Hatch
' - Angled double breakline + central zig-zag on 22-CSA-NC splitting solid vs dashed hidden steps
' - Step numbering (ALL / ODD / OFF) & FFL elevations on 10-CSA-Text
' - Walking arrow with filled start dot & solid arrowhead on 12-CSA-Ky hieu
' - Section cut axis with MATCATSAN1 block scaled to scaleDenom / 100
' - CAD grid axes (picked from AutoCAD or auto-aligned to beams/walls) + grid-tied Dim chains
'   with step-count TextOverride ("<>\X280 x 9 BAC")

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
End Type

Public Type CSAPlanCircle
    cx As Double
    cy As Double
    radius As Double
    layerName As String
    filled As Boolean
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
    lookDir As String     ' "L", "R", "U", "D"
    blkScale As Double
    bothEnds As Boolean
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
    Dim scDenom As Double, scMult As Double, blkScale As Double
    Dim titleText As String, mark As String

    ResetModel m
    scDenom = CSA_ParseScaleDenom(v.ScaleText)
    scMult = scDenom / 25#
    If scMult < 0.5 Then scMult = 1#
    blkScale = scDenom / 100#

    m.scaleDenom = scDenom
    m.scaleText = CSA_FormatScaleSlash(v.ScaleText)

    mark = Trim$(v.SectionMark)
    If Len(mark) = 0 Then mark = "1"
    mark = ShortSectionMark(mark)

    If v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
        BuildSingleFlightPlan v, m, mark, scMult, blkScale
    ElseIf v.StairType = CSA_TYPE_THREE_FLIGHT Then
        BuildThreeFlightPlan v, m, mark, scMult, blkScale
    Else
        BuildTwoFlightPlan v, m, mark, scMult, blkScale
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
End Sub

' =============================================================================
' EXAMPLE 1: TWO-FLIGHT U-STAIR PLAN (VERTICAL ORIENTATION MATCHING ST-01)
' =============================================================================
Private Sub BuildTwoFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                               ByVal mark As String, ByVal scMult As Double, ByVal blkScale As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, gap As Double, innerW As Double, wallT As Double
    Dim l1 As Double, l2 As Double, l3 As Double, totalL As Double
    Dim n1 As Long, n2 As Long, tread As Double
    Dim xF1L As Double, xF1R As Double, xF2L As Double, xF2R As Double
    Dim yL1 As Double, yL2 As Double, yTop As Double
    Dim cutYL As Double, cutYR As Double, yPos As Double, yMid As Double, tCut As Double, xSplit As Double
    Dim i As Long, stepNo As Long, stepModeU As String, showHidden As Boolean, isAbove As Boolean
    Dim wX1 As Double, wX2 As Double, wYLand As Double, wYEnd As Double
    Dim midElev As Double, cutX As Double
    Dim bW As Double, bH As Double
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long
    Dim xDim1 As Double, xDim2 As Double, yDim1 As Double, yDim2 As Double
    Dim stepOv As String, stName As String

    x0 = v.InsertX: y0 = v.InsertY
    wFlight = IIf(v.FlightWidthMm > 200#, v.FlightWidthMm, IIf(v.Width > 200#, v.Width, 1200#))
    gap = IIf(v.WellGap >= 0#, v.WellGap, 200#)
    innerW = 2# * wFlight + gap
    wallT = IIf(v.PlanWallThicknessMm > 0#, v.PlanWallThicknessMm, 0#)

    n1 = IIf(v.FlightSteps > 0, v.FlightSteps, IIf(v.Flight1Risers > 0, v.Flight1Risers, 9))
    n2 = IIf(v.Flight2Risers > 0, v.Flight2Risers, n1)
    If v.FlightRunLen > 100# And n1 > 0 Then
        tread = v.FlightRunLen / CDbl(n1)
    Else
        tread = IIf(v.Tread > 100#, v.Tread, 280#)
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
    stName = Trim$(v.StairName)
    If Len(stName) = 0 Then stName = "ST-01"

    ' 1. Resolve CAD grid axes (picked from CAD or auto-aligned to outer beams / side walls)
    ResolvePlanGrids gx, gxN, gy, gyN, _
                     x0 - wallT * 0.5, x0 + innerW + wallT * 0.5, _
                     y0 + IIf(v.LowOuterBeamW > 0.5, v.LowOuterBeamW * 0.5, 0#), _
                     yTop - IIf(v.UpOuterBeamW > 0.5, v.UpOuterBeamW * 0.5, 0#), _
                     "1", "2", "A", "B"

    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - 700#, yTop + 1250#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, x0 - wallT - 1550#, x0 + innerW + wallT + 700#, gy(i).label, True
    Next i

    ' 2. Optional side walls with 45-deg concrete hatch (05-CSA-Hatch)
    If wallT > 1# Then
        AddRect m, x0 - wallT, y0, x0, yTop, CSA_LAYER_PLAN, True, ""
        AddRect m, x0 + innerW, y0, x0 + innerW + wallT, yTop, CSA_LAYER_PLAN, True, ""
    End If

    ' 3. Beams DT1..DT4 synchronized 1:1 with DST Section (09-CSA-Beam, DASHED)
    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowOuterBeamW > 0.5 Then
        bW = v.LowOuterBeamW
        AddRect m, x0, y0, x0 + innerW, y0 + bW, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, x0 + innerW * 0.5, y0 + bW * 0.5, 95# * scMult, FormatBeamLabel("DT1", bW, bH), CSA_LAYER_TEXT, True
    End If
    If v.LowInnerBeamW > 0.5 Then
        bW = v.LowInnerBeamW
        AddRect m, x0, yL1 - bW, x0 + innerW, yL1, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xF2L + wFlight * 0.5, yL1 - bW * 0.5, 95# * scMult, FormatBeamLabel("DT2", bW, bH), CSA_LAYER_TEXT, True
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpInnerBeamW > 0.5 Then
        bW = v.UpInnerBeamW
        AddRect m, x0, yL2, x0 + innerW, yL2 + bW, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, x0 + innerW * 0.5, yL2 + bW * 0.5, 95# * scMult, FormatBeamLabel("DT3", bW, bH), CSA_LAYER_TEXT, True
    End If
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, x0, yTop - bW, x0 + innerW, yTop, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, x0 + innerW * 0.5, yTop - bW * 0.5, 95# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True
    End If

    ' 4. Stairwell outer outline & well gap box
    AddRect m, x0, y0, x0 + innerW, yTop, CSA_LAYER_PLAN, False, ""
    If gap > 1# Then
        AddRect m, xF1R, yL1, xF2L, yL2, CSA_LAYER_PLAN, False, ""
    End If

    ' 5. Flight 1 treads (left, going UP +Y, all solid) + step numbers 1..n1
    For i = 0 To n1
        yPos = yL1 + CDbl(i) * tread
        AddLine m, xF1L, yPos, xF1R, yPos, CSA_LAYER_PLAN
        If i < n1 And ShouldLabelStep(i + 1, stepModeU) Then
            AddText m, xF1L + 150#, yPos + tread * 0.5, 90# * scMult, CStr(i + 1), CSA_LAYER_TEXT, True
        End If
    Next i

    ' 6. Flight 2 treads (right, returning -Y) split by angled double breakline
    cutYL = yL2 - 2.3 * tread
    cutYR = yL2 - 0.8 * tread
    If cutYL < yL1 + 0.5 * tread Then cutYL = yL1 + 0.5 * tread
    For i = 0 To n2
        yPos = yL2 - CDbl(i) * tread
        If yPos < yL1 - 1# Then Exit For
        If yPos >= cutYR Then
            AddLine m, xF2L, yPos, xF2R, yPos, CSA_LAYER_PLAN
        ElseIf yPos <= cutYL Then
            If showHidden Then AddLine m, xF2L, yPos, xF2R, yPos, CSA_LAYER_PLAN, "DASHED", blkScale
        Else
            tCut = (yPos - cutYL) / (cutYR - cutYL)
            xSplit = xF2L + tCut * (xF2R - xF2L)
            AddLine m, xF2L, yPos, xSplit, yPos, CSA_LAYER_PLAN
            If showHidden Then AddLine m, xSplit, yPos, xF2R, yPos, CSA_LAYER_PLAN, "DASHED", blkScale
        End If
        If i < n2 Then
            stepNo = n1 + i + 1
            yMid = yPos - tread * 0.5
            If yMid >= yL1 Then
                isAbove = (yMid < cutYL + (150# / wFlight) * (cutYR - cutYL))
                If (Not isAbove Or showHidden) And ShouldLabelStep(stepNo, stepModeU) Then
                    AddText m, xF2L + 150#, yMid, 90# * scMult, CStr(stepNo), CSA_LAYER_TEXT, True
                End If
            End If
        End If
    Next i

    ' Angled double breakline with central zig-zag on Flight 2 (22-CSA-NC)
    AddAngledBreakline m, xF2L, cutYL, xF2R, cutYR, CSA_LAYER_CUT

    ' 7. Walking path arrow (filled dot at step 1 -> up Flight 1 -> across mid landing -> down Flight 2)
    wX1 = xF1L + wFlight * 0.5
    wX2 = xF2L + wFlight * 0.5
    wYLand = yL2 + l3 * 0.52
    If showHidden Then
        wYEnd = yL1 + tread * 0.5
    Else
        wYEnd = (cutYL + cutYR) * 0.5 - 30#
    End If
    AddCircle m, wX1, yL1 + tread * 0.5, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, wX1, yL1 + tread * 0.5, wX1, wYLand, CSA_LAYER_SYMBOL
    AddLine m, wX1, wYLand, wX2, wYLand, CSA_LAYER_SYMBOL
    AddLine m, wX2, wYLand, wX2, wYEnd, CSA_LAYER_SYMBOL
    AddArrowHead m, wX2, wYEnd, -PI_HALF, 130#

    ' 8. Elevations (FFL) & Stair Name
    midElev = (v.BottomElevation + v.TopElevation) * 0.5
    AddText m, x0 + innerW * 0.5, y0 + l1 * 0.62, 125# * scMult, stName, CSA_LAYER_TEXT, True
    AddText m, x0 + innerW * 0.5, y0 + l1 * 0.4, 105# * scMult, "FFL " & CSA_FormatElevation(v.BottomElevation), CSA_LAYER_TEXT, True
    AddText m, x0 + innerW * 0.5, yL2 + l3 * 0.74, 105# * scMult, "FFL " & CSA_FormatElevation(midElev), CSA_LAYER_TEXT, True

    ' 9. Section cut line with MATCATSAN1 (vertical along Flight 1 looking LEFT)
    cutX = xF1L + wFlight * 0.68
    AddSectionCut m, cutX, y0 - 520#, cutX, yTop + 520#, mark, "L", blkScale, v.PlanCutBothEnds

    ' 10. Auto-tied Plan Dimensions (04-CSA-Dim) with step-count override
    If v.DrawDimensions Then
        xDim1 = x0 - wallT - 500#
        xDim2 = x0 - wallT - 950#
        yDim1 = yTop + 520#
        yDim2 = yTop + 950#
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(n1) & " " & CSA_Tr("CAD_STEPS_UNIT")

        ' Vertical Dim chain (Left) tied to horizontal grids gy()
        If gyN >= 1 And Abs(gy(0).coord - y0) > 1# Then
            AddDimV m, xDim1, gy(0).coord, y0, x0 - wallT, ""
        End If
        AddDimV m, xDim1, y0, yL1, x0 - wallT, ""
        AddDimV m, xDim1, yL1, yL2, x0 - wallT, stepOv
        AddDimV m, xDim1, yL2, yTop, x0 - wallT, ""
        If gyN >= 2 And Abs(yTop - gy(gyN - 1).coord) > 1# Then
            AddDimV m, xDim1, yTop, gy(gyN - 1).coord, x0 - wallT, ""
        End If
        If gyN >= 2 Then
            For i = 0 To gyN - 2
                AddDimV m, xDim2, gy(i).coord, gy(i + 1).coord, x0 - wallT, ""
            Next i
        Else
            AddDimV m, xDim2, y0, yTop, x0 - wallT, ""
        End If

        ' Horizontal Dim chain (Top) tied to vertical grids gx()
        If gxN >= 1 And Abs(gx(0).coord - x0) > 1# Then
            AddDimH m, gx(0).coord, x0, yDim1, yTop, ""
        End If
        AddDimH m, xF1L, xF1R, yDim1, yTop, ""
        If gap > 1# Then AddDimH m, xF1R, xF2L, yDim1, yTop, ""
        AddDimH m, xF2L, xF2R, yDim1, yTop, ""
        If gxN >= 2 And Abs(xF2R - gx(gxN - 1).coord) > 1# Then
            AddDimH m, xF2R, gx(gxN - 1).coord, yDim1, yTop, ""
        End If
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yDim2, yTop, ""
            Next i
        Else
            AddDimH m, x0, x0 + innerW, yDim2, yTop, ""
        End If
    End If

    m.titleX = x0 + innerW * 0.5
    m.titleY = y0 - 980#
    m.minX = x0 - wallT - 1900#: m.maxX = x0 + innerW + wallT + 750#
    m.minY = y0 - 1420#: m.maxY = yTop + 1650#
End Sub

' =============================================================================
' EXAMPLE 2: SINGLE-FLIGHT STRAIGHT PLAN (HORIZONTAL ORIENTATION MATCHING ST-02)
' =============================================================================
Private Sub BuildSingleFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                                  ByVal mark As String, ByVal scMult As Double, ByVal blkScale As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, wallT As Double, slabWing As Double
    Dim nSteps As Long, tread As Double, l2 As Double, l3 As Double
    Dim xSlabL As Double, xStep0 As Double, xLand0 As Double, xEnd As Double
    Dim cutXB As Double, cutXT As Double, xPos As Double, xMid As Double, tCut As Double, ySplit As Double
    Dim i As Long, stepModeU As String, showHidden As Boolean, isAbove As Boolean
    Dim wY As Double, wXEnd As Double, cutY As Double, midY As Double
    Dim bW As Double, bH As Double, stName As String
    Dim gx() As CSAGridRef, gxN As Long, gy() As CSAGridRef, gyN As Long
    Dim yDim1 As Double, yDim2 As Double, xDim1 As Double, xDim2 As Double, stepOv As String

    x0 = v.InsertX: y0 = v.InsertY
    wFlight = IIf(v.FlightWidthMm > 200#, v.FlightWidthMm, IIf(v.Width > 200#, v.Width, 1400#))
    wallT = IIf(v.PlanWallThicknessMm > 0#, v.PlanWallThicknessMm, 0#)
    slabWing = 900#

    nSteps = IIf(v.FlightSteps > 0, v.FlightSteps, IIf(v.Flight1Risers > 0, v.Flight1Risers, 12))
    If v.FlightRunLen > 100# And nSteps > 0 Then
        tread = v.FlightRunLen / CDbl(nSteps)
    Else
        tread = IIf(v.Tread > 100#, v.Tread, 280#)
    End If
    l2 = CDbl(nSteps) * tread
    l3 = IIf(v.UpperLandingLen > 0#, v.UpperLandingLen, IIf(v.UpperLanding > 0#, v.UpperLanding, 1500#))

    xSlabL = x0 - slabWing
    xStep0 = x0
    xLand0 = x0 + l2
    xEnd = xLand0 + l3

    stepModeU = NormalizeStepNumMode(v.PlanStepNumMode)
    showHidden = v.PlanShowHiddenSteps
    stName = Trim$(v.StairName)
    If Len(stName) = 0 Then stName = "ST-02"

    ' 1. Resolve CAD grids (vertical 1, 2 along run; horizontal A, B across width)
    ResolvePlanGrids gx, gxN, gy, gyN, _
                     xStep0 - IIf(v.LowInnerBeamW > 0.5, v.LowInnerBeamW * 0.5, 0#), _
                     xEnd - IIf(v.UpOuterBeamW > 0.5, v.UpOuterBeamW * 0.5, 0#), _
                     y0 - wallT * 0.5, y0 + wFlight + wallT * 0.5, _
                     "1", "2", "A", "B"

    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - wallT - 900#, y0 + wFlight + wallT + 1350#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, xSlabL - 1350#, xEnd + 750#, gy(i).label, True
    Next i

    ' 2. Optional top & bottom side walls with concrete hatch
    If wallT > 1# Then
        AddRect m, xStep0 - IIf(v.LowInnerBeamW > 0#, v.LowInnerBeamW, 200#), y0 + wFlight, xEnd, y0 + wFlight + wallT, CSA_LAYER_PLAN, True, ""
        AddRect m, xStep0 - IIf(v.LowInnerBeamW > 0#, v.LowInnerBeamW, 200#), y0 - wallT, xEnd, y0, CSA_LAYER_PLAN, True, ""
    End If

    ' 3. Left lower-floor slab wing + vertical zig-zag breakline (matching 1-flight DST section)
    AddLine m, xSlabL, y0, xStep0, y0, CSA_LAYER_PLAN
    AddLine m, xSlabL, y0 + wFlight, xStep0, y0 + wFlight, CSA_LAYER_PLAN
    midY = y0 + wFlight * 0.5
    AddLine m, xSlabL, y0 - 70#, xSlabL, midY - 65#, CSA_LAYER_CUT
    AddLine m, xSlabL, midY - 65#, xSlabL - 50#, midY - 18#, CSA_LAYER_CUT
    AddLine m, xSlabL - 50#, midY - 18#, xSlabL + 50#, midY + 18#, CSA_LAYER_CUT
    AddLine m, xSlabL + 50#, midY + 18#, xSlabL, midY + 65#, CSA_LAYER_CUT
    AddLine m, xSlabL, midY + 65#, xSlabL, y0 + wFlight + 70#, CSA_LAYER_CUT

    ' 4. Beams DT2 (starter), DT3 (upper inner), DT4 (upper outer) on 09-CSA-Beam DASHED
    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowInnerBeamW > 0.5 Then
        bW = v.LowInnerBeamW
        AddRect m, xStep0 - bW, y0, xStep0, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xStep0 - bW * 0.5, y0 - wallT - 260#, 95# * scMult, FormatBeamLabel("DT2", bW, bH), CSA_LAYER_TEXT, True
        AddLine m, xStep0 - bW * 0.5, y0, xStep0 - bW * 0.5, y0 - wallT - 180#, CSA_LAYER_BEAM
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpInnerBeamW > 0.5 Then
        bW = v.UpInnerBeamW
        AddRect m, xLand0, y0, xLand0 + bW, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xLand0 + bW * 0.5, y0 - wallT - 260#, 95# * scMult, FormatBeamLabel("DT3", bW, bH), CSA_LAYER_TEXT, True
        AddLine m, xLand0 + bW * 0.5, y0, xLand0 + bW * 0.5, y0 - wallT - 180#, CSA_LAYER_BEAM
    End If
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, xEnd - bW, y0, xEnd, y0 + wFlight, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xEnd - bW * 0.5, y0 - wallT - 260#, 95# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True
        AddLine m, xEnd - bW * 0.5, y0, xEnd - bW * 0.5, y0 - wallT - 180#, CSA_LAYER_BEAM
    End If

    ' 5. Flight & upper landing outline + treads split by angled double breakline
    AddRect m, xStep0, y0, xEnd, y0 + wFlight, CSA_LAYER_PLAN, False, ""
    cutXB = xStep0 + CDbl(nSteps) * 0.52 * tread
    cutXT = cutXB + 1.5 * tread
    If cutXT > xLand0 - 0.5 * tread Then cutXT = xLand0 - 0.5 * tread
    For i = 0 To nSteps
        xPos = xStep0 + CDbl(i) * tread
        If xPos <= cutXB Then
            AddLine m, xPos, y0, xPos, y0 + wFlight, CSA_LAYER_PLAN
        ElseIf xPos >= cutXT Then
            If showHidden Then AddLine m, xPos, y0, xPos, y0 + wFlight, CSA_LAYER_PLAN, "DASHED", blkScale
        Else
            tCut = (xPos - cutXB) / (cutXT - cutXB)
            ySplit = y0 + tCut * wFlight
            AddLine m, xPos, ySplit, xPos, y0 + wFlight, CSA_LAYER_PLAN
            If showHidden Then AddLine m, xPos, y0, xPos, ySplit, CSA_LAYER_PLAN, "DASHED", blkScale
        End If
        If i < nSteps And ShouldLabelStep(i + 1, stepModeU) Then
            xMid = xPos + tread * 0.5
            isAbove = (xMid > cutXB + ((wFlight - 150#) / wFlight) * (cutXT - cutXB))
            If Not isAbove Or showHidden Then
                AddText m, xMid, y0 + wFlight - 150#, 90# * scMult, CStr(i + 1), CSA_LAYER_TEXT, True
            End If
        End If
    Next i
    AddAngledBreakline m, cutXB, y0, cutXT, y0 + wFlight, CSA_LAYER_CUT

    ' 6. Walking path arrow (left -> right)
    wY = y0 + wFlight * 0.5
    wXEnd = IIf(showHidden, xLand0 + 220#, (cutXB + cutXT) * 0.5 + 30#)
    AddCircle m, xStep0 + tread * 0.5, wY, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, xStep0 + tread * 0.5, wY, wXEnd, wY, CSA_LAYER_SYMBOL
    AddArrowHead m, wXEnd, wY, 0#, 130#

    ' 7. Elevations (FFL) & Stair Name
    AddText m, xSlabL + slabWing * 0.36, y0 + wFlight * 0.62, 120# * scMult, stName, CSA_LAYER_TEXT, True
    AddText m, xSlabL + slabWing * 0.36, y0 + wFlight * 0.4, 100# * scMult, "FFL " & CSA_FormatElevation(v.BottomElevation), CSA_LAYER_TEXT, True
    If l3 > 200# Then
        AddText m, xLand0 + l3 * 0.55, y0 + wFlight * 0.5, 105# * scMult, "FFL " & CSA_FormatElevation(v.TopElevation), CSA_LAYER_TEXT, True
    End If

    ' 8. Section cut line 1-1 running horizontally (looking UP) with MATCATSAN1
    cutY = y0 + wFlight * 0.34
    AddSectionCut m, xSlabL - 380#, cutY, xEnd + 420#, cutY, mark, "U", blkScale, v.PlanCutBothEnds

    ' 9. Dimensions tied to CAD grids
    If v.DrawDimensions Then
        yDim1 = y0 + wFlight + wallT + 500#
        yDim2 = y0 + wFlight + wallT + 950#
        xDim1 = xSlabL - 500#
        xDim2 = xSlabL - 950#
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(nSteps) & " " & CSA_Tr("CAD_STEPS_UNIT")

        If gxN >= 1 And Abs(gx(0).coord - xStep0) > 1# Then
            AddDimH m, gx(0).coord, xStep0, yDim1, y0 + wFlight + wallT, ""
        End If
        AddDimH m, xStep0, xLand0, yDim1, y0 + wFlight + wallT, stepOv
        If l3 > 1# Then AddDimH m, xLand0, xEnd, yDim1, y0 + wFlight + wallT, ""
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yDim2, y0 + wFlight + wallT, ""
            Next i
        Else
            AddDimH m, xStep0, xEnd, yDim2, y0 + wFlight + wallT, ""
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
    m.titleY = y0 - wallT - 780#
    m.minX = xSlabL - 1700#: m.maxX = xEnd + 800#
    m.minY = y0 - wallT - 1220#: m.maxY = y0 + wFlight + wallT + 1700#
End Sub

' =============================================================================
' THREE-FLIGHT U-STAIR PLAN (UPGRADED WITH STEP NUMS, BEAMS, MATCATSAN1, GRIDS)
' =============================================================================
Private Sub BuildThreeFlightPlan(ByRef v As CSAStairInput, ByRef m As CSAPlanModel, _
                                 ByVal mark As String, ByVal scMult As Double, ByVal blkScale As Double)
    Dim x0 As Double, y0 As Double
    Dim wFlight As Double, gap As Double, landW As Double, uLand As Double, wallT As Double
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
    tread = IIf(v.Tread > 100#, v.Tread, 280#)
    n1 = IIf(v.Flight1Risers > 0, v.Flight1Risers, 6)
    n2 = IIf(v.Flight2Risers > 0, v.Flight2Risers, 4)
    n3 = IIf(v.Flight3Risers > 0, v.Flight3Risers, 6)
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
                     y0 - wallT * 0.5, yTop + wallT * 0.5, _
                     "1", "2", "A", "B"
    For i = 0 To gxN - 1
        AddPlanGrid m, True, gx(i).coord, y0 - wallT - 700#, yTop + wallT + 1250#, gx(i).label, False
    Next i
    For i = 0 To gyN - 1
        AddPlanGrid m, False, gy(i).coord, xU - 1450#, xR + 750#, gy(i).label, True
    Next i

    If wallT > 1# Then
        AddRect m, xU, y0 - wallT, xR, y0, CSA_LAYER_PLAN, True, ""
        AddRect m, xU, yTop, xR, yTop + wallT, CSA_LAYER_PLAN, True, ""
    End If

    bH = IIf(v.LowBeamDownstand > 0#, v.LowBeamDownstand, 400#)
    If v.LowOuterBeamW > 0.5 Then
        bW = v.LowOuterBeamW
        AddRect m, xU, y0, xU + bW, yTop, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xU + bW * 0.5, y0 - wallT - 240#, 90# * scMult, FormatBeamLabel("DT1", bW, bH), CSA_LAYER_TEXT, True
    End If
    bH = IIf(v.UpBeamDownstand > 0#, v.UpBeamDownstand, 400#)
    If v.UpOuterBeamW > 0.5 Then
        bW = v.UpOuterBeamW
        AddRect m, xR - bW, y0, xR, yTop, CSA_LAYER_BEAM, False, "DASHED"
        AddText m, xR - bW * 0.5, y0 - wallT - 240#, 90# * scMult, FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True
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
        If posY < yF2Bot + gap Then AddLine m, xL, posY, xR, posY, CSA_LAYER_PLAN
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
        If posX > xF Then
            If v.PlanShowHiddenSteps Then
                AddLine m, posX, yF2Bot + gap, posX, yTop, CSA_LAYER_PLAN, "DASHED", blkScale
            Else
                AddLine m, posX, yF2Bot + gap, posX, yTop, CSA_LAYER_PLAN
            End If
        End If
    Next i
    For i = 0 To n3 - 1
        If ShouldLabelStep(n1 + n2 + i + 1, stepModeU) Then
            AddText m, xL - (CDbl(i) + 0.5) * tread, yF2Bot + gap + 150#, 85# * scMult, CStr(n1 + n2 + i + 1), CSA_LAYER_TEXT, True
        End If
    Next i

    ' Central stairwell well X marker
    AddLine m, xF, yF2Bot, xL, yF2Bot + gap, CSA_LAYER_GRID
    AddLine m, xF, yF2Bot + gap, xL, yF2Bot, CSA_LAYER_GRID

    ' Breakline across Flight 2
    AddAngledBreakline m, xL, yF2Bot + gap * 0.42, xR, yF2Bot + gap * 0.58, CSA_LAYER_CUT

    ' Walking path arrow
    AddCircle m, xF + tread * 0.5, y0 + wFlight * 0.5, 45#, CSA_LAYER_SYMBOL, True
    AddLine m, xF + tread * 0.5, y0 + wFlight * 0.5, xL + landW * 0.5, y0 + wFlight * 0.5, CSA_LAYER_SYMBOL
    AddLine m, xL + landW * 0.5, y0 + wFlight * 0.5, xL + landW * 0.5, yF2Bot + gap + wFlight * 0.5, CSA_LAYER_SYMBOL
    AddLine m, xL + landW * 0.5, yF2Bot + gap + wFlight * 0.5, xF + tread * 0.5, yF2Bot + gap + wFlight * 0.5, CSA_LAYER_SYMBOL
    AddArrowHead m, xF + tread * 0.5, yF2Bot + gap + wFlight * 0.5, PI_VAL, 130#

    ' Elevations & MATCATSAN1
    AddText m, xU + IIf(uLand > 200#, uLand * 0.5, 350#), y0 + wFlight * 0.5, 100# * scMult, "FFL " & CSA_FormatElevation(v.BottomElevation), CSA_LAYER_TEXT, True
    AddText m, xL + landW * 0.5, y0 + wFlight * 0.5, 95# * scMult, "FFL " & CSA_FormatElevation((v.BottomElevation + v.TopElevation) * 0.5), CSA_LAYER_TEXT, True
    cutY = y0 + wFlight * 0.5
    AddSectionCut m, xU - 450#, cutY, xR + 450#, cutY, mark, "U", blkScale, v.PlanCutBothEnds

    If v.DrawDimensions Then
        stepOv = "<>\X" & CSA_FormatMTextNum(tread) & " x " & CStr(n1) & " " & CSA_Tr("CAD_STEPS_UNIT")
        If uLand > 1# Then AddDimH m, xU, xF, yTop + wallT + 480#, yTop + wallT, ""
        AddDimH m, xF, xL, yTop + wallT + 480#, yTop + wallT, stepOv
        AddDimH m, xL, xR, yTop + wallT + 480#, yTop + wallT, ""
        If gxN >= 2 Then
            For i = 0 To gxN - 2
                AddDimH m, gx(i).coord, gx(i + 1).coord, yTop + wallT + 900#, yTop + wallT, ""
            Next i
        Else
            AddDimH m, xU, xR, yTop + wallT + 900#, yTop + wallT, ""
        End If
        AddDimV m, xU - 480#, y0, yF2Bot, xU, ""
        If gap > 1# Then AddDimV m, xU - 480#, yF2Bot, yF2Bot + gap, xU, ""
        AddDimV m, xU - 480#, yF2Bot + gap, yTop, xU, ""
        AddDimV m, xU - 920#, y0, yTop, xU, ""
    End If

    m.titleX = (xU + xR) * 0.5
    m.titleY = y0 - wallT - 760#
    m.minX = xU - 1800#: m.maxX = xR + 800#
    m.minY = y0 - wallT - 1200#: m.maxY = yTop + wallT + 1650#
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

Private Function ShortSectionMark(ByVal fullMark As String) As String
    Dim pos As Long
    pos = InStr(1, fullMark, "-")
    If pos > 1 Then
        ShortSectionMark = Trim$(Left$(fullMark, pos - 1))
    Else
        ShortSectionMark = Trim$(fullMark)
    End If
    If Len(ShortSectionMark) = 0 Then ShortSectionMark = "1"
End Function

' =============================================================================
' MODEL PRIMITIVE BUILDERS
' =============================================================================
Private Sub ResetModel(ByRef m As CSAPlanModel)
    m.lineCount = 0
    m.rectCount = 0
    m.circleCount = 0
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
                    ByVal hatched As Boolean, Optional ByVal linetypeName As String = "")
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
    Dim gap As Double, zigHalf As Double, zigAmp As Double, mx As Double, my As Double
    Dim side As Long, sideSign As Double, ox As Double, oy As Double
    Dim p0x As Double, p0y As Double, p1x As Double, p1y As Double, p2x As Double, p2y As Double
    Dim p3x As Double, p3y As Double, p4x As Double, p4y As Double, p5x As Double, p5y As Double

    dx = x2 - x1: dy = y2 - y1
    segLen = Sqr(dx * dx + dy * dy)
    If segLen < 10# Then Exit Sub
    ux = dx / segLen: uy = dy / segLen
    nx = -uy: ny = ux
    gap = 32#: zigHalf = 60#: zigAmp = 45#
    mx = (x1 + x2) * 0.5: my = (y1 + y2) * 0.5

    For side = 0 To 1
        sideSign = IIf(side = 0, -0.5, 0.5)
        ox = nx * gap * sideSign: oy = ny * gap * sideSign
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

Private Sub AddArrowHead(ByRef m As CSAPlanModel, ByVal x As Double, ByVal y As Double, _
                         ByVal angleRad As Double, ByVal headSize As Double)
    Dim backAng As Double, p1x As Double, p1y As Double, p2x As Double, p2y As Double
    backAng = 0.42
    p1x = x - headSize * Cos(angleRad - backAng)
    p1y = y - headSize * Sin(angleRad - backAng)
    p2x = x - headSize * Cos(angleRad + backAng)
    p2y = y - headSize * Sin(angleRad + backAng)
    AddLine m, x, y, p1x, p1y, CSA_LAYER_SYMBOL
    AddLine m, x, y, p2x, p2y, CSA_LAYER_SYMBOL
    AddLine m, p1x, p1y, p2x, p2y, CSA_LAYER_SYMBOL
End Sub

Private Sub AddSectionCut(ByRef m As CSAPlanModel, ByVal x1 As Double, ByVal y1 As Double, _
                          ByVal x2 As Double, ByVal y2 As Double, ByVal mark As String, _
                          ByVal lookDir As String, ByVal blkScale As Double, ByVal bothEnds As Boolean)
    AddLine m, x1, y1, x2, y2, CSA_LAYER_SYMBOL, "CENTER", blkScale
    If m.cutSymCount = 0 Then ReDim m.cutSyms(0 To 0) Else ReDim Preserve m.cutSyms(0 To m.cutSymCount)
    m.cutSyms(m.cutSymCount).x = x1
    m.cutSyms(m.cutSymCount).y = y1
    m.cutSyms(m.cutSymCount).x2 = x2
    m.cutSyms(m.cutSymCount).y2 = y2
    m.cutSyms(m.cutSymCount).mark = mark
    m.cutSyms(m.cutSymCount).lookDir = lookDir
    m.cutSyms(m.cutSymCount).blkScale = blkScale
    m.cutSyms(m.cutSymCount).bothEnds = bothEnds
    m.cutSyms(m.cutSymCount).layerName = CSA_LAYER_SYMBOL
    m.cutSymCount = m.cutSymCount + 1
End Sub
