Attribute VB_Name = "modCSAStairSectionGeom"
Option Explicit

' Complete pure-geometry Section Concrete Details & Rebar v5.6 engine.
' Zero ActiveX and zero Excel dependency; computes the exact 24-point Lisp v5.6
' section outline and reinforcement directly from UserForm parameters.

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

Public Type CSASecBeamHatch
    x1 As Double
    y1 As Double
    x2 As Double
    y2 As Double
    layerName As String
    hatchScale As Double
End Type

Public Type CSASecBeamDetail
    nameText As String
    widthMm As Double
    heightMm As Double
    coverMm As Double
    topElevM As Double
    topBarSpec As String
    botBarSpec As String
    tieSpec As String
    scaleText As String
End Type

Public Type CSASecGrid
    x As Double
    yBot As Double
    yTop As Double
    label As String
    layerName As String
End Type

Public Type CSASecCaption
    enabled As Boolean
    minX As Double
    maxX As Double
    minY As Double
    titleText As String
    sectionMark As String
    scaleText As String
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
    grids() As CSASecGrid
    gridCount As Long
    callouts() As CSASecCallout
    calloutCount As Long
    texts() As CSASecText
    textCount As Long
    beamHatches() As CSASecBeamHatch
    beamHatchCount As Long
    beamDetails() As CSASecBeamDetail
    beamDetailCount As Long
    stepHatches() As CSASecPoly
    stepHatchCount As Long
    hatchScale As Double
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
' PUBLIC ENTRY POINTS, 24-PT UI GENERATOR & PREFLIGHT VALIDATION (LISP v5.6)
' =============================================================================

Private Function EffectiveBeamDrop(ByVal totalHeightMm As Double, ByVal slabThickMm As Double) As Double
    If totalHeightMm <= 0# Then
        EffectiveBeamDrop = 0#
    ElseIf totalHeightMm > slabThickMm Then
        EffectiveBeamDrop = totalHeightMm - slabThickMm
    Else
        EffectiveBeamDrop = 0#
    End If
End Function

Private Function IsSingleFlight(ByRef v As CSAStairInput) As Boolean
    IsSingleFlight = (v.StairType = CSA_TYPE_SINGLE_FLIGHT)
End Function

Private Function SingleFlightHasStarterBeam(ByRef v As CSAStairInput) As Boolean
    SingleFlightHasStarterBeam = (IsSingleFlight(v) And v.LowInnerBeamW > 0.5 And _
                                  EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab) > 0.5)
End Function

Private Function SingleFlightWingLen(ByRef v As CSAStairInput) As Double
    ' Horizontal length of both left & right lower floor-slab wings for Single-Flight stairs.
    ' Automatically widens if a thin lower floor slab requires a longer horizontal anchor bend.
    Dim wing As Double, bD As Double, bSp As Double, tD As Double, tSp As Double
    Dim tmpClean As String, maxD As Double, ancMult As Double, reqAnc As Double, remH As Double
    wing = 550#
    If Not SingleFlightHasStarterBeam(v) Then
        maxD = 12#
        If CSA_ParseBar(v.FlightBotBar, bD, bSp, tmpClean) Then
            If bD > maxD Then maxD = bD
        End If
        If CSA_ParseBar(v.FlightTopBar, tD, tSp, tmpClean) Then
            If tD > maxD Then maxD = tD
        End If
        ancMult = IIf(v.AnchorFactor > 0#, v.AnchorFactor, 30#)
        reqAnc = maxD * ancMult
        remH = reqAnc - (v.LowerSlab - v.CoverMm)
        If remH > 0# Then
            If remH + 220# > wing Then wing = remH + 220#
        End If
    End If
    SingleFlightWingLen = wing
End Function

Private Function IsLowerOuterUpstand(ByRef v As CSAStairInput) As Boolean
    IsLowerOuterUpstand = (Not IsSingleFlight(v)) And _
                          (UCase$(Trim$(v.LowOuterBeamAlign)) = "BOTTOM") And _
                          (v.LowOuterBeamW > 0.5) And _
                          (EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab) > 0.5)
End Function

Private Function IsUpperOuterUpstand(ByRef v As CSAStairInput) As Boolean
    IsUpperOuterUpstand = (UCase$(Trim$(v.UpOuterBeamAlign)) = "BOTTOM") And _
                          (v.UpOuterBeamW > 0.5) And _
                          (EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab) > 0.5)
End Function

Private Function ResolveLowerJointMode(ByRef v As CSAStairInput) As String
    If UCase$(Trim$(v.LowerJointMode)) = "BEAMDROP" Then
        ResolveLowerJointMode = "BeamDrop"
    Else
        ResolveLowerJointMode = "Crossed"
    End If
End Function

Private Function ResolveUpperJointMode(ByRef v As CSAStairInput) As String
    ' Upper stepped-neck mode is disabled (not used in real stair construction):
    ' upper joint is strictly either BeamDrop (with inner upper beam) or Flush.
    Dim m As String, upDrop As Double
    m = UCase$(Trim$(v.UpperJointMode))
    upDrop = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)
    If m = "FLUSH" Then
        ResolveUpperJointMode = "Flush"
    ElseIf v.UpInnerBeamW > 0.5 And upDrop > 0.5 Then
        ResolveUpperJointMode = "BeamDrop"
    Else
        ResolveUpperJointMode = "Flush"
    End If
End Function

Public Function CSA_ComputeSection24Points(ByRef v As CSAStairInput, _
                                           ByVal ox As Double, ByVal oy As Double, _
                                           ByRef raw() As CSAPt2D, _
                                           ByRef issue As String) As Boolean
    ' Closed-form 24-point concrete outline generator (100% UI-driven).
    ' Supports 2-flight/3-flight landings, Single-Flight (starter beam or lower floor slab
    ' with 2-sided slab wings and neck width = exact inclined slab thickness),
    ' and both Downstand (TOP-flush) and Upstand (BOTTOM-flush) outer beams.
    Dim riseMm As Double, av21 As Double, u30 As Double, bi25 As Double
    Dim l1 As Double, l2 As Double, l3 As Double
    Dim d31 As Double, d33 As Double, bu21 As Double, bu22 As Double, ao27 As Double
    Dim g36 As Double, j36 As Double, r36 As Double, bq25 As Double, bf25 As Double
    Dim upMode As String, effBf25 As Double, effBu22 As Double
    Dim alpha As Double, sinA As Double, dxOff As Double
    Dim cc4 As Double, cd4 As Double, cc5 As Double, cd5 As Double
    Dim ce20Pt As CSAPt2D, ce23Pt As CSAPt2D, cg3Pt As CSAPt2D
    Dim ce9Pt As CSAPt2D, ce12Pt As CSAPt2D, ce15Pt As CSAPt2D, ceY0Pt As CSAPt2D, cg1Pt As CSAPt2D
    Dim p15x As Double, p9x As Double, i As Long
    Dim maxBeamRight As Double, isSingle As Boolean, lowUpstand As Boolean, upUpstand As Boolean

    issue = ""
    isSingle = IsSingleFlight(v)
    riseMm = v.FloorHeight
    If riseMm <= 0# Then riseMm = (v.TopElevation - v.BottomElevation) * 1000#
    If riseMm <= 0# Then issue = CSA_Tr("ERR_FLOOR_H"): Exit Function

    l1 = v.LowerLandingLen: l2 = v.FlightRunLen: l3 = v.UpperLandingLen
    d31 = v.LowerSlab
    bu21 = v.UpperSlab
    ao27 = v.InclinedSlab
    g36 = v.LowOuterBeamW: j36 = v.LowBeamClearSpan: r36 = v.LowInnerBeamW
    bq25 = v.UpOuterBeamW: bf25 = v.UpInnerBeamW

    If isSingle Then
        If l2 <= 0# Or l3 <= 0# Then
            issue = CSA_Tr("ERR_SPANS_1F")
            Exit Function
        End If
    Else
        If l1 <= 0# Or l2 <= 0# Or l3 <= 0# Then
            issue = CSA_Tr("ERR_SPANS_POS")
            Exit Function
        End If
    End If
    If v.LowerSteps < 0 Or v.FlightSteps <= 0 Then
        issue = CSA_Tr("ERR_STEP_COUNTS")
        Exit Function
    End If
    If d31 <= 0# Or bu21 <= 0# Or ao27 <= 0# Then
        issue = CSA_Tr("ERR_SLABS_POS")
        Exit Function
    End If
    If v.LowBeamDownstand < 0# Or v.UpBeamDownstand < 0# Or g36 < 0# Or j36 < 0# Or r36 < 0# Or bq25 < 0# Or bf25 < 0# Then
        issue = CSA_Tr("ERR_BEAMS_NEG")
        Exit Function
    End If

    ' Total beam height includes horizontal landing slab thickness: H_beam >= h_slab when beam exists.
    If ((Not isSingle And g36 > 0.5) Or r36 > 0.5) And v.LowBeamDownstand > 0# Then
        If v.LowBeamDownstand < d31 - 0.001 Then
            issue = CSA_Tr("ERR_BEAM_LT_SLAB")
            Exit Function
        End If
        d33 = v.LowBeamDownstand - d31
    Else
        d33 = 0#
    End If
    If (bq25 > 0.5 Or bf25 > 0.5) And v.UpBeamDownstand > 0# Then
        If v.UpBeamDownstand < bu21 - 0.001 Then
            issue = CSA_Tr("ERR_BEAM_LT_SLAB")
            Exit Function
        End If
        bu22 = v.UpBeamDownstand - bu21
    Else
        bu22 = 0#
    End If

    lowUpstand = IsLowerOuterUpstand(v)
    upUpstand = IsUpperOuterUpstand(v)

    upMode = ResolveUpperJointMode(v)
    If upMode = "BeamDrop" Then
        effBf25 = bf25: effBu22 = bu22
    Else
        effBf25 = 0#: effBu22 = 0#
    End If

    If isSingle Then
        ' Single-Flight stair foot always starts at X = 0 (floor slab wings extend left & right in outline).
        l1 = 0#: g36 = 0#: j36 = 0#
        If Not (r36 > 0.5 And d33 > 0.5) Then
            r36 = 0#: d33 = 0#
        End If
    Else
        If g36 > l1 Then
            issue = CSA_Tr("ERR_LOW_OUTER_L1")
            Exit Function
        End If
        If r36 > 0.5 Then
            maxBeamRight = l1 + IIf(v.LowerSteps > 0, ao27 + 60#, 60#)
            If (g36 + j36) >= (l1 + 0.5) Or (g36 + j36 + r36) > maxBeamRight Then
                issue = CSA_Tr("ERR_LOW_BEAM_POS")
                Exit Function
            End If
        End If
    End If
    If (bq25 + effBf25) > l3 Then
        issue = CSA_Tr("ERR_UP_BEAMS_L3")
        Exit Function
    End If

    av21 = riseMm / CDbl(v.LowerSteps + v.FlightSteps)
    u30 = av21 * CDbl(v.LowerSteps)
    bi25 = l3 - bq25 - effBf25

    ' STT 1..6 (0..5): top concrete contour
    raw(0) = CSA_Pt(0#, 0#)
    raw(1) = CSA_Pt(l1, 0#)
    raw(2) = CSA_Pt(l1, u30)
    raw(3) = CSA_Pt(l1 + l2, riseMm - av21)
    raw(4) = CSA_Pt(l1 + l2, riseMm)
    raw(5) = CSA_Pt(l1 + l2 + l3, riseMm)

    If raw(3).Y - raw(2).Y <= 0.001 Then
        issue = CSA_Tr("ERR_FLIGHT_RISE")
        Exit Function
    End If

    ' STT 7..12 (6..11): upper landing underside & beams (upstand outer beam stays flush with soffit)
    raw(6) = CSA_Pt(raw(5).X, IIf(bq25 = 0# Or bu22 <= 0# Or upUpstand, raw(5).Y - bu21, raw(5).Y - bu21 - bu22))
    raw(7) = CSA_Pt(raw(6).X - bq25, raw(6).Y)
    raw(8) = CSA_Pt(raw(5).X - bq25, raw(5).Y - bu21)
    raw(9) = CSA_Pt(IIf(effBf25 = 0#, raw(8).X, raw(8).X - bi25), raw(8).Y)
    raw(10) = CSA_Pt(raw(9).X, IIf(effBf25 = 0#, raw(9).Y, raw(9).Y - effBu22))
    raw(11) = CSA_Pt(raw(10).X - effBf25, raw(10).Y)

    ' STT 24..17 (23..16): lower landing underside & beams (or single-flight starter beam)
    raw(23) = CSA_Pt(0#, 0#)
    raw(22) = CSA_Pt(0#, IIf(g36 = 0# Or d33 <= 0# Or lowUpstand, -d31, -d31 - d33))
    raw(21) = CSA_Pt(g36, raw(22).Y)
    raw(20) = CSA_Pt(g36, -d31)
    raw(19) = CSA_Pt(raw(20).X + j36, raw(20).Y)
    raw(18) = CSA_Pt(raw(19).X, IIf(r36 = 0# Or d33 <= 0#, raw(19).Y, raw(19).Y - d33))
    raw(17) = CSA_Pt(IIf(r36 = 0# Or d33 <= 0#, raw(19).X, raw(18).X + r36), IIf(r36 = 0# Or d33 <= 0#, raw(19).Y, raw(18).Y))
    raw(16) = CSA_Pt(raw(18).X + r36, raw(19).Y)

    ' Inclined soffit line parallel to raw(2)->raw(3) at normal thickness ao27
    alpha = Atn((raw(3).Y - raw(2).Y) / (raw(3).X - raw(2).X))
    sinA = Sin(alpha)
    If Abs(sinA) <= 0.000001 Then
        issue = CSA_Tr("ERR_FLIGHT_FLAT")
        Exit Function
    End If
    dxOff = ao27 / sinA
    cc4 = raw(2).X + dxOff: cd4 = raw(2).Y
    cc5 = raw(3).X + dxOff: cd5 = raw(3).Y

    ' Upper soffit intersection (CG3, CG4 -> raw(13))
    If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, raw(8).X, raw(8).Y, raw(8).X - 1000#, raw(8).Y, ce20Pt) Then
        issue = CSA_Tr("ERR_SOLVE_SOFFIT")
        Exit Function
    End If
    If effBf25 = 0# Then
        ce23Pt = ce20Pt
    Else
        If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, raw(11).X, raw(11).Y, raw(11).X, raw(11).Y + 1000#, ce23Pt) Then
            issue = CSA_Tr("ERR_SOLVE_SOFFIT")
            Exit Function
        End If
    End If
    If effBu22 = 0# Then
        cg3Pt = ce20Pt
    ElseIf ce20Pt.X <= ce23Pt.X Then
        cg3Pt = ce20Pt
    Else
        cg3Pt = ce23Pt
    End If

    ' Lower soffit intersection (CG1, CG2 -> raw(14))
    If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, raw(20).X, raw(20).Y, raw(20).X + 1000#, raw(20).Y, ce12Pt) Then
        issue = CSA_Tr("ERR_SOLVE_SOFFIT")
        Exit Function
    End If

    If isSingle Then
        ' Single-Flight neck width ALWAYS equals inclined slab thickness ao27 (not starter beam width r36).
        ' Right vertical neck face drops straight down at X = ao27 onto floor/beam top Y = 0.
        If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, ao27, 0#, ao27, 1000#, ce15Pt) Then
            issue = CSA_Tr("ERR_SOLVE_SOFFIT")
            Exit Function
        End If
        If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, 0#, 0#, 1000#, 0#, ceY0Pt) Then
            issue = CSA_Tr("ERR_SOLVE_SOFFIT")
            Exit Function
        End If
        If u30 > 0# And ce15Pt.Y > 0.5 Then
            raw(14) = ce15Pt
            raw(15) = CSA_Pt(ao27, 0#)
        Else
            raw(14) = ceY0Pt
            raw(15) = ceY0Pt
        End If
    ElseIf r36 <= 0.5 Or d33 <= 0.5 Then
        ' Beamless lower joint: clean miter intersection between horizontal slab soffit and inclined soffit
        If u30 = 0# Then
            raw(19) = ce12Pt: raw(18) = ce12Pt: raw(17) = ce12Pt: raw(16) = ce12Pt
            raw(15) = ce12Pt: raw(14) = ce12Pt
        Else
            p15x = l1 + ao27
            If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, p15x, -d31, p15x, -d31 + 1000#, ce15Pt) Then
                issue = CSA_Tr("ERR_SOLVE_SOFFIT")
                Exit Function
            End If
            If ce15Pt.X >= ce12Pt.X Then
                raw(19) = CSA_Pt(p15x, -d31): raw(18) = raw(19): raw(17) = raw(19)
                raw(16) = raw(19): raw(15) = raw(19): raw(14) = ce15Pt
            Else
                raw(19) = ce12Pt: raw(18) = ce12Pt: raw(17) = ce12Pt
                raw(16) = ce12Pt: raw(15) = ce12Pt: raw(14) = ce12Pt
            End If
        End If
    Else
        If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, raw(16).X, raw(16).Y, raw(16).X, raw(16).Y + 1000#, ce9Pt) Then
            issue = CSA_Tr("ERR_SOLVE_SOFFIT")
            Exit Function
        End If
        If u30 = 0# Then
            ce15Pt = ce9Pt
        Else
            p15x = IIf(l1 + ao27 > raw(16).X, l1 + ao27, raw(16).X)
            If Not CSA_LineIntersect(cc4, cd4, cc5, cd5, p15x, raw(16).Y, p15x, raw(16).Y + 1000#, ce15Pt) Then
                issue = CSA_Tr("ERR_SOLVE_SOFFIT")
                Exit Function
            End If
        End If
        cg1Pt = ce9Pt
        If ce12Pt.X > cg1Pt.X Then cg1Pt = ce12Pt
        If ce15Pt.X > cg1Pt.X Then cg1Pt = ce15Pt
        raw(14) = cg1Pt
        If u30 = 0# Then
            raw(15) = raw(14)
        Else
            p15x = IIf(l1 + ao27 > raw(16).X, l1 + ao27, raw(16).X)
            raw(15) = CSA_Pt(p15x, raw(16).Y)
        End If
    End If

    raw(13) = cg3Pt

    If effBf25 = 0# Then
        ' Flush soffit transition at upper joint (no stepped upper neck).
        p9x = IIf(ce20Pt.X < raw(8).X, ce20Pt.X, raw(8).X)
        raw(9) = CSA_Pt(p9x, raw(8).Y)
        raw(10) = raw(9)
        raw(11) = raw(9)
        raw(12) = raw(13)
    ElseIf Abs(raw(13).X - ce23Pt.X) < 0.000001 And Abs(raw(13).Y - ce23Pt.Y) < 0.000001 Then
        raw(12) = raw(11)
    Else
        raw(12) = CSA_Pt(raw(11).X, raw(11).Y + effBu22)
    End If

    If ox <> 0# Or oy <> 0# Then
        For i = 0 To 23
            raw(i) = CSA_Pt(ox + raw(i).X, oy + raw(i).Y)
        Next i
    End If

    CSA_ComputeSection24Points = True
End Function

Public Function CSA_SupportLabel(ByRef v As CSAStairInput) As String
    Dim raw(0 To 23) As CSAPt2D, lowB As CSABeamBox, upB As CSABeamBox, dummy As String
    Dim lowLbl As String, upLbl As String
    If Not CSA_ComputeSection24Points(v, 0#, 0#, raw, dummy) Then
        CSA_SupportLabel = CSA_Tr("SUP_CHECK_GEOM")
        Exit Function
    End If
    lowB = SupportBeam(raw, False)
    upB = SupportBeam(raw, True)
    If IsSingleFlight(v) Then
        lowLbl = IIf(lowB.exists, CSA_Tr("SUP_SINGLE_BEAM"), CSA_Tr("SUP_SINGLE_SLAB"))
    ElseIf lowB.exists Then
        lowLbl = IIf(ResolveLowerJointMode(v) = "BeamDrop", CSA_Tr("SUP_BEAM_DROP"), CSA_Tr("SUP_BEAM_CROSSED"))
    Else
        lowLbl = CSA_Tr("SUP_PLATE_CROSSED")
    End If
    If upB.exists Then
        upLbl = CSA_Tr("SUP_BEAM")
    Else
        upLbl = CSA_Tr("SUP_FLUSH")
    End If
    CSA_SupportLabel = CSA_Tr("SUP_LOW_PREFIX") & lowLbl & CSA_Tr("SUP_UP_PREFIX") & upLbl
End Function

Private Function SupportLabelAscii(ByRef v As CSAStairInput) As String
    Dim raw(0 To 23) As CSAPt2D, lowB As CSABeamBox, upB As CSABeamBox, dummy As String
    Dim lowLbl As String, upLbl As String
    If Not CSA_ComputeSection24Points(v, 0#, 0#, raw, dummy) Then
        SupportLabelAscii = "JOINTS: CHECK GEOMETRY"
        Exit Function
    End If
    lowB = SupportBeam(raw, False)
    upB = SupportBeam(raw, True)
    If IsSingleFlight(v) Then
        lowLbl = IIf(lowB.exists, "Starter beam", "Floor slab")
    ElseIf lowB.exists Then
        lowLbl = IIf(ResolveLowerJointMode(v) = "BeamDrop", "Beam (Drop)", "Beam (Crossed)")
    Else
        lowLbl = "Plate (Crossed)"
    End If
    If upB.exists Then
        upLbl = "Beam"
    Else
        upLbl = "Flush joint"
    End If
    SupportLabelAscii = "Lower: " & lowLbl & " | Upper: " & upLbl
End Function

Private Function RegionDisplayName(ByVal regKey As String) As String
    Select Case UCase$(Trim$(regKey))
        Case "FLIGHT": RegionDisplayName = CSA_Tr("REG_FLIGHT")
        Case "LOWER": RegionDisplayName = CSA_Tr("REG_LOWER")
        Case "UPPER": RegionDisplayName = CSA_Tr("REG_UPPER")
        Case Else: RegionDisplayName = regKey
    End Select
End Function

Public Function CSA_ValidateConcreteDetails(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Validates geometric consistency of concrete spans, slabs, outer beams (downstand/upstand), and inclined waist.
    Dim raw(0 To 23) As CSAPt2D, p As CSAPt2D, q As CSAPt2D
    Dim actual(0 To 7) As Double, expected(0 To 7) As Double, i As Long
    Dim isSingle As Boolean, lowUpstand As Boolean, upUpstand As Boolean
    issue = ""
    If Not CSA_ComputeSection24Points(v, 0#, 0#, raw, issue) Then Exit Function
    isSingle = IsSingleFlight(v)
    lowUpstand = IsLowerOuterUpstand(v)
    upUpstand = IsUpperOuterUpstand(v)

    expected(0) = IIf(isSingle, raw(1).X - raw(0).X, v.LowerLandingLen)
    expected(1) = v.FlightRunLen
    expected(2) = v.UpperLandingLen
    expected(3) = v.LowerSlab
    expected(4) = IIf((Not isSingle) And (Not lowUpstand) And v.LowOuterBeamW > 0.5, EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab), 0#)
    expected(5) = v.UpperSlab
    expected(6) = IIf((Not upUpstand) And v.UpOuterBeamW > 0.5, EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab), 0#)
    expected(7) = v.InclinedSlab
    p = CSA_Mid2D(raw(2), raw(3))
    If Not CSA_ProjectPt(p, raw(13), raw(14), q) Or v.InclinedSlab <= 0# Or _
       Not CSA_IsParallel(raw(2), raw(3), raw(13), raw(14)) Then
        issue = CSA_Tr("ERR_INC_GEOM")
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
            issue = CSA_Tr("ERR_CONC_INCONSIST")
            Exit Function
        End If
    Next i
    CSA_ValidateConcreteDetails = True
End Function

Public Function CSA_ValidateStepOptions(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Exact 1:1 port of csad:steps-error.
    issue = ""
    If v.LowerSteps < 0 Or v.FlightSteps <= 0 Or v.FloorHeight <= 0# Then
        issue = CSA_Tr("ERR_STEP_OPTS")
        Exit Function
    End If
    CSA_ValidateStepOptions = True
End Function

Public Function CSA_ValidateRebarPreflight(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    ' Exact 1:1 port of csar:error (never shortens anchors unless FitAnchorToBeam is enabled).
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
    Dim regNames As Variant, rIdx As Long, regEnabled As Boolean, hasClearSpan As Boolean
    Dim tBar As CSAPt2D, tDot As CSAPt2D
    Dim tmpNeckCnt As Long, tmpNeckD As Double
    Dim tmpTieD As Double, tmpTieSp As Double

    issue = ""
    If Not CSA_ValidateConcreteDetails(v, issue) Then Exit Function
    If Not CSA_ComputeSection24Points(v, 0#, 0#, raw, issue) Then Exit Function
    If raw(3).Y - raw(2).Y <= 0.000001 Then
        issue = CSA_Tr("ERR_CROSSED_RISE")
        Exit Function
    End If

    cover = v.CoverMm: ancMult = v.AnchorFactor: layers = v.RebarLayers
    If cover <= 0# Or v.FlightWidthMm <= 0# Or v.LandingWidthMm <= 0# Or _
       v.StartBarMark <= 0 Or v.MemberCount <= 0 Then
        issue = CSA_Tr("ERR_REBAR_POS")
        Exit Function
    End If
    If Not v.FitAnchorToBeam And ancMult <= 0# Then
        issue = CSA_Tr("ERR_ANCHOR_POS")
        Exit Function
    End If
    If layers <> 1 And layers <> 2 Then
        issue = CSA_Tr("ERR_LAYERS_12")
        Exit Function
    End If
    If Not CSA_ParseBar(v.LowerLandingBar, lLowD, lLowSp, tmpClean) Or _
       Not CSA_ParseBar(v.UpperLandingBar, lUpD, lUpSp, tmpClean) Or _
       Not CSA_ParseBar(v.FlightBotBar, fBotD, fBotSp, tmpClean) Or _
       Not CSA_ParseBar(v.FlightTopBar, fTopD, fTopSp, tmpClean) Or _
       Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then
        issue = CSA_Tr("ERR_BAR_FORMAT")
        Exit Function
    End If
    If Len(Trim$(v.NeckLongBar)) > 0 Then
        If Not CSA_ParseCountBar(v.NeckLongBar, tmpNeckCnt, tmpNeckD, 4) Then
            issue = CSA_Tr("ERR_NECK_BAR")
            Exit Function
        End If
    End If
    If Len(Trim$(v.NeckTieBar)) > 0 Then
        If Not CSA_ParseBar(v.NeckTieBar, tmpTieD, tmpTieSp, tmpClean) Then
            issue = CSA_Tr("ERR_NECK_BAR")
            Exit Function
        End If
    End If

    BuildConcreteOutline raw, v, rawPath
    CSA_CleanPath rawPath, poly

    ' 1. Flight anchorage fit checks
    For layerIdx = 0 To layers - 1
        isTop = (layerIdx = 1)
        barD = IIf(isTop, fTopD, fBotD)
        ancLen = IIf(ancMult > 0#, ancMult, 30#) * barD
        issue = FlightFitError(raw, poly, v, cover, barD, ancLen, isTop)
        If Len(issue) > 0 Then Exit Function
    Next layerIdx

    ' 2. Flight 2-layer body axis overlap check
    If layers = 2 Then
        axBot = FlightAxis(raw, cover, False)
        axTop = FlightAxis(raw, cover, True)
        SegToPath axBot, pBot: SegToPath axTop, pTop
        If CSA_PathDistance(pBot, pTop) < (fBotD + fTopD) * 0.5 Then
            issue = CSA_Tr("ERR_FLIGHT_OVERLAP")
            Exit Function
        End If
    End If

    ' 3. Landing bars fit & overlap checks (skip lower landing on Single Flight)
    For sideIdx = 0 To 1
        isUpper = (sideIdx = 1)
        If IIf(isUpper, v.HasUpperLandingBars, (Not IsSingleFlight(v)) And v.HasLowerLandingBars) Then
            barD = IIf(isUpper, lUpD, lLowD)
            ancLen = IIf(ancMult > 0#, ancMult, 30#) * barD
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                okPath = BuildLandingPath(raw, poly, v, cover, barD, ancLen, isUpper, isTop, lPath)
                If Not okPath Or CSA_PathClearance(lPath, poly) < (cover - 0.01) Then
                    issue = IIf(isUpper, CSA_Tr("ERR_SIDE_UP"), CSA_Tr("ERR_SIDE_LOW")) & _
                            CSA_Tr("ERR_LAND_WORD") & _
                            IIf(isTop, CSA_Tr("ERR_LAYER_TOP"), CSA_Tr("ERR_LAYER_BOT")) & _
                            CSA_Tr("ERR_ANCHOR_WORD") & _
                            Replace(Format$(ancLen, "0.0"), ",", ".") & _
                            " mm" & IIf(v.DrawEndHooks, CSA_Tr("ERR_HOOK_PLUS"), "") & _
                            CSA_Tr("ERR_FIT_LAND_TAIL")
                    Exit Function
                End If
            Next layerIdx
            If layers = 2 Then
                axBot = LandingLine(raw, cover, isUpper, False)
                axTop = LandingLine(raw, cover, isUpper, True)
                SegToPath axBot, pBot: SegToPath axTop, pTop
                If CSA_PathDistance(pBot, pTop) < barD Then
                    issue = CSA_Tr("ERR_LAND_OVERLAP")
                    Exit Function
                End If
            End If
        End If
    Next sideIdx

    ' 4. Transverse distribution lines (outside beam/neck zones, 10 mm inward from longitudinal bar)
    dispD = IIf(distD > 14#, distD, 14#)
    dotRad = cover + CSA_DOT_OFFSET_MM
    regNames = Array("FLIGHT", "LOWER", "UPPER")
    For rIdx = 0 To 2
        If rIdx = 0 Then
            regEnabled = True
        ElseIf rIdx = 1 Then
            regEnabled = (Not IsSingleFlight(v)) And v.HasLowerLandingDots
        Else
            regEnabled = v.HasUpperLandingDots
        End If
        If regEnabled Then
            hasClearSpan = True
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                dLine = RegionDistLine(raw, v, cover, distD, CStr(regNames(rIdx)), isTop)
                span = CSA_Dist2D(dLine.A, dLine.B)
                If rIdx > 0 And span <= 1# Then
                    hasClearSpan = False
                Else
                    SegToPath dLine, pLine
                    If span <= 0.001 Or (span / distSp) > 2000# Or _
                       CSA_PathClearance(pLine, poly) < (dotRad - 0.01) Then
                        issue = CSA_Tr("ERR_TRANS_FIT")
                        Exit Function
                    End If
                End If
            Next layerIdx
            If layers = 2 And hasClearSpan Then
                dLine = RegionDistLine(raw, v, cover, distD, CStr(regNames(rIdx)), False)
                dLineOther = RegionDistLine(raw, v, cover, distD, CStr(regNames(rIdx)), True)
                SegToPath dLine, pLine: SegToPath dLineOther, pLineOther
                If CSA_PathDistance(pLine, pLineOther) < dispD Then
                    issue = CSA_Tr("ERR_TRANS_OVERLAP")
                    Exit Function
                End If
            End If
        End If
    Next rIdx

    ' 5. Unsupported lower neck tie & 4d8 fit check
    issue = NeckError(raw, poly, v, cover)
    If Len(issue) > 0 Then Exit Function

    ' 6. Callout paired targets check (50 mm horizontal separation on real bar & dot)
    For rIdx = 0 To 2
        If rIdx = 0 Then
            regEnabled = True
        ElseIf rIdx = 1 Then
            regEnabled = (Not IsSingleFlight(v)) And (v.HasLowerLandingBars Or v.HasLowerLandingDots)
        Else
            regEnabled = (v.HasUpperLandingBars Or v.HasUpperLandingDots)
        End If
        If regEnabled Then
            For layerIdx = 0 To layers - 1
                isTop = (layerIdx = 1)
                dLine = RegionDistLine(raw, v, cover, distD, CStr(regNames(rIdx)), isTop)
                If rIdx = 0 Or CSA_Dist2D(dLine.A, dLine.B) > 1# Then
                    If Not FindCalloutTargets(raw, poly, v, CStr(regNames(rIdx)), isTop, tBar, tDot) Then
                        issue = CSA_Tr("ERR_LEADER_1") & RegionDisplayName(CStr(regNames(rIdx))) & CSA_Tr("ERR_LEADER_2")
                        Exit Function
                    End If
                End If
            Next layerIdx
        End If
    Next rIdx

    CSA_ValidateRebarPreflight = True
End Function

Public Function CSA_ValidateSectionPreflight(ByRef v As CSAStairInput, ByRef issue As String) As Boolean
    Dim raw(0 To 23) As CSAPt2D
    issue = ""
    If Len(Trim$(v.StairName)) = 0 Then
        issue = CSA_Tr("ERR_NAME_REQ")
        Exit Function
    End If
    If v.TitleHeightMm <= 0# Or v.DimSpacingMm <= 0# Then
        issue = CSA_Tr("ERR_TITLE_GAP")
        Exit Function
    End If
    If v.HatchScale <= 0# Then
        issue = CSA_Tr("ERR_HATCH_SCALE")
        Exit Function
    End If
    If v.PreviewRebar Then
        If v.DotBlankSizeMm <= 0# Or v.TickSizeMm <= 0# Then
            issue = CSA_Tr("ERR_ORIGIN_TICK")
            Exit Function
        End If
        If UCase$(Trim$(v.BarSymbol)) <> "%%C" And UCase$(Trim$(v.BarSymbol)) <> "T" Then
            issue = CSA_Tr("ERR_BAR_SYM")
            Exit Function
        End If
    End If
    If v.TopElevation <= v.BottomElevation Then
        issue = CSA_Tr("ERR_ELEV_ORDER")
        Exit Function
    End If
    If Not CSA_ComputeSection24Points(v, 0#, 0#, raw, issue) Then Exit Function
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
End Function

Public Sub CSA_BuildSectionModel(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    ResetSecModel m
    BuildSection24 v, m
End Sub

' =============================================================================
' FULL 24-POINT SECTION BUILDER (100% UI-DRIVEN, ZERO EXCEL)
' =============================================================================
Private Sub BuildSection24(ByRef v As CSAStairInput, ByRef m As CSASectionModel)
    Dim raw(0 To 23) As CSAPt2D, rawPath As CSAPath2D, cleanPoly As CSAPath2D, geomErr As String
    Dim i As Long, minX As Double, maxX As Double, minY As Double, maxY As Double
    Dim gap As Double, titleH As Double, symMark As String, hScale As Double
    Dim runSpan As Double, stepText As String
    Dim cover As Double, ancMult As Double, layers As Long, markNo As Long
    Dim fBotD As Double, fBotSp As Double, fTopD As Double, fTopSp As Double
    Dim lLowD As Double, lLowSp As Double, lUpD As Double, lUpSp As Double
    Dim distD As Double, distSp As Double, tmpClean As String
    Dim layerIdx As Long, isTop As Boolean, sideIdx As Long, isUpper As Boolean
    Dim barD As Double, barSpec As String, path2 As CSAPath2D, okPath As Boolean
    Dim tBar As CSAPt2D, tDot As CSAPt2D, shelfPt As CSAPt2D, regName As String, callRight As Boolean
    Dim regNames As Variant, rIdx As Long, regEnabled As Boolean
    Dim dLine As CSASeg2D, dotsPath As CSAPath2D, k As Long
    Dim nBox As CSANeckBox, rBox As CSAPath2D, nDots(0 To 3) As CSAPt2D, rTie As Double
    Dim nTarget As CSAPt2D, nShelf As CSAPt2D, botShelfY As Double, tieTargetY As Double
    Dim lowB As CSABeamBox, upB As CSABeamBox, stepModeU As String
    Dim stepPoly As CSASecPoly, bStep As Double, hStep As Double, treadN As Long
    Dim isSingle As Boolean, lowDrop As Double, upDrop As Double
    Dim sfTopPath As CSAPath2D, sfBotPath As CSAPath2D
    Dim sfLeftX As Double, sfRightX As Double, dimMinX As Double
    Dim symPref As String, beamMainSpec As String, beamTieSpec As String, secScaleTxt As String
    Dim neckLongCnt As Long, neckLongD As Double, neckLongSpec As String, neckTieSpec As String
    Dim neckCx As Double, neckCy As Double, topShelfY As Double
    Dim gXLeft As Double, gXRight As Double, gRefX As Double, gYBot As Double, gYTop As Double
    Dim gTmp As Double, gLblTmp As String, gIdx As Long, gJ As Long
    Dim secGridXs() As Double, secGridLbls() As String, secGridN As Long
    Dim hasGridEdgeOff As Boolean, botRowY As Double, totalRowY As Double

    If Not CSA_ComputeSection24Points(v, v.InsertX, v.InsertY, raw, geomErr) Then Exit Sub
    isSingle = IsSingleFlight(v)
    BuildConcreteOutline raw, v, rawPath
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
    hScale = IIf(v.HatchScale > 0#, v.HatchScale, CSA_ParseScaleDenom(v.ScaleText) / 2#)
    m.hatchScale = hScale
    secScaleTxt = CSA_FormatScaleSlash(v.ScaleText)

    ' 1. Concrete outline on 21-CSA-BD (Single-Flight uses open top/bottom wings closed by 22-CSA-NC breaklines)
    If isSingle Then
        BuildSingleFlightTopOutline raw, v, sfTopPath, sfLeftX, sfRightX
        AddPathPoly m, sfTopPath, CSA_LAYER_CONCRETE, False
    Else
        AddPathPoly m, cleanPoly, CSA_LAYER_CONCRETE, True
    End If

    ' 1b. Beam dashed rectangles + concrete hatch (05-CSA-Hatch) + DT1..DT4 beam cross-section specs
    lowB = SupportBeam(raw, False)
    upB = SupportBeam(raw, True)
    lowDrop = EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab)
    upDrop = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)
    symPref = IIf(UCase$(Trim$(v.BarSymbol)) = "T", "T", "%%C")
    beamMainSpec = "2" & symPref & "16"
    beamTieSpec = symPref & "8-100"
    If (Not isSingle) And v.LowOuterBeamW > 0.5 And lowDrop > 0.5 Then
        If IsLowerOuterUpstand(v) Then
            AddBeamHatch m, raw(0).X, raw(20).Y, raw(0).X + v.LowOuterBeamW, raw(0).Y + lowDrop, CSA_LAYER_HATCH, hScale
            If v.DrawBeamSections Then
                AddBeamDetail m, "DT1", v.LowOuterBeamW, v.LowBeamDownstand, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                              v.BottomElevation + lowDrop / 1000#, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
            End If
        Else
            AddBeamHatch m, raw(22).X, raw(22).Y, raw(21).X, raw(0).Y, CSA_LAYER_HATCH, hScale
            If v.DrawBeamSections Then
                AddBeamDetail m, "DT1", v.LowOuterBeamW, v.LowBeamDownstand, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                              v.BottomElevation, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
            End If
        End If
    End If
    If lowB.exists Then
        AddBeamHatch m, lowB.leftX, lowB.bottomY, lowB.rightX, raw(0).Y, CSA_LAYER_HATCH, hScale
        If v.DrawBeamSections Then
            AddBeamDetail m, "DT2", lowB.rightX - lowB.leftX, raw(0).Y - lowB.bottomY, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                          v.BottomElevation, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
        End If
    End If
    If upB.exists Then
        AddBeamHatch m, upB.leftX, upB.bottomY, upB.rightX, raw(4).Y, CSA_LAYER_HATCH, hScale
        If v.DrawBeamSections Then
            AddBeamDetail m, "DT3", upB.rightX - upB.leftX, raw(4).Y - upB.bottomY, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                          v.TopElevation, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
        End If
    End If
    If v.UpOuterBeamW > 0.5 And upDrop > 0.5 Then
        If IsUpperOuterUpstand(v) Then
            AddBeamHatch m, raw(5).X - v.UpOuterBeamW, raw(8).Y, raw(5).X, raw(5).Y + upDrop, CSA_LAYER_HATCH, hScale
            If v.DrawBeamSections Then
                AddBeamDetail m, "DT4", v.UpOuterBeamW, v.UpBeamDownstand, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                              v.TopElevation + upDrop / 1000#, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
            End If
        Else
            AddBeamHatch m, raw(7).X, raw(6).Y, raw(6).X, raw(5).Y, CSA_LAYER_HATCH, hScale
            If v.DrawBeamSections Then
                AddBeamDetail m, "DT4", v.UpOuterBeamW, v.UpBeamDownstand, IIf(v.CoverMm > 25#, v.CoverMm, 25#), _
                              v.TopElevation, beamMainSpec, beamMainSpec, beamTieSpec, secScaleTxt
            End If
        End If
    End If

    ' 2. Build structural grid axes for Section (synced from Plan CAD grids if picked, else outer beam centers)
    dimMinX = IIf(isSingle, raw(1).X, minX)
    secGridN = 0
    If v.DrawSectionGrids Then
        If gCSACachedSecGridCount >= 2 Then
            gRefX = IIf(isSingle, raw(1).X, raw(0).X)
            ReDim secGridXs(0 To gCSACachedSecGridCount - 1)
            ReDim secGridLbls(0 To gCSACachedSecGridCount - 1)
            For gIdx = 0 To gCSACachedSecGridCount - 1
                secGridXs(gIdx) = gRefX + gCSACachedSecGrids(gIdx).coord
                secGridLbls(gIdx) = Trim$(gCSACachedSecGrids(gIdx).label)
                If Len(secGridLbls(gIdx)) = 0 Then secGridLbls(gIdx) = CStr(gIdx + 1)
            Next gIdx
            secGridN = gCSACachedSecGridCount
            ' Sort ascending by X
            For gIdx = 0 To secGridN - 2
                For gJ = gIdx + 1 To secGridN - 1
                    If secGridXs(gJ) < secGridXs(gIdx) Then
                        gTmp = secGridXs(gIdx): secGridXs(gIdx) = secGridXs(gJ): secGridXs(gJ) = gTmp
                        gLblTmp = secGridLbls(gIdx): secGridLbls(gIdx) = secGridLbls(gJ): secGridLbls(gJ) = gLblTmp
                    End If
                Next gJ
            Next gIdx
        Else
            ReDim secGridXs(0 To 1)
            ReDim secGridLbls(0 To 1)
            If isSingle Then
                If lowB.exists Then
                    gXLeft = (lowB.leftX + lowB.rightX) * 0.5
                Else
                    gXLeft = raw(1).X
                End If
            ElseIf v.LowOuterBeamW > 0.5 Then
                gXLeft = raw(0).X + v.LowOuterBeamW * 0.5
            Else
                gXLeft = raw(0).X
            End If
            If v.UpOuterBeamW > 0.5 Then
                gXRight = raw(5).X - v.UpOuterBeamW * 0.5
            Else
                gXRight = raw(5).X
            End If
            If gXRight <= gXLeft + 50# Then
                gXLeft = dimMinX
                gXRight = maxX
            End If
            secGridXs(0) = gXLeft: secGridLbls(0) = "1"
            secGridXs(1) = gXRight: secGridLbls(1) = "2"
            secGridN = 2
        End If
    End If

    hasGridEdgeOff = False
    If secGridN >= 2 Then
        If Abs(secGridXs(0) - dimMinX) > 1# Or Abs(maxX - secGridXs(secGridN - 1)) > 1# Or secGridN > 2 Then
            hasGridEdgeOff = True
        End If
        botRowY = minY - 2# * gap
        totalRowY = IIf(hasGridEdgeOff, minY - 3# * gap, minY - 2# * gap)
        gYBot = totalRowY - 260#
        gYTop = maxY + 2# * gap + 220#
        For gIdx = 0 To secGridN - 1
            AddSecGrid m, secGridXs(gIdx), gYBot, gYTop, secGridLbls(gIdx), CSA_LAYER_GRID
        Next gIdx
    Else
        botRowY = minY - 2# * gap
        totalRowY = botRowY
        gYBot = minY
    End If

    ' 2b. Centered MText section title + red scale (placed cleanly below grid bubbles)
    m.caption.enabled = v.DrawSectionSymbol
    m.caption.minX = minX: m.caption.maxX = maxX
    m.caption.minY = IIf(secGridN >= 2, gYBot - 180#, minY)
    m.caption.titleText = Trim$(v.StairName)
    m.caption.sectionMark = symMark
    m.caption.scaleText = secScaleTxt
    m.caption.titleHeight = titleH
    m.caption.dimGap = gap
    m.caption.showSymbol = v.DrawSectionSymbol

    ' 3. Dimensions (Grid-tied bottom overall dims + Concrete detail dims + total beam height dims)
    If v.DrawDimensions Then
        If v.DrawOverallWidth Then
            If secGridN >= 2 Then
                If hasGridEdgeOff Then
                    If Abs(secGridXs(0) - dimMinX) > 1# Then
                        AddSecDim m, "grid_off_left", "H", dimMinX, minY, secGridXs(0), minY, _
                                  (dimMinX + secGridXs(0)) * 0.5, botRowY, ""
                    End If
                    For gIdx = 0 To secGridN - 2
                        AddSecDim m, "grid_span_" & CStr(gIdx + 1), "H", secGridXs(gIdx), minY, secGridXs(gIdx + 1), minY, _
                                  (secGridXs(gIdx) + secGridXs(gIdx + 1)) * 0.5, botRowY, ""
                    Next gIdx
                    If Abs(maxX - secGridXs(secGridN - 1)) > 1# Then
                        AddSecDim m, "grid_off_right", "H", secGridXs(secGridN - 1), minY, maxX, minY, _
                                  (secGridXs(secGridN - 1) + maxX) * 0.5, botRowY, ""
                    End If
                    AddSecDim m, "overall_width", "H", secGridXs(0), minY, secGridXs(secGridN - 1), minY, _
                              (secGridXs(0) + secGridXs(secGridN - 1)) * 0.5, totalRowY, ""
                Else
                    AddSecDim m, "overall_width", "H", secGridXs(0), minY, secGridXs(secGridN - 1), minY, _
                              (secGridXs(0) + secGridXs(secGridN - 1)) * 0.5, botRowY, ""
                End If
            Else
                AddSecDim m, "overall_width", "H", dimMinX, minY, maxX, minY, _
                          (dimMinX + maxX) * 0.5, minY - 2# * gap, ""
            End If
        End If
        stepText = ""
        If v.DrawStepCounts And v.FlightSteps > 0 Then
            runSpan = raw(3).X - raw(1).X
            stepText = CStr(v.FlightSteps) & " STEPS x " & _
                       Replace(Format$(runSpan / CDbl(v.FlightSteps), "0.00"), ",", ".") & "mm = <>"
        End If
        If v.DrawConcreteDetails Then
            AddSection15DetailDims m, v, raw, minX, maxX, minY, maxY, gap, stepText
        ElseIf v.DrawStepCounts And Len(stepText) > 0 Then
            AddSecDim m, "flight_run", "H", raw(1).X, raw(1).Y, raw(3).X, raw(3).Y, _
                      minX, maxY + 775#, stepText
        End If
    End If

    ' 4. Elevation horizontal guides (01-CSA-Grid) + Cao do blocks on LEFT side (11-CSA-Cao Do, scale 0.25)
    If v.DrawElevations Then
        AddLevelGuide m, minX - 500#, maxX + 500#, raw(0).Y, v.BottomElevation
        AddLevelGuide m, minX - 500#, maxX + 500#, raw(4).Y, v.TopElevation
    End If

    ' 5. Complete Rebar detailing (2-flight, 3-flight, Single-Flight, downstand & upstand outer beams)
    If v.PreviewRebar Then
        cover = v.CoverMm
        ancMult = IIf(v.AnchorFactor > 0#, v.AnchorFactor, 30#)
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
            If BuildMainPath(raw, cleanPoly, v, cover, barD, ancMult * barD, isTop, path2) Then
                AddPathPoly m, path2, CSA_LAYER_REBAR, False
                If FindCalloutTargets(raw, cleanPoly, v, "FLIGHT", isTop, tBar, tDot) Then
                    shelfPt = CalcNotePosition(tBar, tDot, isTop, False, Not isTop)
                    AddCallout m, tBar.X, tBar.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                               CSA_FormatBarNotation(barSpec, v.BarSymbol), False, Not isTop
                End If
                markNo = markNo + 1
            End If
        Next layerIdx

        ' 5b. Landing longitudinal bars (LOWER then UPPER; skip LOWER on Single Flight)
        For sideIdx = 0 To 1
            isUpper = (sideIdx = 1)
            If IIf(isUpper, v.HasUpperLandingBars, (Not isSingle) And v.HasLowerLandingBars) Then
                barD = IIf(isUpper, lUpD, lLowD)
                barSpec = IIf(isUpper, v.UpperLandingBar, v.LowerLandingBar)
                regName = IIf(isUpper, "UPPER", "LOWER")
                For layerIdx = 0 To layers - 1
                    isTop = (layerIdx = 1)
                    okPath = BuildLandingPath(raw, cleanPoly, v, cover, barD, ancMult * barD, isUpper, isTop, path2)
                    If okPath Then
                        AddPathPoly m, path2, CSA_LAYER_REBAR, False
                        If FindCalloutTargets(raw, cleanPoly, v, regName, isTop, tBar, tDot) Then
                            callRight = LandingCalloutRight(regName, isTop)
                            shelfPt = CalcNotePosition(tBar, tDot, isTop, False, callRight)
                            AddCallout m, tBar.X, tBar.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                                       CSA_FormatBarNotation(barSpec, v.BarSymbol), False, callRight
                        End If
                        markNo = markNo + 1
                    End If
                Next layerIdx
            End If
        Next sideIdx

        ' 5c. Transverse distribution dots (strictly outside beam/neck zones, 10 mm from longitudinal bar)
        regNames = Array("FLIGHT", "LOWER", "UPPER")
        For layerIdx = 0 To layers - 1
            isTop = (layerIdx = 1)
            For rIdx = 0 To 2
                regName = CStr(regNames(rIdx))
                If rIdx = 0 Then
                    regEnabled = True
                ElseIf rIdx = 1 Then
                    regEnabled = (Not isSingle) And v.HasLowerLandingDots
                Else
                    regEnabled = v.HasUpperLandingDots
                End If
                If regEnabled Then
                    dLine = RegionDistLine(raw, v, cover, distD, regName, isTop)
                    If CSA_Dist2D(dLine.A, dLine.B) > 1# Then
                        BuildStations dLine.A, dLine.B, distSp, dotsPath
                        For k = 0 To dotsPath.count - 1
                            AddSecDot m, dotsPath.pts(k).X, dotsPath.pts(k).Y, distD, CSA_LAYER_REBAR
                        Next k
                        If FindCalloutTargets(raw, cleanPoly, v, regName, isTop, tBar, tDot) Then
                            callRight = LandingCalloutRight(regName, isTop)
                            shelfPt = CalcNotePosition(tBar, tDot, isTop, True, callRight)
                            AddCallout m, tDot.X, tDot.Y, shelfPt.X, shelfPt.Y, CStr(markNo), _
                                       CSA_FormatBarNotation(v.DistBar, v.BarSymbol), True, callRight
                        End If
                        markNo = markNo + 1
                    End If
                End If
            Next rIdx
        Next layerIdx

        ' 5d. Optional / automatic (>=150mm) LOWER neck stirrups on 19-CSA-Tie + 4 corner longitudinal bars.
        ' Stirrup & corner bars sit strictly ABOVE y = 0 (never inside lower slab or beam).
        ' Upper neck stirrups are never created (disabled per real stair construction practice).
        If NeckEnabled(raw, v, False) Then
            neckLongCnt = 4: neckLongD = 8#
            If Len(Trim$(v.NeckLongBar)) > 0 Then
                If Not CSA_ParseCountBar(v.NeckLongBar, neckLongCnt, neckLongD, 4) Then
                    neckLongCnt = 4: neckLongD = 8#
                End If
                neckLongSpec = CSA_FormatCountBar(v.NeckLongBar, v.BarSymbol, 4)
            Else
                neckLongSpec = CSA_FormatCountBar("4d8", v.BarSymbol, 4)
            End If
            If Len(Trim$(v.NeckTieBar)) > 0 Then
                neckTieSpec = CSA_FormatBarNotation(v.NeckTieBar, v.BarSymbol)
            Else
                neckTieSpec = CSA_FormatBarNotation("8a200", v.BarSymbol)
            End If

            nBox = CalcNeckBox(raw, cover, False)
            rTie = CalcNeckFilletRadius(nBox)
            BuildRoundedBox nBox, rTie, rBox
            AddRoundedRectPoly m, rBox, CSA_LAYER_TIE
            CalcNeckDots nBox, rTie, nDots
            For k = 0 To 3
                AddSecDot m, nDots(k).X, nDots(k).Y, neckLongD, CSA_LAYER_REBAR
            Next k

            ' 4-bar X-spider callout lines connecting all 4 corner dots through their exact center (image_3)
            AddSecLine m, nDots(0).X, nDots(0).Y, nDots(2).X, nDots(2).Y, CSA_LAYER_DIM
            AddSecLine m, nDots(1).X, nDots(1).Y, nDots(3).X, nDots(3).Y, CSA_LAYER_DIM
            neckCx = (nDots(0).X + nDots(2).X) * 0.5
            neckCy = (nDots(0).Y + nDots(2).Y) * 0.5

            ' Lower neck stirrup callout (pure 2-point horizontal leader to the RIGHT, strictly above y = 0)
            topShelfY = nDots(2).Y - 10#
            If topShelfY < neckCy + 55# Then topShelfY = neckCy + 55#
            tieTargetY = topShelfY - 165#
            If tieTargetY < raw(1).Y + 95# Then tieTargetY = raw(1).Y + 95#
            If tieTargetY > nBox.topY - 20# Then tieTargetY = nBox.topY - 20#
            If tieTargetY < nBox.bottomY + 18# Then tieTargetY = (nBox.bottomY + nBox.topY) * 0.5
            botShelfY = tieTargetY
            nTarget = CSA_Pt(nBox.rightX, tieTargetY)
            nShelf = CSA_Pt(nBox.rightX + 120#, botShelfY)
            AddCallout m, nTarget.X, nTarget.Y, nShelf.X, nShelf.Y, CStr(markNo), _
                       neckTieSpec, False, True
            markNo = markNo + 1

            ' 4 longitudinal corner bars callout: Arch tick at X-center, vertical stem up, horizontal shelf right
            nTarget = CSA_Pt(neckCx, neckCy)
            nShelf = CSA_Pt(nBox.rightX + 120#, topShelfY)
            AddCallout m, nTarget.X, nTarget.Y, nShelf.X, nShelf.Y, CStr(markNo), _
                       neckLongSpec, False, True
            markNo = markNo + 1
        End If
    End If

    ' 5e. Single-Flight bottom floor-slab/beam contour (21-CSA-BD) + 2 outer zig-zag breaklines (22-CSA-NC)
    If isSingle Then
        BuildSingleFlightBottomOutline raw, v, sfBotPath, sfLeftX, sfRightX
        AddPathPoly m, sfBotPath, CSA_LAYER_CONCRETE, False
        AddBreaklinePoly m, sfLeftX, raw(1).Y, raw(20).Y, CSA_LAYER_CUT
        AddBreaklinePoly m, sfRightX, raw(1).Y, raw(20).Y, CSA_LAYER_CUT
    End If

    ' 6. Optional stair steps sitting directly on the inclined slab top line raw(2)->raw(3):
    '    treadN = FlightSteps - 1 step triangles so every inner step corner lies collinear with
    '    raw(2)->raw(3), each riser height equals av21 (= raw(4).Y - raw(3).Y), and the final
    '    riser raw(3)->raw(4) meets the upper landing seamlessly.
    '    - RC: open sawtooth polyline on 21-CSA-BD
    '    - BRICK: treadN individual closed 3-vertex triangles on 05-CSA-Hatch (hatched with AR-B88)
    stepModeU = UCase$(Trim$(v.StepDrawMode))
    If (stepModeU = "RC" Or stepModeU = "BRICK") And v.FlightSteps >= 2 Then
        treadN = v.FlightSteps - 1
        If treadN > 60 Then treadN = 60
        bStep = (raw(3).X - raw(2).X) / CDbl(treadN)
        hStep = (raw(3).Y - raw(2).Y) / CDbl(treadN)
        If bStep > 1# And hStep > 1# Then
            If stepModeU = "BRICK" Then
                For k = 0 To treadN - 1
                    InitPoly stepPoly, CSA_LAYER_HATCH, True
                    AddPolyPt stepPoly, raw(2).X + CDbl(k) * bStep, raw(2).Y + CDbl(k) * hStep
                    AddPolyPt stepPoly, raw(2).X + CDbl(k) * bStep, raw(2).Y + CDbl(k + 1) * hStep
                    AddPolyPt stepPoly, raw(2).X + CDbl(k + 1) * bStep, raw(2).Y + CDbl(k + 1) * hStep
                    AddStepHatchPoly m, stepPoly
                Next k
            Else
                InitPoly stepPoly, CSA_LAYER_CONCRETE, False
                AddPolyPt stepPoly, raw(2).X, raw(2).Y
                For k = 0 To treadN - 1
                    AddPolyPt stepPoly, raw(2).X + CDbl(k) * bStep, raw(2).Y + CDbl(k + 1) * hStep
                    AddPolyPt stepPoly, raw(2).X + CDbl(k + 1) * bStep, raw(2).Y + CDbl(k + 1) * hStep
                Next k
                CommitPoly m, stepPoly
            End If
        End If
    End If
End Sub

Private Sub AddSection15DetailDims(ByRef m As CSASectionModel, ByRef v As CSAStairInput, _
                                   ByRef raw() As CSAPt2D, _
                                   ByVal minX As Double, ByVal maxX As Double, _
                                   ByVal minY As Double, ByVal maxY As Double, _
                                   ByVal gap As Double, ByVal stepText As String)
    Dim upperY As Double, p As CSAPt2D, q As CSAPt2D, midPt As CSAPt2D
    Dim isSingle As Boolean, lowUpstand As Boolean, upUpstand As Boolean
    Dim lowDrop As Double, upDrop As Double, lowB As CSABeamBox, slabDimX As Double
    isSingle = IsSingleFlight(v)
    lowUpstand = IsLowerOuterUpstand(v)
    upUpstand = IsUpperOuterUpstand(v)
    lowDrop = EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab)
    upDrop = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)
    lowB = SupportBeam(raw, False)

    If Not isSingle Then
        AddSecDim m, "lower_landing", "H", raw(0).X, raw(0).Y, raw(1).X, raw(1).Y, minX, maxY + 775#, ""
    End If
    AddSecDim m, "flight_run", "H", raw(1).X, raw(1).Y, raw(3).X, raw(3).Y, minX, maxY + 775#, stepText
    AddSecDim m, "upper_landing", "H", raw(3).X, raw(3).Y, raw(5).X, raw(5).Y, minX, maxY + 775#, ""
    slabDimX = IIf(isSingle, minX, raw(20).X)
    AddSecDim m, "floor_rise", "V", slabDimX, raw(0).Y, raw(4).X, raw(4).Y, minX - 3# * gap, maxY, ""
    If Not v.HideSectionBeamDims Then
        AddSecDim m, "lower_slab", "V", slabDimX, raw(20).Y, slabDimX, raw(0).Y, minX - gap, minY, ""

        If isSingle Then
            If lowB.exists Then
                AddSecDim m, "lower_downstand", "V", lowB.leftX, lowB.bottomY, lowB.leftX, raw(20).Y, minX - gap, minY, ""
                AddSecDim m, "lower_beam_total", "V", lowB.leftX, lowB.bottomY, lowB.leftX, raw(0).Y, minX - 2# * gap, minY, ""
                AddSecDim m, "lower_last_beam_width", "H", lowB.leftX, lowB.bottomY, lowB.rightX, lowB.bottomY, minX, minY - gap, ""
            End If
        Else
            If lowUpstand And lowDrop > 0.5 Then
                AddSecDim m, "lower_downstand", "V", raw(0).X, raw(0).Y, raw(0).X, raw(0).Y + lowDrop, minX - gap, raw(0).Y + lowDrop, ""
                AddSecDim m, "lower_beam_total", "V", raw(0).X, raw(20).Y, raw(0).X, raw(0).Y + lowDrop, minX - 2# * gap, raw(0).Y + lowDrop, ""
                AddSecDim m, "lower_first_beam_width", "H", raw(0).X, raw(0).Y + lowDrop, raw(0).X + v.LowOuterBeamW, raw(0).Y + lowDrop, minX, raw(0).Y + lowDrop + gap, ""
            Else
                AddSecDim m, "lower_downstand", "V", raw(22).X, raw(22).Y, raw(20).X, raw(20).Y, minX - gap, minY, ""
                If (raw(20).Y - raw(22).Y) > 0.5 Then
                    AddSecDim m, "lower_beam_total", "V", raw(22).X, raw(22).Y, raw(0).X, raw(0).Y, minX - 2# * gap, minY, ""
                End If
                AddSecDim m, "lower_first_beam_width", "H", raw(22).X, raw(22).Y, raw(21).X, raw(21).Y, minX, minY - gap, ""
            End If
            AddSecDim m, "lower_last_beam_width", "H", raw(18).X, raw(18).Y, raw(17).X, raw(17).Y, minX, minY - gap, ""
        End If

        AddSecDim m, "upper_slab", "V", raw(8).X, raw(8).Y, raw(4).X, raw(4).Y, maxX + gap, maxY, ""
        upperY = IIf(raw(6).Y < raw(11).Y, raw(6).Y, raw(11).Y) - gap
        If upUpstand And upDrop > 0.5 Then
            AddSecDim m, "upper_downstand", "V", raw(5).X, raw(5).Y, raw(5).X, raw(5).Y + upDrop, maxX + gap, maxY, ""
            AddSecDim m, "upper_beam_total", "V", raw(5).X, raw(8).Y, raw(5).X, raw(5).Y + upDrop, maxX + 2# * gap, maxY, ""
            AddSecDim m, "upper_first_beam_width", "H", raw(11).X, raw(11).Y, raw(10).X, raw(10).Y, maxX, upperY, ""
            AddSecDim m, "upper_last_beam_width", "H", raw(5).X - v.UpOuterBeamW, raw(5).Y + upDrop, raw(5).X, raw(5).Y + upDrop, maxX, raw(5).Y + upDrop + gap, ""
        Else
            AddSecDim m, "upper_downstand", "V", raw(6).X, raw(6).Y, raw(8).X, raw(8).Y, maxX + gap, maxY, ""
            If (raw(8).Y - raw(6).Y) > 0.5 Then
                AddSecDim m, "upper_beam_total", "V", raw(6).X, raw(6).Y, raw(5).X, raw(5).Y, maxX + 2# * gap, maxY, ""
            End If
            AddSecDim m, "upper_first_beam_width", "H", raw(11).X, raw(11).Y, raw(10).X, raw(10).Y, maxX, upperY, ""
            AddSecDim m, "upper_last_beam_width", "H", raw(7).X, raw(7).Y, raw(6).X, raw(6).Y, maxX, upperY, ""
        End If
    End If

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

Private Sub BuildRawPath(ByRef raw() As CSAPt2D, ByRef outPath As CSAPath2D)
    Dim i As Long
    CSA_PathReset outPath
    For i = 0 To 23
        CSA_PathPush outPath, raw(i)
    Next i
End Sub

Private Sub SingleFlightWingBounds(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, _
                                   ByRef outLeftX As Double, ByRef outRightX As Double)
    Dim wing As Double, baseR As Double, lowB As CSABeamBox
    wing = SingleFlightWingLen(v)
    outLeftX = raw(1).X - wing
    baseR = raw(15).X
    lowB = SupportBeam(raw, False)
    If lowB.exists And lowB.rightX > baseR Then baseR = lowB.rightX
    outRightX = baseR + wing
End Sub

Private Sub BuildSingleFlightTopOutline(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, _
                                        ByRef outPath As CSAPath2D, _
                                        ByRef outLeftX As Double, ByRef outRightX As Double)
    ' Open top/flight/upper-landing concrete contour for Single-Flight stairs:
    ' starts at left floor-slab breakline, goes up flight & upper landing, down soffit & neck,
    ' and exits along right floor-slab top to the right breakline.
    Dim i As Long, upUp As Boolean, upRise As Double
    upUp = IsUpperOuterUpstand(v)
    upRise = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)
    SingleFlightWingBounds raw, v, outLeftX, outRightX

    CSA_PathReset outPath
    CSA_PathPush outPath, CSA_Pt(outLeftX, raw(1).Y)
    For i = 1 To 4
        CSA_PathPush outPath, raw(i)
    Next i
    If upUp Then
        CSA_PathPush outPath, CSA_Pt(raw(5).X - v.UpOuterBeamW, raw(5).Y)
        CSA_PathPush outPath, CSA_Pt(raw(5).X - v.UpOuterBeamW, raw(5).Y + upRise)
        CSA_PathPush outPath, CSA_Pt(raw(5).X, raw(5).Y + upRise)
    Else
        CSA_PathPush outPath, raw(5)
    End If
    For i = 6 To 15
        CSA_PathPush outPath, raw(i)
    Next i
    CSA_PathPush outPath, CSA_Pt(outRightX, raw(1).Y)
End Sub

Private Sub BuildSingleFlightBottomOutline(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, _
                                           ByRef outPath As CSAPath2D, _
                                           ByRef outLeftX As Double, ByRef outRightX As Double)
    ' Open bottom floor-slab (and optional starter-beam) concrete contour for Single-Flight stairs,
    ' running from right floor-slab breakline back to left floor-slab breakline.
    Dim lowB As CSABeamBox
    SingleFlightWingBounds raw, v, outLeftX, outRightX
    lowB = SupportBeam(raw, False)

    CSA_PathReset outPath
    CSA_PathPush outPath, CSA_Pt(outRightX, raw(20).Y)
    If lowB.exists Then
        CSA_PathPush outPath, CSA_Pt(lowB.rightX, raw(20).Y)
        CSA_PathPush outPath, CSA_Pt(lowB.rightX, lowB.bottomY)
        CSA_PathPush outPath, CSA_Pt(lowB.leftX, lowB.bottomY)
        CSA_PathPush outPath, CSA_Pt(lowB.leftX, raw(20).Y)
    End If
    CSA_PathPush outPath, CSA_Pt(outLeftX, raw(20).Y)
End Sub

Private Sub AddBreaklinePoly(ByRef m As CSASectionModel, ByVal xPos As Double, _
                             ByVal yTop As Double, ByVal yBot As Double, ByVal layerName As String)
    ' Compact CAD zig-zag section breakline (1/2 breaksize) closing an open floor-slab wing on 22-CSA-NC.
    Dim p As CSASecPoly, slabH As Double, ext As Double, midY As Double
    Dim zigH As Double, zigW As Double
    slabH = Abs(yTop - yBot)
    ext = slabH * 0.15
    If ext < 35# Then ext = 35#
    midY = (yTop + yBot) * 0.5
    zigH = slabH * 0.08
    If zigH < 12# Then zigH = 12#
    If zigH > 22# Then zigH = 22#
    zigW = 28#

    InitPoly p, layerName, False
    AddPolyPt p, xPos, yTop + ext
    AddPolyPt p, xPos, midY + zigH
    AddPolyPt p, xPos + zigW, midY + zigH * 0.35
    AddPolyPt p, xPos - zigW, midY - zigH * 0.35
    AddPolyPt p, xPos, midY - zigH
    AddPolyPt p, xPos, yBot - ext
    CommitPoly m, p
End Sub

Private Sub BuildConcreteOutline(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, ByRef outPath As CSAPath2D)
    ' Builds the closed concrete outline from raw(0..23) (used for bounds & rebar clearance).
    ' Supports Single-Flight 2-sided floor slab wings + optional starter beam, and both
    ' downstand (TOP) and upstand (BOTTOM) outer beams.
    Dim i As Long, lowUp As Boolean, upUp As Boolean, lowRise As Double, upRise As Double
    Dim topP As CSAPath2D, botP As CSAPath2D, lx As Double, rx As Double
    If IsSingleFlight(v) Then
        BuildSingleFlightTopOutline raw, v, topP, lx, rx
        BuildSingleFlightBottomOutline raw, v, botP, lx, rx
        CSA_PathReset outPath
        CSA_PathAppend outPath, topP, False
        CSA_PathAppend outPath, botP, False
        Exit Sub
    End If

    lowUp = IsLowerOuterUpstand(v)
    upUp = IsUpperOuterUpstand(v)
    lowRise = EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab)
    upRise = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)

    CSA_PathReset outPath
    If lowUp Then
        CSA_PathPush outPath, CSA_Pt(raw(0).X, raw(0).Y + lowRise)
        CSA_PathPush outPath, CSA_Pt(raw(0).X + v.LowOuterBeamW, raw(0).Y + lowRise)
        CSA_PathPush outPath, CSA_Pt(raw(0).X + v.LowOuterBeamW, raw(0).Y)
    Else
        CSA_PathPush outPath, raw(0)
    End If
    For i = 1 To 4
        CSA_PathPush outPath, raw(i)
    Next i
    If upUp Then
        CSA_PathPush outPath, CSA_Pt(raw(5).X - v.UpOuterBeamW, raw(5).Y)
        CSA_PathPush outPath, CSA_Pt(raw(5).X - v.UpOuterBeamW, raw(5).Y + upRise)
        CSA_PathPush outPath, CSA_Pt(raw(5).X, raw(5).Y + upRise)
    Else
        CSA_PathPush outPath, raw(5)
    End If
    For i = 6 To 22
        CSA_PathPush outPath, raw(i)
    Next i
    If Not lowUp Then CSA_PathPush outPath, raw(23)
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

Private Function HasSteppedUpperNeck(ByRef raw() As CSAPt2D) As Boolean
    ' Upper stepped neck is permanently disabled per practical stair design standards.
    HasSteppedUpperNeck = False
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

Private Sub BuildLandingEnd(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, _
                            ByVal cover As Double, ByVal ancLen As Double, _
                            ByVal upper As Boolean, ByVal isTop As Boolean, _
                            ByVal fitToBeam As Boolean, ByRef outPath As CSAPath2D)
    ' Outer landing edge anchorage:
    ' - Downstand outer beam (Align = "TOP"): both bars bend 90 deg DOWN into outer beam (15 mm apart).
    ' - Upstand outer beam (Align = "BOTTOM"): both bars bend 90 deg UP into outer beam (bottom bar at
    '   outer cover face, top bar 15 mm inward), respecting >= 50 mm top clearance when fitToBeam = True.
    ' - Free edge without outer beam: top returns to lower axis; bottom stops 20 mm inward.
    Dim topBody As CSASeg2D, botBody As CSASeg2D, edge As CSAPt2D
    Dim yTop As Double, yBot As Double
    Dim outerW As Double, beamDrop As Double, beamBot As Double, beamTop As Double, slabT As Double
    Dim isUpstand As Boolean
    Dim minClr As Double, beamSafe As Double, horizIn As Double, extraLeg As Double
    Dim outerLeg As Double, yTipOuter As Double, xInner As Double, yTipInner As Double
    CSA_PathReset outPath
    topBody = LandingLine(raw, cover, upper, True)
    botBody = LandingLine(raw, cover, upper, False)
    If upper Then edge = topBody.B Else edge = topBody.A
    yTop = topBody.A.Y
    yBot = botBody.A.Y

    If upper Then
        outerW = v.UpOuterBeamW
        beamDrop = EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab)
        isUpstand = IsUpperOuterUpstand(v)
        beamBot = raw(6).Y
        beamTop = raw(5).Y + beamDrop
        slabT = raw(5).Y - raw(8).Y
    Else
        outerW = v.LowOuterBeamW
        beamDrop = EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab)
        isUpstand = IsLowerOuterUpstand(v)
        beamBot = raw(22).Y
        beamTop = raw(0).Y + beamDrop
        slabT = raw(0).Y - raw(20).Y
    End If

    If outerW > 0.5 And beamDrop > 0.5 And outerW >= (2# * cover + 15#) Then
        minClr = IIf(fitToBeam, IIf(50# > cover, 50#, cover), cover)
        horizIn = outerW - cover
        extraLeg = beamDrop * 0.55
        If extraLeg > ancLen * 0.6 Then extraLeg = ancLen * 0.6
        outerLeg = ancLen - horizIn
        If outerLeg < slabT + extraLeg Then outerLeg = slabT + extraLeg

        If isUpstand Then
            ' Upstand (bottom-flush) outer beam: bottom bar on outer face bends UP, top bar 15 mm inward bends UP
            beamSafe = beamTop - minClr
            If beamSafe < yTop Then beamSafe = beamTop - cover
            yTipOuter = yBot + outerLeg
            If yTipOuter > beamSafe Then yTipOuter = beamSafe
            If Not isTop Then
                CSA_PathPush outPath, CSA_Pt(edge.X, yTipOuter)
                CSA_PathPush outPath, CSA_Pt(edge.X, yBot)
            Else
                xInner = edge.X + IIf(upper, -15#, 15#)
                yTipInner = yTipOuter - 10#
                If yTipInner > beamSafe Then yTipInner = beamSafe
                If yTipInner > yTop + 15# Then
                    CSA_PathPush outPath, CSA_Pt(xInner, yTipInner)
                    CSA_PathPush outPath, CSA_Pt(xInner, yTop)
                Else
                    CSA_PathPush outPath, CSA_Pt(edge.X, yBot)
                    CSA_PathPush outPath, CSA_Pt(edge.X, yTop)
                End If
            End If
        Else
            ' Downstand (top-flush) outer beam: top bar on outer face bends DOWN, bottom bar 15 mm inward bends DOWN
            beamSafe = beamBot + minClr
            If beamSafe > yBot Then beamSafe = beamBot + cover
            yTipOuter = yTop - outerLeg
            If yTipOuter < beamSafe Then yTipOuter = beamSafe
            If isTop Then
                CSA_PathPush outPath, CSA_Pt(edge.X, yTipOuter)
                CSA_PathPush outPath, CSA_Pt(edge.X, yTop)
            Else
                xInner = edge.X + IIf(upper, -15#, 15#)
                yTipInner = yTipOuter + 10#
                If yTipInner < beamSafe Then yTipInner = beamSafe
                If yTipInner < yBot - 15# Then
                    CSA_PathPush outPath, CSA_Pt(xInner, yTipInner)
                    CSA_PathPush outPath, CSA_Pt(xInner, yBot)
                Else
                    CSA_PathPush outPath, CSA_Pt(edge.X + IIf(upper, -20#, 20#), yBot)
                End If
            End If
        End If
    Else
        If isTop Then
            CSA_PathPush outPath, CSA_Pt(edge.X, yBot)
            CSA_PathPush outPath, CSA_Pt(edge.X, yTop)
        Else
            CSA_PathPush outPath, CSA_Pt(edge.X + IIf(upper, -20#, 20#), yBot)
        End If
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

Private Function BuildBeamFlightEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                    ByVal cover As Double, ByVal diamMm As Double, _
                                    ByVal embedMm As Double, ByVal upper As Boolean, _
                                    ByVal isTop As Boolean, ByVal drawHooks As Boolean, _
                                    ByVal fitToBeam As Boolean, ByRef outPath As CSAPath2D) As Boolean
    ' Lower BeamDrop anchorage (TH2):
    ' FlTop bends 90 deg DOWN at xTop (neck/beam left cover face), FlBot bends 90 deg DOWN at
    ' xBot = xTop + 15 mm (parallel vertical legs 15 mm apart).
    ' When fitToBeam = False: never shortens embedMm.
    ' When fitToBeam = True: clamps tip >= 50 mm above beam bottom soffit.
    Dim beam As CSABeamBox, axis As CSASeg2D, bendPt As CSAPt2D, tipPt As CSAPt2D
    Dim xTop As Double, xBot As Double, xVert As Double
    Dim targetY As Double, bonusY As Double, minBotClr As Double, minTipY As Double
    CSA_PathReset outPath
    If upper Then
        BuildBeamFlightEnd = BuildUpperBeamFlightEnd(raw, poly, cover, diamMm, embedMm, isTop, drawHooks, fitToBeam, outPath)
        Exit Function
    End If
    beam = SupportBeam(raw, False)
    axis = FlightAxis(raw, cover, isTop)
    xTop = beam.leftX + cover
    If NeckHeight(raw, False) > 0.5 Then
        If raw(1).X + cover > xTop Then xTop = raw(1).X + cover
    End If
    xBot = xTop + 15#
    If xBot > beam.rightX - cover Then xBot = beam.rightX - cover
    If isTop Then xVert = xTop Else xVert = xBot
    If Not CSA_AtX(axis.A, axis.B, xVert, bendPt) Then Exit Function
    targetY = bendPt.Y - embedMm
    If fitToBeam Then
        minBotClr = IIf(50# > cover, 50#, cover)
        minTipY = beam.bottomY + minBotClr
        If minTipY > bendPt.Y - 25# Then minTipY = beam.bottomY + cover
        bonusY = raw(20).Y - 120#
        If bonusY < minTipY Then bonusY = minTipY
        If bonusY < targetY Then targetY = bonusY
        If targetY < minTipY Then targetY = minTipY
    Else
        bonusY = raw(20).Y - 120#
        If bonusY < beam.bottomY + cover Then bonusY = beam.bottomY + cover
        If bonusY < targetY Then targetY = bonusY
    End If
    tipPt = CSA_Pt(xVert, targetY)
    If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
    CSA_PathPush outPath, tipPt
    CSA_PathPush outPath, bendPt
    BuildBeamFlightEnd = True
End Function

Private Function BuildUpperBeamFlightEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                         ByVal cover As Double, ByVal diamMm As Double, _
                                         ByVal ancLen As Double, ByVal isTop As Boolean, _
                                         ByVal drawHooks As Boolean, ByVal fitToBeam As Boolean, _
                                         ByRef outPath As CSAPath2D) As Boolean
    ' Unified upper beam (TH1) & upper stepped neck (TH3) flight anchorage:
    ' FlTop enters upper landing horizontally at yUpTop - 10 mm;
    ' FlBot bends 90 deg UP at xRight - cover to yUpBot + 20 mm, then 90 deg RIGHT into upper landing by ancLen.
    Dim beam As CSABeamBox, axis As CSASeg2D
    Dim bendPt As CSAPt2D, kneePt As CSAPt2D, tipPt As CSAPt2D
    Dim yUpTop As Double, yUpBot As Double, yHoriz As Double, xRight As Double, nx As Double
    Dim tipX As Double, maxTipX As Double
    CSA_PathReset outPath
    beam = SupportBeam(raw, True)
    axis = FlightAxis(raw, cover, isTop)
    yUpTop = raw(4).Y - cover
    yUpBot = raw(8).Y + cover
    maxTipX = raw(5).X - cover - IIf(drawHooks, 2# * diamMm, 0#)
    If isTop Then
        yHoriz = yUpTop - 10#
        If Not CSA_AtY(axis.A, axis.B, yHoriz, bendPt) Then Exit Function
        tipX = bendPt.X + ancLen
        If fitToBeam And tipX > maxTipX Then tipX = maxTipX
        If tipX < bendPt.X + 20# Then tipX = bendPt.X + 20#
        tipPt = CSA_Pt(tipX, yHoriz)
        If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
        CSA_PathPush outPath, tipPt
        CSA_PathPush outPath, bendPt
    Else
        If beam.exists Then xRight = beam.rightX Else xRight = raw(9).X
        nx = xRight - cover
        yHoriz = yUpBot + 20#
        If yHoriz > yUpTop - 25# Then yHoriz = (yUpBot + yUpTop - 10#) * 0.5
        If CSA_AtX(axis.A, axis.B, nx, bendPt) Then
            If bendPt.Y < yHoriz - 1# Then
                kneePt = CSA_Pt(nx, yHoriz)
                tipX = nx + ancLen
                If fitToBeam And tipX > maxTipX Then tipX = maxTipX
                If tipX < nx + 20# Then tipX = nx + 20#
                tipPt = CSA_Pt(tipX, yHoriz)
                If drawHooks Then CSA_PathPush outPath, HookPoint(kneePt, tipPt, diamMm, poly)
                CSA_PathPush outPath, tipPt
                CSA_PathPush outPath, kneePt
                CSA_PathPush outPath, bendPt
                BuildUpperBeamFlightEnd = True
                Exit Function
            End If
        End If
        If Not CSA_AtY(axis.A, axis.B, yHoriz, bendPt) Then Exit Function
        tipX = bendPt.X + ancLen
        If fitToBeam And tipX > maxTipX Then tipX = maxTipX
        If tipX < bendPt.X + 20# Then tipX = bendPt.X + 20#
        tipPt = CSA_Pt(tipX, yHoriz)
        If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
        CSA_PathPush outPath, tipPt
        CSA_PathPush outPath, bendPt
    End If
    BuildUpperBeamFlightEnd = True
End Function

Private Function BuildUpperBeamLandingEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                          ByRef v As CSAStairInput, ByVal cover As Double, _
                                          ByVal diamMm As Double, ByVal ancLen As Double, _
                                          ByVal isTop As Boolean, ByVal yVal As Double, _
                                          ByVal drawHooks As Boolean, ByRef outPath As CSAPath2D) As Boolean
    ' Unified upper landing anchorage (TH1 beam, TH3 stepped neck, and Flush top):
    ' UpTop bends 90 deg DOWN at raw(4).X + cover to flight mid-waist, then diagonally down-left into flight;
    ' UpBot follows flight top axis - 10 mm down-left into flight.
    Dim axis As CSASeg2D, bendPt As CSAPt2D, kneePt As CSAPt2D, tipPt As CSAPt2D
    Dim midOff As Double, maxMidOff As Double, vLen As Double, diagLen As Double, maxDiag As Double
    CSA_PathReset outPath
    If isTop Then
        bendPt = CSA_Pt(raw(4).X + cover, yVal)
        midOff = v.InclinedSlab * 0.5
        maxMidOff = v.InclinedSlab - cover - 10#
        If midOff > maxMidOff Then midOff = maxMidOff
        If midOff < cover + 10# Then midOff = cover + 10#
        axis = FlightAxis(raw, midOff, False)
        If Not CSA_AtX(axis.A, axis.B, bendPt.X, kneePt) Then Exit Function
        vLen = yVal - kneePt.Y
        diagLen = ancLen - vLen
        If diagLen < 0.6 * ancLen Then diagLen = 0.6 * ancLen
        If v.FitAnchorToBeam Then
            maxDiag = CSA_Dist2D(kneePt, axis.A) * 0.45
            If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
        End If
        tipPt = CSA_AdvancePt(kneePt, axis.A, diagLen)
        CSA_PathPush outPath, bendPt
        CSA_PathPush outPath, kneePt
        CSA_PathPush outPath, tipPt
        If drawHooks Then CSA_PathPush outPath, HookPoint(kneePt, tipPt, diamMm, poly)
    Else
        axis = FlightAxis(raw, cover + 10#, True)
        If Not CSA_AtY(axis.A, axis.B, yVal, bendPt) Then Exit Function
        diagLen = ancLen
        If v.FitAnchorToBeam Then
            maxDiag = CSA_Dist2D(bendPt, axis.A) * 0.45
            If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
        End If
        tipPt = CSA_AdvancePt(bendPt, axis.A, diagLen)
        CSA_PathPush outPath, bendPt
        CSA_PathPush outPath, tipPt
        If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
    End If
    BuildUpperBeamLandingEnd = True
End Function

Private Function BuildLowerNeckFlightEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                         ByVal cover As Double, ByVal diamMm As Double, _
                                         ByVal ancLen As Double, ByVal isTop As Boolean, _
                                         ByVal drawHooks As Boolean, ByVal fitToBeam As Boolean, _
                                         ByRef outPath As CSAPath2D) As Boolean
    ' Lower stepped-neck flight anchorage (both WITH and WITHOUT lower inner beam):
    ' - FlBot (isTop=False): crosses neck diagonally to LEFT cover face (xLeft = raw(1).X + cover),
    '   then bends 90 deg straight DOWN into the lower beam or lower slab.
    ' - FlTop (isTop=True): runs down-left to RIGHT cover face (xRight = raw(14).X - cover, clamped
    '   within beam right cover if beam is narrower), then bends 90 deg straight DOWN into the lower
    '   beam or lower slab.
    ' Pairs 15 mm horizontally apart from LoTop (xLeft + 15) and LoBot (xRight - 15).
    Dim beam As CSABeamBox, axis As CSASeg2D, bendPt As CSAPt2D, tipPt As CSAPt2D
    Dim xLeft As Double, xRight As Double, xVert As Double
    Dim targetY As Double, minBotClr As Double, minTipY As Double, minPenY As Double

    CSA_PathReset outPath
    beam = SupportBeam(raw, False)
    axis = FlightAxis(raw, cover, isTop)

    xLeft = raw(1).X + cover
    xRight = raw(14).X - cover
    If beam.exists Then
        If beam.leftX + cover > xLeft Then xLeft = beam.leftX + cover
        If beam.rightX - cover < xRight Then xRight = beam.rightX - cover
    End If
    If xRight < xLeft + 15# Then xRight = raw(14).X - cover

    xVert = IIf(isTop, xRight, xLeft)
    If Not CSA_AtX(axis.A, axis.B, xVert, bendPt) Then Exit Function

    If beam.exists Then
        targetY = raw(0).Y - ancLen
        minBotClr = IIf(50# > cover, 50#, cover)
        minTipY = beam.bottomY + minBotClr
        If minTipY > raw(20).Y - 25# Then minTipY = beam.bottomY + cover
        minPenY = raw(20).Y - 40#
        If minPenY < minTipY Then minPenY = minTipY
        If targetY > minPenY Then targetY = minPenY
        If fitToBeam Then
            If targetY < minTipY Then targetY = minTipY
        Else
            If targetY < minTipY And (bendPt.Y - minTipY) >= ancLen Then
                targetY = minTipY
            End If
        End If
    Else
        ' Beamless lower neck: vertical leg terminates cleanly inside lower slab above bottom bar
        targetY = raw(20).Y + cover + 15#
        If targetY > bendPt.Y - 40# Then targetY = raw(20).Y + cover
    End If

    tipPt = CSA_Pt(xVert, targetY)
    If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
    CSA_PathPush outPath, tipPt
    CSA_PathPush outPath, bendPt
    BuildLowerNeckFlightEnd = True
End Function

Private Function BuildLowerNeckLandingEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                          ByRef v As CSAStairInput, ByVal cover As Double, _
                                          ByVal diamMm As Double, ByVal ancLen As Double, _
                                          ByVal isTop As Boolean, ByVal yVal As Double, _
                                          ByVal drawHooks As Boolean, ByRef outPath As CSAPath2D) As Boolean
    ' Lower stepped-neck landing anchorage (both WITH and WITHOUT lower inner beam):
    ' - LoTop (isTop=True): runs to x = xLeft + 15 mm (15 mm right of FlBot), bends 90 deg UP to
    '   FlightAxis(cover + 15 mm, True) (15 mm below FlTop), and anchors diagonally up-right into flight.
    ' - LoBot (isTop=False): runs to x = xRight - 15 mm (15 mm left of FlTop), bends 90 deg UP to
    '   FlightAxis(cover + 15 mm, False) (15 mm above FlBot), and anchors diagonally up-right into flight.
    Dim beam As CSABeamBox, axis As CSASeg2D, bendPt As CSAPt2D, kneePt As CSAPt2D, tipPt As CSAPt2D
    Dim xLeft As Double, xRight As Double, xVert As Double
    Dim diagLen As Double, maxDiag As Double, spanAvail As Double

    CSA_PathReset outPath
    beam = SupportBeam(raw, False)

    xLeft = raw(1).X + cover
    xRight = raw(14).X - cover
    If beam.exists Then
        If beam.leftX + cover > xLeft Then xLeft = beam.leftX + cover
        If beam.rightX - cover < xRight Then xRight = beam.rightX - cover
    End If
    If xRight < xLeft + 15# Then xRight = raw(14).X - cover

    If isTop Then
        xVert = xLeft + 15#
        If xVert > xRight Then xVert = xRight
    Else
        xVert = xRight - 15#
        If xVert < xLeft Then xVert = xLeft
    End If

    axis = FlightAxis(raw, cover + 15#, isTop)
    bendPt = CSA_Pt(xVert, yVal)
    If Not CSA_AtX(axis.A, axis.B, xVert, kneePt) Then Exit Function

    spanAvail = CSA_Dist2D(kneePt, axis.B)
    diagLen = ancLen
    If v.FitAnchorToBeam Then
        maxDiag = spanAvail * 0.45
        If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
    End If
    If diagLen > spanAvail - 30# And spanAvail > 60# Then diagLen = spanAvail - 30#
    tipPt = CSA_AdvancePt(kneePt, axis.B, diagLen)

    CSA_PathPush outPath, bendPt
    CSA_PathPush outPath, kneePt
    CSA_PathPush outPath, tipPt
    If drawHooks Then CSA_PathPush outPath, HookPoint(kneePt, tipPt, diamMm, poly)
    BuildLowerNeckLandingEnd = True
End Function

Private Function BuildSingleFlightStarterEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                             ByVal cover As Double, ByVal diamMm As Double, _
                                             ByVal ancLen As Double, ByVal isTop As Boolean, _
                                             ByVal drawHooks As Boolean, ByVal fitToBeam As Boolean, _
                                             ByRef outPath As CSAPath2D) As Boolean
    ' Single-Flight lower anchorage (both WITH starter beam and WITHOUT starter beam / floor slab):
    ' - Both inclined flight bars drop vertically along the LEFT face (FlTop at xLeft + cover,
    '   FlBot 15 mm right at xLeft + cover + 15 mm), identical to beam detailing.
    ' - WITH starter beam: drops straight DOWN into starter beam (clamped >= 50 mm above soffit when fitToBeam).
    ' - WITHOUT starter beam (floor slab of thickness LowerSlab):
    '   * If slab thickness is sufficient (LowerSlab - cover >= ancLen): drops straight DOWN to -ancLen.
    '   * If slab thickness is NOT sufficient: automatically bends 90 deg HORIZONTALLY along floor slab bottom
    '     cover (FlTop bends LEFT into left wing, FlBot bends RIGHT into right wing) so total embedment = ancLen.
    Dim beam As CSABeamBox, axis As CSASeg2D, bendPt As CSAPt2D, cornerPt As CSAPt2D, tipPt As CSAPt2D
    Dim xTop As Double, xBot As Double, xVert As Double, maxVertX As Double
    Dim targetY As Double, minBotClr As Double, minTipY As Double
    Dim ySlabBot As Double, availVert As Double, remHoriz As Double, yHoriz As Double

    CSA_PathReset outPath
    beam = SupportBeam(raw, False)
    axis = FlightAxis(raw, cover, isTop)

    xTop = raw(1).X + cover
    xBot = xTop + 15#
    maxVertX = raw(14).X - cover
    If beam.exists And (beam.rightX - cover) > maxVertX Then
        If NeckHeight(raw, False) <= 0.5 Then maxVertX = beam.rightX - cover
    End If
    If xBot > maxVertX Then xBot = maxVertX
    xVert = IIf(isTop, xTop, xBot)
    If Not CSA_AtX(axis.A, axis.B, xVert, bendPt) Then Exit Function

    If beam.exists Then
        targetY = raw(0).Y - ancLen
        If targetY > bendPt.Y - 60# Then targetY = bendPt.Y - 60#
        minBotClr = IIf(50# > cover, 50#, cover)
        minTipY = beam.bottomY + minBotClr
        If minTipY > bendPt.Y - 25# Then minTipY = beam.bottomY + cover
        If fitToBeam Then
            If targetY < minTipY Then targetY = minTipY
        Else
            If targetY < minTipY And (bendPt.Y - minTipY) >= ancLen Then
                targetY = minTipY
            End If
        End If
        tipPt = CSA_Pt(xVert, targetY)
        If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
        CSA_PathPush outPath, tipPt
        CSA_PathPush outPath, bendPt
    Else
        ySlabBot = raw(20).Y + cover
        availVert = raw(0).Y - ySlabBot
        If bendPt.Y <= ySlabBot + 15# And Not isTop Then
            ' Flush single-flight (LowerSteps = 0) on thin floor slab: inclined bottom bar reaches
            ' slab bottom cover before xBot -> bend smoothly LEFT along slab bottom + 15 mm.
            yHoriz = ySlabBot + 15#
            If yHoriz > raw(0).Y - cover Then yHoriz = ySlabBot
            If Not CSA_AtY(axis.A, axis.B, yHoriz, bendPt) Then Exit Function
            tipPt = CSA_Pt(bendPt.X - ancLen, yHoriz)
            If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
            CSA_PathPush outPath, tipPt
            CSA_PathPush outPath, bendPt
        ElseIf availVert >= ancLen - 0.5 Then
            ' Floor slab thickness is sufficient for straight vertical anchorage
            targetY = raw(0).Y - ancLen
            If targetY < ySlabBot Then targetY = ySlabBot
            If targetY > bendPt.Y - 60# Then targetY = bendPt.Y - 60#
            tipPt = CSA_Pt(xVert, targetY)
            If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
            CSA_PathPush outPath, tipPt
            CSA_PathPush outPath, bendPt
        Else
            ' Floor slab too thin for straight vertical anchor -> auto-bend 90 deg horizontally into slab wings
            remHoriz = ancLen - availVert
            If remHoriz < 60# Then remHoriz = 60#
            cornerPt = CSA_Pt(xVert, ySlabBot)
            If isTop Then
                tipPt = CSA_Pt(xVert - remHoriz, ySlabBot)
            Else
                tipPt = CSA_Pt(xVert + remHoriz, ySlabBot)
            End If
            If drawHooks Then CSA_PathPush outPath, HookPoint(cornerPt, tipPt, diamMm, poly)
            CSA_PathPush outPath, tipPt
            CSA_PathPush outPath, cornerPt
            CSA_PathPush outPath, bendPt
        End If
    End If
    BuildSingleFlightStarterEnd = True
End Function

Private Function BuildMainEnd(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                              ByRef v As CSAStairInput, ByVal cover As Double, _
                              ByVal diamMm As Double, ByVal ancLen As Double, _
                              ByVal upper As Boolean, ByVal isTop As Boolean, _
                              ByRef outPath As CSAPath2D) As Boolean
    Dim beam As CSABeamBox, axis As CSASeg2D, jA As CSAPt2D, jB As CSAPt2D
    Dim bendPt As CSAPt2D, tipPt As CSAPt2D
    Dim yUpTop As Double, yUpBot As Double, yVal As Double, gapVal As Double
    Dim lowMode As String, drawHooks As Boolean, tipX As Double, limX As Double

    beam = SupportBeam(raw, upper)
    axis = FlightAxis(raw, cover, isTop)
    drawHooks = v.DrawEndHooks

    If upper Then
        yUpTop = raw(4).Y - cover
        yUpBot = raw(8).Y + cover
        If beam.exists Then
            BuildMainEnd = BuildUpperBeamFlightEnd(raw, poly, cover, diamMm, ancLen, isTop, drawHooks, v.FitAnchorToBeam, outPath)
        Else
            ' Flush upper joint detail ("Nut phang, noi vao chieu nghi"):
            ' Both flight top & flight bottom cross past concave soffit corner into upper landing top zone.
            CSA_PathReset outPath
            If isTop Then
                yVal = yUpTop - 10#
            Else
                gapVal = IIf(diamMm > 12#, diamMm, 12#)
                yVal = yUpTop - 10# - gapVal
                If yVal < yUpBot + 10# Then yVal = yUpBot + 10#
            End If
            If Not CSA_AtY(axis.A, axis.B, yVal, bendPt) Then Exit Function
            tipX = bendPt.X + ancLen
            If v.FitAnchorToBeam Then
                limX = raw(5).X - cover - IIf(drawHooks, 2# * diamMm, 0#)
                If tipX > limX Then tipX = limX
                If tipX < bendPt.X + 20# Then tipX = bendPt.X + 20#
            End If
            tipPt = CSA_Pt(tipX, yVal)
            If drawHooks Then CSA_PathPush outPath, HookPoint(bendPt, tipPt, diamMm, poly)
            CSA_PathPush outPath, tipPt
            CSA_PathPush outPath, bendPt
            BuildMainEnd = True
        End If
    Else
        If IsSingleFlight(v) Then
            BuildMainEnd = BuildSingleFlightStarterEnd(raw, poly, cover, diamMm, ancLen, isTop, drawHooks, v.FitAnchorToBeam, outPath)
        ElseIf NeckHeight(raw, False) > 10# Then
            BuildMainEnd = BuildLowerNeckFlightEnd(raw, poly, cover, diamMm, ancLen, isTop, drawHooks, v.FitAnchorToBeam, outPath)
        Else
            lowMode = ResolveLowerJointMode(v)
            If lowMode = "BeamDrop" And beam.exists Then
                BuildMainEnd = BuildBeamFlightEnd(raw, poly, cover, diamMm, ancLen, False, isTop, drawHooks, v.FitAnchorToBeam, outPath)
            Else
                ' Crossed / alternate lower anchorage ("Be neo xen ke"): works with or without lower beam.
                CSA_PathReset outPath
                JointTurn raw, poly, cover, False, isTop, jA, jB
                tipX = jA.X - ancLen
                If v.FitAnchorToBeam Then
                    limX = raw(0).X + cover + IIf(drawHooks, 2# * diamMm, 0#)
                    If tipX < limX Then tipX = limX
                    If tipX > jA.X - 20# Then tipX = jA.X - 20#
                End If
                tipPt = CSA_Pt(tipX, jA.Y)
                If drawHooks Then CSA_PathPush outPath, HookPoint(jA, tipPt, diamMm, poly)
                CSA_PathPush outPath, tipPt
                CSA_PathPush outPath, jA
                CSA_PathPush outPath, jB
                BuildMainEnd = True
            End If
        End If
    End If
End Function

Private Function FlightFitError(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                ByRef v As CSAStairInput, ByVal cover As Double, _
                                ByVal diamMm As Double, ByVal embedMm As Double, _
                                ByVal isTop As Boolean) As String
    Dim axis As CSASeg2D, sideIdx As Long, isUpper As Boolean
    Dim endPath As CSAPath2D, chkPath As CSAPath2D, ok As Boolean, beam As CSABeamBox
    Dim kindLabel As String
    axis = FlightAxis(raw, cover, isTop)
    For sideIdx = 0 To 1
        isUpper = (sideIdx = 1)
        ok = BuildMainEnd(raw, poly, v, cover, diamMm, embedMm, isUpper, isTop, endPath)
        CSA_PathReset chkPath
        If ok Then
            CSA_PathAppend chkPath, endPath
            CSA_PathPush chkPath, CSA_Mid2D(axis.A, axis.B)
        End If
        If Not ok Or CSA_PathClearance(chkPath, poly) < (cover - 0.01) Then
            beam = SupportBeam(raw, isUpper)
            If beam.exists Then
                kindLabel = CSA_Tr("ERR_KIND_BEAM")
            Else
                kindLabel = CSA_Tr("ERR_KIND_PLATE")
            End If
            FlightFitError = IIf(isUpper, CSA_Tr("ERR_SIDE_UP"), CSA_Tr("ERR_SIDE_LOW")) & kindLabel & _
                CSA_Tr("ERR_FLIGHT_WORD") & IIf(isTop, CSA_Tr("ERR_LAYER_TOP"), CSA_Tr("ERR_LAYER_BOT")) & _
                CSA_Tr("ERR_ANCHOR_WORD") & Replace(Format$(embedMm, "0.0"), ",", ".") & " mm" & _
                IIf(v.DrawEndHooks, CSA_Tr("ERR_HOOK_PLUS"), "") & CSA_Tr("ERR_FIT_FLIGHT_TAIL")
            Exit Function
        End If
    Next sideIdx
End Function

Private Function BuildMainPath(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                               ByRef v As CSAStairInput, ByVal cover As Double, _
                               ByVal diamMm As Double, ByVal ancLen As Double, _
                               ByVal isTop As Boolean, ByRef outPath As CSAPath2D) As Boolean
    Dim lowP As CSAPath2D, upP As CSAPath2D, joined As CSAPath2D
    If Not BuildMainEnd(raw, poly, v, cover, diamMm, ancLen, False, isTop, lowP) Then Exit Function
    If Not BuildMainEnd(raw, poly, v, cover, diamMm, ancLen, True, isTop, upP) Then Exit Function
    CSA_PathReset joined
    CSA_PathAppend joined, lowP, False
    CSA_PathAppend joined, upP, True
    CSA_CleanPath joined, outPath
    BuildMainPath = (outPath.count >= 2)
End Function

Private Function BuildLandingPath(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                  ByRef v As CSAStairInput, ByVal cover As Double, _
                                  ByVal diamMm As Double, ByVal ancLen As Double, _
                                  ByVal upper As Boolean, ByVal isTop As Boolean, _
                                  ByRef outPath As CSAPath2D) As Boolean
    Dim ending As CSAPath2D, edge As CSAPt2D, beam As CSABeamBox, joined As CSAPath2D
    Dim tailP As CSAPath2D, bendPt As CSAPt2D
    Dim axis As CSASeg2D, jA As CSAPt2D, knee As CSAPt2D, tipPt As CSAPt2D
    Dim lowMode As String, drawHooks As Boolean
    Dim yUpTop As Double, yUpBot As Double, remLen As Double
    Dim diagLen As Double, maxDiag As Double, rx As Double, upLen As Double

    BuildLandingEnd raw, v, cover, ancLen, upper, isTop, v.FitAnchorToBeam, ending
    edge = ending.pts(ending.count - 1)
    beam = SupportBeam(raw, upper)
    drawHooks = v.DrawEndHooks
    CSA_PathReset joined
    CSA_PathAppend joined, ending, False

    If upper Then
        yUpTop = raw(4).Y - cover
        yUpBot = raw(8).Y + cover
        If isTop Or beam.exists Then
            If Not BuildUpperBeamLandingEnd(raw, poly, v, cover, diamMm, ancLen, isTop, edge.Y, drawHooks, tailP) Then Exit Function
            CSA_PathAppend joined, tailP, False
        Else
            ' Flush upper joint bottom bar: runs straight past concave soffit corner to riser cover face
            ' (with up-return if remaining anchor length > 1 mm).
            rx = raw(4).X + cover
            If raw(13).X > rx + 10# Then
                bendPt = CSA_Pt(rx, yUpBot)
                CSA_PathPush joined, bendPt
                remLen = ancLen - (raw(13).X - rx)
                If remLen > 1# Then
                    upLen = IIf(remLen < (yUpTop - yUpBot), remLen, yUpTop - yUpBot)
                    tipPt = CSA_Pt(rx, yUpBot + upLen)
                    CSA_PathPush joined, tipPt
                    If drawHooks Then CSA_PathPush joined, HookPoint(bendPt, tipPt, diamMm, poly)
                Else
                    If drawHooks Then CSA_PathPush joined, HookPoint(edge, bendPt, diamMm, poly)
                End If
            Else
                axis = FlightAxis(raw, cover + 10#, True)
                If Not CSA_AtY(axis.A, axis.B, yUpBot, bendPt) Then Exit Function
                diagLen = ancLen
                If v.FitAnchorToBeam Then
                    maxDiag = CSA_Dist2D(bendPt, axis.A) * 0.45
                    If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
                End If
                tipPt = CSA_AdvancePt(bendPt, axis.A, diagLen)
                CSA_PathPush joined, bendPt
                CSA_PathPush joined, tipPt
                If drawHooks Then CSA_PathPush joined, HookPoint(bendPt, tipPt, diamMm, poly)
            End If
        End If
    Else
        If NeckHeight(raw, False) > 10# Then
            If Not BuildLowerNeckLandingEnd(raw, poly, v, cover, diamMm, ancLen, isTop, edge.Y, drawHooks, tailP) Then Exit Function
            CSA_PathAppend joined, tailP, False
        Else
            lowMode = ResolveLowerJointMode(v)
            If Not isTop And lowMode = "BeamDrop" And beam.exists Then
                axis = FlightAxis(raw, cover, False)
                JointTurnAt raw, poly, cover, False, False, axis, edge.Y, jA, knee
                diagLen = ancLen
                If v.FitAnchorToBeam Then
                    maxDiag = CSA_Dist2D(knee, axis.B) * 0.45
                    If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
                End If
                tipPt = CSA_AdvancePt(knee, CSA_Mid2D(axis.A, axis.B), diagLen)
                CSA_PathPush joined, jA
                CSA_PathPush joined, knee
                CSA_PathPush joined, tipPt
                If drawHooks Then CSA_PathPush joined, HookPoint(knee, tipPt, diamMm, poly)
            Else
                ' Crossed / alternate lower anchorage ("Be neo xen ke"): works with or without lower beam.
                axis = FlightAxis(raw, cover + IIf(isTop, 10#, 0#), False)
                JointTurnAt raw, poly, cover, False, False, axis, edge.Y, jA, knee
                diagLen = ancLen
                If v.FitAnchorToBeam Then
                    maxDiag = CSA_Dist2D(knee, axis.B) * 0.45
                    If diagLen > maxDiag And maxDiag > 40# Then diagLen = maxDiag
                End If
                tipPt = CSA_AdvancePt(knee, CSA_Mid2D(axis.A, axis.B), diagLen)
                CSA_PathPush joined, jA
                CSA_PathPush joined, knee
                CSA_PathPush joined, tipPt
                If drawHooks Then CSA_PathPush joined, HookPoint(knee, tipPt, diamMm, poly)
            End If
        End If
    End If
    CSA_CleanPath joined, outPath
    BuildLandingPath = (outPath.count >= 2)
End Function

Private Function NeckHeight(ByRef raw() As CSAPt2D, ByVal upper As Boolean) As Double
    If upper Then NeckHeight = raw(4).Y - raw(3).Y Else NeckHeight = raw(2).Y - raw(1).Y
End Function

Private Function NeckEnabled(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, ByVal upper As Boolean) As Boolean
    ' Lower neck only: automatic R4 stirrup + 4 corner bars whenever lower neck height >= 150 mm
    ' (both Single-Flight and 2/3-Flight stairs), or optional toggle on unsupported lower neck > 100 mm.
    ' Upper neck stirrups are never created.
    Dim b As CSABeamBox, nh As Double, minTopY As Double
    If upper Then Exit Function
    nh = NeckHeight(raw, False)
    minTopY = raw(1).Y + 2# * v.CoverMm + 24#
    If nh >= 150# Then
        If raw(14).Y >= minTopY Then
            NeckEnabled = True
            Exit Function
        End If
    End If
    If Not v.DrawNeckStirrups Then Exit Function
    b = SupportBeam(raw, False)
    NeckEnabled = (nh > 100# And Not b.exists And raw(14).Y >= minTopY)
End Function

Private Function CalcNeckBox(ByRef raw() As CSAPt2D, ByVal cover As Double, _
                             ByVal upper As Boolean) As CSANeckBox
    ' Stirrup outer edge offset = exact concrete cover (BTBV) from ALL 4 neck faces:
    ' left (raw(1).X + cover), right (raw(14).X - cover), bottom (raw(1).Y + cover above slab/beam top),
    ' and top (cover below neck top / soffit corner).
    Dim b As CSANeckBox, inset As Double
    inset = cover
    If upper Then
        b.leftX = raw(3).X + inset
        b.bottomY = raw(13).Y + inset
        b.rightX = raw(9).X - inset
        b.topY = raw(4).Y - inset
    Else
        b.leftX = raw(1).X + inset
        b.rightX = raw(14).X - inset
        b.bottomY = raw(1).Y + inset
        b.topY = raw(2).Y - inset
        If (raw(14).Y - inset) < b.topY Then b.topY = raw(14).Y - inset
        If b.topY < b.bottomY + 24# Then b.topY = b.bottomY + 24#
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

Private Function CalcNeckFilletRadius(ByRef b As CSANeckBox) As Double
    ' Concentric fillet radius matching the outer rim of the 0.65-scale CHAM THEP corner dots (~10 mm),
    ' capped safely if the neck box is narrow so quarter-arcs never invert.
    Dim r As Double, maxR As Double, halfW As Double, halfH As Double
    r = 10#
    halfW = (b.rightX - b.leftX) * 0.45
    halfH = (b.topY - b.bottomY) * 0.45
    maxR = IIf(halfW < halfH, halfW, halfH)
    If maxR < 4# Then maxR = 4#
    If r > maxR Then r = maxR
    CalcNeckFilletRadius = r
End Function

Private Sub CalcNeckDots(ByRef b As CSANeckBox, ByVal rTie As Double, ByRef outDots() As CSAPt2D)
    ' Places the 4 corner dots concentric with the 4 stirrup corner fillet arcs of radius rTie
    ' so the stirrup wraps tangentially around the outside of each corner dot.
    outDots(0) = CSA_Pt(b.leftX + rTie, b.bottomY + rTie)
    outDots(1) = CSA_Pt(b.rightX - rTie, b.bottomY + rTie)
    outDots(2) = CSA_Pt(b.rightX - rTie, b.topY - rTie)
    outDots(3) = CSA_Pt(b.leftX + rTie, b.topY - rTie)
End Sub

Private Function NeckError(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                           ByRef v As CSAStairInput, ByVal cover As Double) As String
    Dim b As CSANeckBox, bp As CSAPath2D
    If NeckEnabled(raw, v, False) Then
        b = CalcNeckBox(raw, cover, False)
        BuildBoxPath b, bp
        If (b.rightX - b.leftX) < 24# Or (b.topY - b.bottomY) < 24# Or _
           CSA_PathClearance(bp, poly) < (cover - 0.01) Then
            NeckError = CSA_Tr("ERR_SIDE_LOW") & CSA_Tr("ERR_NECK_TAIL")
        End If
    End If
End Function

Private Function RegionDistLine(ByRef raw() As CSAPt2D, ByRef v As CSAStairInput, _
                                ByVal cover As Double, ByVal distDiam As Double, _
                                ByVal region As String, ByVal isTop As Boolean) As CSASeg2D
    ' Transverse dot rebar centerline offset 10 mm inward from longitudinal rebar.
    ' For horizontal landings (LOWER / UPPER), dots are placed strictly in the clear slab span
    ' OUTSIDE support beam (downstand or upstand) and lower-neck zones.
    Dim rad As Double, seg As CSASeg2D, span As Double, dx As Double, dy As Double, res As CSASeg2D
    Dim lx As Double, rx As Double, y As Double
    Dim lowB As CSABeamBox, upB As CSABeamBox, hasOuter As Boolean
    rad = cover + CSA_DOT_OFFSET_MM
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
    ElseIf region = "UPPER" Then
        upB = SupportBeam(raw, True)
        hasOuter = (v.UpOuterBeamW > 0.5 And EffectiveBeamDrop(v.UpBeamDownstand, v.UpperSlab) > 0.5)
        If upB.exists Then
            lx = upB.rightX + rad
        Else
            lx = raw(4).X + rad
        End If
        rx = IIf(hasOuter, raw(5).X - v.UpOuterBeamW, raw(5).X) - rad
        y = IIf(isTop, raw(4).Y - rad, raw(8).Y + rad)
        If rx <= lx + 1# Then rx = lx
        res.A = CSA_Pt(lx, y): res.B = CSA_Pt(rx, y)
        RegionDistLine = res
    Else
        lowB = SupportBeam(raw, False)
        hasOuter = ((Not IsSingleFlight(v)) And v.LowOuterBeamW > 0.5 And EffectiveBeamDrop(v.LowBeamDownstand, v.LowerSlab) > 0.5)
        lx = IIf(hasOuter, raw(0).X + v.LowOuterBeamW, raw(0).X) + rad
        If lowB.exists Then
            rx = lowB.leftX - rad
        ElseIf NeckHeight(raw, False) > 0.5 Then
            rx = raw(1).X - rad
        Else
            rx = raw(IIf(isTop, 1, 15)).X - rad
        End If
        y = IIf(isTop, raw(0).Y - rad, raw(20).Y + rad)
        If rx <= lx + 1# Then rx = lx
        res.A = CSA_Pt(lx, y): res.B = CSA_Pt(rx, y)
        RegionDistLine = res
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

Private Function LandingCalloutRight(ByVal region As String, ByVal isTop As Boolean) As Boolean
    ' Consistent opposite-direction callout layout across all regions (LOWER, FLIGHT, UPPER):
    ' Top layer callouts point LEFT (isRight=False); bottom layer callouts point RIGHT (isRight=True).
    LandingCalloutRight = (Not isTop)
End Function

Private Function FindCalloutTargets(ByRef raw() As CSAPt2D, ByRef poly As CSAPath2D, _
                                    ByRef v As CSAStairInput, ByVal region As String, _
                                    ByVal isTop As Boolean, ByRef outBarPt As CSAPt2D, _
                                    ByRef outDotPt As CSAPt2D) As Boolean
    ' Real dot + real bar 50 mm horizontally apart; bar stem sits on the shelf direction side
    ' so shorter bar stem and longer dot stem never cross each other.
    Dim cover As Double, ancMult As Double, mainD As Double, mainSp As Double, distD As Double, distSp As Double
    Dim tmpClean As String, axis As CSASeg2D, dLine As CSASeg2D, barPath As CSAPath2D
    Dim dots As CSAPath2D, dotIdx As Long, pickFrac As Double
    Dim firstCand As CSAPt2D, secondCand As CSAPt2D, tmpPt As CSAPt2D
    Dim okFirst As Boolean, okSecond As Boolean, span As Double, shelfRight As Boolean

    cover = v.CoverMm
    ancMult = IIf(v.AnchorFactor > 0#, v.AnchorFactor, 30#)
    If Not CSA_ParseBar(v.DistBar, distD, distSp, tmpClean) Then Exit Function
    If region = "FLIGHT" Then
        If Not CSA_ParseBar(IIf(isTop, v.FlightTopBar, v.FlightBotBar), mainD, mainSp, tmpClean) Then Exit Function
        axis = FlightAxis(raw, cover, isTop)
        dLine = RegionDistLine(raw, v, cover, distD, "FLIGHT", isTop)
        If Not BuildMainPath(raw, poly, v, cover, mainD, ancMult * mainD, isTop, barPath) Then Exit Function
        pickFrac = IIf(isTop, 0.7, 0.5)
    Else
        If Not CSA_ParseBar(IIf(region = "UPPER", v.UpperLandingBar, v.LowerLandingBar), mainD, mainSp, tmpClean) Then Exit Function
        axis = LandingLine(raw, cover, (region = "UPPER"), isTop)
        dLine = RegionDistLine(raw, v, cover, distD, region, isTop)
        If Not BuildLandingPath(raw, poly, v, cover, mainD, ancMult * mainD, (region = "UPPER"), isTop, barPath) Then Exit Function
        pickFrac = IIf(isTop, 0.65, 0.35)
    End If

    span = CSA_Dist2D(dLine.A, dLine.B)
    If span <= 0.001 Or (span / distSp) > 2000# Then Exit Function
    BuildStations dLine.A, dLine.B, distSp, dots
    If dots.count < 1 Then Exit Function
    dotIdx = CLng(Int(pickFrac * CDbl(dots.count - 1)))
    outDotPt = dots.pts(dotIdx)

    okFirst = CSA_AtX(axis.A, axis.B, outDotPt.X - 50#, firstCand)
    okSecond = CSA_AtX(axis.A, axis.B, outDotPt.X + 50#, secondCand)
    shelfRight = LandingCalloutRight(region, isTop)
    If shelfRight Then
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
    ' Uniform compact callout geometry across lower landing, flight, and upper landing:
    ' - Top side: 160 mm inner bar shelf, 370 mm outer dot shelf (text sits above shelf, clear of top slab).
    ' - Bottom side: 230 mm inner bar shelf, 470 mm outer dot shelf so text above shelf clears soffit
    '   and bar/dot callouts always stack vertically without colliding horizontally (image_4).
    Dim xVal As Double, yVal As Double, dxOff As Double, dyOff As Double
    dxOff = 60#
    If isTop Then
        dyOff = IIf(isDotted, 370#, 160#)
    Else
        dyOff = IIf(isDotted, 470#, 230#)
    End If
    If isRight Then
        xVal = IIf(barPt.X > dotPt.X, barPt.X, dotPt.X) + dxOff
    Else
        xVal = IIf(barPt.X < dotPt.X, barPt.X, dotPt.X) - dxOff
    End If
    yVal = barPt.Y + IIf(isTop, 1#, -1#) * dyOff
    CalcNotePosition = CSA_Pt(xVal, yVal)
End Function

' =============================================================================
' MODEL ARRAY BUILDER HELPERS
' =============================================================================
Private Sub ResetSecModel(ByRef m As CSASectionModel)
    m.polyCount = 0: m.lineCount = 0: m.dotCount = 0
    m.dimCount = 0: m.levelCount = 0: m.gridCount = 0: m.calloutCount = 0: m.textCount = 0
    m.beamHatchCount = 0: m.beamDetailCount = 0: m.stepHatchCount = 0: m.hatchScale = 12.5
    m.caption.enabled = False
    Erase m.polys: Erase m.lines: Erase m.dots
    Erase m.dims: Erase m.levels: Erase m.grids: Erase m.callouts: Erase m.texts
    Erase m.beamHatches: Erase m.beamDetails: Erase m.stepHatches
End Sub

Private Sub AddSecGrid(ByRef m As CSASectionModel, ByVal x As Double, _
                       ByVal yBot As Double, ByVal yTop As Double, _
                       ByVal labelText As String, ByVal layerName As String)
    If m.gridCount = 0 Then
        ReDim m.grids(0 To 0)
    Else
        ReDim Preserve m.grids(0 To m.gridCount)
    End If
    m.grids(m.gridCount).x = x
    m.grids(m.gridCount).yBot = yBot
    m.grids(m.gridCount).yTop = yTop
    m.grids(m.gridCount).label = labelText
    m.grids(m.gridCount).layerName = layerName
    m.gridCount = m.gridCount + 1
End Sub

Private Sub AddBeamDetail(ByRef m As CSASectionModel, ByVal beamName As String, _
                          ByVal wMm As Double, ByVal hMm As Double, ByVal coverMm As Double, _
                          ByVal topElevM As Double, ByVal topBar As String, ByVal botBar As String, _
                          ByVal tieSpec As String, ByVal scaleText As String)
    If wMm < 50# Or hMm < 50# Then Exit Sub
    If m.beamDetailCount = 0 Then
        ReDim m.beamDetails(0 To 0)
    Else
        ReDim Preserve m.beamDetails(0 To m.beamDetailCount)
    End If
    m.beamDetails(m.beamDetailCount).nameText = beamName
    m.beamDetails(m.beamDetailCount).widthMm = wMm
    m.beamDetails(m.beamDetailCount).heightMm = hMm
    m.beamDetails(m.beamDetailCount).coverMm = coverMm
    m.beamDetails(m.beamDetailCount).topElevM = topElevM
    m.beamDetails(m.beamDetailCount).topBarSpec = topBar
    m.beamDetails(m.beamDetailCount).botBarSpec = botBar
    m.beamDetails(m.beamDetailCount).tieSpec = tieSpec
    m.beamDetails(m.beamDetailCount).scaleText = scaleText
    m.beamDetailCount = m.beamDetailCount + 1
End Sub

Private Sub AddBeamHatch(ByRef m As CSASectionModel, ByVal x1 As Double, ByVal y1 As Double, _
                         ByVal x2 As Double, ByVal y2 As Double, ByVal layerName As String, _
                         ByVal hatchScale As Double)
    If Abs(x2 - x1) < 1# Or Abs(y2 - y1) < 1# Then Exit Sub
    If m.beamHatchCount = 0 Then
        ReDim m.beamHatches(0 To 0)
    Else
        ReDim Preserve m.beamHatches(0 To m.beamHatchCount)
    End If
    m.beamHatches(m.beamHatchCount).x1 = IIf(x1 < x2, x1, x2)
    m.beamHatches(m.beamHatchCount).y1 = IIf(y1 < y2, y1, y2)
    m.beamHatches(m.beamHatchCount).x2 = IIf(x1 > x2, x1, x2)
    m.beamHatches(m.beamHatchCount).y2 = IIf(y1 > y2, y1, y2)
    m.beamHatches(m.beamHatchCount).layerName = layerName
    m.beamHatches(m.beamHatchCount).hatchScale = IIf(hatchScale > 0#, hatchScale, 12.5)
    m.beamHatchCount = m.beamHatchCount + 1
End Sub

Private Sub AddStepHatchPoly(ByRef m As CSASectionModel, ByRef p As CSASecPoly)
    If p.ptCount < 3 Then Exit Sub
    If m.stepHatchCount = 0 Then
        ReDim m.stepHatches(0 To 0)
    Else
        ReDim Preserve m.stepHatches(0 To m.stepHatchCount)
    End If
    m.stepHatches(m.stepHatchCount) = p
    m.stepHatchCount = m.stepHatchCount + 1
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
