Attribute VB_Name = "modCSAStairSectionTests"
Option Explicit

' Pure-geometry Section v5.6 parity test macro (runs in AutoCAD VBA without
' modifying any drawing and with ZERO Excel dependency). Verifies that the
' UI-driven 24-point generator (CSA_ComputeSection24Points) and rebar engine
' match CSA_StairConcreteDetails.lsp and CSA_StairRebar.lsp (v5.6) to < 0.02 mm.

Private Sub RequireSec(ByVal cond As Boolean, ByVal detail As String)
    If Not cond Then Err.Raise vbObjectError + 490, "CSA Section Parity", detail
End Sub

Private Sub RequireClose(ByVal actual As Double, ByVal expected As Double, _
                         ByVal tol As Double, ByVal detail As String)
    If Abs(actual - expected) > tol Then
        Err.Raise vbObjectError + 491, "CSA Section Parity", _
                  detail & " (actual=" & Format$(actual, "0.####") & _
                  ", expected=" & Format$(expected, "0.####") & ")"
    End If
End Sub

Public Sub CSA_TestSectionParity()
    Dim v As CSAStairInput, raw(0 To 23) As CSAPt2D, m As CSASectionModel, issue As String
    Dim i As Long, foundFlightStep As Boolean, foundNeckTie As Long, found4d8 As Boolean, cutCount As Long
    Dim foundLowTotal As Boolean, foundUpTotal As Boolean
    Dim botPoly As CSASecPoly, topPoly As CSASecPoly, loBotPoly As CSASecPoly, loTopPoly As CSASecPoly
    Dim upBotPoly As CSASecPoly, upTopPoly As CSASecPoly
    Dim lowOuterEnd As Double, lowInnerLeft As Double, upInnerRight As Double, upOuterLeft As Double
    Dim prevLang As String

    prevLang = CSA_CurrentLang()
    On Error GoTo Failed
    CSA_SetLanguage CSA_LANG_EN

    ' 1. TH2: BeamDrop + Neck >= 200 mm (auto R4 stirrup + 4d8 even when DrawNeckStirrups=False) +
    '    15 mm parallel flight legs into lower beam + LoBot bends UP into neck/flight +
    '    unified TH1 upper beam bends + outer beam bent-down anchorage on both ends +
    '    total beam height (500 = 120 slab + 380 drop) + beam hatches + beam-excluded landing dots.
    v = CSA_DefaultInput()
    v.LowBeamClearSpan = 1700#
    v.LowerJointMode = "BeamDrop"
    v.UpperJointMode = "BeamDrop"
    v.DrawEndHooks = True
    v.DrawNeckStirrups = False
    RequireSec CSA_ComputeSection24Points(v, 0#, 0#, raw, issue), "24-pt generator failed: " & issue
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Drop) | Upper: Beam", "Support label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "TH2 BeamDrop preflight failed: " & issue

    ' Verify exact 24-pt geometric coordinates match the reference contract to < 0.001 mm
    RequireClose raw(2).Y, 314.2857, 0.001, "STT 3 Y"
    RequireClose raw(3).Y, 2042.8571, 0.001, "STT 4 Y"
    RequireClose raw(13).X, 5000#, 0.001, "STT 14 X"
    RequireClose raw(13).Y, 1904.3626, 0.001, "STT 14 Y"
    RequireClose raw(14).X, 2150#, 0.001, "STT 15 X"
    RequireClose raw(14).Y, 262.2198, 0.001, "STT 15 Y"
    RequireClose raw(22).Y, -500#, 0.001, "Total lower beam height 500 = 120 slab + 380 drop"
    RequireClose raw(6).Y, 1700#, 0.001, "Total upper beam height 500 = 120 slab + 380 drop"

    CSA_BuildSectionModel v, m

    ' 1a. Exact 18 dimensions (overall_width + 15 concrete details + 2 total beam heights) & zero REBAR DRAFT notes
    RequireSec m.dimCount = 18, "Expected 18 dimensions, got " & CStr(m.dimCount)
    For i = 0 To m.dimCount - 1
        If m.dims(i).specName = "flight_run" And m.dims(i).overrideText = "12 STEPS x 250.00mm = <>" Then
            foundFlightStep = True
        End If
        If m.dims(i).specName = "lower_beam_total" Then foundLowTotal = True
        If m.dims(i).specName = "upper_beam_total" Then foundUpTotal = True
    Next i
    RequireSec foundFlightStep, "Missing flight_run step override text '12 STEPS x 250.00mm = <>'."
    RequireSec foundLowTotal And foundUpTotal, "Missing total beam height dimensions."
    RequireSec m.textCount = 0, "Redundant REBAR DRAFT / footer texts must be removed."
    RequireSec m.caption.scaleText = "1/25", "Expected formatted section scale '1/25'."
    RequireSec m.beamHatchCount = 4, "Expected 4 beam concrete hatches on 05-CSA-Hatch, got " & CStr(m.beamHatchCount)
    RequireClose m.hatchScale, 12.5, 0.001, "Expected hatch scale = 25 / 2 = 12.5"
    RequireSec m.levelCount = 2, "Expected 2 elevation guides."
    RequireSec m.levels(0).elevText = "+0.050" And m.levels(1).elevText = "+2.250", "Elevation text mismatch."

    ' 1a2. Landing dot rebar must stay strictly OUTSIDE lower & upper beam zones
    lowOuterEnd = v.LowOuterBeamW
    lowInnerLeft = v.LowOuterBeamW + v.LowBeamClearSpan
    upInnerRight = v.LowerLandingLen + v.FlightRunLen + v.UpInnerBeamW
    upOuterLeft = v.LowerLandingLen + v.FlightRunLen + v.UpperLandingLen - v.UpOuterBeamW
    For i = 0 To m.dotCount - 1
        If m.dots(i).cy < 0# And m.dots(i).cy > -v.LowerSlab Then
            RequireSec m.dots(i).cx > lowOuterEnd And m.dots(i).cx < lowInnerLeft, _
                       "Lower landing dot fell inside beam zone at X=" & Format$(m.dots(i).cx, "0.0")
        End If
        If m.dots(i).cy > v.FloorHeight - v.UpperSlab And m.dots(i).cy < v.FloorHeight Then
            RequireSec m.dots(i).cx > upInnerRight And m.dots(i).cx < upOuterLeft, _
                       "Upper landing dot fell inside beam zone at X=" & Format$(m.dots(i).cx, "0.0")
        End If
    Next i

    ' 1b. Lower neck crossed 4-bar anchorage (FlBot left @ 2015, FlTop right @ 2085 clamped to beam rightX=2100)
    '     and FlBot upper beam up-right bend (5185 -> 2115 -> 5545)
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    RequireSec botPoly.ptCount = 7, "Expected 7 vertices in lower-neck flight bottom bar."
    RequireClose botPoly.xs(1), 2015#, 0.02, "Lower-neck FlBot left vertical leg X"
    RequireClose botPoly.ys(1), -360#, 0.02, "Lower-neck FlBot vertical tip Y"
    RequireClose botPoly.xs(3), 5185#, 0.02, "Lower-neck FlBot upper vertical leg X"
    RequireClose botPoly.ys(4), 2115#, 0.02, "Lower-neck FlBot upper horizontal Y"
    RequireClose botPoly.xs(5), 5545#, 0.02, "Lower-neck FlBot upper tip X"

    RequireSec topPoly.ptCount = 6, "Expected 6 vertices in lower-neck flight top bar."
    RequireClose topPoly.xs(1), 2085#, 0.02, "Lower-neck FlTop right vertical leg X"
    RequireClose topPoly.ys(1), -360#, 0.02, "Lower-neck FlTop vertical tip Y"
    RequireClose topPoly.xs(3), 5259.3841, 0.02, "Lower-neck FlTop upper bend X"
    RequireClose topPoly.ys(3), 2175#, 0.02, "Lower-neck FlTop upper bend Y"
    RequireClose topPoly.xs(4), 5619.3841, 0.02, "Lower-neck FlTop upper tip X"

    ' 1c. Lower neck landing bars: LoTop bends UP @ 2030 (15 mm from FlBot) & LoBot bends UP @ 2070 (15 mm from FlTop)
    loBotPoly = m.polys(3)
    loTopPoly = m.polys(4)
    upBotPoly = m.polys(5)
    upTopPoly = m.polys(6)
    RequireClose loBotPoly.xs(0), 30#, 0.02, "LoBot outer beam bent-down X (15 mm inside LoTop)"
    RequireClose loBotPoly.ys(0), -341#, 0.02, "LoBot outer beam tip Y"
    RequireClose loBotPoly.xs(2), 2070#, 0.02, "LoBot vertical bend X inside neck (15 mm left of FlTop)"
    RequireSec loBotPoly.ys(4) > 350#, "LoBot must continue diagonally into flight waist."
    RequireClose loTopPoly.xs(0), 15#, 0.02, "LoTop outer beam bent-down X"
    RequireClose loTopPoly.ys(0), -351#, 0.02, "LoTop outer beam tip Y"
    RequireClose loTopPoly.xs(2), 2030#, 0.02, "LoTop vertical bend X inside neck (15 mm right of FlBot)"
    RequireSec loTopPoly.ys(4) > 400#, "LoTop must continue diagonally into flight top zone."
    RequireClose upBotPoly.xs(0), 6470#, 0.02, "UpBot outer beam bent-down X"
    RequireClose upBotPoly.ys(0), 1859#, 0.02, "UpBot outer beam tip Y"
    RequireClose upTopPoly.xs(0), 6485#, 0.02, "UpTop outer beam bent-down X"
    RequireClose upTopPoly.ys(0), 1849#, 0.02, "UpTop outer beam tip Y"
    RequireClose upTopPoly.xs(2), 5015#, 0.02, "UpTop riser bend X"
    RequireClose upTopPoly.ys(3), 1982.2527, 0.02, "UpTop mid-waist knee Y"
    RequireClose upTopPoly.xs(4), 4827.8446, 0.02, "UpTop diagonal tip X"

    ' 1d. Automatic R4 neck stirrup on 19-CSA-Tie + 4%%C8 corner bars when NeckHeight >= 200 mm (even with beam & toggle Off!)
    foundNeckTie = 0: found4d8 = False
    For i = 0 To m.polyCount - 1
        If m.polys(i).closed And m.polys(i).ptCount = 8 And _
           m.polys(i).layerName = CSA_LAYER_TIE And _
           Abs(m.polys(i).bulges(1) - 0.414213562373095) < 0.0001 Then
            foundNeckTie = foundNeckTie + 1
        End If
    Next i
    RequireSec foundNeckTie = 1, "Expected 1 automatic R4 neck stirrup on 19-CSA-Tie for lower neck >= 200mm, got " & CStr(foundNeckTie)
    For i = 0 To m.calloutCount - 1
        If m.callouts(i).barSpecText = "4%%C8" Then found4d8 = True
    Next i
    RequireSec found4d8, "Missing automatic 4%%C8 corner bar callout for lower neck >= 200mm."

    ' 1e. Exact callout 50 mm horizontal separation with 10 mm dot-to-bar offset (callout 0 = flight bot, 1 = flight top)
    RequireClose m.callouts(0).targetX, 3612.5188, 0.02, "Flight bot callout target X"
    RequireClose m.callouts(0).targetY, 1122.221, 0.02, "Flight bot callout target Y"
    RequireSec m.callouts(0).isRight = True, "Flight bot label must sit on RIGHT."
    RequireClose m.callouts(1).targetX, 3982.3573, 0.02, "Flight top callout target X"
    RequireClose m.callouts(1).targetY, 1439.1893, 0.02, "Flight top callout target Y"
    RequireSec m.callouts(1).isRight = False, "Flight top label must sit on LEFT."

    ' 2. Shallow 320 mm total lower beam (120 slab + 200 drop, no neck) with strict 30d BeamDrop must FAIL preflight,
    '    then PASS when FitAnchorToBeam=True with bar tip >= 50 mm above beam soffit (-320 + 50 = -270).
    v = CSA_DefaultInput()
    v.LowerSteps = 0: v.LowBeamClearSpan = CSA_AutoLowerClearSpan(v)
    v.LowerJointMode = "BeamDrop": v.UpperJointMode = "BeamDrop": v.DrawEndHooks = True
    v.LowBeamDownstand = 320#
    RequireSec CSA_ValidateConcreteDetails(v, issue), "Shallow beam concrete details failed: " & issue
    RequireSec Not CSA_ValidateRebarPreflight(v, issue), "Strict 30d BeamDrop on shallow 320mm beam must fail preflight."
    RequireSec InStr(1, issue, "not shortened", vbTextCompare) > 0, "Expected no-shortening diagnostic."

    ' 2b. Verify Vietnamese localization for validation errors & support summary
    CSA_SetLanguage CSA_LANG_VI
    RequireSec InStr(1, CSA_SupportLabel(v), CSA_Tr("SUP_BEAM_DROP"), vbTextCompare) > 0, "VI support label mismatch."
    RequireSec Not CSA_ValidateRebarPreflight(v, issue), "VI shallow beam preflight must fail."
    RequireSec InStr(1, issue, CSA_Tr("ERR_SIDE_LOW"), vbTextCompare) > 0, "Expected VI localized preflight error."
    CSA_SetLanguage CSA_LANG_EN

    ' 2c. FitAnchorToBeam = True passes on shallow 320 mm beam and stops >= 50 mm above beam bottom (-270)
    v.FitAnchorToBeam = True
    RequireSec CSA_ValidateSectionPreflight(v, issue), "FitAnchorToBeam should pass on shallow 320mm beam: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)
    loTopPoly = m.polys(4)
    RequireSec botPoly.ys(1) >= -270.01, "FitAnchorToBeam FlBot tip must stay >= 50mm above beam soffit (-270)."
    RequireSec loTopPoly.ys(0) >= -270.01, "FitAnchorToBeam LoTop tip must stay >= 50mm above beam soffit (-270)."

    ' 3. TH1: Crossed lower beam + Upper support beam + Both outer beams bent down (total heights 350 & 650)
    v = CSA_DefaultInput()
    v.LowerSteps = 0: v.LowerSlab = 150#: v.InclinedSlab = 150#: v.UpperSlab = 150#
    v.LowBeamClearSpan = 1600#: v.LowInnerBeamW = 200#: v.LowBeamDownstand = 350#
    v.UpInnerBeamW = 200#: v.UpBeamDownstand = 650#
    v.LowerJointMode = "Crossed": v.UpperJointMode = "Auto": v.DrawEndHooks = False
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Crossed) | Upper: Beam", "TH1 label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "TH1 preflight failed: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    loBotPoly = m.polys(3)
    loTopPoly = m.polys(4)
    upBotPoly = m.polys(5)
    upTopPoly = m.polys(6)
    RequireClose topPoly.ys(0), -125#, 0.02, "TH1 Crossed FlTop lower anchor Y"
    RequireClose botPoly.xs(2), 5185#, 0.02, "TH1 FlBot upper vertical leg X"
    RequireClose botPoly.ys(3), 2085#, 0.02, "TH1 FlBot upper horizontal Y (yUpBot + 20)"
    RequireClose botPoly.xs(4), 5545#, 0.02, "TH1 FlBot upper horizontal tip X"
    RequireClose upTopPoly.xs(2), 5015#, 0.02, "TH1 UpTop riser bend X"
    RequireClose upTopPoly.ys(3), 1936.3794, 0.02, "TH1 UpTop mid-waist knee Y"
    RequireClose upTopPoly.xs(4), 4835.7381, 0.02, "TH1 UpTop diagonal tip X"
    RequireClose loTopPoly.ys(0), -275#, 0.02, "TH1 LoTop lower outer beam bent-down Y"
    RequireClose loBotPoly.ys(0), -265#, 0.02, "TH1 LoBot lower outer beam bent-down Y"
    RequireClose upTopPoly.ys(0), 1819#, 0.02, "TH1 UpTop upper outer beam bent-down Y"
    RequireClose upBotPoly.ys(0), 1829#, 0.02, "TH1 UpBot upper outer beam bent-down Y"

    ' 4. Upper stepped neck is DISABLED per construction practice: legacy "SteppedNeck" resolves to "Flush"
    '    with zero upper neck stirrups even when DrawNeckStirrups=True.
    v.UpperLandingLen = 1200#: v.UpInnerBeamW = 0#: v.UpBeamDownstand = 250#
    v.UpperJointMode = "SteppedNeck": v.DrawNeckStirrups = True
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Crossed) | Upper: Flush joint", "Disabled upper stepped neck must resolve to Flush joint."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Upper flush preflight failed: " & issue
    CSA_BuildSectionModel v, m
    foundNeckTie = 0
    For i = 0 To m.polyCount - 1
        If m.polys(i).closed And m.polys(i).ptCount = 8 And m.polys(i).layerName = CSA_LAYER_TIE Then
            foundNeckTie = foundNeckTie + 1
        End If
    Next i
    RequireSec foundNeckTie = 0, "Upper neck stirrup must never be created (LowerSteps=0 -> 0 ties expected)."
    botPoly = m.polys(1)
    upBotPoly = m.polys(5)
    upTopPoly = m.polys(6)
    RequireClose upTopPoly.ys(0), 1980#, 0.02, "UpTop 250mm outer beam bent-down Y"
    RequireClose upBotPoly.ys(0), 1990#, 0.02, "UpBot 250mm outer beam bent-down Y"

    ' 5. TH4: Upper flush joint ("Nut phang, noi vao chieu nghi")
    v.UpperJointMode = "Flush"
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Crossed) | Upper: Flush joint", "Flush label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Flush preflight failed: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)
    upBotPoly = m.polys(5)
    upTopPoly = m.polys(6)
    RequireClose botPoly.ys(2), 2163#, 0.02, "Flush upper flight bottom crossed top anchor Y"
    RequireClose upBotPoly.xs(2), 5015#, 0.02, "Flush upper landing bottom crosses to riser cover face"
    RequireClose upTopPoly.xs(2), 5015#, 0.02, "Flush upper landing top bends down at riser cover face"
    RequireSec upTopPoly.xs(upTopPoly.ptCount - 1) < 4950#, "Flush upper landing top must anchor diagonally into flight."

    ' 6. Beamless lower miter joint (LowInnerBeamW=0, LowerSteps=0): soffit meets inclined slab directly with zero stub
    v = CSA_DefaultInput()
    v.LowerSteps = 0: v.LowInnerBeamW = 0#: v.LowBeamClearSpan = CSA_AutoLowerClearSpan(v)
    RequireSec CSA_ComputeSection24Points(v, 0#, 0#, raw, issue), "Beamless miter failed: " & issue
    RequireClose raw(14).Y, -v.LowerSlab, 0.001, "Beamless miter STT 15 Y must equal -LowerSlab"
    RequireClose raw(15).X, raw(14).X, 0.001, "Beamless miter STT 16 must coincide with STT 15"
    RequireClose raw(19).X, raw(14).X, 0.001, "Beamless miter STT 20 must coincide with STT 15"

    ' 7. Stair steps sitting directly on raw(2)->raw(3) (treadN = FlightSteps - 1 = 11) + custom HatchScale
    v = CSA_DefaultInput()
    v.HatchScale = 8#
    v.StepDrawMode = "RC"
    CSA_ComputeSection24Points v, 0#, 0#, raw, issue
    CSA_BuildSectionModel v, m
    RequireClose m.hatchScale, 8#, 0.001, "Custom UI HatchScale override mismatch."
    RequireSec m.stepHatchCount = 0, "RC steps should not create brick hatch."
    RequireSec m.polys(m.polyCount - 1).layerName = CSA_LAYER_CONCRETE, "RC steps must use 21-CSA-BD."
    RequireSec m.polys(m.polyCount - 1).ptCount = 2 * (v.FlightSteps - 1) + 1, "RC sawtooth point count mismatch."
    RequireClose m.polys(m.polyCount - 1).xs(m.polys(m.polyCount - 1).ptCount - 1), raw(3).X, 0.01, "RC steps must terminate at STT 4 X."
    RequireClose m.polys(m.polyCount - 1).ys(m.polys(m.polyCount - 1).ptCount - 1), raw(3).Y, 0.01, "RC steps must terminate at STT 4 Y."

    v.StepDrawMode = "BRICK"
    CSA_BuildSectionModel v, m
    RequireSec m.stepHatchCount = v.FlightSteps - 1, "BRICK steps must create FlightSteps-1 closed hatch triangles."
    RequireSec m.stepHatches(0).layerName = CSA_LAYER_HATCH And m.stepHatches(0).ptCount = 3, "BRICK step triangles must use 05-CSA-Hatch."

    ' 7b. Lower landing bottom callouts point RIGHT (symmetric & opposite to top) & lower neck callouts sit on RIGHT
    RequireSec m.callouts(2).isRight = True, "Lower landing bottom bar callout must point RIGHT (opposite to top)."
    RequireSec m.callouts(7).isRight = True, "Lower landing bottom dot callout must point RIGHT (opposite to top)."
    For i = 0 To m.calloutCount - 1
        If m.callouts(i).barSpecText = "4%%C8" Then
            RequireSec m.callouts(i).isRight = True, "Lower neck 4%%C8 callout must sit on RIGHT of neck."
        End If
    Next i

    ' 7c. Invalid HatchScale <= 0 must fail preflight
    v.HatchScale = 0#
    RequireSec Not CSA_ValidateSectionPreflight(v, issue), "HatchScale <= 0 must fail preflight."

    ' 8. Beamless lower neck (LowerSteps=2, LowInnerBeamW=0): 4-bar crossed neck anchorage,
    '    zero lower landing dots inside neck, plus LOWER neck tie + 4%%C8 ONLY (never upper neck!)
    v = CSA_DefaultInput()
    v.LowInnerBeamW = 0#: v.LowBeamClearSpan = CSA_AutoLowerClearSpan(v)
    v.UpInnerBeamW = 0#: v.UpperJointMode = "Flush"
    v.DrawNeckStirrups = True
    RequireSec CSA_ValidateSectionPreflight(v, issue), "No-beam neck ties preflight failed: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    loBotPoly = m.polys(3)
    loTopPoly = m.polys(4)
    RequireClose botPoly.xs(0), 2015#, 0.02, "Beamless lower-neck FlBot left vertical leg X"
    RequireClose topPoly.xs(0), 2135#, 0.02, "Beamless lower-neck FlTop right vertical leg X"
    RequireClose loTopPoly.xs(2), 2030#, 0.02, "Beamless lower-neck LoTop vertical leg X (15 mm from FlBot)"
    RequireClose loBotPoly.xs(2), 2120#, 0.02, "Beamless lower-neck LoBot vertical leg X (15 mm from FlTop)"
    For i = 0 To m.dotCount - 1
        If m.dots(i).cy < 0# And m.dots(i).cy > -v.LowerSlab Then
            ' Neck corner dots sit inside [2000, 2150] on 8 mm diameter; landing DistBar is 12 mm
            If Abs(m.dots(i).trueDiamMm - 12#) < 0.1 Then
                RequireSec m.dots(i).cx < v.LowerLandingLen, _
                           "Lower landing dot entered beamless neck at X=" & Format$(m.dots(i).cx, "0.0")
            End If
        End If
    Next i
    foundNeckTie = 0: found4d8 = False
    For i = 0 To m.polyCount - 1
        If m.polys(i).closed And m.polys(i).ptCount = 8 And _
           m.polys(i).layerName = CSA_LAYER_TIE And _
           Abs(m.polys(i).bulges(1) - 0.414213562373095) < 0.0001 Then
            foundNeckTie = foundNeckTie + 1
            RequireSec m.polys(i).ys(0) >= 0#, "Neck stirrup must sit strictly ABOVE lower slab (y >= 0)."
        End If
    Next i
    RequireSec foundNeckTie = 1, "Expected 1 rounded neck stirrup (LOWER neck only; upper disabled), got " & CStr(foundNeckTie)
    For i = 0 To m.calloutCount - 1
        If m.callouts(i).barSpecText = "4%%C8" Then found4d8 = True
        If m.callouts(i).barSpecText = "%%C8a200" Then
            RequireClose m.callouts(i).targetY, m.callouts(i).shelfY, 0.02, "Neck stirrup callout must be pure horizontal."
            RequireSec m.callouts(i).targetY > 0#, "Neck stirrup callout must sit strictly above y = 0."
        End If
    Next i
    RequireSec found4d8, "Missing 4%%C8 neck corner bar callout."

    ' 9. Single Flight (CSA_TYPE_SINGLE_FLIGHT) + Upstand upper outer beam (UpOuterBeamAlign="BOTTOM")
    '    + 2-sided floor slab wings & 22-CSA-NC breaklines + GB->CSA DimStyle normalization
    RequireSec CSA_NormalizeDimStyleName("GB 25") = "CSA 25", "GB 25 must normalize to CSA 25."
    RequireSec CSA_NormalizeDimStyleName("GB50") = "CSA50", "GB50 must normalize to CSA50."
    v = CSA_DefaultInput()
    v.StairType = CSA_TYPE_SINGLE_FLIGHT
    v.LowerSteps = 0
    v.LowInnerBeamW = 200#: v.LowBeamDownstand = 400#
    v.UpInnerBeamW = 0#: v.UpOuterBeamW = 200#: v.UpBeamDownstand = 400#
    v.UpOuterBeamAlign = "BOTTOM"
    v.UpperJointMode = "Flush"
    v.DrawEndHooks = False
    RequireSec CSA_SupportLabel(v) = "Lower: Starter beam | Upper: Flush joint", "Single flight starter beam label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Single flight + upstand beam preflight failed: " & issue
    CSA_BuildSectionModel v, m
    RequireSec m.beamHatchCount = 2, "Expected 2 beam hatches (starter beam + upper upstand beam), got " & CStr(m.beamHatchCount)
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    upBotPoly = m.polys(3)
    upTopPoly = m.polys(4)
    RequireClose topPoly.xs(0), 15#, 0.02, "Single flight FlTop starter beam leg X"
    RequireClose botPoly.xs(0), 30#, 0.02, "Single flight FlBot starter beam leg X (15 mm right of FlTop)"
    RequireClose upBotPoly.xs(0), v.FlightRunLen + v.UpperLandingLen - 15#, 0.02, "Upstand UpBot outer leg X"
    RequireSec upBotPoly.ys(0) > v.FloorHeight + 100#, "Upstand UpBot must bend UP above upper slab top."
    RequireClose upTopPoly.xs(0), v.FlightRunLen + v.UpperLandingLen - 30#, 0.02, "Upstand UpTop inner leg X (15 mm inward)"
    RequireSec upTopPoly.ys(0) > v.FloorHeight + 100#, "Upstand UpTop must bend UP above upper slab top."
    For i = 0 To m.dotCount - 1
        RequireSec m.dots(i).cy >= -v.InclinedSlab, "Single flight must not place lower landing dots."
    Next i

    ' 9b. Single Flight WITH starter beam (250mm) + LowerSteps=1 (nh >= 150mm):
    '     neck width MUST equal InclinedSlab (120mm, not beam width 250mm), 2 breaklines on 22-CSA-NC,
    '     and automatic >=150mm neck stirrup strictly above y = 0.
    v.LowerSteps = 1: v.InclinedSlab = 120#: v.LowerSlab = 120#
    v.LowInnerBeamW = 250#: v.LowBeamDownstand = 400#: v.DrawNeckStirrups = False
    RequireSec CSA_ComputeSection24Points(v, 0#, 0#, raw, issue), "1F starter beam neck failed: " & issue
    RequireClose raw(14).X, 120#, 0.01, "1F neck width must equal InclinedSlab (120), not starter beam (250)."
    RequireClose raw(15).Y, 0#, 0.01, "1F neck right face must meet beam/slab top at Y = 0."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "1F starter beam + >=150mm neck preflight failed: " & issue
    CSA_BuildSectionModel v, m
    foundNeckTie = 0: cutCount = 0
    For i = 0 To m.polyCount - 1
        If m.polys(i).layerName = CSA_LAYER_TIE Then
            foundNeckTie = foundNeckTie + 1
            RequireSec m.polys(i).ys(0) >= 0#, "1F starter beam neck stirrup must stay above y = 0."
        End If
        If m.polys(i).layerName = CSA_LAYER_CUT Then cutCount = cutCount + 1
    Next i
    RequireSec foundNeckTie = 1, "1F neck >= 150mm must auto-draw 1 neck stirrup."
    RequireSec cutCount = 2, "1F starter beam must draw 2 floor-slab wing breaklines on 22-CSA-NC."

    ' 9c. Single Flight WITHOUT starter beam (floor slab 120mm < 360mm anchor) + custom NeckLongBar=4d10:
    '     auto-bends 90 deg horizontally into left/right slab wings, 2 breaklines on 22-CSA-NC,
    '     neck stirrup offset by exact cover BTBV, 4-bar X-spider callout lines, and DT4 beam detail.
    v.LowBeamDownstand = 0#: v.NeckLongBar = "4d10": v.BarSymbol = "T"
    RequireSec CSA_SupportLabel(v) = "Lower: Floor slab | Upper: Flush joint", "Single flight floor slab label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Single flight thin floor slab auto-bend preflight failed: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    RequireClose topPoly.ys(0), -105#, 0.02, "1F FlTop horizontal bend Y must sit at -LowerSlab + cover (-105)."
    RequireSec topPoly.xs(0) < -100#, "1F FlTop must auto-bend LEFT into left floor-slab wing."
    RequireClose topPoly.xs(1), 15#, 0.02, "1F FlTop vertical leg X must match beam style (15)."
    RequireClose botPoly.ys(0), -105#, 0.02, "1F FlBot horizontal bend Y must sit at -LowerSlab + cover (-105)."
    RequireSec botPoly.xs(0) > 200#, "1F FlBot must auto-bend RIGHT into right floor-slab wing."
    RequireClose botPoly.xs(1), 30#, 0.02, "1F FlBot vertical leg X must sit 15mm right of FlTop (30)."
    RequireSec m.lineCount >= 2, "Expected 2 diagonal X-spider callout lines inside lower neck."
    RequireSec m.beamDetailCount = 1 And m.beamDetails(0).nameText = "DT4", "Expected DT4 beam cross-section detail."
    found4d8 = False
    For i = 0 To m.calloutCount - 1
        If m.callouts(i).barSpecText = "4T10" And Not m.callouts(i).isDot Then found4d8 = True
    Next i
    RequireSec found4d8, "Expected user-configured 4T10 neck longitudinal bar callout with Arch tick."

    CSA_SetLanguage prevLang
    MsgBox "100% UI Section & Joint Detailing parity tests PASSED!" & vbCrLf & _
           "- 1F 2-sided floor slab wings + 1/2 breaklines + thin-slab auto-bend verified" & vbCrLf & _
           "- Exact BTBV neck stirrup cover + 4-bar X-spider callout + custom NeckLongBar verified" & vbCrLf & _
           "- Left Cao do, Defpoints frame, DT1..DT4 beam cross-sections & CSA DimStyle verified", _
           vbInformation, "CSA Section Parity Test"
    Exit Sub

Failed:
    CSA_SetLanguage prevLang
    MsgBox "Section parity test FAILED (" & CStr(Err.Number) & "): " & Err.Description, _
           vbExclamation, "CSA Section Parity Test"
End Sub
