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
    Dim i As Long, foundFlightStep As Boolean, foundNeckTie As Long, found4d8 As Boolean
    Dim botPoly As CSASecPoly, topPoly As CSASecPoly, loTopPoly As CSASecPoly
    Dim upBotPoly As CSASecPoly, upTopPoly As CSASecPoly

    On Error GoTo Failed

    ' 1. Legacy v5.6 Lisp parity mode (BeamDrop + 30 deg hooks + R4 neck ties)
    v = CSA_DefaultInput()
    v.LowerJointMode = "BeamDrop"
    v.UpperJointMode = "BeamDrop"
    v.DrawEndHooks = True
    v.DrawNeckStirrups = True
    RequireSec CSA_ComputeSection24Points(v, 0#, 0#, raw, issue), "24-pt generator failed: " & issue
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Drop) | Upper: Beam", "Support label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "BeamDrop preflight failed: " & issue

    ' Verify exact 24-pt geometric coordinates match the reference contract to < 0.001 mm
    RequireClose raw(2).Y, 314.2857, 0.001, "STT 3 Y"
    RequireClose raw(3).Y, 2042.8571, 0.001, "STT 4 Y"
    RequireClose raw(13).X, 5000#, 0.001, "STT 14 X"
    RequireClose raw(13).Y, 1904.3626, 0.001, "STT 14 Y"
    RequireClose raw(14).X, 2150#, 0.001, "STT 15 X"
    RequireClose raw(14).Y, 262.2198, 0.001, "STT 15 Y"

    CSA_BuildSectionModel v, m

    ' 1a. Exact 16 dimensions (overall_width + 15 concrete details) & step override text
    RequireSec m.dimCount = 16, "Expected 16 dimensions, got " & CStr(m.dimCount)
    For i = 0 To m.dimCount - 1
        If m.dims(i).specName = "flight_run" And m.dims(i).overrideText = "12 x 250.00 = <>" Then
            foundFlightStep = True
        End If
    Next i
    RequireSec foundFlightStep, "Missing flight_run step override text '12 x 250.00 = <>'."
    RequireSec m.levelCount = 2, "Expected 2 elevation guides."
    RequireSec m.levels(0).elevText = "+0.050" And m.levels(1).elevText = "+2.250", "Elevation text mismatch."

    ' 1b. Exact Lisp v5.6 main flight rebar coordinates (poly 0=concrete, 1=flight bot, 2=flight top)
    botPoly = m.polys(1)
    topPoly = m.polys(2)
    RequireSec botPoly.ptCount = 6, "Expected 6 vertices in flight bottom bar."
    RequireClose botPoly.xs(0), 2123#, 0.02, "Flight bot hook X"
    RequireClose botPoly.ys(0), -339.2154, 0.02, "Flight bot hook Y"
    RequireClose botPoly.xs(1), 2135#, 0.02, "Flight bot tip X"
    RequireClose botPoly.ys(1), -360#, 0.02, "Flight bot tip Y"
    RequireClose botPoly.xs(3), 5185#, 0.02, "Flight bot upper bend X"
    RequireClose botPoly.ys(3), 2028.2697, 0.02, "Flight bot upper bend Y"
    RequireClose botPoly.xs(4), 5185#, 0.02, "Flight bot upper tip X"
    RequireClose botPoly.ys(4), 1668.2697, 0.02, "Flight bot upper tip Y"

    RequireSec topPoly.ptCount = 6, "Expected 6 vertices in flight top bar."
    RequireClose topPoly.xs(3), 5259.3841, 0.02, "Flight top upper bend X"
    RequireClose topPoly.ys(3), 2175#, 0.02, "Flight top upper bend Y"
    RequireClose topPoly.xs(4), 5619.3841, 0.02, "Flight top upper tip X"
    RequireClose topPoly.ys(4), 2175#, 0.02, "Flight top upper tip Y"

    ' 1c. Exact callout 50 mm horizontal separation (callout 0 = flight bot, 1 = flight top)
    RequireClose m.callouts(0).targetX, 3613.0181, 0.02, "Flight bot callout target X"
    RequireClose m.callouts(0).targetY, 1122.5087, 0.02, "Flight bot callout target Y"
    RequireSec m.callouts(0).isRight = True, "Flight bot label must sit on RIGHT."
    RequireClose m.callouts(1).targetX, 3981.858, 0.02, "Flight top callout target X"
    RequireClose m.callouts(1).targetY, 1438.9016, 0.02, "Flight top callout target Y"
    RequireSec m.callouts(1).isRight = False, "Flight top label must sit on LEFT."

    ' 2. Shallow 280 mm beams with BeamDrop & 30d must FAIL preflight without shortening anchor!
    v = CSA_DefaultInput()
    v.LowerJointMode = "BeamDrop": v.UpperJointMode = "BeamDrop": v.DrawEndHooks = True
    v.LowBeamDownstand = 280#: v.UpBeamDownstand = 280#
    RequireSec CSA_ValidateConcreteDetails(v, issue), "Shallow beam concrete details failed: " & issue
    RequireSec Not CSA_ValidateRebarPreflight(v, issue), "30d BeamDrop on 280mm beam must fail preflight."
    RequireSec InStr(1, issue, "not shortened", vbTextCompare) > 0, "Expected no-shortening diagnostic."

    ' 3. Joint Detail 1: Crossed / alternate lower anchorage WITH shallow 200mm lower beam ("Be neo xen ke")
    v = CSA_DefaultInput()
    v.LowerSteps = 0: v.LowerSlab = 150#: v.InclinedSlab = 150#: v.UpperSlab = 150#
    v.LowBeamClearSpan = 1600#: v.LowInnerBeamW = 200#: v.LowBeamDownstand = 200#
    v.UpInnerBeamW = 0#: v.UpBeamDownstand = 100#
    v.LowerJointMode = "Crossed": v.UpperJointMode = "SteppedNeck"
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Crossed) | Upper: Stepped neck", "Joint 1/2 label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Joint 1+2 preflight failed: " & issue
    CSA_BuildSectionModel v, m
    topPoly = m.polys(2)    ' Flight top bar crosses down to lower landing bottom + 10 = -125
    loTopPoly = m.polys(4)  ' Lower landing top bar crosses concave corner at -15 into flight bottom + 10
    RequireClose topPoly.ys(0), -125#, 0.02, "Crossed flight top lower anchor Y"
    RequireClose loTopPoly.ys(1), -15#, 0.02, "Crossed lower landing top Y"
    RequireSec loTopPoly.xs(2) > 2100#, "Lower landing top must cross past concave corner L1=2000."

    ' 4. Joint Detail 2: Upper stepped neck ("Be thep voi co") verified on same model
    botPoly = m.polys(1)    ' Flight bottom bends vertically UP at stepped neck right face (5185) to yUpTop (2185)
    upBotPoly = m.polys(5)  ' Upper landing bottom crosses stepped neck into flight top - 10
    upTopPoly = m.polys(6)  ' Upper landing top bends vertically DOWN at riser face (5015)
    RequireClose botPoly.xs(2), 5185#, 0.02, "Stepped neck flight bottom vertical leg X"
    RequireClose botPoly.ys(3), 2185#, 0.02, "Stepped neck flight bottom top Y"
    RequireSec upBotPoly.xs(1) < 5185#, "Upper landing bottom must cross past stepped neck soffit corner."
    RequireClose upTopPoly.xs(2), 5015#, 0.02, "Stepped neck upper landing top riser leg X"

    ' 5. Joint Detail 3: Upper flush joint ("Co thang khong giat, noi vao chieu nghi")
    v.UpperJointMode = "Flush"
    RequireSec CSA_SupportLabel(v) = "Lower: Beam (Crossed) | Upper: Flush joint", "Joint 3 label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Joint 3 preflight failed: " & issue
    CSA_BuildSectionModel v, m
    botPoly = m.polys(1)    ' Flight bottom crosses straight past concave soffit up to yUpTop - 22 = 2163
    upBotPoly = m.polys(5)  ' Upper landing bottom crosses straight past concave soffit to x=5015
    upTopPoly = m.polys(6)  ' Upper landing top bends down at 5015 then diagonally into mid-waist
    RequireClose botPoly.ys(2), 2163#, 0.02, "Flush upper flight bottom crossed top anchor Y"
    RequireClose upBotPoly.xs(1), 5015#, 0.02, "Flush upper landing bottom crosses to riser cover face"
    RequireClose upTopPoly.xs(2), 5015#, 0.02, "Flush upper landing top bends down at riser cover face"
    RequireSec upTopPoly.xs(upTopPoly.ptCount - 1) < 4950#, "Flush upper landing top must anchor diagonally into flight."

    ' 6. Optional R4 neck ties + 4%%C8 still activate cleanly when DrawNeckStirrups = True on beam-free stair
    v = CSA_DefaultInput()
    v.LowInnerBeamW = 0#: v.LowBeamClearSpan = 1800#
    v.UpInnerBeamW = 0#: v.UpperJointMode = "Flush"
    v.DrawNeckStirrups = True
    RequireSec CSA_ValidateSectionPreflight(v, issue), "No-beam R4 neck ties preflight failed: " & issue
    CSA_BuildSectionModel v, m
    foundNeckTie = 0
    For i = 0 To m.polyCount - 1
        If m.polys(i).closed And m.polys(i).ptCount = 8 And _
           Abs(m.polys(i).bulges(1) - 0.414213562373095) < 0.0001 Then
            foundNeckTie = foundNeckTie + 1
        End If
    Next i
    RequireSec foundNeckTie = 2, "Expected 2 R4 rounded neck stirrups, got " & CStr(foundNeckTie)
    For i = 0 To m.calloutCount - 1
        If m.callouts(i).barSpecText = "4%%C8" Then found4d8 = True
    Next i
    RequireSec found4d8, "Missing 4%%C8 neck corner bar callout."

    MsgBox "100% UI Section & Joint Detailing parity tests PASSED!" & vbCrLf & _
           "- Legacy v5.6 BeamDrop + 30 deg hooks + 15 concrete dims verified" & vbCrLf & _
           "- Joint 1: Crossed lower anchorage with shallow beam verified" & vbCrLf & _
           "- Joint 2: Upper stepped neck vertical anchorage verified" & vbCrLf & _
           "- Joint 3: Upper flush crossed anchorage into landing verified" & vbCrLf & _
           "- Optional R4 neck ties + 4%%C8 verified", _
           vbInformation, "CSA Section Parity Test"
    Exit Sub

Failed:
    MsgBox "Section parity test FAILED (" & CStr(Err.Number) & "): " & Err.Description, _
           vbExclamation, "CSA Section Parity Test"
End Sub
