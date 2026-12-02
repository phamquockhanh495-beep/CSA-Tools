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
    Dim botPoly As CSASecPoly, topPoly As CSASecPoly

    On Error GoTo Failed

    ' 1. Default UI parameters (500 mm downstand, BJ38=30) must pass ALL v5.6 checks out of the box!
    v = CSA_DefaultInput()
    RequireSec CSA_ComputeSection24Points(v, 0#, 0#, raw, issue), "24-pt generator failed: " & issue
    RequireSec CSA_SupportLabel(v) = "Beam supports: Lower + Upper", "Support label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Default UI preflight failed: " & issue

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

    ' 2. Shallow 280 mm beams with BJ38=30 must FAIL preflight without shortening anchor!
    v = CSA_DefaultInput()
    v.LowBeamDownstand = 280#: v.UpBeamDownstand = 280#
    RequireSec CSA_ValidateConcreteDetails(v, issue), "Shallow beam concrete details failed: " & issue
    RequireSec Not CSA_ValidateRebarPreflight(v, issue), "BJ38=30 on 280mm beam must fail preflight."
    RequireSec InStr(1, issue, "Upper beam / flight bottom", vbTextCompare) > 0, "Expected Upper beam error, got: " & issue
    RequireSec InStr(1, issue, "not shortened", vbTextCompare) > 0, "Expected no-shortening diagnostic."

    ' 3. Removing inner support beams (LowInnerBeamW=0, UpInnerBeamW=0) passes preflight AND activates BOTH R4 neck ties + 4%%C8!
    v = CSA_DefaultInput()
    v.LowInnerBeamW = 0#: v.LowBeamClearSpan = 1800#
    v.UpInnerBeamW = 0#
    RequireSec CSA_SupportLabel(v) = "Beam supports: None", "No-beam support label mismatch."
    RequireSec CSA_ValidateSectionPreflight(v, issue), "No-beam plate-joint preflight failed: " & issue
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

    MsgBox "100% UI Section v5.6 parity tests PASSED!" & vbCrLf & _
           "- Zero Excel: 24-pt UI generator matches reference within 0.001 mm" & vbCrLf & _
           "- 15 concrete detail dims + overall_width + step text" & vbCrLf & _
           "- Shallow beam BJ38=30 rejected without shortening" & vbCrLf & _
           "- Rebar & callouts match Lisp v5.6 within 0.02 mm" & vbCrLf & _
           "- Beam-free plate joints + R4 neck ties + 4%%C8 verified", _
           vbInformation, "CSA Section Parity Test"
    Exit Sub

Failed:
    MsgBox "Section parity test FAILED (" & CStr(Err.Number) & "): " & Err.Description, _
           vbExclamation, "CSA Section Parity Test"
End Sub
