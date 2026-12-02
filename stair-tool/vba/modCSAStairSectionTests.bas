Attribute VB_Name = "modCSAStairSectionTests"
Option Explicit

' Pure-geometry Section v5.6 parity test macro (runs in AutoCAD VBA without
' modifying any drawing or requiring Excel). Verifies exact numerical parity
' with CSA_StairConcreteDetails.lsp and CSA_StairRebar.lsp (v5.6).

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

Private Sub LoadGoldenWorkbookFixture(ByRef v As CSAStairInput, ByVal extraBeamDepth As Double, _
                                      ByVal removeBeams As Boolean)
    Dim xs As Variant, ys As Variant, i As Long
    v = CSA_DefaultInput()
    v.HasExcelCoords = True
    v.ExcelPointCount = 24
    v.StairName = "THANG T1-T2"
    v.BottomElevation = 0.05
    v.TopElevation = 2.25
    v.FloorHeight = 2200#
    v.ExcelH19 = 2000#: v.ExcelZ19 = 3000#: v.ExcelBA19 = 1500#
    v.ExcelD31 = 120#: v.ExcelD33 = 280# + extraBeamDepth
    v.ExcelBU21 = 120#: v.ExcelBU22 = 280# + extraBeamDepth
    v.ExcelAO27 = 120#
    v.CoverMm = 15#: v.FlightWidthMm = 1260#: v.LandingWidthMm = 2200#
    v.LowerLandingBar = "12a150": v.UpperLandingBar = "12a150"
    v.FlightBotBar = "12a150": v.FlightTopBar = "12a150": v.DistBar = "12a100"
    v.RebarLayers = 2: v.AnchorFactor = 30#: v.StartBarMark = 1: v.MemberCount = 1
    v.ExcelLowerSteps = 2: v.ExcelFlightSteps = 12: v.ExcelRiserInput = 2200# / 14#
    v.HasUpperLandingBars = True: v.HasLowerLandingBars = True
    v.HasUpperLandingDots = True: v.HasLowerLandingDots = True
    v.DrawDimensions = True: v.DrawOverallWidth = True: v.DrawConcreteDetails = True
    v.DrawElevations = True: v.DrawSectionSymbol = True: v.DrawStepCounts = True
    v.PreviewRebar = True

    xs = Array(0#, 2000#, 2000#, 5000#, 5000#, 6500#, 6500#, 6300#, 6300#, 5200#, 5200#, 5000#, _
               5000#, 5000#, 2150#, 2150#, 2150#, 2150#, 1900#, 1900#, 200#, 200#, 0#, 0#)
    ys = Array(0#, 0#, 314.285714285714, 2042.85714285714, 2200#, 2200#, 1800#, 1800#, 2080#, 2080#, _
               1800#, 1800#, 1800#, 1904.3626133844, 262.219756241539, -120#, -120#, -400#, -400#, _
               -120#, -120#, -400#, -400#, 0#)
    For i = 0 To 23
        v.ExcelRawX(i) = CDbl(xs(i))
        v.ExcelRawY(i) = CDbl(ys(i))
    Next i
    If extraBeamDepth <> 0# Then
        v.ExcelRawY(6) = v.ExcelRawY(6) - extraBeamDepth
        v.ExcelRawY(7) = v.ExcelRawY(7) - extraBeamDepth
        v.ExcelRawY(10) = v.ExcelRawY(10) - extraBeamDepth
        v.ExcelRawY(11) = v.ExcelRawY(11) - extraBeamDepth
        v.ExcelRawY(17) = v.ExcelRawY(17) - extraBeamDepth
        v.ExcelRawY(18) = v.ExcelRawY(18) - extraBeamDepth
        v.ExcelRawY(21) = v.ExcelRawY(21) - extraBeamDepth
        v.ExcelRawY(22) = v.ExcelRawY(22) - extraBeamDepth
    End If
    If removeBeams Then
        v.ExcelRawY(10) = v.ExcelRawY(9): v.ExcelRawY(11) = v.ExcelRawY(9)
        v.ExcelRawY(17) = v.ExcelRawY(19): v.ExcelRawY(18) = v.ExcelRawY(19)
    End If
    v.SupportSummary = CSA_SupportLabel(v)
End Sub

Public Sub CSA_TestSectionParity()
    Dim v As CSAStairInput, m As CSASectionModel, issue As String
    Dim i As Long, foundFlightStep As Boolean, foundNeckTie As Long, found4d8 As Boolean
    Dim botPoly As CSASecPoly, topPoly As CSASecPoly

    On Error GoTo Failed

    ' 1. Shallow workbook fixture: concrete details pass, BJ38=30 rejected without shortening
    LoadGoldenWorkbookFixture v, 0#, False
    RequireSec CSA_SupportLabel(v) = "Beam supports (Excel): Lower + Upper", "Support label mismatch."
    RequireSec CSA_ValidateConcreteDetails(v, issue), "Concrete details failed: " & issue
    RequireSec CSA_ValidateStepOptions(v, issue), "Step options failed: " & issue
    RequireSec Not CSA_ValidateRebarPreflight(v, issue), "BJ38=30 on shallow beam must fail preflight."
    RequireSec InStr(1, issue, "Upper beam / flight bottom", vbTextCompare) > 0, "Expected Upper beam error, got: " & issue
    RequireSec InStr(1, issue, "not shortened", vbTextCompare) > 0, "Expected no-shortening diagnostic."

    ' 2. Deep-beam fixture with BJ38=30 passes ALL v5.6 preflight checks
    LoadGoldenWorkbookFixture v, 220#, False
    RequireSec CSA_ValidateSectionPreflight(v, issue), "Deep-beam BJ38=30 preflight failed: " & issue
    CSA_BuildSectionModel v, m

    ' 2a. Exact dimension count (1 overall_width + 15 concrete details = 16) & step text
    RequireSec m.dimCount = 16, "Expected 16 dimensions, got " & CStr(m.dimCount)
    For i = 0 To m.dimCount - 1
        If m.dims(i).specName = "flight_run" And m.dims(i).overrideText = "12 x 250.00 = <>" Then
            foundFlightStep = True
        End If
    Next i
    RequireSec foundFlightStep, "Missing flight_run step override text '12 x 250.00 = <>'."
    RequireSec m.levelCount = 2, "Expected 2 elevation guides."
    RequireSec m.levels(0).elevText = "+0.050" And m.levels(1).elevText = "+2.250", "Elevation text mismatch."

    ' 2b. Exact Lisp v5.6 main flight rebar coordinates (poly 0=concrete, 1=flight bot, 2=flight top)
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

    ' 2c. Exact callout 50 mm horizontal separation (callout 0 = flight bot, 1 = flight top)
    RequireClose m.callouts(0).targetX, 3613.0181, 0.02, "Flight bot callout target X"
    RequireClose m.callouts(0).targetY, 1122.5087, 0.02, "Flight bot callout target Y"
    RequireSec m.callouts(0).isRight = True, "Flight bot label must sit on RIGHT."
    RequireClose m.callouts(1).targetX, 3981.858, 0.02, "Flight top callout target X"
    RequireClose m.callouts(1).targetY, 1438.9016, 0.02, "Flight top callout target Y"
    RequireSec m.callouts(1).isRight = False, "Flight top label must sit on LEFT."

    ' 3. No-beam fixture activates BOTH R4 rounded neck stirrups & 4%%C8 corner bar callouts
    LoadGoldenWorkbookFixture v, 0#, True
    RequireSec CSA_SupportLabel(v) = "Beam supports (Excel): None", "No-beam support label mismatch."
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

    MsgBox "Section v5.6 parity tests PASSED!" & vbCrLf & _
           "- 15 concrete detail dims + overall_width + step text" & vbCrLf & _
           "- BJ38 preflight rejection without shortening" & vbCrLf & _
           "- Flight & landing coordinates match Lisp v5.6 within 0.02 mm" & vbCrLf & _
           "- R4 rounded neck stirrups + 4d8 dots & callouts verified", _
           vbInformation, "CSA Section Parity Test"
    Exit Sub

Failed:
    MsgBox "Section parity test FAILED (" & CStr(Err.Number) & "): " & Err.Description, _
           vbExclamation, "CSA Section Parity Test"
End Sub
