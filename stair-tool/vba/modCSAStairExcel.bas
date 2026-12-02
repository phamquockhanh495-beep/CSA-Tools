Attribute VB_Name = "modCSAStairExcel"
Option Explicit

' Exact 1:1 port of csad:loadexcel (Cau Thang Tools workbook contract).
' Prefers attaching to an already-open Excel session (read-only, never writes,
' never closes a user-opened workbook). Retains previous state on any failure.

Public Function CSA_LoadInputFromExcel(ByVal filePath As String, ByRef v As CSAStairInput, _
                                       ByRef message As String) As Boolean
    Dim xl As Object, wb As Object, ws As Object
    Dim createdExcel As Boolean, openedWorkbook As Boolean, keepOpen As Boolean
    Dim wbItem As Object, fileName As String, sepPos As Long
    Dim loaded As CSAStairInput
    Dim r As Long, rawCount As Long
    Dim idVal As Variant, xVal As Variant, yVal As Variant
    Dim idNum As Double, xNum As Double, yNum As Double
    Dim rawPath As CSAPath2D, cleanPath As CSAPath2D
    Dim riseVal As Double, bottomVal As Double, firstY As Double, maxY As Double
    Dim titleText As String, i As Long
    Dim meta(0 To 7) As Double, metaAddrs As Variant
    Dim optNum As Double, flagVal As Boolean, layerMode As Long
    Dim diamTmp As Double, spTmp As Double, cleanTmp As String

    On Error GoTo Fail
    keepOpen = v.OpenExcel
    sepPos = InStrRev(filePath, "\")
    fileName = IIf(sepPos > 0, Mid$(filePath, sepPos + 1), filePath)

    ' 1. Attach to already-running Excel session first.
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo Fail
    If Not xl Is Nothing Then
        For Each wbItem In xl.Workbooks
            If StrComp(CStr(wbItem.FullName), filePath, vbTextCompare) = 0 Or _
               StrComp(CStr(wbItem.Name), fileName, vbTextCompare) = 0 Then
                Set wb = wbItem
                Exit For
            End If
        Next wbItem
    End If

    ' 2. If workbook is not open in Excel yet, open read-only safely.
    If wb Is Nothing Then
        If xl Is Nothing Then
            Set xl = CreateObject("Excel.Application")
            createdExcel = True
        End If
        Set wb = xl.Workbooks.Open(filePath, False, True)
        openedWorkbook = True
        If keepOpen And createdExcel Then xl.Visible = True
    End If

    loaded = v
    loaded.OpenExcel = keepOpen
    loaded.ExcelPath = filePath

    On Error Resume Next
    Set ws = wb.Worksheets("Cau Thang Tools")
    On Error GoTo Fail

    If ws Is Nothing Then
        message = "Sheet 'Cau Thang Tools' was not found in the selected workbook."
        GoTo CleanupFail
    End If

    ' 3. Read BY2:CA500 with strict sequential STT 1..N validation (csad:loadexcel).
    CSA_PathReset rawPath
    rawCount = 0
    r = 2
    Do While r <= 500
        idVal = ws.Cells(r, 77).Value2
        If IsError(idVal) Then
            message = "Excel error at row " & CStr(r) & ", column BY."
            GoTo CleanupFail
        End If
        If IsEmpty(idVal) Or Trim$(CStr(idVal)) = "" Then Exit Do
        xVal = ws.Cells(r, 78).Value2
        yVal = ws.Cells(r, 79).Value2
        If IsError(xVal) Or IsError(yVal) Then
            message = "Excel error at row " & CStr(r) & " in BZ/CA."
            GoTo CleanupFail
        End If
        If Not CSA_TryParseDouble(idVal, idNum) Or _
           Not CSA_TryParseDouble(xVal, xNum) Or _
           Not CSA_TryParseDouble(yVal, yNum) Or _
           Abs(idNum - CDbl(rawCount + 1)) > 0.000001 Then
            message = "Invalid STT/X/Y at row " & CStr(r) & "."
            GoTo CleanupFail
        End If
        CSA_PathPush rawPath, CSA_Pt(xNum, yNum)
        rawCount = rawCount + 1
        r = r + 1
    Loop
    If r > 500 Then
        idVal = ws.Cells(501, 77).Value2
        If Not IsEmpty(idVal) And Trim$(CStr(idVal)) <> "" Then
            message = "Coordinate table exceeds row 500."
            GoTo CleanupFail
        End If
    End If

    CSA_CleanPath rawPath, cleanPath
    If cleanPath.count < 3 Or CSA_PolygonArea(cleanPath) < 0.000001 Then
        message = "Coordinate outline is empty or degenerate."
        GoTo CleanupFail
    End If
    If rawCount <> 24 Then
        message = "Cau Thang Tools coordinate contract requires 24 rows (found " & CStr(rawCount) & ")."
        GoTo CleanupFail
    End If

    firstY = cleanPath.pts(0).Y
    maxY = firstY
    For i = 0 To cleanPath.count - 1
        If cleanPath.pts(i).Y > maxY Then maxY = cleanPath.pts(i).Y
    Next i

    ' 4. Read D22 (rise mm), M30 (bottom elevation m), AD33 (title).
    If Not ReadCellDouble(ws, "D22", riseVal) Or riseVal <= 0# Or _
       Not ReadCellDouble(ws, "M30", bottomVal) Or _
       Abs(riseVal - (maxY - firstY)) > 0.5 Then
        message = "D22/M30 or the floor-level geometry does not match this workbook contract."
        GoTo CleanupFail
    End If

    loaded.FloorHeight = riseVal
    loaded.BottomElevation = bottomVal
    loaded.TopElevation = bottomVal + riseVal / 1000#
    titleText = ReadCellString(ws, "AD33", loaded.StairName)
    If Len(titleText) > 0 Then loaded.StairName = titleText

    ' 5. Copy raw 24 coordinates.
    For i = 0 To 23
        loaded.ExcelRawX(i) = rawPath.pts(i).X
        loaded.ExcelRawY(i) = rawPath.pts(i).Y
    Next i
    loaded.HasExcelCoords = True
    loaded.ExcelPointCount = 24

    ' 6. Read 8 concrete metadata cells: H19, Z19, BA19, D31, D33, BU21, BU22, AO27.
    metaAddrs = Array("H19", "Z19", "BA19", "D31", "D33", "BU21", "BU22", "AO27")
    For i = 0 To 7
        If Not ReadCellDouble(ws, CStr(metaAddrs(i)), meta(i)) Or meta(i) < 0# Then
            message = "Invalid concrete parameter in " & CStr(metaAddrs(i)) & "."
            GoTo CleanupFail
        End If
    Next i
    loaded.ExcelH19 = meta(0)
    loaded.ExcelZ19 = meta(1)
    loaded.ExcelBA19 = meta(2)
    loaded.ExcelD31 = meta(3)
    loaded.ExcelD33 = meta(4)
    loaded.ExcelBU21 = meta(5)
    loaded.ExcelBU22 = meta(6)
    loaded.ExcelAO27 = meta(7)
    loaded.Landing = meta(0)
    loaded.UpperLanding = meta(2)
    loaded.Slab = meta(7)
    loaded.BeamDownstand = meta(4)

    ' 7. Read 14 rebar cells BJ28:BJ41 (exact Lisp mapping: BJ32=LowerLanding, BJ33=UpperLanding).
    If Not ReadCellDouble(ws, "BJ28", optNum) Then optNum = 0#
    loaded.CoverMm = optNum
    If ReadCellDouble(ws, "BJ29", optNum) And optNum > 0# Then
        loaded.FlightWidthMm = optNum
        loaded.Width = optNum
    Else
        loaded.FlightWidthMm = 0#
    End If
    If ReadCellDouble(ws, "BJ31", optNum) And optNum > 0# Then
        loaded.LandingWidthMm = optNum
    Else
        loaded.LandingWidthMm = 0#
    End If
    loaded.LowerLandingBar = ReadCellString(ws, "BJ32", "")
    loaded.UpperLandingBar = ReadCellString(ws, "BJ33", "")
    loaded.FlightBotBar = ReadCellString(ws, "BJ34", "")
    loaded.FlightTopBar = ReadCellString(ws, "BJ35", "")
    loaded.DistBar = ReadCellString(ws, "BJ36", "")
    layerMode = CSA_ParseLayerMode(ws.Range("BJ37").Value2)
    loaded.RebarLayers = layerMode
    If ReadCellDouble(ws, "BJ38", optNum) Then loaded.AnchorFactor = optNum Else loaded.AnchorFactor = 0#
    If ReadCellDouble(ws, "BJ39", optNum) Then loaded.StartBarMark = CLng(optNum) Else loaded.StartBarMark = 0
    If ReadCellDouble(ws, "BJ40", optNum) Then loaded.MemberCount = CLng(optNum) Else loaded.MemberCount = 0

    ' 8. Read 7 section options: U28, AI23, AV21, Z23, Z24, Z25, Z26.
    If ReadCellDouble(ws, "U28", optNum) Then loaded.ExcelLowerSteps = CLng(optNum) Else loaded.ExcelLowerSteps = -1
    If ReadCellDouble(ws, "AI23", optNum) Then loaded.ExcelFlightSteps = CLng(optNum) Else loaded.ExcelFlightSteps = 0
    If ReadCellDouble(ws, "AV21", optNum) Then
        loaded.ExcelRiserInput = optNum
        If optNum > 0# Then loaded.Riser = optNum
    Else
        loaded.ExcelRiserInput = 0#
    End If
    If loaded.ExcelFlightSteps > 0 And loaded.ExcelZ19 > 0# Then
        loaded.Tread = loaded.ExcelZ19 / CDbl(loaded.ExcelFlightSteps)
    End If

    If CSA_ParseYesNo(ws.Range("Z23").Value2, flagVal) Then
        loaded.HasUpperLandingBars = flagVal
    Else
        message = "Z23 must be Yes/No."
        GoTo CleanupFail
    End If
    If CSA_ParseYesNo(ws.Range("Z24").Value2, flagVal) Then
        loaded.HasLowerLandingBars = flagVal
    Else
        message = "Z24 must be Yes/No."
        GoTo CleanupFail
    End If
    If CSA_ParseYesNo(ws.Range("Z25").Value2, flagVal) Then
        loaded.HasUpperLandingDots = flagVal
    Else
        message = "Z25 must be Yes/No."
        GoTo CleanupFail
    End If
    If CSA_ParseYesNo(ws.Range("Z26").Value2, flagVal) Then
        loaded.HasLowerLandingDots = flagVal
    Else
        message = "Z26 must be Yes/No."
        GoTo CleanupFail
    End If

    loaded.SupportSummary = CSA_SupportLabel(loaded)
    CSA_DistributeRisers loaded

    ' Validate bar strings only when rebar is later rendered (matching Lisp loadexcel behavior).
    If Not CSA_ParseBar(loaded.FlightBotBar, diamTmp, spTmp, cleanTmp) Then
        ' Keep raw value so preflight reports exact BJ32:BJ36 error.
    End If

    v = loaded
    message = CStr(rawCount) & " Excel rows / " & CStr(cleanPath.count) & " vertices loaded. " & v.SupportSummary
    CSA_LoadInputFromExcel = True

CleanupOk:
    On Error Resume Next
    If openedWorkbook And Not keepOpen Then
        If Not wb Is Nothing Then wb.Close False
        If createdExcel And Not xl Is Nothing Then xl.Quit
    End If
    Exit Function

CleanupFail:
    On Error Resume Next
    If openedWorkbook And Not keepOpen Then
        If Not wb Is Nothing Then wb.Close False
        If createdExcel And Not xl Is Nothing Then xl.Quit
    End If
    Exit Function

Fail:
    message = "Excel load failed: " & Err.Description
    Resume CleanupFail
End Function

Private Function ReadCellDouble(ByVal ws As Object, ByVal addr As String, ByRef outVal As Double) As Boolean
    Dim raw As Variant
    On Error GoTo BadCell
    raw = ws.Range(addr).Value2
    ReadCellDouble = CSA_TryParseDouble(raw, outVal)
    Exit Function
BadCell:
    ReadCellDouble = False
End Function

Private Function ReadCellString(ByVal ws As Object, ByVal addr As String, ByVal fallback As String) As String
    Dim raw As Variant
    On Error GoTo BadCell
    raw = ws.Range(addr).Value2
    If IsError(raw) Or IsEmpty(raw) Or IsNull(raw) Then
        ReadCellString = fallback
    ElseIf Len(Trim$(CStr(raw))) > 0 Then
        ReadCellString = Trim$(CStr(raw))
    Else
        ReadCellString = fallback
    End If
    Exit Function
BadCell:
    ReadCellString = fallback
End Function
