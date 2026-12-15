Attribute VB_Name = "modCSAStairMath"
Option Explicit

' Pure 2D geometry, polygon clearance, segment intersection, and notation parsing.
' Zero ActiveX dependency; 1:1 mathematical parity with CSA_StairDrawing.core.lsp,
' CSA_StairConcreteDetails.lsp, and CSA_StairRebar.lsp (v5.6).

Public Type CSAPt2D
    X As Double
    Y As Double
End Type

Public Type CSASeg2D
    A As CSAPt2D
    B As CSAPt2D
End Type

Public Type CSAPath2D
    pts() As CSAPt2D
    count As Long
End Type

Public Function CSA_Pt(ByVal xVal As Double, ByVal yVal As Double) As CSAPt2D
    Dim p As CSAPt2D
    p.X = xVal: p.Y = yVal
    CSA_Pt = p
End Function

Public Function CSA_Dist2D(ByRef a As CSAPt2D, ByRef b As CSAPt2D) As Double
    CSA_Dist2D = Sqr((b.X - a.X) * (b.X - a.X) + (b.Y - a.Y) * (b.Y - a.Y))
End Function

Public Function CSA_Mid2D(ByRef a As CSAPt2D, ByRef b As CSAPt2D) As CSAPt2D
    CSA_Mid2D = CSA_Pt((a.X + b.X) * 0.5, (a.Y + b.Y) * 0.5)
End Function

Public Function CSA_AdvancePt(ByRef a As CSAPt2D, ByRef b As CSAPt2D, ByVal amount As Double) As CSAPt2D
    Dim span As Double
    span = CSA_Dist2D(a, b)
    If span < 0.000000001 Then
        CSA_AdvancePt = a
    Else
        CSA_AdvancePt = CSA_Pt(a.X + amount * (b.X - a.X) / span, _
                               a.Y + amount * (b.Y - a.Y) / span)
    End If
End Function

Public Function CSA_ProjectPt(ByRef p As CSAPt2D, ByRef a As CSAPt2D, ByRef b As CSAPt2D, _
                              ByRef outQ As CSAPt2D) As Boolean
    Dim dx As Double, dy As Double, denom As Double, factor As Double
    dx = b.X - a.X: dy = b.Y - a.Y
    denom = dx * dx + dy * dy
    If denom <= 0.000000001 Then Exit Function
    factor = ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / denom
    outQ = CSA_Pt(a.X + factor * dx, a.Y + factor * dy)
    CSA_ProjectPt = True
End Function

Public Function CSA_IsParallel(ByRef a As CSAPt2D, ByRef b As CSAPt2D, _
                               ByRef c As CSAPt2D, ByRef d As CSAPt2D) As Boolean
    Dim denom As Double, crossVal As Double
    denom = CSA_Dist2D(a, b) * CSA_Dist2D(c, d)
    If denom <= 0.000000001 Then Exit Function
    crossVal = (b.X - a.X) * (d.Y - c.Y) - (b.Y - a.Y) * (d.X - c.X)
    CSA_IsParallel = (Abs(crossVal) / denom < 0.000001)
End Function

Public Function CSA_OffsetSeg(ByRef a As CSAPt2D, ByRef b As CSAPt2D, ByVal offsetVal As Double) As CSASeg2D
    ' Positive = left normal; points are oriented uphill (matches csar:offset).
    Dim segLen As Double, dx As Double, dy As Double, res As CSASeg2D
    segLen = CSA_Dist2D(a, b)
    If segLen < 0.000000001 Then
        res.A = a: res.B = b
        CSA_OffsetSeg = res
        Exit Function
    End If
    dx = (b.X - a.X) / segLen
    dy = (b.Y - a.Y) / segLen
    res.A = CSA_Pt(a.X - dy * offsetVal, a.Y + dx * offsetVal)
    res.B = CSA_Pt(b.X - dy * offsetVal, b.Y + dx * offsetVal)
    CSA_OffsetSeg = res
End Function

Public Function CSA_AtX(ByRef a As CSAPt2D, ByRef b As CSAPt2D, ByVal targetX As Double, _
                        ByRef outPt As CSAPt2D) As Boolean
    Dim dx As Double
    dx = b.X - a.X
    If Abs(dx) <= 0.000001 Then Exit Function
    outPt = CSA_Pt(targetX, a.Y + (targetX - a.X) * (b.Y - a.Y) / dx)
    CSA_AtX = True
End Function

Public Function CSA_AtY(ByRef a As CSAPt2D, ByRef b As CSAPt2D, ByVal targetY As Double, _
                        ByRef outPt As CSAPt2D) As Boolean
    Dim dy As Double
    dy = b.Y - a.Y
    If Abs(dy) <= 0.000001 Then Exit Function
    outPt = CSA_Pt(a.X + (targetY - a.Y) * (b.X - a.X) / dy, targetY)
    CSA_AtY = True
End Function

Public Function CSA_LineIntersect(ByVal x1 As Double, ByVal y1 As Double, _
                                  ByVal x2 As Double, ByVal y2 As Double, _
                                  ByVal x3 As Double, ByVal y3 As Double, _
                                  ByVal x4 As Double, ByVal y4 As Double, _
                                  ByRef outPt As CSAPt2D) As Boolean
    ' Unbounded 2D line-line intersection (exact match to workbook GD helper).
    Dim denom As Double, det1 As Double, det2 As Double
    denom = (x1 - x2) * (y3 - y4) - (y1 - y2) * (x3 - x4)
    If Abs(denom) <= 0.000000001 Then Exit Function
    det1 = x1 * y2 - y1 * x2
    det2 = x3 * y4 - y3 * x4
    outPt = CSA_Pt((det1 * (x3 - x4) - (x1 - x2) * det2) / denom, _
                   (det1 * (y3 - y4) - (y1 - y2) * det2) / denom)
    CSA_LineIntersect = True
End Function

Public Sub CSA_PathReset(ByRef path As CSAPath2D)
    path.count = 0
    Erase path.pts
End Sub

Public Sub CSA_PathPush(ByRef path As CSAPath2D, ByRef p As CSAPt2D)
    If path.count = 0 Then
        ReDim path.pts(0 To 0)
    Else
        ReDim Preserve path.pts(0 To path.count)
    End If
    path.pts(path.count) = p
    path.count = path.count + 1
End Sub

Public Sub CSA_PathAppend(ByRef dst As CSAPath2D, ByRef src As CSAPath2D, _
                          Optional ByVal reversed As Boolean = False)
    Dim i As Long
    If src.count <= 0 Then Exit Sub
    If reversed Then
        For i = src.count - 1 To 0 Step -1
            CSA_PathPush dst, src.pts(i)
        Next i
    Else
        For i = 0 To src.count - 1
            CSA_PathPush dst, src.pts(i)
        Next i
    End If
End Sub

Public Sub CSA_CleanPath(ByRef src As CSAPath2D, ByRef dst As CSAPath2D)
    ' Exact port of csad:cleanpoints (deduplicate consecutive & closing duplicate).
    Dim i As Long
    CSA_PathReset dst
    For i = 0 To src.count - 1
        If dst.count = 0 Then
            CSA_PathPush dst, src.pts(i)
        ElseIf CSA_Dist2D(src.pts(i), dst.pts(dst.count - 1)) > 0.000001 Then
            CSA_PathPush dst, src.pts(i)
        End If
    Next i
    If dst.count > 1 Then
        If CSA_Dist2D(dst.pts(0), dst.pts(dst.count - 1)) < 0.000001 Then
            dst.count = dst.count - 1
            ReDim Preserve dst.pts(0 To dst.count - 1)
        End If
    End If
End Sub

Public Function CSA_PolygonArea(ByRef poly As CSAPath2D) As Double
    Dim i As Long, j As Long, acc As Double
    If poly.count < 3 Then Exit Function
    For i = 0 To poly.count - 1
        j = (i + 1) Mod poly.count
        acc = acc + (poly.pts(i).X * poly.pts(j).Y - poly.pts(j).X * poly.pts(i).Y)
    Next i
    CSA_PolygonArea = Abs(acc) * 0.5
End Function

Public Function CSA_PointSegDist(ByRef p As CSAPt2D, ByRef a As CSAPt2D, ByRef b As CSAPt2D) As Double
    Dim dx As Double, dy As Double, denom As Double, fac As Double, q As CSAPt2D
    dx = b.X - a.X: dy = b.Y - a.Y
    denom = dx * dx + dy * dy
    If denom < 0.000000001 Then
        CSA_PointSegDist = CSA_Dist2D(p, a)
        Exit Function
    End If
    fac = ((p.X - a.X) * dx + (p.Y - a.Y) * dy) / denom
    If fac < 0# Then fac = 0#
    If fac > 1# Then fac = 1#
    q = CSA_Pt(a.X + fac * dx, a.Y + fac * dy)
    CSA_PointSegDist = CSA_Dist2D(p, q)
End Function

Public Function CSA_SegIntersect(ByRef a As CSAPt2D, ByRef b As CSAPt2D, _
                                 ByRef c As CSAPt2D, ByRef d As CSAPt2D) As Boolean
    ' Strict closed segment intersection matching AutoLISP (inters a b c d T).
    Dim rX As Double, rY As Double, sX As Double, sY As Double
    Dim denom As Double, qpX As Double, qpY As Double, t As Double, u As Double
    Const EPS As Double = 0.000000001
    rX = b.X - a.X: rY = b.Y - a.Y
    sX = d.X - c.X: sY = d.Y - c.Y
    denom = rX * sY - rY * sX
    qpX = c.X - a.X: qpY = c.Y - a.Y
    If Abs(denom) > EPS Then
        t = (qpX * sY - qpY * sX) / denom
        u = (qpX * rY - qpY * rX) / denom
        CSA_SegIntersect = (t >= -EPS And t <= 1# + EPS And u >= -EPS And u <= 1# + EPS)
    Else
        ' Parallel / collinear check
        If Abs(qpX * rY - qpY * rX) > 0.000001 Then Exit Function
        Dim minAX As Double, maxAX As Double, minAY As Double, maxAY As Double
        Dim minCX As Double, maxCX As Double, minCY As Double, maxCY As Double
        minAX = IIf(a.X < b.X, a.X, b.X): maxAX = IIf(a.X > b.X, a.X, b.X)
        minAY = IIf(a.Y < b.Y, a.Y, b.Y): maxAY = IIf(a.Y > b.Y, a.Y, b.Y)
        minCX = IIf(c.X < d.X, c.X, d.X): maxCX = IIf(c.X > d.X, c.X, d.X)
        minCY = IIf(c.Y < d.Y, c.Y, d.Y): maxCY = IIf(c.Y > d.Y, c.Y, d.Y)
        CSA_SegIntersect = (minAX <= maxCX + EPS And maxAX >= minCX - EPS And _
                            minAY <= maxCY + EPS And maxAY >= minCY - EPS)
    End If
End Function

Public Function CSA_SegSegDist(ByRef a As CSAPt2D, ByRef b As CSAPt2D, _
                               ByRef c As CSAPt2D, ByRef d As CSAPt2D) As Double
    Dim m1 As Double, m2 As Double, m3 As Double, m4 As Double, res As Double
    If CSA_SegIntersect(a, b, c, d) Then
        CSA_SegSegDist = 0#
        Exit Function
    End If
    m1 = CSA_PointSegDist(a, c, d)
    m2 = CSA_PointSegDist(b, c, d)
    m3 = CSA_PointSegDist(c, a, b)
    m4 = CSA_PointSegDist(d, a, b)
    res = m1
    If m2 < res Then res = m2
    If m3 < res Then res = m3
    If m4 < res Then res = m4
    CSA_SegSegDist = res
End Function

Public Function CSA_PointInPolygon(ByRef p As CSAPt2D, ByRef poly As CSAPath2D) As Boolean
    ' Ray-casting check matching csar:inside.
    Dim i As Long, j As Long, inside As Boolean
    Dim a As CSAPt2D, b As CSAPt2D, crossing As Double
    If poly.count < 3 Then Exit Function
    For i = 0 To poly.count - 1
        j = (i + 1) Mod poly.count
        a = poly.pts(i): b = poly.pts(j)
        If (a.Y > p.Y) <> (b.Y > p.Y) Then
            crossing = a.X + (p.Y - a.Y) * (b.X - a.X) / (b.Y - a.Y)
            If p.X < crossing Then inside = Not inside
        End If
    Next i
    CSA_PointInPolygon = inside
End Function

Public Function CSA_PathClearance(ByRef path As CSAPath2D, ByRef poly As CSAPath2D) As Double
    ' Exact port of csar:path-clearance.
    Dim i As Long, j As Long, k As Long, res As Double, d As Double
    Dim midPt As CSAPt2D
    res = 1E+20
    If path.count < 2 Or poly.count < 3 Then
        CSA_PathClearance = 0#
        Exit Function
    End If
    For i = 0 To path.count - 2
        midPt = CSA_Mid2D(path.pts(i), path.pts(i + 1))
        If Not CSA_PointInPolygon(midPt, poly) Then res = 0#
        For j = 0 To poly.count - 1
            k = (j + 1) Mod poly.count
            d = CSA_SegSegDist(path.pts(i), path.pts(i + 1), poly.pts(j), poly.pts(k))
            If d < res Then res = d
        Next j
    Next i
    CSA_PathClearance = res
End Function

Public Function CSA_PathDistance(ByRef firstPath As CSAPath2D, ByRef secondPath As CSAPath2D) As Double
    ' Exact port of csar:path-distance.
    Dim i As Long, j As Long, res As Double, d As Double
    res = 1E+20
    For i = 0 To firstPath.count - 2
        For j = 0 To secondPath.count - 2
            d = CSA_SegSegDist(firstPath.pts(i), firstPath.pts(i + 1), _
                               secondPath.pts(j), secondPath.pts(j + 1))
            If d < res Then res = d
        Next j
    Next i
    CSA_PathDistance = res
End Function

Public Function CSA_PointPathDist(ByRef pt As CSAPt2D, ByRef path As CSAPath2D) As Double
    Dim i As Long, res As Double, d As Double
    res = 1E+20
    For i = 0 To path.count - 2
        d = CSA_PointSegDist(pt, path.pts(i), path.pts(i + 1))
        If d < res Then res = d
    Next i
    CSA_PointPathDist = res
End Function

Public Function CSA_ParseBar(ByVal barSpec As String, ByRef diamMm As Double, _
                             ByRef spacingMm As Double, ByRef cleanLabel As String) As Boolean
    ' Exact port of csar:bar: accepts "12a150", "%%C12a150", "T12@150", "D10 a 200", etc.
    Dim s As String, idx As Long, dStr As String, spStr As String
    s = UCase$(Replace(Trim$(barSpec), " ", ""))
    If Left$(s, 3) = "%%C" Then s = Mid$(s, 4)
    If Len(s) > 1 Then
        If Left$(s, 1) = "D" Or Left$(s, 1) = "T" Or Left$(s, 1) = "R" Then s = Mid$(s, 2)
    End If
    idx = InStr(1, s, "A")
    If idx = 0 Then idx = InStr(1, s, "@")
    If idx <= 1 Then Exit Function
    dStr = Left$(s, idx - 1)
    spStr = Mid$(s, idx + 1)
    If Not CSA_TryParseDouble(dStr, diamMm) Then Exit Function
    If Not CSA_TryParseDouble(spStr, spacingMm) Then Exit Function
    If diamMm <= 0# Or spacingMm <= 0# Then Exit Function
    cleanLabel = dStr & "a" & spStr
    CSA_ParseBar = True
End Function

Public Function CSA_FormatBarNotation(ByVal barSpec As String, ByVal symbolPrefix As String, _
                                      Optional ByVal countPrefix As Long = 0) As String
    Dim d As Double, sp As Double, clean As String, pref As String
    pref = IIf(UCase$(Trim$(symbolPrefix)) = "T", "T", "%%C")
    If countPrefix > 0 Then
        If CSA_ParseBar(barSpec, d, sp, clean) Then
            CSA_FormatBarNotation = CStr(countPrefix) & pref & CSA_TrimZero(d)
        Else
            CSA_FormatBarNotation = CStr(countPrefix) & pref & Trim$(barSpec)
        End If
    ElseIf CSA_ParseBar(barSpec, d, sp, clean) Then
        CSA_FormatBarNotation = pref & clean
    Else
        CSA_FormatBarNotation = pref & Trim$(barSpec)
    End If
End Function

Public Function CSA_ParseCountBar(ByVal barSpec As String, ByRef outCount As Long, _
                                  ByRef outDiam As Double, _
                                  Optional ByVal defaultCount As Long = 4) As Boolean
    ' Parses count + diameter specs such as "4d8", "4T10", "4%%C12", "4-10", "d10", "10".
    Dim s As String, i As Long, ch As String, sepPos As Long
    Dim cntStr As String, dStr As String, cntVal As Double
    s = UCase$(Replace(Trim$(barSpec), " ", ""))
    If Len(s) = 0 Then Exit Function
    s = Replace(s, "%%C", "D")
    sepPos = 0
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "D" Or ch = "T" Or ch = "R" Or ch = "-" Or ch = "X" Then
            sepPos = i
            Exit For
        End If
    Next i
    If sepPos = 0 Then
        ' Pure diameter number (e.g. "10" -> defaultCount bars of 10 mm)
        If Not CSA_TryParseDouble(s, outDiam) Then Exit Function
        If outDiam <= 0# Then Exit Function
        outCount = IIf(defaultCount > 0, defaultCount, 4)
        CSA_ParseCountBar = True
    ElseIf sepPos = 1 Then
        ' Leading symbol only (e.g. "d10", "T12" -> defaultCount bars)
        dStr = Mid$(s, 2)
        If Not CSA_TryParseDouble(dStr, outDiam) Then Exit Function
        If outDiam <= 0# Then Exit Function
        outCount = IIf(defaultCount > 0, defaultCount, 4)
        CSA_ParseCountBar = True
    Else
        cntStr = Left$(s, sepPos - 1)
        dStr = Mid$(s, sepPos + 1)
        If Not CSA_TryParseDouble(cntStr, cntVal) Then Exit Function
        If Not CSA_TryParseDouble(dStr, outDiam) Then Exit Function
        If cntVal < 1# Or outDiam <= 0# Then Exit Function
        outCount = CLng(cntVal)
        CSA_ParseCountBar = True
    End If
End Function

Public Function CSA_FormatCountBar(ByVal barSpec As String, ByVal symbolPrefix As String, _
                                   Optional ByVal defaultCount As Long = 4) As String
    Dim cnt As Long, d As Double, pref As String
    pref = IIf(UCase$(Trim$(symbolPrefix)) = "T", "T", "%%C")
    If CSA_ParseCountBar(barSpec, cnt, d, defaultCount) Then
        CSA_FormatCountBar = CStr(cnt) & pref & CSA_TrimZero(d)
    Else
        CSA_FormatCountBar = CStr(defaultCount) & pref & "8"
    End If
End Function

Public Function CSA_FormatElevation(ByVal elevM As Double) As String
    ' Exact port of csad:leveltext + csad:fixed3 (always +/- and 3 decimals).
    Dim absVal As Double, s As String
    If Abs(elevM) < 0.0005 Then
        CSA_FormatElevation = "+0.000"
        Exit Function
    End If
    absVal = Abs(elevM)
    s = Replace(Format$(absVal, "0.000"), ",", ".")
    If elevM >= 0# Then
        CSA_FormatElevation = "+" & s
    Else
        CSA_FormatElevation = "-" & s
    End If
End Function

Public Function CSA_TrimZero(ByVal num As Double) As String
    Dim s As String
    s = Replace(Format$(num, "0.##"), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    CSA_TrimZero = s
End Function

Public Function CSA_TryParseDouble(ByVal raw As Variant, ByRef outVal As Double) As Boolean
    Dim s As String, i As Long, ch As String, hasDigit As Boolean, hasDot As Boolean
    If IsError(raw) Or IsEmpty(raw) Or IsNull(raw) Then Exit Function
    If VarType(raw) = vbDouble Or VarType(raw) = vbSingle Or VarType(raw) = vbLong Or _
       VarType(raw) = vbInteger Or VarType(raw) = vbCurrency Or VarType(raw) = vbDecimal Then
        outVal = CDbl(raw)
        CSA_TryParseDouble = True
        Exit Function
    End If
    s = Trim$(CStr(raw))
    If Len(s) = 0 Then Exit Function
    ' Allow leading + or - and dot decimal separator (locale-safe Val).
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            hasDigit = True
        ElseIf ch = "." Then
            If hasDot Then Exit Function
            hasDot = True
        ElseIf (ch = "+" Or ch = "-") And i = 1 Then
            ' valid sign
        Else
            Exit Function
        End If
    Next i
    If Not hasDigit Then Exit Function
    outVal = Val(s)
    CSA_TryParseDouble = True
End Function

Public Function CSA_ParseYesNo(ByVal raw As Variant, ByRef outFlag As Boolean) As Boolean
    ' Exact port of csar:flag: returns True iff valid Yes/No/1/0/True/False.
    Dim s As String, num As Double
    If IsError(raw) Or IsEmpty(raw) Or IsNull(raw) Then Exit Function
    If VarType(raw) = vbBoolean Then
        outFlag = CBool(raw): CSA_ParseYesNo = True: Exit Function
    End If
    If CSA_TryParseDouble(raw, num) Then
        If num = 1# Then outFlag = True: CSA_ParseYesNo = True: Exit Function
        If num = 0# Then outFlag = False: CSA_ParseYesNo = True: Exit Function
        Exit Function
    End If
    s = UCase$(Trim$(CStr(raw)))
    If s = "YES" Or s = "Y" Or s = "TRUE" Or s = "1" Then
        outFlag = True: CSA_ParseYesNo = True
    ElseIf s = "NO" Or s = "N" Or s = "FALSE" Or s = "0" Then
        outFlag = False: CSA_ParseYesNo = True
    End If
End Function

Public Function CSA_ParseLayerMode(ByVal raw As Variant) As Long
    ' Exact port of csar:layers: accepts "1 lop", "2 lop", 1, or 2; returns 0 if invalid.
    Dim s As String, num As Double
    If IsError(raw) Or IsEmpty(raw) Or IsNull(raw) Then Exit Function
    If CSA_TryParseDouble(raw, num) Then
        If num = 1# Then CSA_ParseLayerMode = 1
        If num = 2# Then CSA_ParseLayerMode = 2
        Exit Function
    End If
    s = Trim$(CStr(raw))
    If Left$(s, 1) = "1" Then
        CSA_ParseLayerMode = 1
    ElseIf Left$(s, 1) = "2" Then
        CSA_ParseLayerMode = 2
    End If
End Function
