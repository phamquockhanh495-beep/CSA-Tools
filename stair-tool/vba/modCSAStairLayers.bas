Attribute VB_Name = "modCSAStairLayers"
Option Explicit

Public Function CSA_DefaultLayerColor(ByVal layerName As String) As Integer
    Select Case LCase$(layerName)
        Case LCase$(CSA_LAYER_PREVIEW): CSA_DefaultLayerColor = 4
        Case LCase$(CSA_LAYER_GRID): CSA_DefaultLayerColor = 8
        Case LCase$(CSA_LAYER_DIM): CSA_DefaultLayerColor = 146
        Case LCase$(CSA_LAYER_HATCH): CSA_DefaultLayerColor = 8
        Case LCase$(CSA_LAYER_PLAN): CSA_DefaultLayerColor = 150
        Case LCase$(CSA_LAYER_BEAM): CSA_DefaultLayerColor = 70
        Case LCase$(CSA_LAYER_TEXT): CSA_DefaultLayerColor = 4
        Case LCase$(CSA_LAYER_LEVEL): CSA_DefaultLayerColor = 7
        Case LCase$(CSA_LAYER_SYMBOL): CSA_DefaultLayerColor = 232
        Case LCase$(CSA_LAYER_REBAR): CSA_DefaultLayerColor = 10
        Case LCase$(CSA_LAYER_TIE): CSA_DefaultLayerColor = 210
        Case LCase$(CSA_LAYER_NOTE): CSA_DefaultLayerColor = 145
        Case LCase$(CSA_LAYER_CONCRETE): CSA_DefaultLayerColor = 90
        Case LCase$(CSA_LAYER_CUT): CSA_DefaultLayerColor = 8
        Case Else: CSA_DefaultLayerColor = 7
    End Select
End Function

Public Sub CSA_EnsureLayer(ByVal layerName As String, ByVal colorIndex As Integer, _
                           Optional ByVal allowCreate As Boolean = False)
    Dim lyr As Object
    On Error Resume Next
    Set lyr = ThisDrawing.Layers.Item(layerName)
    On Error GoTo 0
    If lyr Is Nothing Then
        If layerName <> CSA_LAYER_PREVIEW And Not allowCreate Then
            Err.Raise vbObjectError + 410, "CSA Stair", CSA_Tr("ERR_LAYER_MISSING") & layerName
        End If
        Set lyr = ThisDrawing.Layers.Add(layerName)
        If colorIndex > 0 Then
            lyr.color = colorIndex
        Else
            lyr.color = CSA_DefaultLayerColor(layerName)
        End If
        If layerName = CSA_LAYER_PREVIEW Then lyr.Plottable = False
    End If
    If lyr.Lock Or lyr.Freeze Or Not lyr.LayerOn Then
        Err.Raise vbObjectError + 411, "CSA Stair", CSA_Tr("ERR_LAYER_LOCKED") & layerName
    End If
End Sub

Public Sub CSA_EnsureLayers()
    CSA_EnsureLayer CSA_LAYER_PREVIEW, 4, True
    ' Preview needs only one temporary layer. Existing CSA definitions stay intact.
End Sub

Public Sub CSA_MarkPreview(ByVal ent As Object)
    Dim app As Object, codes(0 To 1) As Integer, values(0 To 1) As Variant
    If ent.Layer <> CSA_LAYER_PREVIEW Then Exit Sub
    On Error Resume Next
    Set app = ThisDrawing.RegisteredApplications.Item(CSA_PREVIEW_APP)
    On Error GoTo 0
    If app Is Nothing Then Set app = ThisDrawing.RegisteredApplications.Add(CSA_PREVIEW_APP)
    codes(0) = 1001: values(0) = CSA_PREVIEW_APP
    codes(1) = 1000: values(1) = "v1"
    ent.SetXData codes, values
End Sub

Private Function CSA_IsPreview(ByVal ent As Object) As Boolean
    Dim codes As Variant, values As Variant, lyrName As String
    On Error Resume Next
    If ent Is Nothing Then Exit Function
    Err.Clear
    lyrName = CStr(ent.Layer)
    If Err.Number <> 0 Or lyrName <> CSA_LAYER_PREVIEW Then
        Err.Clear
        Exit Function
    End If
    ent.GetXData CSA_PREVIEW_APP, codes, values
    If Err.Number = 0 And IsArray(codes) Then CSA_IsPreview = True
    Err.Clear
End Function

Public Function CSA_SnapshotPreviewHandles() As Object
    Dim dict As Object, ent As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1
    If Not CSA_HostReady() Then
        Set CSA_SnapshotPreviewHandles = dict
        Exit Function
    End If
    For Each ent In ThisDrawing.ModelSpace
        If CSA_IsPreview(ent) Then
            On Error Resume Next
            dict(CStr(ent.Handle)) = True
            On Error GoTo 0
        End If
    Next ent
    Set CSA_SnapshotPreviewHandles = dict
End Function

Public Sub CSA_ClearPreview(Optional ByVal onlyHandles As Object = Nothing)
    Dim toDelete As Collection
    Dim ent As Object, lyr As Object
    Dim item As Variant, hnd As String
    If Not CSA_HostReady() Then Exit Sub
    Set toDelete = New Collection

    For Each ent In ThisDrawing.ModelSpace
        If CSA_IsPreview(ent) Then
            If onlyHandles Is Nothing Then
                toDelete.Add ent
            Else
                hnd = ""
                On Error Resume Next
                hnd = CStr(ent.Handle)
                On Error GoTo 0
                If Len(hnd) > 0 Then
                    If onlyHandles.Exists(hnd) Then toDelete.Add ent
                End If
            End If
        End If
    Next ent

    ' Verify every layer holding old preview entities is on/thawed/unlocked first.
    For Each item In toDelete
        Set lyr = ThisDrawing.Layers.Item(CStr(item.Layer))
        If lyr.Lock Or lyr.Freeze Or Not lyr.LayerOn Then
            Err.Raise vbObjectError + 412, "CSA Stair", CSA_Tr("ERR_PREV_LOCKED")
        End If
    Next item

    For Each item In toDelete
        item.Delete
    Next item
    ThisDrawing.Regen CSA_AC_ACTIVE_VIEWPORT
End Sub

Public Sub CSA_CleanPreviewCommand()
    If Not CSA_HostReady() Then Exit Sub
    CSA_ClearPreview
    MsgBox CSA_Tr("MSG_CLEAR_OK"), vbInformation, CSA_Tr("DLG_TITLE")
End Sub

Public Function CSA_NormalizeDimStyleName(ByVal styleName As String) As String
    ' Migrates legacy GB DimStyle names (e.g. "GB 25", "GB_50", "GB-100", "GB50") to CSA ("CSA 25", ...).
    Dim s As String
    s = Trim$(styleName)
    If UCase$(Left$(s, 3)) = "GB " Then
        CSA_NormalizeDimStyleName = "CSA " & Mid$(s, 4)
    ElseIf UCase$(Left$(s, 3)) = "GB_" Then
        CSA_NormalizeDimStyleName = "CSA_" & Mid$(s, 4)
    ElseIf UCase$(Left$(s, 3)) = "GB-" Then
        CSA_NormalizeDimStyleName = "CSA-" & Mid$(s, 4)
    ElseIf Len(s) >= 3 And UCase$(Left$(s, 2)) = "GB" And IsNumeric(Mid$(s, 3)) Then
        CSA_NormalizeDimStyleName = "CSA" & Mid$(s, 3)
    ElseIf StrComp(s, "GB", vbTextCompare) = 0 Then
        CSA_NormalizeDimStyleName = "CSA"
    Else
        CSA_NormalizeDimStyleName = s
    End If
End Function

Public Function CSA_EnsureDimStyle(ByVal doc As Object, ByVal styleName As String) As Boolean
    ' Ensures the requested CSA DimStyle exists in doc.DimStyles.
    ' When missing and a matching legacy GB DimStyle exists (e.g. "GB 25" for "CSA 25"),
    ' creates the CSA DimStyle and copies all formatting from the legacy GB style.
    Dim targetName As String, legacyName As String
    Dim existing As Object, legacyObj As Object, newObj As Object
    targetName = CSA_NormalizeDimStyleName(styleName)
    If Len(targetName) = 0 Then Exit Function

    On Error Resume Next
    Set existing = doc.DimStyles.Item(targetName)
    If Not existing Is Nothing Then
        CSA_EnsureDimStyle = True
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear

    If UCase$(Left$(targetName, 4)) = "CSA " Then
        legacyName = "GB " & Mid$(targetName, 5)
    ElseIf UCase$(Left$(targetName, 4)) = "CSA_" Then
        legacyName = "GB_" & Mid$(targetName, 5)
    ElseIf UCase$(Left$(targetName, 4)) = "CSA-" Then
        legacyName = "GB-" & Mid$(targetName, 5)
    ElseIf Len(targetName) >= 4 And UCase$(Left$(targetName, 3)) = "CSA" And IsNumeric(Mid$(targetName, 4)) Then
        legacyName = "GB" & Mid$(targetName, 4)
    Else
        legacyName = ""
    End If

    Set legacyObj = Nothing
    If Len(legacyName) > 0 Then Set legacyObj = doc.DimStyles.Item(legacyName)
    Err.Clear

    Set newObj = doc.DimStyles.Add(targetName)
    If Not newObj Is Nothing Then
        If Not legacyObj Is Nothing Then
            newObj.CopyFrom legacyObj
        Else
            newObj.CopyFrom doc.ActiveDimStyle
        End If
        CSA_EnsureDimStyle = True
    End If
    Err.Clear
    On Error GoTo 0
End Function
