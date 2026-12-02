Attribute VB_Name = "modCSAStairPreview"
Option Explicit

Public Sub CSA_RenderPreview(ByRef v As CSAStairInput)
    Dim message As String, planMsg As String
    Dim planInput As CSAStairInput
    Dim oldPrev As Object
    If Not CSA_HostReady() Then Exit Sub
    If Not CSA_ValidateSectionPreflight(v, message) Then
        MsgBox message, vbExclamation, "CSA Stair Drawing"
        Exit Sub
    End If
    Set oldPrev = CSA_SnapshotPreviewHandles()
    CSA_InitRenderState
    CSA_RenderLayer = CSA_LAYER_PREVIEW
    CSA_EnsureLayers
    ' Draw new Section preview first (ignoring old preview in collision obstacles);
    ' replace old preview ONLY after new geometry succeeds (matching Lisp v5.6).
    CSA_DrawSectionModel v, True, oldPrev
    If CSA_ValidateInput(v, planMsg) Then
        ' Draw Plan View preview offset cleanly above Section upper dim chain
        planInput = v
        planInput.InsertY = v.InsertY + v.FloorHeight + 2400#
        CSA_DrawPlanModel planInput, True
    End If
    CSA_ClearPreview oldPrev
    ThisDrawing.Regen CSA_AC_ACTIVE_VIEWPORT
    ThisDrawing.Application.ZoomExtents
End Sub

Public Sub CSA_DrawSectionFinal(ByRef v As CSAStairInput)
    Dim message As String
    Dim oldPrev As Object
    If Not CSA_HostReady() Then Exit Sub
    If Not CSA_ValidateSectionPreflight(v, message) Then
        MsgBox message, vbExclamation, "CSA Stair Drawing"
        Exit Sub
    End If
    Set oldPrev = CSA_SnapshotPreviewHandles()
    CSA_InitRenderState
    CSA_RenderLayer = CSA_LAYER_CONCRETE
    CSA_EnsureLayer CSA_LAYER_CONCRETE, CSA_DefaultLayerColor(CSA_LAYER_CONCRETE), v.CreateLayers
    ' Draw final section on CSA layers first; delete old preview ONLY after success.
    CSA_DrawSectionModel v, False, oldPrev
    CSA_ClearPreview
    ThisDrawing.Regen CSA_AC_ACTIVE_VIEWPORT
End Sub

Public Sub CSA_DrawPlanFinal(ByRef v As CSAStairInput)
    Dim message As String
    If Not CSA_HostReady() Then Exit Sub
    If Not CSA_ValidateInput(v, message) Then
        MsgBox message, vbExclamation, "CSA Stair Drawing"
        Exit Sub
    End If
    CSA_InitRenderState
    CSA_RenderLayer = CSA_LAYER_PLAN
    CSA_EnsureLayer CSA_LAYER_PLAN, CSA_DefaultLayerColor(CSA_LAYER_PLAN), v.CreateLayers
    CSA_DrawPlanModel v, False
    CSA_ClearPreview
    ThisDrawing.Regen CSA_AC_ACTIVE_VIEWPORT
End Sub
