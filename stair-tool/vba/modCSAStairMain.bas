Attribute VB_Name = "modCSAStairMain"
Option Explicit

Public gCSAStair As CSAStairInput
Public gCSAPendingAction As String
Public gCSAActiveController As clsCSAStairFormController

Public Sub CSA_StairTools()
    Dim actionName As String
    If Not CSA_HostReady() Then Exit Sub
    If Len(gCSAStair.StairName) = 0 Then gCSAStair = CSA_DefaultInput()
    gCSAPendingAction = ""
    Set gCSAActiveController = Nothing
    Load frmCSAStair
    Do
        gCSAPendingAction = ""
        If Not gCSAActiveController Is Nothing Then gCSAActiveController.PrepareForShow
        frmCSAStair.Show
        actionName = gCSAPendingAction
        If Len(actionName) = 0 Then Exit Do
        If gCSAActiveController Is Nothing Then Exit Do
        gCSAActiveController.RunPendingAction actionName
    Loop
    If Not gCSAActiveController Is Nothing Then
        On Error Resume Next
        Unload frmCSAStair
        On Error GoTo 0
    End If
    Set gCSAActiveController = Nothing
End Sub

Public Sub DST()
    CSA_StairTools
End Sub

Public Sub CSA_STAIRDRAW()
    CSA_StairTools
End Sub

Public Sub CSA_STAIRPREVIEW()
    If Len(gCSAStair.StairName) = 0 Then gCSAStair = CSA_DefaultInput()
    CSA_RenderPreview gCSAStair
End Sub

Public Sub CSA_StairPreviewCommand()
    If Len(gCSAStair.StairName) = 0 Then gCSAStair = CSA_DefaultInput()
    CSA_RenderPreview gCSAStair
End Sub
