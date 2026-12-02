Attribute VB_Name = "modCSAStairTypes"
Option Explicit

' Native CSA layer names (migrated from GB -> CSA per CSA Drawing Data standard).
Public Const CSA_LAYER_PREVIEW As String = "CSA-PREVIEW"
Public Const CSA_LAYER_GRID As String = "01-CSA-Grid"
Public Const CSA_LAYER_DIM As String = "04-CSA-Dim"
Public Const CSA_LAYER_HATCH As String = "05-CSA-Hatch"
Public Const CSA_LAYER_PLAN As String = "06-CSA-Slab-bor"
Public Const CSA_LAYER_BEAM As String = "09-CSA-Beam"
Public Const CSA_LAYER_TEXT As String = "10-CSA-Text"
Public Const CSA_LAYER_LEVEL As String = "11-CSA-Cao Do"
Public Const CSA_LAYER_SYMBOL As String = "12-CSA-Ky hieu"
Public Const CSA_LAYER_REBAR As String = "18-CSA-Reinf"
Public Const CSA_LAYER_TIE As String = "19-CSA-Tie"
Public Const CSA_LAYER_NOTE As String = "20-CSA-GC"
Public Const CSA_LAYER_CONCRETE As String = "21-CSA-BD"
Public Const CSA_LAYER_CUT As String = "22-CSA-NC"
Public Const CSA_PREVIEW_APP As String = "CSA_STAIR_PREVIEW"
Public Const CSA_FINAL_APP As String = "CSA_STAIR_FINAL"

Public Const CSA_VIEW_SECTION As String = "SECTION"
Public Const CSA_VIEW_PLAN As String = "PLAN"

Public Const CSA_TYPE_TWO_FLIGHT As String = "Two Flight (With Landing)"
Public Const CSA_TYPE_THREE_FLIGHT As String = "Three Flight"
Public Const CSA_TYPE_SINGLE_FLIGHT As String = "Single Flight"

Public CSA_RenderLayer As String

Public Type CSAStairInput
    StairName As String
    StairType As String
    FloorHeight As Double
    BottomElevation As Double
    TopElevation As Double
    Width As Double
    Riser As Double
    Tread As Double
    Landing As Double
    UpperLanding As Double
    WellGap As Double
    SupportWidth As Double
    Slab As Double
    ScaleText As String
    DimStyleName As String
    SectionMark As String
    StartDirection As String
    InsertX As Double
    InsertY As Double
    Flight1Risers As Long
    Flight2Risers As Long
    Flight3Risers As Long
    DrawDimensions As Boolean
    PreviewRebar As Boolean
    CreateLayers As Boolean
    OpenExcel As Boolean
    ExcelPath As String
    ' Lisp v5.6 Section presentation & detailing options
    TitleHeightMm As Double
    DimSpacingMm As Double
    DotBlankSizeMm As Double
    TickSizeMm As Double
    DrawOverallWidth As Boolean
    DrawConcreteDetails As Boolean
    DrawElevations As Boolean
    DrawSectionSymbol As Boolean
    DrawStepCounts As Boolean
    SupportSummary As String
    ' Lisp v5.6 Rebar detailing parameters (BJ28:BJ41)
    CoverMm As Double
    FlightWidthMm As Double
    LandingWidthMm As Double
    LowerLandingBar As String     ' BJ32
    UpperLandingBar As String     ' BJ33
    FlightBotBar As String        ' BJ34
    FlightTopBar As String        ' BJ35
    DistBar As String             ' BJ36
    RebarLayers As Long           ' BJ37 (1 or 2)
    AnchorFactor As Double        ' BJ38
    StartBarMark As Long          ' BJ39
    MemberCount As Long           ' BJ40
    BarSymbol As String           ' "%%C" or "T"
    BeamDownstand As Double
    ' Excel 24-point contract payload (Cau Thang Tools BY2:CA25 + 8 metadata + 7 options)
    HasExcelCoords As Boolean
    ExcelPointCount As Long
    ExcelRawX(0 To 23) As Double
    ExcelRawY(0 To 23) As Double
    ExcelH19 As Double
    ExcelZ19 As Double
    ExcelBA19 As Double
    ExcelD31 As Double
    ExcelD33 As Double
    ExcelBU21 As Double
    ExcelBU22 As Double
    ExcelAO27 As Double
    ExcelLowerSteps As Long       ' U28
    ExcelFlightSteps As Long      ' AI23
    ExcelRiserInput As Double     ' AV21
    HasUpperLandingBars As Boolean ' Z23
    HasLowerLandingBars As Boolean ' Z24
    HasUpperLandingDots As Boolean ' Z25
    HasLowerLandingDots As Boolean ' Z26
End Type

Public Type CSAFlight
    StartX As Double
    StartY As Double
    StartZ As Double
    Angle As Double
    RiserCount As Long
    Riser As Double
    Tread As Double
    Width As Double
    RunLength As Double
End Type

Public Type CSAPoint
    X As Double
    Y As Double
    Z As Double
End Type

Public Sub CSA_InitRenderState()
    CSA_RenderLayer = CSA_LAYER_PREVIEW
End Sub

Public Function CSA_DefaultInput() As CSAStairInput
    Dim v As CSAStairInput
    v.StairName = "ST-01"
    v.StairType = CSA_TYPE_TWO_FLIGHT
    v.BottomElevation = 0#
    v.TopElevation = 3.6
    v.FloorHeight = 3600#
    v.Width = 1200#
    v.Riser = 150#
    v.Tread = 300#
    v.Landing = 1500#
    v.UpperLanding = 1500#
    v.WellGap = 200#
    v.SupportWidth = 200#
    v.Slab = 200#
    v.ScaleText = "1:50"
    v.DimStyleName = "GB 25"
    v.SectionMark = "1-1"
    v.StartDirection = "UP"
    v.InsertX = 0#
    v.InsertY = 0#
    v.Flight1Risers = 12
    v.Flight2Risers = 12
    v.Flight3Risers = 0
    v.DrawDimensions = True
    v.PreviewRebar = True
    v.CreateLayers = True
    v.OpenExcel = False
    v.ExcelPath = ""
    v.TitleHeightMm = 200#
    v.DimSpacingMm = 400#
    v.DotBlankSizeMm = 60#
    v.TickSizeMm = 100#
    v.DrawOverallWidth = True
    v.DrawConcreteDetails = True
    v.DrawElevations = True
    v.DrawSectionSymbol = True
    v.DrawStepCounts = True
    v.SupportSummary = "Parametric"
    v.CoverMm = 25#
    v.FlightWidthMm = 1200#
    v.LandingWidthMm = 2200#
    v.LowerLandingBar = "12a150"
    v.UpperLandingBar = "12a150"
    v.FlightBotBar = "12a150"
    v.FlightTopBar = "12a150"
    v.DistBar = "10a200"
    v.RebarLayers = 2
    v.AnchorFactor = 30#
    v.StartBarMark = 1
    v.MemberCount = 1
    v.BarSymbol = "%%C"
    v.BeamDownstand = 250#
    v.HasExcelCoords = False
    v.ExcelPointCount = 0
    v.ExcelLowerSteps = 0
    v.ExcelFlightSteps = 12
    v.ExcelRiserInput = 150#
    v.HasUpperLandingBars = True
    v.HasLowerLandingBars = True
    v.HasUpperLandingDots = True
    v.HasLowerLandingDots = True
    CSA_DefaultInput = v
End Function

Public Function CSA_TotalRisers(ByRef v As CSAStairInput) As Long
    Select Case v.StairType
        Case CSA_TYPE_SINGLE_FLIGHT
            CSA_TotalRisers = v.Flight1Risers
        Case CSA_TYPE_THREE_FLIGHT
            CSA_TotalRisers = v.Flight1Risers + v.Flight2Risers + v.Flight3Risers
        Case Else
            CSA_TotalRisers = v.Flight1Risers + v.Flight2Risers
    End Select
End Function

Public Sub CSA_DistributeRisers(ByRef v As CSAStairInput)
    Dim total As Long
    If v.Riser <= 0# Or v.FloorHeight <= 0# Then Exit Sub
    total = CLng(Int(v.FloorHeight / v.Riser + 0.5))
    If total < 1 Then total = 1
    Select Case v.StairType
        Case CSA_TYPE_SINGLE_FLIGHT
            v.Flight1Risers = total
            v.Flight2Risers = 0
            v.Flight3Risers = 0
        Case CSA_TYPE_THREE_FLIGHT
            v.Flight1Risers = CLng(Int(total / 3#))
            If v.Flight1Risers < 1 Then v.Flight1Risers = 1
            v.Flight2Risers = CLng(Int((total - v.Flight1Risers) / 2#))
            If v.Flight2Risers < 1 Then v.Flight2Risers = 1
            v.Flight3Risers = total - v.Flight1Risers - v.Flight2Risers
            If v.Flight3Risers < 1 Then v.Flight3Risers = 1
        Case Else
            v.Flight1Risers = CLng(Int(total / 2#))
            If v.Flight1Risers < 1 Then v.Flight1Risers = 1
            v.Flight2Risers = total - v.Flight1Risers
            If v.Flight2Risers < 1 Then v.Flight2Risers = 1
            v.Flight3Risers = 0
    End Select
End Sub
