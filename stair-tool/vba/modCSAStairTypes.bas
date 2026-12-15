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

' Dot rebar block ("CHAM THEP" @ 0.65 slab / 0.85 beam, 10 mm from longitudinal bar),
' Plan section-cut block ("MATCATSAN1"), native Leader scale, and printed scale-text height (2.5 mm)
Public Const CSA_BLOCK_DOT As String = "CHAM THEP"
Public Const CSA_BLOCK_MATCAT As String = "MATCATSAN1"
Public Const CSA_DOT_BLOCK_SCALE As Double = 0.65#
Public Const CSA_BEAM_DOT_BLOCK_SCALE As Double = 0.85#
Public Const CSA_DOT_OFFSET_MM As Double = 10#
Public Const CSA_LEADER_SCALE As Double = 0.25#
Public Const CSA_SCALE_PAPER_TEXT_MM As Double = 2.5#

Public Const CSA_VIEW_SECTION As String = "SECTION"
Public Const CSA_VIEW_PLAN As String = "PLAN"

Public Const CSA_TYPE_TWO_FLIGHT As String = "Two Flight (With Landing)"
Public Const CSA_TYPE_THREE_FLIGHT As String = "Three Flight"
Public Const CSA_TYPE_SINGLE_FLIGHT As String = "Single Flight"

Public CSA_RenderLayer As String

Public Type CSAGridRef
    coord As Double
    label As String
End Type

Public gCSACachedSecGrids() As CSAGridRef
Public gCSACachedSecGridCount As Long

Public Type CSAStairInput
    ' General identity & elevations (100% configured on UI; zero Excel dependency)
    StairName As String
    StairType As String
    SectionMark As String
    BottomElevation As Double
    TopElevation As Double
    FloorHeight As Double
    ScaleText As String
    DimStyleName As String
    StartDirection As String
    InsertX As Double
    InsertY As Double

    ' Section Concrete & Support Beam Geometry (generates exact 24-pt Lisp v5.6 polygon)
    LowerLandingLen As Double     ' L1 (horizontal lower landing span, mm)
    FlightRunLen As Double        ' L2 (horizontal inclined flight run, mm)
    UpperLandingLen As Double     ' L3 (horizontal upper landing span, mm)
    LowerSteps As Long            ' Neck riser count at lower joint (0 = flush)
    FlightSteps As Long           ' Inclined flight step count (> 0)
    TreadMode As String           ' "AUTO" (L2 / FlightSteps) or "FIXED" (fixed tread width)
    InclinedSlab As Double        ' Perpendicular inclined waist thickness (mm)
    LowerSlab As Double           ' Lower landing slab thickness (mm)
    UpperSlab As Double           ' Upper landing slab thickness (mm)
    LowOuterBeamW As Double       ' Lower outer beam width (0 = no outer beam)
    LowBeamClearSpan As Double    ' Clear distance from lower outer beam to inner beam
    LowInnerBeamW As Double       ' Lower inner / starter support beam width (0 = no support beam)
    LowBeamDownstand As Double    ' Lower beam total height including horizontal slab (mm)
    LowOuterBeamAlign As String   ' "TOP" (downstand, flush top) or "BOTTOM" (upstand, flush soffit)
    UpInnerBeamW As Double        ' Upper inner support beam width (0 = no support beam)
    UpOuterBeamW As Double        ' Upper outer beam width (0 = no outer beam)
    UpBeamDownstand As Double     ' Upper beam total height including horizontal slab (mm)
    UpOuterBeamAlign As String    ' "TOP" (downstand, flush top) or "BOTTOM" (upstand, flush soffit)

    ' Plan View parameters (kept in sync with general & section geometry)
    Width As Double
    Riser As Double
    Tread As Double
    Landing As Double
    UpperLanding As Double
    WellGap As Double
    SupportWidth As Double
    Slab As Double
    Flight1Risers As Long
    Flight2Risers As Long
    Flight3Risers As Long
    PlanStepNumMode As String     ' "ALL" (1,2,3...), "ODD" (1,3,5...), or "OFF"
    PlanShowHiddenSteps As Boolean ' True = dashed hidden steps above cut plane
    PlanCutBothEnds As Boolean    ' False = 1-end MATCATSAN1 + hook; True = 2-end MATCATSAN1
    PlanPickGridAxes As Boolean   ' True = prompt user to pick CAD grid lines on Plan draw
    PlanWallThicknessMm As Double ' Optional side wall thickness (mm; 0 = off)

    ' Master switches & Lisp v5.6 Section presentation options
    DrawDimensions As Boolean
    PreviewRebar As Boolean
    CreateLayers As Boolean
    TitleHeightMm As Double
    DimSpacingMm As Double
    DotBlankSizeMm As Double
    TickSizeMm As Double
    DrawOverallWidth As Boolean
    DrawConcreteDetails As Boolean
    DrawElevations As Boolean
    DrawSectionSymbol As Boolean
    DrawStepCounts As Boolean
    DrawSectionGrids As Boolean   ' True = draw vertical grid axes on Section & tie bottom overall dim
    SupportSummary As String

    ' Rebar detailing parameters (100% configured on UI)
    CoverMm As Double
    FlightWidthMm As Double
    LandingWidthMm As Double
    LowerLandingBar As String
    UpperLandingBar As String
    FlightBotBar As String
    FlightTopBar As String
    DistBar As String
    NeckLongBar As String         ' Lower neck longitudinal bars (e.g. "4d8", "4d10", "10")
    NeckTieBar As String          ' Lower neck stirrup bar (e.g. "8a200")
    RebarLayers As Long           ' 1 or 2
    AnchorFactor As Double        ' x d (e.g. 30 for 30d)
    StartBarMark As Long
    MemberCount As Long
    BarSymbol As String           ' "%%C" or "T"
    HasUpperLandingBars As Boolean
    HasLowerLandingBars As Boolean
    HasUpperLandingDots As Boolean
    HasLowerLandingDots As Boolean
    LowerJointMode As String      ' "Crossed" (alternate across beam/slab) or "BeamDrop"
    UpperJointMode As String      ' "Auto", "Flush", or "BeamDrop"
    DrawEndHooks As Boolean       ' True = 30 deg / 2d hooks; False = clean straight ends
    DrawNeckStirrups As Boolean   ' True = R4 rounded neck stirrup + 4 corner bars when beam-free lower neck > 100
    FitAnchorToBeam As Boolean    ' True = fit anchor to concrete/beam (>= 50 mm above soffit / below top)
    DrawBeamSections As Boolean   ' True = draw DT1..DT4 beam cross-section details beside stair section
    StepDrawMode As String        ' "NONE", "RC" (21-CSA-BD), or "BRICK" (05-CSA-Hatch, AR-B88)
    HatchScale As Double          ' Pattern scale for AR-CONC / AR-B88 hatches (default = scale / 2)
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

Public Sub CSA_ClearCachedSecGrids()
    gCSACachedSecGridCount = 0
    Erase gCSACachedSecGrids
End Sub

Public Sub CSA_SetCachedSecGrids(ByRef refs() As CSAGridRef, ByVal cnt As Long)
    Dim i As Long
    If cnt <= 0 Then
        CSA_ClearCachedSecGrids
        Exit Sub
    End If
    ReDim gCSACachedSecGrids(0 To cnt - 1)
    For i = 0 To cnt - 1
        gCSACachedSecGrids(i) = refs(i)
    Next i
    gCSACachedSecGridCount = cnt
End Sub

Public Function CSA_ParseScaleDenom(ByVal scaleText As String) As Double
    Dim s As String, pos As Long, tail As String, v As Double
    s = Trim$(scaleText)
    pos = InStr(1, s, ":")
    If pos = 0 Then pos = InStr(1, s, "/")
    If pos > 0 Then
        tail = Trim$(Mid$(s, pos + 1))
    Else
        tail = s
    End If
    On Error Resume Next
    v = CDbl(Replace(tail, ",", "."))
    On Error GoTo 0
    If v <= 0# Then v = 25#
    CSA_ParseScaleDenom = v
End Function

Public Function CSA_FormatScaleSlash(ByVal scaleText As String) As String
    Dim d As Double
    d = CSA_ParseScaleDenom(scaleText)
    CSA_FormatScaleSlash = "1/" & CSA_FormatMTextNum(d)
End Function

Public Function CSA_FormatMTextNum(ByVal val As Double) As String
    Dim s As String
    s = Replace(Format$(val, "0.##"), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    CSA_FormatMTextNum = s
End Function

Public Function CSA_ScaleLineHeightMm(ByVal scaleText As String) As Double
    ' Matches printed rebar callout text height (2.5 mm on paper):
    ' TL 1/25 -> 62.5 mm; TL 1/50 -> 125 mm; TL 1/100 -> 250 mm.
    CSA_ScaleLineHeightMm = CSA_SCALE_PAPER_TEXT_MM * CSA_ParseScaleDenom(scaleText)
End Function

Public Function CSA_BuildTitleScaleMText(ByVal titleLine As String, ByVal scaleLine As String, _
                                         ByVal scaleText As String) As String
    ' Underlined title line + RED (\C1;) scale line at exact printed height (2.5 * scaleDenom mm).
    Dim scaleH As String
    scaleH = CSA_FormatMTextNum(CSA_ScaleLineHeightMm(scaleText))
    CSA_BuildTitleScaleMText = "\L" & titleLine & "\l\P\C1;\H" & scaleH & ";" & scaleLine
End Function

Public Function CSA_AutoLowerClearSpan(ByRef v As CSAStairInput) As Double
    ' Computes clean lower clear span from L1, beam widths, slab thickness and neck steps
    ' so lower inner beam never detaches under the inclined flight or bloats the lower neck.
    Dim beamRightX As Double, clearSpan As Double, neckExt As Double
    If v.LowInnerBeamW <= 0.5 Then
        clearSpan = v.LowerLandingLen - v.LowOuterBeamW
    ElseIf v.LowerSteps > 0 Then
        neckExt = IIf(v.InclinedSlab < v.LowInnerBeamW, v.InclinedSlab, v.LowInnerBeamW)
        beamRightX = v.LowerLandingLen + neckExt
        clearSpan = beamRightX - v.LowInnerBeamW - v.LowOuterBeamW
    Else
        clearSpan = v.LowerLandingLen - v.LowOuterBeamW - v.LowInnerBeamW
    End If
    If clearSpan < 0# Then clearSpan = 0#
    CSA_AutoLowerClearSpan = clearSpan
End Function

Public Function CSA_DefaultInput() As CSAStairInput
    Dim v As CSAStairInput
    v.StairName = "THANG T1-T2"
    v.StairType = CSA_TYPE_TWO_FLIGHT
    v.SectionMark = "1-1"
    v.BottomElevation = 0.05
    v.TopElevation = 2.25
    v.FloorHeight = 2200#
    v.ScaleText = "1:25"
    v.DimStyleName = "CSA 25"
    v.StartDirection = "UP"
    v.InsertX = 0#
    v.InsertY = 0#

    ' Concrete & beams defaults: LowBeamDownstand/UpBeamDownstand store TOTAL beam height
    ' (including landing slab thickness, e.g. 500 mm = 120 mm slab + 380 mm drop/rise).
    v.LowerLandingLen = 2000#
    v.FlightRunLen = 3000#
    v.UpperLandingLen = 1500#
    v.LowerSteps = 2
    v.FlightSteps = 12
    v.TreadMode = "AUTO"
    v.InclinedSlab = 120#
    v.LowerSlab = 120#
    v.UpperSlab = 120#
    v.LowOuterBeamW = 200#
    v.LowInnerBeamW = 250#
    v.LowBeamClearSpan = CSA_AutoLowerClearSpan(v)
    v.LowBeamDownstand = 500#
    v.LowOuterBeamAlign = "TOP"
    v.UpInnerBeamW = 200#
    v.UpOuterBeamW = 200#
    v.UpBeamDownstand = 500#
    v.UpOuterBeamAlign = "TOP"

    ' Plan view defaults synced with FloorHeight = 2200 (14 risers = 7 + 7)
    v.FlightWidthMm = 1260#
    v.LandingWidthMm = 2200#
    v.Width = v.FlightWidthMm
    v.Riser = v.FloorHeight / CDbl(v.LowerSteps + v.FlightSteps)
    v.Tread = v.FlightRunLen / CDbl(v.FlightSteps)
    v.Landing = v.UpperLandingLen
    v.UpperLanding = v.UpperLandingLen
    v.WellGap = 200#
    v.SupportWidth = v.LowOuterBeamW
    v.Slab = v.InclinedSlab
    v.Flight1Risers = 7
    v.Flight2Risers = 7
    v.Flight3Risers = 0
    v.PlanStepNumMode = "ALL"
    v.PlanShowHiddenSteps = True
    v.PlanCutBothEnds = False
    v.PlanPickGridAxes = True
    v.PlanWallThicknessMm = 200#

    ' Display & section options
    v.DrawDimensions = True
    v.PreviewRebar = True
    v.CreateLayers = True
    v.TitleHeightMm = 200#
    v.DimSpacingMm = 400#
    v.DotBlankSizeMm = 150#
    v.TickSizeMm = 100#
    v.DrawOverallWidth = True
    v.DrawConcreteDetails = True
    v.DrawElevations = True
    v.DrawSectionSymbol = True
    v.DrawStepCounts = True
    v.DrawSectionGrids = True
    v.SupportSummary = "Lower: Beam (Crossed) | Upper: Beam"

    ' Rebar detailing defaults
    v.CoverMm = 15#
    v.LowerLandingBar = "12a150"
    v.UpperLandingBar = "12a150"
    v.FlightBotBar = "12a150"
    v.FlightTopBar = "12a150"
    v.DistBar = "12a100"
    v.NeckLongBar = "4d8"
    v.NeckTieBar = "8a200"
    v.RebarLayers = 2
    v.AnchorFactor = 30#
    v.StartBarMark = 1
    v.MemberCount = 1
    v.BarSymbol = "%%C"
    v.HasUpperLandingBars = True
    v.HasLowerLandingBars = True
    v.HasUpperLandingDots = True
    v.HasLowerLandingDots = True
    v.LowerJointMode = "Crossed"
    v.UpperJointMode = "Auto"
    v.DrawEndHooks = False
    v.DrawNeckStirrups = False
    v.FitAnchorToBeam = False
    v.DrawBeamSections = True
    v.StepDrawMode = "NONE"
    v.HatchScale = CSA_ParseScaleDenom(v.ScaleText) / 2#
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
