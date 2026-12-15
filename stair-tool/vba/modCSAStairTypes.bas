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
Public Const CSA_BLOCK_GRID_BUBBLE As String = "KH"
Public Const CSA_DOT_BLOCK_SCALE As Double = 0.65#
Public Const CSA_BEAM_DOT_BLOCK_SCALE As Double = 0.85#
Public Const CSA_DOT_OFFSET_MM As Double = 10#
Public Const CSA_LEADER_SCALE As Double = 0.25#
Public Const CSA_SCALE_PAPER_TEXT_MM As Double = 2.5#
Public Const CSA_GRID_TEXT_PAPER_MM As Double = 3.5#
Public Const CSA_PLAN_SYM_SCALE_MULT As Double = 1.4#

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
    PlanWallLeft As Boolean       ' True = draw left side wall (top wall on 1-flight)
    PlanWallRight As Boolean      ' True = draw right side wall (bottom wall on 1-flight)
    PlanRotate90 As Boolean       ' True = rotate Plan View orientation by 90 degrees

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
    HideSectionBeamDims As Boolean ' True = skip beam width & height dims on Section (DT beams)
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

    ' Plan view defaults synced 1:1 with Section FlightSteps per flight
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
    v.Flight1Risers = v.LowerSteps + v.FlightSteps
    v.Flight2Risers = v.Flight1Risers
    v.Flight3Risers = 0
    v.PlanStepNumMode = "ALL"
    v.PlanShowHiddenSteps = True
    v.PlanCutBothEnds = False
    v.PlanPickGridAxes = True
    v.PlanWallThicknessMm = 200#
    v.PlanWallLeft = True
    v.PlanWallRight = True
    v.PlanRotate90 = False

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
    v.HideSectionBeamDims = False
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
    ' Section represents 1 cut flight (Flight 1); Flight 2/3 are display-only on Plan View.
    CSA_TotalRisers = v.Flight1Risers
End Function

Public Sub CSA_DistributeRisers(ByRef v As CSAStairInput)
    ' Section draws 1 cut flight (LowerSteps + FlightSteps, including the final concrete
    ' riser onto the upper landing). That exact total is Flight 1 on Plan View; Flight 2/3
    ' are display-only on Plan View and never added into single-flight rise validation.
    Dim flSteps As Long
    If v.LowerSteps + v.FlightSteps > 0 Then
        flSteps = v.LowerSteps + v.FlightSteps
    ElseIf v.Riser > 0# And v.FloorHeight > 0# Then
        flSteps = CLng(Int(v.FloorHeight / v.Riser + 0.5))
    Else
        flSteps = 12
    End If
    If flSteps < 1 Then flSteps = 1
    Select Case v.StairType
        Case CSA_TYPE_SINGLE_FLIGHT
            v.Flight1Risers = flSteps
            v.Flight2Risers = 0
            v.Flight3Risers = 0
        Case CSA_TYPE_THREE_FLIGHT
            v.Flight1Risers = flSteps
            v.Flight2Risers = IIf(flSteps \ 2 >= 2, flSteps \ 2, 2)
            v.Flight3Risers = flSteps
        Case Else
            v.Flight1Risers = flSteps
            v.Flight2Risers = flSteps
            v.Flight3Risers = 0
    End Select
End Sub

Public Sub CSA_SaveUserSettings(ByRef v As CSAStairInput)
    ' Persists all user-edited parameters across sessions using VBA Registry storage.
    Const APP_KEY As String = "CSA_StairTool"
    Const SEC_KEY As String = "LastState"
    On Error Resume Next
    SaveSetting APP_KEY, SEC_KEY, "HasSaved", "1"
    SaveSetting APP_KEY, SEC_KEY, "StairName", v.StairName
    SaveSetting APP_KEY, SEC_KEY, "StairType", v.StairType
    SaveSetting APP_KEY, SEC_KEY, "SectionMark", v.SectionMark
    SaveSetting APP_KEY, SEC_KEY, "BottomElevation", CSA_FormatMTextNum(v.BottomElevation)
    SaveSetting APP_KEY, SEC_KEY, "TopElevation", CSA_FormatMTextNum(v.TopElevation)
    SaveSetting APP_KEY, SEC_KEY, "ScaleText", v.ScaleText
    SaveSetting APP_KEY, SEC_KEY, "DimStyleName", v.DimStyleName
    SaveSetting APP_KEY, SEC_KEY, "StartDirection", v.StartDirection
    SaveSetting APP_KEY, SEC_KEY, "LowerLandingLen", CSA_FormatMTextNum(v.LowerLandingLen)
    SaveSetting APP_KEY, SEC_KEY, "FlightRunLen", CSA_FormatMTextNum(v.FlightRunLen)
    SaveSetting APP_KEY, SEC_KEY, "UpperLandingLen", CSA_FormatMTextNum(v.UpperLandingLen)
    SaveSetting APP_KEY, SEC_KEY, "LowerSteps", CStr(v.LowerSteps)
    SaveSetting APP_KEY, SEC_KEY, "FlightSteps", CStr(v.FlightSteps)
    SaveSetting APP_KEY, SEC_KEY, "TreadMode", v.TreadMode
    SaveSetting APP_KEY, SEC_KEY, "Tread", CSA_FormatMTextNum(v.Tread)
    SaveSetting APP_KEY, SEC_KEY, "InclinedSlab", CSA_FormatMTextNum(v.InclinedSlab)
    SaveSetting APP_KEY, SEC_KEY, "LowerSlab", CSA_FormatMTextNum(v.LowerSlab)
    SaveSetting APP_KEY, SEC_KEY, "UpperSlab", CSA_FormatMTextNum(v.UpperSlab)
    SaveSetting APP_KEY, SEC_KEY, "LowOuterBeamW", CSA_FormatMTextNum(v.LowOuterBeamW)
    SaveSetting APP_KEY, SEC_KEY, "LowBeamClearSpan", CSA_FormatMTextNum(v.LowBeamClearSpan)
    SaveSetting APP_KEY, SEC_KEY, "LowInnerBeamW", CSA_FormatMTextNum(v.LowInnerBeamW)
    SaveSetting APP_KEY, SEC_KEY, "LowBeamDownstand", CSA_FormatMTextNum(v.LowBeamDownstand)
    SaveSetting APP_KEY, SEC_KEY, "LowOuterBeamAlign", v.LowOuterBeamAlign
    SaveSetting APP_KEY, SEC_KEY, "UpInnerBeamW", CSA_FormatMTextNum(v.UpInnerBeamW)
    SaveSetting APP_KEY, SEC_KEY, "UpOuterBeamW", CSA_FormatMTextNum(v.UpOuterBeamW)
    SaveSetting APP_KEY, SEC_KEY, "UpBeamDownstand", CSA_FormatMTextNum(v.UpBeamDownstand)
    SaveSetting APP_KEY, SEC_KEY, "UpOuterBeamAlign", v.UpOuterBeamAlign
    SaveSetting APP_KEY, SEC_KEY, "FlightWidthMm", CSA_FormatMTextNum(v.FlightWidthMm)
    SaveSetting APP_KEY, SEC_KEY, "LandingWidthMm", CSA_FormatMTextNum(v.LandingWidthMm)
    SaveSetting APP_KEY, SEC_KEY, "Landing", CSA_FormatMTextNum(v.Landing)
    SaveSetting APP_KEY, SEC_KEY, "WellGap", CSA_FormatMTextNum(v.WellGap)
    SaveSetting APP_KEY, SEC_KEY, "Flight1Risers", CStr(v.Flight1Risers)
    SaveSetting APP_KEY, SEC_KEY, "Flight2Risers", CStr(v.Flight2Risers)
    SaveSetting APP_KEY, SEC_KEY, "Flight3Risers", CStr(v.Flight3Risers)
    SaveSetting APP_KEY, SEC_KEY, "PlanStepNumMode", v.PlanStepNumMode
    SaveSetting APP_KEY, SEC_KEY, "PlanShowHiddenSteps", IIf(v.PlanShowHiddenSteps, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "PlanPickGridAxes", IIf(v.PlanPickGridAxes, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "PlanWallThicknessMm", CSA_FormatMTextNum(v.PlanWallThicknessMm)
    SaveSetting APP_KEY, SEC_KEY, "PlanWallLeft", IIf(v.PlanWallLeft, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "PlanWallRight", IIf(v.PlanWallRight, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "PlanRotate90", IIf(v.PlanRotate90, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawDimensions", IIf(v.DrawDimensions, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "PreviewRebar", IIf(v.PreviewRebar, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "CreateLayers", IIf(v.CreateLayers, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "TitleHeightMm", CSA_FormatMTextNum(v.TitleHeightMm)
    SaveSetting APP_KEY, SEC_KEY, "DimSpacingMm", CSA_FormatMTextNum(v.DimSpacingMm)
    SaveSetting APP_KEY, SEC_KEY, "DotBlankSizeMm", CSA_FormatMTextNum(v.DotBlankSizeMm)
    SaveSetting APP_KEY, SEC_KEY, "TickSizeMm", CSA_FormatMTextNum(v.TickSizeMm)
    SaveSetting APP_KEY, SEC_KEY, "DrawOverallWidth", IIf(v.DrawOverallWidth, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawConcreteDetails", IIf(v.DrawConcreteDetails, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawElevations", IIf(v.DrawElevations, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawSectionSymbol", IIf(v.DrawSectionSymbol, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawStepCounts", IIf(v.DrawStepCounts, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawSectionGrids", IIf(v.DrawSectionGrids, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "HideSectionBeamDims", IIf(v.HideSectionBeamDims, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawBeamSections", IIf(v.DrawBeamSections, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "CoverMm", CSA_FormatMTextNum(v.CoverMm)
    SaveSetting APP_KEY, SEC_KEY, "LowerLandingBar", v.LowerLandingBar
    SaveSetting APP_KEY, SEC_KEY, "UpperLandingBar", v.UpperLandingBar
    SaveSetting APP_KEY, SEC_KEY, "FlightBotBar", v.FlightBotBar
    SaveSetting APP_KEY, SEC_KEY, "FlightTopBar", v.FlightTopBar
    SaveSetting APP_KEY, SEC_KEY, "DistBar", v.DistBar
    SaveSetting APP_KEY, SEC_KEY, "NeckLongBar", v.NeckLongBar
    SaveSetting APP_KEY, SEC_KEY, "NeckTieBar", v.NeckTieBar
    SaveSetting APP_KEY, SEC_KEY, "RebarLayers", CStr(v.RebarLayers)
    SaveSetting APP_KEY, SEC_KEY, "AnchorFactor", CSA_FormatMTextNum(v.AnchorFactor)
    SaveSetting APP_KEY, SEC_KEY, "StartBarMark", CStr(v.StartBarMark)
    SaveSetting APP_KEY, SEC_KEY, "MemberCount", CStr(v.MemberCount)
    SaveSetting APP_KEY, SEC_KEY, "BarSymbol", v.BarSymbol
    SaveSetting APP_KEY, SEC_KEY, "HasUpperLandingBars", IIf(v.HasUpperLandingBars, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "HasLowerLandingBars", IIf(v.HasLowerLandingBars, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "HasUpperLandingDots", IIf(v.HasUpperLandingDots, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "HasLowerLandingDots", IIf(v.HasLowerLandingDots, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "LowerJointMode", v.LowerJointMode
    SaveSetting APP_KEY, SEC_KEY, "UpperJointMode", v.UpperJointMode
    SaveSetting APP_KEY, SEC_KEY, "DrawEndHooks", IIf(v.DrawEndHooks, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "DrawNeckStirrups", IIf(v.DrawNeckStirrups, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "FitAnchorToBeam", IIf(v.FitAnchorToBeam, "1", "0")
    SaveSetting APP_KEY, SEC_KEY, "StepDrawMode", v.StepDrawMode
    SaveSetting APP_KEY, SEC_KEY, "HatchScale", CSA_FormatMTextNum(v.HatchScale)
    Err.Clear
    On Error GoTo 0
End Sub

Public Function CSA_LoadUserSettings(ByRef v As CSAStairInput) As Boolean
    Const APP_KEY As String = "CSA_StairTool"
    Const SEC_KEY As String = "LastState"
    Dim flag As String
    On Error Resume Next
    flag = GetSetting(APP_KEY, SEC_KEY, "HasSaved", "")
    If flag <> "1" Then
        Err.Clear
        Exit Function
    End If
    v.StairName = RegStr(APP_KEY, SEC_KEY, "StairName", v.StairName)
    v.StairType = RegStr(APP_KEY, SEC_KEY, "StairType", v.StairType)
    v.SectionMark = RegStr(APP_KEY, SEC_KEY, "SectionMark", v.SectionMark)
    v.BottomElevation = RegDbl(APP_KEY, SEC_KEY, "BottomElevation", v.BottomElevation)
    v.TopElevation = RegDbl(APP_KEY, SEC_KEY, "TopElevation", v.TopElevation)
    v.FloorHeight = (v.TopElevation - v.BottomElevation) * 1000#
    v.ScaleText = RegStr(APP_KEY, SEC_KEY, "ScaleText", v.ScaleText)
    v.DimStyleName = RegStr(APP_KEY, SEC_KEY, "DimStyleName", v.DimStyleName)
    v.StartDirection = RegStr(APP_KEY, SEC_KEY, "StartDirection", v.StartDirection)
    v.LowerLandingLen = RegDbl(APP_KEY, SEC_KEY, "LowerLandingLen", v.LowerLandingLen)
    v.FlightRunLen = RegDbl(APP_KEY, SEC_KEY, "FlightRunLen", v.FlightRunLen)
    v.UpperLandingLen = RegDbl(APP_KEY, SEC_KEY, "UpperLandingLen", v.UpperLandingLen)
    v.LowerSteps = RegLng(APP_KEY, SEC_KEY, "LowerSteps", v.LowerSteps)
    v.FlightSteps = RegLng(APP_KEY, SEC_KEY, "FlightSteps", v.FlightSteps)
    v.TreadMode = RegStr(APP_KEY, SEC_KEY, "TreadMode", v.TreadMode)
    v.Tread = RegDbl(APP_KEY, SEC_KEY, "Tread", v.Tread)
    v.InclinedSlab = RegDbl(APP_KEY, SEC_KEY, "InclinedSlab", v.InclinedSlab)
    v.LowerSlab = RegDbl(APP_KEY, SEC_KEY, "LowerSlab", v.LowerSlab)
    v.UpperSlab = RegDbl(APP_KEY, SEC_KEY, "UpperSlab", v.UpperSlab)
    v.LowOuterBeamW = RegDbl(APP_KEY, SEC_KEY, "LowOuterBeamW", v.LowOuterBeamW)
    v.LowBeamClearSpan = RegDbl(APP_KEY, SEC_KEY, "LowBeamClearSpan", v.LowBeamClearSpan)
    v.LowInnerBeamW = RegDbl(APP_KEY, SEC_KEY, "LowInnerBeamW", v.LowInnerBeamW)
    v.LowBeamDownstand = RegDbl(APP_KEY, SEC_KEY, "LowBeamDownstand", v.LowBeamDownstand)
    v.LowOuterBeamAlign = RegStr(APP_KEY, SEC_KEY, "LowOuterBeamAlign", v.LowOuterBeamAlign)
    v.UpInnerBeamW = RegDbl(APP_KEY, SEC_KEY, "UpInnerBeamW", v.UpInnerBeamW)
    v.UpOuterBeamW = RegDbl(APP_KEY, SEC_KEY, "UpOuterBeamW", v.UpOuterBeamW)
    v.UpBeamDownstand = RegDbl(APP_KEY, SEC_KEY, "UpBeamDownstand", v.UpBeamDownstand)
    v.UpOuterBeamAlign = RegStr(APP_KEY, SEC_KEY, "UpOuterBeamAlign", v.UpOuterBeamAlign)
    v.FlightWidthMm = RegDbl(APP_KEY, SEC_KEY, "FlightWidthMm", v.FlightWidthMm)
    v.LandingWidthMm = RegDbl(APP_KEY, SEC_KEY, "LandingWidthMm", v.LandingWidthMm)
    v.Width = v.FlightWidthMm
    v.Slab = v.InclinedSlab
    v.UpperLanding = v.UpperLandingLen
    v.Landing = RegDbl(APP_KEY, SEC_KEY, "Landing", v.Landing)
    v.WellGap = RegDbl(APP_KEY, SEC_KEY, "WellGap", v.WellGap)
    v.Flight1Risers = RegLng(APP_KEY, SEC_KEY, "Flight1Risers", v.Flight1Risers)
    v.Flight2Risers = RegLng(APP_KEY, SEC_KEY, "Flight2Risers", v.Flight2Risers)
    v.Flight3Risers = RegLng(APP_KEY, SEC_KEY, "Flight3Risers", v.Flight3Risers)
    v.PlanStepNumMode = RegStr(APP_KEY, SEC_KEY, "PlanStepNumMode", v.PlanStepNumMode)
    v.PlanShowHiddenSteps = RegBool(APP_KEY, SEC_KEY, "PlanShowHiddenSteps", v.PlanShowHiddenSteps)
    v.PlanCutBothEnds = False
    v.PlanPickGridAxes = RegBool(APP_KEY, SEC_KEY, "PlanPickGridAxes", v.PlanPickGridAxes)
    v.PlanWallThicknessMm = RegDbl(APP_KEY, SEC_KEY, "PlanWallThicknessMm", v.PlanWallThicknessMm)
    v.PlanWallLeft = RegBool(APP_KEY, SEC_KEY, "PlanWallLeft", v.PlanWallLeft)
    v.PlanWallRight = RegBool(APP_KEY, SEC_KEY, "PlanWallRight", v.PlanWallRight)
    v.PlanRotate90 = RegBool(APP_KEY, SEC_KEY, "PlanRotate90", v.PlanRotate90)
    v.DrawDimensions = RegBool(APP_KEY, SEC_KEY, "DrawDimensions", v.DrawDimensions)
    v.PreviewRebar = RegBool(APP_KEY, SEC_KEY, "PreviewRebar", v.PreviewRebar)
    v.CreateLayers = RegBool(APP_KEY, SEC_KEY, "CreateLayers", v.CreateLayers)
    v.TitleHeightMm = RegDbl(APP_KEY, SEC_KEY, "TitleHeightMm", v.TitleHeightMm)
    v.DimSpacingMm = RegDbl(APP_KEY, SEC_KEY, "DimSpacingMm", v.DimSpacingMm)
    v.DotBlankSizeMm = RegDbl(APP_KEY, SEC_KEY, "DotBlankSizeMm", v.DotBlankSizeMm)
    v.TickSizeMm = RegDbl(APP_KEY, SEC_KEY, "TickSizeMm", v.TickSizeMm)
    v.DrawOverallWidth = RegBool(APP_KEY, SEC_KEY, "DrawOverallWidth", v.DrawOverallWidth)
    v.DrawConcreteDetails = RegBool(APP_KEY, SEC_KEY, "DrawConcreteDetails", v.DrawConcreteDetails)
    v.DrawElevations = RegBool(APP_KEY, SEC_KEY, "DrawElevations", v.DrawElevations)
    v.DrawSectionSymbol = RegBool(APP_KEY, SEC_KEY, "DrawSectionSymbol", v.DrawSectionSymbol)
    v.DrawStepCounts = RegBool(APP_KEY, SEC_KEY, "DrawStepCounts", v.DrawStepCounts)
    v.DrawSectionGrids = RegBool(APP_KEY, SEC_KEY, "DrawSectionGrids", v.DrawSectionGrids)
    v.HideSectionBeamDims = RegBool(APP_KEY, SEC_KEY, "HideSectionBeamDims", v.HideSectionBeamDims)
    v.DrawBeamSections = RegBool(APP_KEY, SEC_KEY, "DrawBeamSections", v.DrawBeamSections)
    v.CoverMm = RegDbl(APP_KEY, SEC_KEY, "CoverMm", v.CoverMm)
    v.LowerLandingBar = RegStr(APP_KEY, SEC_KEY, "LowerLandingBar", v.LowerLandingBar)
    v.UpperLandingBar = RegStr(APP_KEY, SEC_KEY, "UpperLandingBar", v.UpperLandingBar)
    v.FlightBotBar = RegStr(APP_KEY, SEC_KEY, "FlightBotBar", v.FlightBotBar)
    v.FlightTopBar = RegStr(APP_KEY, SEC_KEY, "FlightTopBar", v.FlightTopBar)
    v.DistBar = RegStr(APP_KEY, SEC_KEY, "DistBar", v.DistBar)
    v.NeckLongBar = RegStr(APP_KEY, SEC_KEY, "NeckLongBar", v.NeckLongBar)
    v.NeckTieBar = RegStr(APP_KEY, SEC_KEY, "NeckTieBar", v.NeckTieBar)
    v.RebarLayers = RegLng(APP_KEY, SEC_KEY, "RebarLayers", v.RebarLayers)
    v.AnchorFactor = RegDbl(APP_KEY, SEC_KEY, "AnchorFactor", v.AnchorFactor)
    v.StartBarMark = RegLng(APP_KEY, SEC_KEY, "StartBarMark", v.StartBarMark)
    v.MemberCount = RegLng(APP_KEY, SEC_KEY, "MemberCount", v.MemberCount)
    v.BarSymbol = RegStr(APP_KEY, SEC_KEY, "BarSymbol", v.BarSymbol)
    v.HasUpperLandingBars = RegBool(APP_KEY, SEC_KEY, "HasUpperLandingBars", v.HasUpperLandingBars)
    v.HasLowerLandingBars = RegBool(APP_KEY, SEC_KEY, "HasLowerLandingBars", v.HasLowerLandingBars)
    v.HasUpperLandingDots = RegBool(APP_KEY, SEC_KEY, "HasUpperLandingDots", v.HasUpperLandingDots)
    v.HasLowerLandingDots = RegBool(APP_KEY, SEC_KEY, "HasLowerLandingDots", v.HasLowerLandingDots)
    v.LowerJointMode = RegStr(APP_KEY, SEC_KEY, "LowerJointMode", v.LowerJointMode)
    v.UpperJointMode = RegStr(APP_KEY, SEC_KEY, "UpperJointMode", v.UpperJointMode)
    v.DrawEndHooks = RegBool(APP_KEY, SEC_KEY, "DrawEndHooks", v.DrawEndHooks)
    v.DrawNeckStirrups = RegBool(APP_KEY, SEC_KEY, "DrawNeckStirrups", v.DrawNeckStirrups)
    v.FitAnchorToBeam = RegBool(APP_KEY, SEC_KEY, "FitAnchorToBeam", v.FitAnchorToBeam)
    v.StepDrawMode = RegStr(APP_KEY, SEC_KEY, "StepDrawMode", v.StepDrawMode)
    v.HatchScale = RegDbl(APP_KEY, SEC_KEY, "HatchScale", v.HatchScale)
    If v.LowerSteps + v.FlightSteps > 0 And v.FloorHeight > 0# Then
        v.Riser = v.FloorHeight / CDbl(v.LowerSteps + v.FlightSteps)
    End If
    Err.Clear
    On Error GoTo 0
    CSA_LoadUserSettings = True
End Function

Private Function RegStr(ByVal appK As String, ByVal secK As String, ByVal keyName As String, ByVal fallback As String) As String
    Dim s As String
    On Error Resume Next
    s = GetSetting(appK, secK, keyName, fallback)
    If Err.Number <> 0 Then s = fallback
    Err.Clear
    On Error GoTo 0
    RegStr = s
End Function

Private Function RegDbl(ByVal appK As String, ByVal secK As String, ByVal keyName As String, ByVal fallback As Double) As Double
    Dim s As String, num As Double
    On Error Resume Next
    s = Trim$(GetSetting(appK, secK, keyName, ""))
    If Len(s) = 0 Then
        RegDbl = fallback
        Exit Function
    End If
    num = CDbl(Replace(s, ",", "."))
    If Err.Number <> 0 Then num = fallback
    Err.Clear
    On Error GoTo 0
    RegDbl = num
End Function

Private Function RegLng(ByVal appK As String, ByVal secK As String, ByVal keyName As String, ByVal fallback As Long) As Long
    Dim s As String, num As Long
    On Error Resume Next
    s = Trim$(GetSetting(appK, secK, keyName, ""))
    If Len(s) = 0 Then
        RegLng = fallback
        Exit Function
    End If
    num = CLng(s)
    If Err.Number <> 0 Then num = fallback
    Err.Clear
    On Error GoTo 0
    RegLng = num
End Function

Private Function RegBool(ByVal appK As String, ByVal secK As String, ByVal keyName As String, ByVal fallback As Boolean) As Boolean
    Dim s As String
    On Error Resume Next
    s = Trim$(GetSetting(appK, secK, keyName, ""))
    If s = "1" Then
        RegBool = True
    ElseIf s = "0" Then
        RegBool = False
    Else
        RegBool = fallback
    End If
    Err.Clear
    On Error GoTo 0
End Function
