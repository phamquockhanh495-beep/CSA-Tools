VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCSAStairFormController"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Programmatic MSForms controller for frmCSAStair (100% self-contained UI, zero Excel).
' Builds all controls at runtime (zero binary .frx dependency) with 4 parameter tabs
' (General, Beams, Rebar, Display & Plan), bilingual EN/VI toggle, live GDI 24-pt
' structural preview, and direct pick-point-and-draw workflow.

Private Const CLR_NAVY As Long = &H82491B       ' #1B4982
Private Const CLR_FORM_BG As Long = &HF8F5F2    ' Light neutral canvas
Private Const CLR_CARD_BG As Long = &HFFFFFF    ' White card
Private Const CLR_SUMMARY_BG As Long = &HEBE5DF ' Summary bar grey
Private Const CLR_ACCENT_BTN As Long = &HF8E6D6 ' Soft blue highlight for Preview
Private Const CLR_TEXT_DARK As Long = &H382818
Private Const CLR_TEXT_MUTED As Long = &H786858
Private Const CLR_ERR_RED As Long = &H2222C0

Private Const REG_APP As String = "CSATools"
Private Const REG_SECTION As String = "StairDrawing"

Private mForm As Object
Private mWatchers As Collection
Private mUpdating As Boolean
Private mNeedsCenter As Boolean
Private mSectionZoom As String
Private mActionNotice As String
Private mActionIsError As Boolean

' Header & language selector
Private lblTitle As MSForms.Label
Private lblSubTitle As MSForms.Label
Private WithEvents cboLanguage As MSForms.ComboBox
Private lblParamsHdr As MSForms.Label
Private lblPreviewHdr As MSForms.Label
Private lblOptionsHdr As MSForms.Label

' Tab 0: General (Identity, Elevations, Spans, Steps, Tread, Widths, CAD)
Private lblStairName As MSForms.Label
Private lblSectionMark As MSForms.Label
Private lblStairType As MSForms.Label
Private lblElevPair As MSForms.Label
Private lblL1Span As MSForms.Label
Private lblL2Span As MSForms.Label
Private lblL3Span As MSForms.Label
Private lblStepsPair As MSForms.Label
Private lblTreadPair As MSForms.Label
Private lblWidthsPair As MSForms.Label
Private lblDimStyle As MSForms.Label
Private lblScale As MSForms.Label

Private txtStairName As MSForms.TextBox
Private txtSectionMark As MSForms.TextBox
Private WithEvents cboStairType As MSForms.ComboBox
Private txtBottomElev As MSForms.TextBox
Private txtTopElev As MSForms.TextBox
Private txtLowerLandingLen As MSForms.TextBox
Private txtFlightRunLen As MSForms.TextBox
Private txtUpperLandingLen As MSForms.TextBox
Private txtLowerSteps As MSForms.TextBox
Private txtFlightSteps As MSForms.TextBox
Private WithEvents cboTreadMode As MSForms.ComboBox
Private txtStepTread As MSForms.TextBox
Private txtFlightWidth As MSForms.TextBox
Private txtLandingWidth As MSForms.TextBox
Private WithEvents cboDimStyle As MSForms.ComboBox
Private WithEvents cboScale As MSForms.ComboBox

' Tab 1: Concrete & Support Beams (Slabs, 4 beams, outer beam alignment & stair steps; 0 = no beam)
Private lblIncSlab As MSForms.Label
Private lblLandSlabs As MSForms.Label
Private lblLowBeamHdr As MSForms.Label
Private lblLowBeamW As MSForms.Label
Private lblLowClear As MSForms.Label
Private lblLowDown As MSForms.Label
Private lblLowOutAlign As MSForms.Label
Private lblUpBeamHdr As MSForms.Label
Private lblUpBeamW As MSForms.Label
Private lblUpDown As MSForms.Label
Private lblUpOutAlign As MSForms.Label
Private lblStepMode As MSForms.Label
Private lblHatchScale As MSForms.Label
Private lblSupportSummary As MSForms.Label

Private txtInclinedSlab As MSForms.TextBox
Private txtLowerSlab As MSForms.TextBox
Private txtUpperSlab As MSForms.TextBox
Private txtLowOuterBeamW As MSForms.TextBox
Private txtLowInnerBeamW As MSForms.TextBox
Private txtLowBeamClearSpan As MSForms.TextBox
Private txtLowBeamDownstand As MSForms.TextBox
Private WithEvents cboLowOuterAlign As MSForms.ComboBox
Private txtUpInnerBeamW As MSForms.TextBox
Private txtUpOuterBeamW As MSForms.TextBox
Private txtUpBeamDownstand As MSForms.TextBox
Private WithEvents cboUpOuterAlign As MSForms.ComboBox
Private WithEvents cboStepMode As MSForms.ComboBox
Private txtHatchScale As MSForms.TextBox

' Tab 2: Rebar Detailing (full bar schedule, joint modes & landing switches)
Private lblCover As MSForms.Label
Private lblFlightBotBar As MSForms.Label
Private lblFlightTopBar As MSForms.Label
Private lblLowLandBar As MSForms.Label
Private lblUpLandBar As MSForms.Label
Private lblDistBar As MSForms.Label
Private lblNeckBars As MSForms.Label
Private lblLayerAnc As MSForms.Label
Private lblMarkQty As MSForms.Label
Private lblBarSym As MSForms.Label
Private lblLowJoint As MSForms.Label
Private lblUpJoint As MSForms.Label

Private txtCover As MSForms.TextBox
Private txtFlightBotBar As MSForms.TextBox
Private txtFlightTopBar As MSForms.TextBox
Private txtLowerLandingBar As MSForms.TextBox
Private txtUpperLandingBar As MSForms.TextBox
Private txtDistBar As MSForms.TextBox
Private txtNeckLongBar As MSForms.TextBox
Private txtNeckTieBar As MSForms.TextBox
Private WithEvents cboRebarLayers As MSForms.ComboBox
Private txtAnchorFactor As MSForms.TextBox
Private txtStartBarMark As MSForms.TextBox
Private txtMemberCount As MSForms.TextBox
Private WithEvents cboBarSymbol As MSForms.ComboBox
Private WithEvents cboLowerJoint As MSForms.ComboBox
Private WithEvents cboUpperJoint As MSForms.ComboBox
Private WithEvents chkUpperLandBars As MSForms.CheckBox
Private WithEvents chkLowerLandBars As MSForms.CheckBox
Private WithEvents chkUpperLandDots As MSForms.CheckBox
Private WithEvents chkLowerLandDots As MSForms.CheckBox
Private WithEvents chkEndHooks As MSForms.CheckBox
Private WithEvents chkNeckStirrups As MSForms.CheckBox
Private WithEvents chkFitAnchorToBeam As MSForms.CheckBox

' Tab 3: Display Options & Plan View Parameters
Private lblTitleGap As MSForms.Label
Private lblDotTick As MSForms.Label
Private lblPlanHdr As MSForms.Label
Private lblFlights123 As MSForms.Label
Private lblPlanTreadLand As MSForms.Label
Private lblPlanGapDir As MSForms.Label
Private lblPlanStepNum As MSForms.Label
Private lblPlanWallThk As MSForms.Label

Private txtTitleHeight As MSForms.TextBox
Private txtDimSpacing As MSForms.TextBox
Private txtDotBlankSize As MSForms.TextBox
Private txtTickSize As MSForms.TextBox
Private WithEvents chkOverallWidth As MSForms.CheckBox
Private WithEvents chkConcreteDetails As MSForms.CheckBox
Private WithEvents chkElevations As MSForms.CheckBox
Private WithEvents chkSectionSymbol As MSForms.CheckBox
Private WithEvents chkStepCounts As MSForms.CheckBox
Private WithEvents chkBeamSections As MSForms.CheckBox
Private WithEvents chkSectionGrids As MSForms.CheckBox
Private WithEvents chkHideBeamDims As MSForms.CheckBox
Private txtFlight1 As MSForms.TextBox
Private txtFlight2 As MSForms.TextBox
Private txtFlight3 As MSForms.TextBox
Private txtTread As MSForms.TextBox
Private txtLanding As MSForms.TextBox
Private txtWellGap As MSForms.TextBox
Private WithEvents cboDirection As MSForms.ComboBox
Private WithEvents cboPlanStepNum As MSForms.ComboBox
Private txtPlanWallThk As MSForms.TextBox
Private WithEvents chkPlanWallLeft As MSForms.CheckBox
Private WithEvents chkPlanWallRight As MSForms.CheckBox
Private WithEvents chkPlanHiddenSteps As MSForms.CheckBox
Private WithEvents chkPlanRotate90 As MSForms.CheckBox
Private WithEvents chkPlanPickGrids As MSForms.CheckBox

' Live Preview & status controls
Private WithEvents mpgParams As MSForms.MultiPage
Private WithEvents mpgPreview As MSForms.MultiPage
Private WithEvents btnZoomFit As MSForms.CommandButton
Private WithEvents btnZoomLower As MSForms.CommandButton
Private WithEvents btnZoomUpper As MSForms.CommandButton
Private WithEvents btnZoomOuter As MSForms.CommandButton
Private imgLogo As MSForms.Image
Private imgSectionPreview As MSForms.Image
Private imgPlanPreview As MSForms.Image
Private imgBothPreview As MSForms.Image
Private lblSummary As MSForms.Label
Private lblStatus As MSForms.Label

' Bottom master options
Private WithEvents chkDimensions As MSForms.CheckBox
Private WithEvents chkRebar As MSForms.CheckBox
Private WithEvents chkCreateLayers As MSForms.CheckBox

' Bottom action buttons (100% UI live preview workflow; includes Draw Plan + Section)
Private WithEvents cmdResetDefaults As MSForms.CommandButton
Private WithEvents cmdDrawSection As MSForms.CommandButton
Private WithEvents cmdDrawPlan As MSForms.CommandButton
Private WithEvents cmdDrawBoth As MSForms.CommandButton
Private WithEvents cmdClear As MSForms.CommandButton
Private WithEvents cmdCancel As MSForms.CommandButton

Public Sub Attach(ByVal form As Object)
    Set mForm = form
    Set mWatchers = New Collection
    Set gCSAActiveController = Me
    mSectionZoom = "FIT"
    mActionNotice = ""
    mActionIsError = False
    mNeedsCenter = False
    mUpdating = True
    CSA_SetLanguage GetSetting(REG_APP, REG_SECTION, "Language", CSA_LANG_EN)
    BuildLayout
    LoadCadDimStyles
    LoadSavedPreferences gCSAStair
    ApplyLanguage
    WriteForm gCSAStair
    UpdateZoomButtons
    mUpdating = False
    RefreshPreview
    mNeedsCenter = True
    CenterOnAutoCAD
End Sub

Public Sub PrepareForShow()
    mNeedsCenter = True
    CenterOnAutoCAD
End Sub

Public Sub CenterOnAutoCAD()
    Dim doc As Object, app As Object, hwndVal As Variant
    Dim cadL As Double, cadT As Double, cadW As Double, cadH As Double
    Dim hasWork As Boolean, wkL As Double, wkT As Double, wkR As Double, wkB As Double
    Dim gotRect As Boolean, formW As Double, formH As Double
    Dim targetL As Double, targetT As Double

    If mForm Is Nothing Then Exit Sub
    formW = mForm.Width
    formH = mForm.Height
    If formW <= 0# Or formH <= 0# Then Exit Sub

    On Error Resume Next
    Set doc = ThisDrawing
    If Not doc Is Nothing Then Set app = doc.Application
    If Not app Is Nothing Then
        Err.Clear
        hwndVal = app.HWND
        If Err.Number <> 0 Then hwndVal = Empty
        Err.Clear
    End If
    On Error GoTo 0

    gotRect = CSA_GetWindowRectPoints(hwndVal, cadL, cadT, cadW, cadH, hasWork, wkL, wkT, wkR, wkB)

    If Not gotRect And Not app Is Nothing Then
        On Error Resume Next
        Err.Clear
        cadL = CSA_PixelsToFormPoints(CDbl(app.WindowLeft))
        cadT = CSA_PixelsToFormPointsY(CDbl(app.WindowTop))
        cadW = CSA_PixelsToFormPoints(CDbl(app.Width))
        cadH = CSA_PixelsToFormPointsY(CDbl(app.Height))
        If Err.Number = 0 And cadW > 20# And cadH > 20# Then gotRect = True
        Err.Clear
        On Error GoTo 0
    End If

    If Not gotRect Then Exit Sub

    targetL = cadL + (cadW - formW) * 0.5
    targetT = cadT + (cadH - formH) * 0.5

    If hasWork Then
        If targetL + formW > wkR Then targetL = wkR - formW
        If targetT + formH > wkB Then targetT = wkB - formH
        If targetL < wkL Then targetL = wkL
        If targetT < wkT Then targetT = wkT
    End If

    On Error Resume Next
    mForm.StartUpPosition = 0
    mForm.Move targetL, targetT
    mForm.Left = targetL
    mForm.Top = targetT
    Err.Clear
    On Error GoTo 0
End Sub

Public Sub Detach()
    Dim w As clsCSAStairFieldWatcher
    On Error Resume Next
    gCSAPendingAction = ""
    If gCSAActiveController Is Me Then Set gCSAActiveController = Nothing
    If Not mWatchers Is Nothing Then
        For Each w In mWatchers
            w.Unbind
        Next w
    End If
    Set mWatchers = Nothing
    Set imgLogo = Nothing
    Set imgSectionPreview = Nothing
    Set imgPlanPreview = Nothing
    Set imgBothPreview = Nothing
    Set mForm = Nothing
End Sub

Private Sub BuildLayout()
    Dim hdr As MSForms.Frame
    Dim leftPanel As MSForms.Frame, rightPanel As MSForms.Frame, optPanel As MSForms.Frame
    Dim pageGen As Object, pageBeam As Object, pageRebar As Object, pageDisp As Object
    Dim rowY As Double, rowStep As Double

    mForm.Caption = "CSA Stair Drawing  |  CSA Tools"
    mForm.Width = 904
    mForm.Height = 562
    mForm.BackColor = CLR_FORM_BG
    mForm.Font.Name = "Segoe UI"
    mForm.Font.Size = 9

    ' --- Header Bar ---
    Set hdr = AddFrame(mForm, "fraHeader", 0, 0, 898, 52, CLR_CARD_BG)
    Set imgLogo = hdr.Controls.Add("Forms.Image.1", "imgLogo", True)
    imgLogo.Left = 12: imgLogo.Top = 8: imgLogo.Width = 36: imgLogo.Height = 36
    imgLogo.BorderStyle = 0
    imgLogo.BackColor = CLR_CARD_BG
    imgLogo.PictureSizeMode = 0
    On Error Resume Next
    Set imgLogo.Picture = CSA_RenderStairIconBitmap(CSA_FormPointsToPixels(36#), CSA_FormPointsToPixels(36#))
    On Error GoTo 0

    Set lblTitle = AddLabel(hdr, "lblTitle", "Stair Drawing", 56, 6, 340, 24, 15, True, CLR_NAVY)
    Set lblSubTitle = AddLabel(hdr, "lblSubTitle", "CSA TOOLS  |  STAIR DRAWING", 56, 30, 340, 14, 8, False, CLR_TEXT_MUTED)

    Set cboLanguage = hdr.Controls.Add("Forms.ComboBox.1", "cboLanguage", True)
    cboLanguage.Left = 776: cboLanguage.Top = 15: cboLanguage.Width = 108: cboLanguage.Height = 20
    cboLanguage.Font.Name = "Segoe UI": cboLanguage.Font.Size = 8.5
    cboLanguage.Style = 2 ' fmStyleDropDownList
    cboLanguage.AddItem CSA_Tr("EN_NAME")
    cboLanguage.AddItem CSA_Tr("VI_NAME")
    cboLanguage.ListIndex = IIf(CSA_CurrentLang() = CSA_LANG_VI, 1, 0)

    ' --- Left Panel: 4-Tab Complete Parameter Setup (widened for full non-abbreviated labels) ---
    Set leftPanel = AddFrame(mForm, "fraParameters", 10, 58, 354, 382, CLR_CARD_BG)
    Set lblParamsHdr = AddSectionBanner(leftPanel, "lblParamsHdr", "  Stair Parameters", 352)

    Set mpgParams = leftPanel.Controls.Add("Forms.MultiPage.1", "mpgParams", True)
    mpgParams.Left = 4: mpgParams.Top = 24: mpgParams.Width = 344: mpgParams.Height = 352
    mpgParams.Font.Name = "Segoe UI": mpgParams.Font.Size = 8.5

    ' Tab 0: General (Identity, Elevations, Spans, Steps, Tread, Widths, Dimension Style & Scale)
    Set pageGen = mpgParams.Pages(0)
    rowY = 6: rowStep = 25
    Set txtStairName = AddLabeledText(pageGen, "Stair Name:", "txtStairName", rowY, 172, 158, "name", lblStairName)
    rowY = rowY + rowStep
    Set txtSectionMark = AddLabeledText(pageGen, "Section Mark:", "txtSectionMark", rowY, 172, 158, "mark", lblSectionMark)
    rowY = rowY + rowStep
    Set cboStairType = AddLabeledCombo(pageGen, "Stair Type:", "cboStairType", rowY, 172, 158, lblStairType)
    rowY = rowY + rowStep
    Set txtBottomElev = AddLabeledText(pageGen, "Bottom / Top Elevation (m):", "txtBottomElev", rowY, 172, 76, "elev", lblElevPair)
    Set txtTopElev = AddSmallText(pageGen, "txtTopElev", 254, rowY, 76, "elev")
    rowY = rowY + rowStep
    Set txtLowerLandingLen = AddLabeledText(pageGen, "Lower Landing L1 (mm):", "txtLowerLandingLen", rowY, 172, 158, "l1", lblL1Span)
    rowY = rowY + rowStep
    Set txtFlightRunLen = AddLabeledText(pageGen, "Flight Run L2 (mm):", "txtFlightRunLen", rowY, 172, 158, "l2", lblL2Span)
    rowY = rowY + rowStep
    Set txtUpperLandingLen = AddLabeledText(pageGen, "Upper Landing L3 (mm):", "txtUpperLandingLen", rowY, 172, 158, "l3", lblL3Span)
    rowY = rowY + rowStep
    Set txtLowerSteps = AddLabeledText(pageGen, "Neck / Flight Steps:", "txtLowerSteps", rowY, 172, 76, "steps", lblStepsPair)
    Set txtFlightSteps = AddSmallText(pageGen, "txtFlightSteps", 254, rowY, 76, "steps")
    rowY = rowY + rowStep
    Set cboTreadMode = AddLabeledCombo(pageGen, "Tread Mode / Width (mm):", "cboTreadMode", rowY, 172, 82, lblTreadPair)
    Set txtStepTread = AddSmallText(pageGen, "txtStepTread", 258, rowY, 72, "tread")
    rowY = rowY + rowStep
    Set txtFlightWidth = AddLabeledText(pageGen, "Flight / Landing Width:", "txtFlightWidth", rowY, 172, 76, "width", lblWidthsPair)
    Set txtLandingWidth = AddSmallText(pageGen, "txtLandingWidth", 254, rowY, 76, "width")
    rowY = rowY + rowStep
    Set cboDimStyle = AddLabeledCombo(pageGen, "Dimension Style:", "cboDimStyle", rowY, 172, 158, lblDimStyle)
    rowY = rowY + rowStep
    Set cboScale = AddLabeledCombo(pageGen, "Drawing Scale:", "cboScale", rowY, 172, 158, lblScale)
    cboScale.AddItem "1:25"
    cboScale.AddItem "1:50"
    cboScale.AddItem "1:75"
    cboScale.AddItem "1:100"

    ' Tab 1: Concrete Slabs, Support Beams (total height includes horizontal slab) & Steps
    Set pageBeam = mpgParams.Pages(1)
    rowY = 4: rowStep = 21
    Set txtInclinedSlab = AddLabeledText(pageBeam, "Inclined Slab Thickness:", "txtInclinedSlab", rowY, 176, 154, "slab", lblIncSlab)
    rowY = rowY + rowStep
    Set txtLowerSlab = AddLabeledText(pageBeam, "Lower / Upper Slab (mm):", "txtLowerSlab", rowY, 176, 74, "slab", lblLandSlabs)
    Set txtUpperSlab = AddSmallText(pageBeam, "txtUpperSlab", 256, rowY, 74, "slab")
    rowY = rowY + rowStep + 1
    Set lblLowBeamHdr = AddLabel(pageBeam, "lblLowBeamHdr", "Lower Landing Beams (0 = no beam)", 4, rowY, 326, 14, 8.5, True, CLR_NAVY)
    rowY = rowY + 15
    Set txtLowOuterBeamW = AddLabeledText(pageBeam, "Outer / Inner Beam Width:", "txtLowOuterBeamW", rowY, 176, 74, "beam", lblLowBeamW)
    Set txtLowInnerBeamW = AddSmallText(pageBeam, "txtLowInnerBeamW", 256, rowY, 74, "beam")
    rowY = rowY + rowStep
    Set txtLowBeamClearSpan = AddLabeledText(pageBeam, "Lower Clear Span (mm):", "txtLowBeamClearSpan", rowY, 176, 154, "lowclear", lblLowClear)
    rowY = rowY + rowStep
    Set txtLowBeamDownstand = AddLabeledText(pageBeam, "Lower Beam Height (mm):", "txtLowBeamDownstand", rowY, 176, 154, "beam", lblLowDown)
    rowY = rowY + rowStep
    Set cboLowOuterAlign = AddLabeledCombo(pageBeam, "Lower Outer Beam Level:", "cboLowOuterAlign", rowY, 176, 154, lblLowOutAlign)
    rowY = rowY + rowStep + 1
    Set lblUpBeamHdr = AddLabel(pageBeam, "lblUpBeamHdr", "Upper Landing Beams (0 = no beam)", 4, rowY, 326, 14, 8.5, True, CLR_NAVY)
    rowY = rowY + 15
    Set txtUpInnerBeamW = AddLabeledText(pageBeam, "Inner / Outer Beam Width:", "txtUpInnerBeamW", rowY, 176, 74, "beam", lblUpBeamW)
    Set txtUpOuterBeamW = AddSmallText(pageBeam, "txtUpOuterBeamW", 256, rowY, 74, "beam")
    rowY = rowY + rowStep
    Set txtUpBeamDownstand = AddLabeledText(pageBeam, "Upper Beam Height (mm):", "txtUpBeamDownstand", rowY, 176, 154, "beam", lblUpDown)
    rowY = rowY + rowStep
    Set cboUpOuterAlign = AddLabeledCombo(pageBeam, "Upper Outer Beam Level:", "cboUpOuterAlign", rowY, 176, 154, lblUpOutAlign)
    rowY = rowY + rowStep + 2
    Set cboStepMode = AddLabeledCombo(pageBeam, "Stair Steps Drawing:", "cboStepMode", rowY, 176, 154, lblStepMode)
    rowY = rowY + rowStep
    Set txtHatchScale = AddLabeledText(pageBeam, "Hatch Pattern Scale:", "txtHatchScale", rowY, 176, 154, "hatch", lblHatchScale)
    rowY = rowY + rowStep + 2
    Set lblSupportSummary = AddLabel(pageBeam, "lblSupportSummary", "Lower: Beam (Crossed) | Upper: Beam", 4, rowY, 326, 44, 8, False, CLR_NAVY)
    lblSupportSummary.BackStyle = 1
    lblSupportSummary.BackColor = CLR_SUMMARY_BG
    lblSupportSummary.WordWrap = True

    ' Tab 2: Reinforcement Detailing (100% UI configuration of all bar schedules, joints & switches)
    Set pageRebar = mpgParams.Pages.Add("pagRebar", "Reinforcement")
    rowY = 4: rowStep = 19
    Set txtCover = AddLabeledText(pageRebar, "Concrete Cover (mm):", "txtCover", rowY, 172, 158, "rebar", lblCover)
    rowY = rowY + rowStep
    Set txtFlightBotBar = AddLabeledText(pageRebar, "Flight Bottom Rebar:", "txtFlightBotBar", rowY, 172, 158, "rebar", lblFlightBotBar)
    rowY = rowY + rowStep
    Set txtFlightTopBar = AddLabeledText(pageRebar, "Flight Top Rebar:", "txtFlightTopBar", rowY, 172, 158, "rebar", lblFlightTopBar)
    rowY = rowY + rowStep
    Set txtLowerLandingBar = AddLabeledText(pageRebar, "Lower Landing Rebar:", "txtLowerLandingBar", rowY, 172, 158, "rebar", lblLowLandBar)
    rowY = rowY + rowStep
    Set txtUpperLandingBar = AddLabeledText(pageRebar, "Upper Landing Rebar:", "txtUpperLandingBar", rowY, 172, 158, "rebar", lblUpLandBar)
    rowY = rowY + rowStep
    Set txtDistBar = AddLabeledText(pageRebar, "Distribution Rebar:", "txtDistBar", rowY, 172, 158, "rebar", lblDistBar)
    rowY = rowY + rowStep
    Set txtNeckLongBar = AddLabeledText(pageRebar, "Neck Long / Tie Rebar:", "txtNeckLongBar", rowY, 172, 76, "rebar", lblNeckBars)
    Set txtNeckTieBar = AddSmallText(pageRebar, "txtNeckTieBar", 254, rowY, 76, "rebar")
    rowY = rowY + rowStep
    Set cboRebarLayers = AddLabeledCombo(pageRebar, "Rebar Layers / Anchor (d):", "cboRebarLayers", rowY, 172, 76, lblLayerAnc)
    cboRebarLayers.AddItem "1"
    cboRebarLayers.AddItem "2"
    Set txtAnchorFactor = AddSmallText(pageRebar, "txtAnchorFactor", 254, rowY, 76, "rebar")
    rowY = rowY + rowStep
    Set txtStartBarMark = AddLabeledText(pageRebar, "Start Bar Mark / Quantity:", "txtStartBarMark", rowY, 172, 76, "rebar", lblMarkQty)
    Set txtMemberCount = AddSmallText(pageRebar, "txtMemberCount", 254, rowY, 76, "rebar")
    rowY = rowY + rowStep
    Set cboBarSymbol = AddLabeledCombo(pageRebar, "Diameter Symbol:", "cboBarSymbol", rowY, 172, 158, lblBarSym)
    cboBarSymbol.AddItem "%%C"
    cboBarSymbol.AddItem "T"
    rowY = rowY + rowStep
    Set cboLowerJoint = AddLabeledCombo(pageRebar, "Lower Joint Anchorage:", "cboLowerJoint", rowY, 172, 158, lblLowJoint)
    rowY = rowY + rowStep
    Set cboUpperJoint = AddLabeledCombo(pageRebar, "Upper Joint Anchorage:", "cboUpperJoint", rowY, 172, 158, lblUpJoint)
    rowY = rowY + rowStep + 2
    Set chkUpperLandBars = AddCheck(pageRebar, "chkUpperLandBars", "Upper landing bars", 6, rowY, 160)
    Set chkLowerLandBars = AddCheck(pageRebar, "chkLowerLandBars", "Lower landing bars", 170, rowY, 162)
    rowY = rowY + 17
    Set chkUpperLandDots = AddCheck(pageRebar, "chkUpperLandDots", "Upper landing dots", 6, rowY, 160)
    Set chkLowerLandDots = AddCheck(pageRebar, "chkLowerLandDots", "Lower landing dots", 170, rowY, 162)
    rowY = rowY + 17
    Set chkEndHooks = AddCheck(pageRebar, "chkEndHooks", "End hooks 30 deg (2d)", 6, rowY, 160)
    Set chkNeckStirrups = AddCheck(pageRebar, "chkNeckStirrups", "Neck stirrups + 4d8", 170, rowY, 162)
    rowY = rowY + 17
    Set chkFitAnchorToBeam = AddCheck(pageRebar, "chkFitAnchorToBeam", "Fit anchor to beam (>= 50 mm above soffit)", 6, rowY, 326)

    ' Tab 3: Display & Plan View Options
    Set pageDisp = mpgParams.Pages.Add("pagDisplay", "Display & Plan")
    rowY = 4: rowStep = 21
    Set txtTitleHeight = AddLabeledText(pageDisp, "Title / Dimension Spacing:", "txtTitleHeight", rowY, 172, 76, "disp", lblTitleGap)
    Set txtDimSpacing = AddSmallText(pageDisp, "txtDimSpacing", 254, rowY, 76, "disp")
    rowY = rowY + rowStep
    Set txtDotBlankSize = AddLabeledText(pageDisp, "Origin / Architectural Tick:", "txtDotBlankSize", rowY, 172, 76, "disp", lblDotTick)
    Set txtTickSize = AddSmallText(pageDisp, "txtTickSize", 254, rowY, 76, "disp")
    rowY = rowY + rowStep + 2
    Set chkOverallWidth = AddCheck(pageDisp, "chkOverallWidth", "Overall length dim", 6, rowY, 160)
    Set chkConcreteDetails = AddCheck(pageDisp, "chkConcreteDetails", "Concrete details (15)", 170, rowY, 162)
    rowY = rowY + 17
    Set chkElevations = AddCheck(pageDisp, "chkElevations", "Elevation marks (Cao do)", 6, rowY, 160)
    Set chkSectionSymbol = AddCheck(pageDisp, "chkSectionSymbol", "Section title & scale", 170, rowY, 162)
    rowY = rowY + 17
    Set chkStepCounts = AddCheck(pageDisp, "chkStepCounts", "Step count x tread", 6, rowY, 160)
    Set chkBeamSections = AddCheck(pageDisp, "chkBeamSections", "Beam sections (DT1-4)", 170, rowY, 162)
    rowY = rowY + 17
    Set chkSectionGrids = AddCheck(pageDisp, "chkSectionGrids", "Section grid axes", 6, rowY, 160)
    Set chkHideBeamDims = AddCheck(pageDisp, "chkHideBeamDims", "Skip beam DT dims", 170, rowY, 162)
    rowY = rowY + 20
    Set lblPlanHdr = AddLabel(pageDisp, "lblPlanHdr", "Plan View Parameters", 4, rowY, 326, 15, 8.5, True, CLR_NAVY)
    rowY = rowY + 16
    Set txtFlight1 = AddLabeledText(pageDisp, "Risers Flight 1 / 2 / 3:", "txtFlight1", rowY, 172, 49, "plan", lblFlights123)
    Set txtFlight2 = AddSmallText(pageDisp, "txtFlight2", 226, rowY, 49, "plan")
    Set txtFlight3 = AddSmallText(pageDisp, "txtFlight3", 280, rowY, 50, "plan")
    rowY = rowY + rowStep
    Set txtTread = AddLabeledText(pageDisp, "Tread / Middle Landing:", "txtTread", rowY, 172, 76, "plan", lblPlanTreadLand)
    Set txtLanding = AddSmallText(pageDisp, "txtLanding", 254, rowY, 76, "plan")
    rowY = rowY + rowStep
    Set txtWellGap = AddLabeledText(pageDisp, "Stairwell Gap / Direction:", "txtWellGap", rowY, 172, 76, "plan", lblPlanGapDir)
    Set cboDirection = pageDisp.Controls.Add("Forms.ComboBox.1", "cboDirection", True)
    cboDirection.Left = 254: cboDirection.Top = rowY: cboDirection.Width = 76: cboDirection.Height = 19
    cboDirection.Font.Name = "Segoe UI": cboDirection.Font.Size = 8.5
    cboDirection.Style = 2
    cboDirection.AddItem "UP"
    cboDirection.AddItem "DN"
    rowY = rowY + rowStep
    Set cboPlanStepNum = AddLabeledCombo(pageDisp, "Step Numbering:", "cboPlanStepNum", rowY, 172, 158, lblPlanStepNum)
    rowY = rowY + rowStep
    Set txtPlanWallThk = AddLabeledText(pageDisp, "Side Wall Thick (mm):", "txtPlanWallThk", rowY, 172, 76, "plan", lblPlanWallThk)
    rowY = rowY + rowStep + 2
    Set chkPlanWallLeft = AddCheck(pageDisp, "chkPlanWallLeft", "Left side wall", 6, rowY, 160)
    Set chkPlanWallRight = AddCheck(pageDisp, "chkPlanWallRight", "Right side wall", 170, rowY, 162)
    rowY = rowY + 17
    Set chkPlanHiddenSteps = AddCheck(pageDisp, "chkPlanHiddenSteps", "Dashed hidden steps", 6, rowY, 160)
    Set chkPlanRotate90 = AddCheck(pageDisp, "chkPlanRotate90", "Rotate plan 90 deg", 170, rowY, 162)
    rowY = rowY + 17
    Set chkPlanPickGrids = AddCheck(pageDisp, "chkPlanPickGrids", "Pick CAD grid axes (Plan & Section)", 6, rowY, 324)

    ' --- Right Panel: Instant Live Preview (Section, Plan, and Simultaneous Split View) ---
    Set rightPanel = AddFrame(mForm, "fraPreview", 372, 58, 516, 382, CLR_CARD_BG)
    Set lblPreviewHdr = AddSectionBanner(rightPanel, "lblPreviewHdr", "  Live Preview", 514)

    Set btnZoomFit = AddButton(rightPanel, "btnZoomFit", "Fit All", 6, 23, 122, 19, CLR_ACCENT_BTN)
    btnZoomFit.Font.Size = 8
    Set btnZoomLower = AddButton(rightPanel, "btnZoomLower", "Lower Joint", 132, 23, 122, 19, CLR_SUMMARY_BG)
    btnZoomLower.Font.Size = 8
    Set btnZoomUpper = AddButton(rightPanel, "btnZoomUpper", "Upper Joint", 258, 23, 122, 19, CLR_SUMMARY_BG)
    btnZoomUpper.Font.Size = 8
    Set btnZoomOuter = AddButton(rightPanel, "btnZoomOuter", "Outer Beams", 384, 23, 122, 19, CLR_SUMMARY_BG)
    btnZoomOuter.Font.Size = 8

    Set mpgPreview = rightPanel.Controls.Add("Forms.MultiPage.1", "mpgPreview", True)
    mpgPreview.Left = 6: mpgPreview.Top = 45: mpgPreview.Width = 502: mpgPreview.Height = 277
    mpgPreview.Font.Name = "Segoe UI": mpgPreview.Font.Size = 9
    mpgPreview.Pages.Add "pagBoth", "Section + Plan"

    Set imgSectionPreview = mpgPreview.Pages(0).Controls.Add("Forms.Image.1", "imgSectionPreview", True)
    imgSectionPreview.Left = 4: imgSectionPreview.Top = 4
    imgSectionPreview.Width = 486: imgSectionPreview.Height = 243
    imgSectionPreview.BorderStyle = 0
    imgSectionPreview.BackColor = CLR_CARD_BG
    imgSectionPreview.PictureSizeMode = 0

    Set imgPlanPreview = mpgPreview.Pages(1).Controls.Add("Forms.Image.1", "imgPlanPreview", True)
    imgPlanPreview.Left = 4: imgPlanPreview.Top = 4
    imgPlanPreview.Width = 486: imgPlanPreview.Height = 243
    imgPlanPreview.BorderStyle = 0
    imgPlanPreview.BackColor = CLR_CARD_BG
    imgPlanPreview.PictureSizeMode = 0

    Set imgBothPreview = mpgPreview.Pages(2).Controls.Add("Forms.Image.1", "imgBothPreview", True)
    imgBothPreview.Left = 4: imgBothPreview.Top = 4
    imgBothPreview.Width = 486: imgBothPreview.Height = 243
    imgBothPreview.BorderStyle = 0
    imgBothPreview.BackColor = CLR_CARD_BG
    imgBothPreview.PictureSizeMode = 0

    Set lblSummary = AddLabel(rightPanel, "lblSummary", "", 6, 326, 502, 19, 8.5, True, CLR_NAVY)
    lblSummary.BackStyle = 1 ' fmBackStyleOpaque
    lblSummary.BackColor = CLR_SUMMARY_BG
    lblSummary.TextAlign = 2 ' fmTextAlignCenter

    Set lblStatus = AddLabel(rightPanel, "lblStatus", "Ready", 8, 347, 498, 31, 8, False, CLR_TEXT_MUTED)
    lblStatus.WordWrap = True

    ' --- Bottom Panel: Master Options (Zero Excel) ---
    Set optPanel = AddFrame(mForm, "fraOptions", 10, 446, 878, 44, CLR_CARD_BG)
    Set lblOptionsHdr = AddSectionBanner(optPanel, "lblOptionsHdr", "  Options", 876)

    Set chkDimensions = AddCheck(optPanel, "chkDimensions", "Draw Dimensions", 14, 23, 220)
    Set chkRebar = AddCheck(optPanel, "chkRebar", "Draw Reinforcement", 290, 23, 220)
    Set chkCreateLayers = AddCheck(optPanel, "chkCreateLayers", "Create CSA Layers", 566, 23, 240)

    ' --- Bottom Action Buttons (includes simultaneous Draw Plan + Section button) ---
    Set cmdResetDefaults = AddButton(mForm, "cmdResetDefaults", "Defaults", 10, 498, 108, 28, CLR_SUMMARY_BG)
    Set cmdDrawSection = AddButton(mForm, "cmdDrawSection", "Draw Section", 126, 498, 148, 28, CLR_SUMMARY_BG)
    Set cmdDrawPlan = AddButton(mForm, "cmdDrawPlan", "Draw Plan", 282, 498, 148, 28, CLR_SUMMARY_BG)
    Set cmdDrawBoth = AddButton(mForm, "cmdDrawBoth", "Draw Plan + Sec", 438, 498, 176, 28, CLR_ACCENT_BTN)
    cmdDrawBoth.Font.Bold = True
    Set cmdClear = AddButton(mForm, "cmdClear", "Clear Draft", 622, 498, 132, 28, CLR_SUMMARY_BG)
    Set cmdCancel = AddButton(mForm, "cmdCancel", "Close", 762, 498, 126, 28, CLR_SUMMARY_BG)
End Sub

Private Sub ApplyLanguage()
    Dim prevUpdating As Boolean, prevTypeIdx As Long
    Dim prevLowJointIdx As Long, prevUpJointIdx As Long, prevStepIdx As Long
    Dim prevTreadModeIdx As Long, prevLowAlignIdx As Long, prevUpAlignIdx As Long
    Dim prevPlanStepIdx As Long
    prevUpdating = mUpdating
    mUpdating = True

    ' Keep MSForms window title bar pure ASCII so non-Vietnamese Windows locales never render "?".
    mForm.Caption = "CSA Stair Drawing  |  CSA Tools"
    lblTitle.Caption = CSA_Tr("TITLE")
    lblSubTitle.Caption = CSA_Tr("SUBTITLE")
    lblParamsHdr.Caption = CSA_Tr("HDR_PARAMS")
    lblPreviewHdr.Caption = CSA_Tr("HDR_PREVIEW")
    lblOptionsHdr.Caption = CSA_Tr("HDR_OPTIONS")

    mpgParams.Pages(0).Caption = CSA_Tr("TAB_GENERAL")
    mpgParams.Pages(1).Caption = CSA_Tr("TAB_BEAMS")
    mpgParams.Pages(2).Caption = CSA_Tr("TAB_REBAR")
    mpgParams.Pages(3).Caption = CSA_Tr("TAB_DISPLAY")
    mpgPreview.Pages(0).Caption = CSA_Tr("TAB_SECTION")
    mpgPreview.Pages(1).Caption = CSA_Tr("TAB_PLAN")
    mpgPreview.Pages(2).Caption = CSA_Tr("TAB_BOTH")
    btnZoomFit.Caption = CSA_Tr("PV_ZOOM_FIT")
    btnZoomLower.Caption = CSA_Tr("PV_ZOOM_LOW")
    btnZoomUpper.Caption = CSA_Tr("PV_ZOOM_UP")
    btnZoomOuter.Caption = CSA_Tr("PV_ZOOM_OUT")

    lblStairName.Caption = CSA_Tr("STAIR_NAME")
    lblSectionMark.Caption = CSA_Tr("SEC_MARK")
    lblStairType.Caption = CSA_Tr("STAIR_TYPE")
    lblElevPair.Caption = CSA_Tr("ELEV_PAIR")
    lblL1Span.Caption = CSA_Tr("L1_SPAN")
    lblL2Span.Caption = CSA_Tr("L2_SPAN")
    lblL3Span.Caption = CSA_Tr("L3_SPAN")
    lblStepsPair.Caption = CSA_Tr("STEPS_PAIR")
    lblTreadPair.Caption = CSA_Tr("TREAD_PAIR")
    lblWidthsPair.Caption = CSA_Tr("WIDTHS_PAIR")
    lblDimStyle.Caption = CSA_Tr("DIMSTYLE")
    lblScale.Caption = CSA_Tr("SCALE")

    lblIncSlab.Caption = CSA_Tr("INC_SLAB")
    lblLandSlabs.Caption = CSA_Tr("LAND_SLABS")
    lblLowBeamHdr.Caption = CSA_Tr("HDR_LOW_BEAM")
    lblLowBeamW.Caption = CSA_Tr("LOW_BEAM_W")
    lblLowClear.Caption = CSA_Tr("LOW_CLEAR")
    lblLowDown.Caption = CSA_Tr("LOW_DOWN")
    lblLowOutAlign.Caption = CSA_Tr("LOW_OUT_ALIGN")
    lblUpBeamHdr.Caption = CSA_Tr("HDR_UP_BEAM")
    lblUpBeamW.Caption = CSA_Tr("UP_BEAM_W")
    lblUpDown.Caption = CSA_Tr("UP_DOWN")
    lblUpOutAlign.Caption = CSA_Tr("UP_OUT_ALIGN")
    lblStepMode.Caption = CSA_Tr("STEP_MODE")
    lblHatchScale.Caption = CSA_Tr("HATCH_SCALE")

    lblCover.Caption = CSA_Tr("COVER")
    lblFlightBotBar.Caption = CSA_Tr("FLIGHT_BOT")
    lblFlightTopBar.Caption = CSA_Tr("FLIGHT_TOP")
    lblLowLandBar.Caption = CSA_Tr("LOW_LAND_BAR")
    lblUpLandBar.Caption = CSA_Tr("UP_LAND_BAR")
    lblDistBar.Caption = CSA_Tr("DIST_BAR")
    lblNeckBars.Caption = CSA_Tr("NECK_BARS")
    lblLayerAnc.Caption = CSA_Tr("LAYER_ANC")
    lblMarkQty.Caption = CSA_Tr("MARK_QTY")
    lblBarSym.Caption = CSA_Tr("BAR_SYM")
    lblLowJoint.Caption = CSA_Tr("LOW_JOINT")
    lblUpJoint.Caption = CSA_Tr("UP_JOINT")
    chkUpperLandBars.Caption = CSA_Tr("OPT_UP_BARS")
    chkLowerLandBars.Caption = CSA_Tr("OPT_LOW_BARS")
    chkUpperLandDots.Caption = CSA_Tr("OPT_UP_DOTS")
    chkLowerLandDots.Caption = CSA_Tr("OPT_LOW_DOTS")
    chkEndHooks.Caption = CSA_Tr("OPT_HOOKS")
    chkNeckStirrups.Caption = CSA_Tr("OPT_NECK_TIES")
    chkFitAnchorToBeam.Caption = CSA_Tr("OPT_FIT_ANC")

    lblTitleGap.Caption = CSA_Tr("TITLE_GAP")
    lblDotTick.Caption = CSA_Tr("DOT_TICK")
    chkOverallWidth.Caption = CSA_Tr("OPT_OVERALL_W")
    chkConcreteDetails.Caption = CSA_Tr("OPT_CONC_DET")
    chkElevations.Caption = CSA_Tr("OPT_ELEV")
    chkSectionSymbol.Caption = CSA_Tr("OPT_SYM")
    chkStepCounts.Caption = CSA_Tr("OPT_STEPS")
    chkBeamSections.Caption = CSA_Tr("OPT_BEAM_SECS")
    chkSectionGrids.Caption = CSA_Tr("OPT_SEC_GRIDS")
    chkHideBeamDims.Caption = CSA_Tr("OPT_HIDE_BEAM_DIMS")
    lblPlanHdr.Caption = CSA_Tr("HDR_PLAN")
    lblFlights123.Caption = CSA_Tr("FLIGHTS_123")
    lblPlanTreadLand.Caption = CSA_Tr("PLAN_TREAD_L")
    lblPlanGapDir.Caption = CSA_Tr("PLAN_GAP_DIR")
    lblPlanStepNum.Caption = CSA_Tr("PLAN_STEP_NUM")
    lblPlanWallThk.Caption = CSA_Tr("PLAN_WALL_THK")
    chkPlanWallLeft.Caption = CSA_Tr("OPT_WALL_LEFT")
    chkPlanWallRight.Caption = CSA_Tr("OPT_WALL_RIGHT")
    chkPlanHiddenSteps.Caption = CSA_Tr("OPT_PLAN_HIDDEN")
    chkPlanRotate90.Caption = CSA_Tr("OPT_PLAN_ROT90")
    chkPlanPickGrids.Caption = CSA_Tr("OPT_PLAN_GRID_PICK")

    prevPlanStepIdx = cboPlanStepNum.ListIndex
    If prevPlanStepIdx < 0 Then prevPlanStepIdx = PlanStepModeToIndex(gCSAStair.PlanStepNumMode)
    cboPlanStepNum.Clear
    cboPlanStepNum.AddItem CSA_Tr("PLAN_STEP_ALL")
    cboPlanStepNum.AddItem CSA_Tr("PLAN_STEP_ODD")
    cboPlanStepNum.AddItem CSA_Tr("PLAN_STEP_OFF")
    cboPlanStepNum.ListIndex = prevPlanStepIdx

    chkDimensions.Caption = CSA_Tr("OPT_DIM")
    chkRebar.Caption = CSA_Tr("OPT_REBAR")
    chkCreateLayers.Caption = CSA_Tr("OPT_LAYERS")

    cmdResetDefaults.Caption = CSA_Tr("BTN_DEFAULTS")
    cmdDrawSection.Caption = CSA_Tr("BTN_SECTION")
    cmdDrawPlan.Caption = CSA_Tr("BTN_PLAN")
    cmdDrawBoth.Caption = CSA_Tr("BTN_BOTH")
    cmdClear.Caption = CSA_Tr("BTN_CLEAR")
    cmdCancel.Caption = CSA_Tr("BTN_CANCEL")

    prevTypeIdx = cboStairType.ListIndex
    If prevTypeIdx < 0 Then prevTypeIdx = StairTypeToIndex(gCSAStair.StairType)
    cboStairType.Clear
    cboStairType.AddItem CSA_Tr("TYPE_2F")
    cboStairType.AddItem CSA_Tr("TYPE_3F")
    cboStairType.AddItem CSA_Tr("TYPE_1F")
    cboStairType.ListIndex = prevTypeIdx

    prevTreadModeIdx = cboTreadMode.ListIndex
    If prevTreadModeIdx < 0 Then prevTreadModeIdx = TreadModeToIndex(gCSAStair.TreadMode)
    cboTreadMode.Clear
    cboTreadMode.AddItem CSA_Tr("TREAD_AUTO")
    cboTreadMode.AddItem CSA_Tr("TREAD_FIXED")
    cboTreadMode.ListIndex = prevTreadModeIdx

    prevLowAlignIdx = cboLowOuterAlign.ListIndex
    If prevLowAlignIdx < 0 Then prevLowAlignIdx = BeamAlignToIndex(gCSAStair.LowOuterBeamAlign)
    cboLowOuterAlign.Clear
    cboLowOuterAlign.AddItem CSA_Tr("ALIGN_TOP")
    cboLowOuterAlign.AddItem CSA_Tr("ALIGN_BOT")
    cboLowOuterAlign.ListIndex = prevLowAlignIdx

    prevUpAlignIdx = cboUpOuterAlign.ListIndex
    If prevUpAlignIdx < 0 Then prevUpAlignIdx = BeamAlignToIndex(gCSAStair.UpOuterBeamAlign)
    cboUpOuterAlign.Clear
    cboUpOuterAlign.AddItem CSA_Tr("ALIGN_TOP")
    cboUpOuterAlign.AddItem CSA_Tr("ALIGN_BOT")
    cboUpOuterAlign.ListIndex = prevUpAlignIdx

    prevStepIdx = cboStepMode.ListIndex
    If prevStepIdx < 0 Then prevStepIdx = StepModeToIndex(gCSAStair.StepDrawMode)
    cboStepMode.Clear
    cboStepMode.AddItem CSA_Tr("STEP_NONE")
    cboStepMode.AddItem CSA_Tr("STEP_RC")
    cboStepMode.AddItem CSA_Tr("STEP_BRICK")
    cboStepMode.ListIndex = prevStepIdx

    prevLowJointIdx = cboLowerJoint.ListIndex
    If prevLowJointIdx < 0 Then prevLowJointIdx = LowerJointToIndex(gCSAStair.LowerJointMode)
    cboLowerJoint.Clear
    cboLowerJoint.AddItem CSA_Tr("JOINT_CROSSED")
    cboLowerJoint.AddItem CSA_Tr("JOINT_BEAM")
    cboLowerJoint.ListIndex = prevLowJointIdx

    prevUpJointIdx = cboUpperJoint.ListIndex
    If prevUpJointIdx < 0 Then prevUpJointIdx = UpperJointToIndex(gCSAStair.UpperJointMode)
    If prevUpJointIdx > 2 Then prevUpJointIdx = 0
    cboUpperJoint.Clear
    cboUpperJoint.AddItem CSA_Tr("UP_JOINT_AUTO")
    cboUpperJoint.AddItem CSA_Tr("UP_JOINT_FLUSH")
    cboUpperJoint.AddItem CSA_Tr("UP_JOINT_BEAM")
    cboUpperJoint.ListIndex = prevUpJointIdx

    UpdateFlightEnableState
    mUpdating = prevUpdating
End Sub

Private Sub AddUniqueComboItem(ByVal cb As MSForms.ComboBox, ByVal itemText As String)
    Dim i As Long, clean As String
    clean = Trim$(itemText)
    If Len(clean) = 0 Then Exit Sub
    For i = 0 To cb.ListCount - 1
        If StrComp(CStr(cb.List(i)), clean, vbTextCompare) = 0 Then Exit Sub
    Next i
    cb.AddItem clean
End Sub

Private Sub LoadCadDimStyles()
    Dim doc As Object, style As Object, preferred As String, i As Long
    cboDimStyle.Clear
    On Error GoTo Fallback
    Set doc = CSA_CadDocument()
    For Each style In doc.DimStyles
        AddUniqueComboItem cboDimStyle, CSA_NormalizeDimStyleName(CStr(style.Name))
    Next style
    AddUniqueComboItem cboDimStyle, "CSA 25"
    AddUniqueComboItem cboDimStyle, "CSA 50"
    AddUniqueComboItem cboDimStyle, "CSA 75"
    AddUniqueComboItem cboDimStyle, "CSA 100"
    If cboDimStyle.ListCount = 0 Then GoTo Fallback
    preferred = CSA_NormalizeDimStyleName(GetSetting(REG_APP, REG_SECTION, "DimStyle", ""))
    If Len(preferred) = 0 Then preferred = CSA_NormalizeDimStyleName(CStr(doc.ActiveDimStyle.Name))
    For i = 0 To cboDimStyle.ListCount - 1
        If StrComp(CStr(cboDimStyle.List(i)), preferred, vbTextCompare) = 0 Then
            cboDimStyle.ListIndex = i
            Exit Sub
        End If
    Next i
    cboDimStyle.ListIndex = 0
    Exit Sub
Fallback:
    cboDimStyle.Clear
    cboDimStyle.AddItem "CSA 25"
    cboDimStyle.AddItem "CSA 50"
    cboDimStyle.AddItem "CSA 75"
    cboDimStyle.AddItem "CSA 100"
    cboDimStyle.ListIndex = 0
End Sub

Private Sub LoadSavedPreferences(ByRef v As CSAStairInput)
    Dim savedScale As String, savedDim As String
    If Not CSA_LoadUserSettings(v) Then
        savedScale = GetSetting(REG_APP, REG_SECTION, "Scale", v.ScaleText)
        savedDim = CSA_NormalizeDimStyleName(GetSetting(REG_APP, REG_SECTION, "DimStyle", ""))
        If Len(savedScale) > 0 Then
            v.ScaleText = savedScale
            v.HatchScale = CSA_ParseScaleDenom(savedScale) / 2#
        End If
        If Len(savedDim) > 0 Then
            v.DimStyleName = savedDim
        ElseIf cboDimStyle.ListIndex >= 0 Then
            v.DimStyleName = CSA_NormalizeDimStyleName(CStr(cboDimStyle.Value))
        End If
    End If
End Sub

Private Sub EnsurePreviewTabFor(ByVal domain As String)
    ' Never pull the user away from simultaneous Section+Plan split view (Tab 2).
    If mpgPreview Is Nothing Then Exit Sub
    If mpgPreview.Value = 2 Then Exit Sub
    If domain = "PLAN" And mpgPreview.Value = 0 Then
        mUpdating = True
        mpgPreview.Value = 1
        mUpdating = False
    ElseIf domain = "SECTION" And mpgPreview.Value = 1 Then
        mUpdating = True
        mpgPreview.Value = 0
        mUpdating = False
    End If
End Sub

Private Sub UpdateZoomButtons()
    Dim modeU As String
    modeU = UCase$(Trim$(mSectionZoom))
    If Len(modeU) = 0 Then modeU = "FIT"
    btnZoomFit.BackColor = IIf(modeU = "FIT", CLR_ACCENT_BTN, CLR_SUMMARY_BG)
    btnZoomFit.Font.Bold = (modeU = "FIT")
    btnZoomLower.BackColor = IIf(modeU = "LOWER", CLR_ACCENT_BTN, CLR_SUMMARY_BG)
    btnZoomLower.Font.Bold = (modeU = "LOWER")
    btnZoomUpper.BackColor = IIf(modeU = "UPPER", CLR_ACCENT_BTN, CLR_SUMMARY_BG)
    btnZoomUpper.Font.Bold = (modeU = "UPPER")
    btnZoomOuter.BackColor = IIf(modeU = "OUTER", CLR_ACCENT_BTN, CLR_SUMMARY_BG)
    btnZoomOuter.Font.Bold = (modeU = "OUTER")
End Sub

Private Sub SetSectionZoom(ByVal modeKey As String)
    mSectionZoom = modeKey
    UpdateZoomButtons
    RefreshPreview
End Sub

Public Sub OnFieldChanged(ByVal fieldKey As String)
    Dim v As CSAStairInput, tmpV As CSAStairInput, msg As String
    Dim l1Val As Double, lowOutW As Double, lowInW As Double, incVal As Double, lowStVal As Double
    Dim l2Val As Double, flStVal As Double, treadVal As Double, nextSteps As Long
    Dim nextJ36 As Double, isFixedTread As Boolean
    If mUpdating Then Exit Sub
    mActionNotice = ""
    mActionIsError = False
    isFixedTread = (cboTreadMode.ListIndex = 1)

    ' Deterministically anchor the lower inner beam at the flight joint when L1, beams, slab or neck steps change.
    ' Avoids incremental delta drift when typing multi-digit values (e.g. 1 -> 15 -> 150 -> 1500).
    If fieldKey = "l1" Or fieldKey = "beam" Or fieldKey = "slab" Or fieldKey = "steps" Then
        If CSA_TryParseDouble(CStr(txtLowerLandingLen.Value), l1Val) And _
           CSA_TryParseDouble(CStr(txtLowOuterBeamW.Value), lowOutW) And _
           CSA_TryParseDouble(CStr(txtLowInnerBeamW.Value), lowInW) And _
           CSA_TryParseDouble(CStr(txtInclinedSlab.Value), incVal) And _
           CSA_TryParseDouble(CStr(txtLowerSteps.Value), lowStVal) Then
            If l1Val > 0# And incVal > 0# And lowOutW >= 0# And lowInW >= 0# And lowStVal >= 0# Then
                tmpV.LowerLandingLen = l1Val
                tmpV.LowOuterBeamW = lowOutW
                tmpV.LowInnerBeamW = lowInW
                tmpV.InclinedSlab = incVal
                tmpV.LowerSteps = CLng(lowStVal)
                nextJ36 = CSA_AutoLowerClearSpan(tmpV)
                mUpdating = True
                txtLowBeamClearSpan.Value = FormatTrim(nextJ36)
                mUpdating = False
            End If
        End If
    End If

    ' Sync Tread / L2 / FlightSteps according to TreadMode ("AUTO" vs "FIXED").
    ' Riser always auto-interpolates from FloorHeight / (LowerSteps + FlightSteps).
    If isFixedTread Then
        If fieldKey = "tread" Or fieldKey = "steps" Then
            If CSA_TryParseDouble(CStr(txtStepTread.Value), treadVal) And _
               CSA_TryParseDouble(CStr(txtFlightSteps.Value), flStVal) Then
                If treadVal > 0# And flStVal >= 1# Then
                    mUpdating = True
                    txtFlightRunLen.Value = FormatTrim(treadVal * CLng(flStVal))
                    txtTread.Value = FormatTrim(treadVal)
                    mUpdating = False
                End If
            End If
        ElseIf fieldKey = "l2" Then
            If CSA_TryParseDouble(CStr(txtFlightRunLen.Value), l2Val) And _
               CSA_TryParseDouble(CStr(txtStepTread.Value), treadVal) Then
                If l2Val > 0# And treadVal > 0# Then
                    nextSteps = CLng(Round(l2Val / treadVal, 0))
                    If nextSteps < 1 Then nextSteps = 1
                    mUpdating = True
                    txtFlightSteps.Value = CStr(nextSteps)
                    txtTread.Value = FormatTrim(treadVal)
                    mUpdating = False
                End If
            End If
        End If
    Else
        If fieldKey = "l2" Or fieldKey = "steps" Then
            If CSA_TryParseDouble(CStr(txtFlightRunLen.Value), l2Val) And _
               CSA_TryParseDouble(CStr(txtFlightSteps.Value), flStVal) Then
                If l2Val > 0# And flStVal >= 1# Then
                    mUpdating = True
                    txtStepTread.Value = FormatTrim(l2Val / CDbl(CLng(flStVal)))
                    txtTread.Value = FormatTrim(l2Val / CDbl(CLng(flStVal)))
                    mUpdating = False
                End If
            End If
        End If
    End If

    ' Keep Plan View flight riser distribution synced when elevations, steps, L2 or tread change.
    If fieldKey = "elev" Or fieldKey = "steps" Or fieldKey = "l2" Or fieldKey = "tread" Then
        If TryReadForm(v, msg, (fieldKey = "elev" Or fieldKey = "steps" Or fieldKey = "l2" Or fieldKey = "tread"), False) Then
            mUpdating = True
            txtFlight1.Value = CStr(v.Flight1Risers)
            txtFlight2.Value = CStr(v.Flight2Risers)
            txtFlight3.Value = CStr(v.Flight3Risers)
            If Not isFixedTread And v.FlightSteps > 0 Then
                txtStepTread.Value = FormatTrim(v.FlightRunLen / CDbl(v.FlightSteps))
                txtTread.Value = FormatTrim(v.FlightRunLen / CDbl(v.FlightSteps))
            End If
            mUpdating = False
        End If
    End If

    If fieldKey = "plan" Then
        EnsurePreviewTabFor "PLAN"
    ElseIf fieldKey = "l1" Or fieldKey = "l2" Or fieldKey = "l3" Or fieldKey = "tread" Or _
           fieldKey = "slab" Or fieldKey = "beam" Or fieldKey = "lowclear" Or fieldKey = "hatch" Or _
           fieldKey = "rebar" Or fieldKey = "disp" Then
        EnsurePreviewTabFor "SECTION"
    End If

    RefreshPreview
End Sub

Public Sub RefreshPreview()
    Dim v As CSAStairInput, msg As String, valid As Boolean
    Dim pxW As Long, pxH As Long
    If mForm Is Nothing Then Exit Sub
    If mNeedsCenter Then
        mNeedsCenter = False
        CenterOnAutoCAD
    End If
    valid = TryReadForm(v, msg, False, (mpgPreview.Value = 1))
    If valid Then gCSAStair = v
    UpdateSummaryBar v, valid, msg

    pxW = CSA_FormPointsToPixels(imgSectionPreview.Width)
    pxH = CSA_FormPointsToPixels(imgSectionPreview.Height)
    On Error Resume Next
    Select Case mpgPreview.Value
        Case 1
            Set imgPlanPreview.Picture = CSA_RenderPlanBitmap(v, pxW, pxH, mSectionZoom)
        Case 2
            Set imgBothPreview.Picture = CSA_RenderBothBitmap(v, pxW, pxH, mSectionZoom)
        Case Else
            Set imgSectionPreview.Picture = CSA_RenderSectionBitmap(v, pxW, pxH, mSectionZoom)
    End Select
    mForm.Repaint
    On Error GoTo 0
End Sub

Private Sub UpdateSummaryBar(ByRef v As CSAStairInput, ByVal valid As Boolean, ByVal msg As String)
    Dim totalSteps As Long, totalSpan As Double, treadMm As Double
    totalSteps = v.LowerSteps + v.FlightSteps
    If v.StairType = CSA_TYPE_SINGLE_FLIGHT Then
        totalSpan = v.FlightRunLen + v.UpperLandingLen
    Else
        totalSpan = v.LowerLandingLen + v.FlightRunLen + v.UpperLandingLen
    End If
    If UCase$(Trim$(v.TreadMode)) = "FIXED" And v.Tread > 0# Then
        treadMm = v.Tread
    ElseIf v.FlightSteps > 0 Then
        treadMm = v.FlightRunLen / CDbl(v.FlightSteps)
    Else
        treadMm = v.Tread
    End If
    lblSummary.Caption = CStr(totalSteps) & " " & CSA_Tr("PV_RISERS") & _
                         " (" & CStr(v.LowerSteps) & "+" & CStr(v.FlightSteps) & ")  |  " & _
                         CSA_Tr("PV_RISE") & " " & FormatTrim(v.Riser) & "  |  " & _
                         CSA_Tr("PV_TREAD") & " " & FormatTrim(treadMm) & "  |  " & _
                         CSA_Tr("PV_SPAN") & " " & FormatTrim(totalSpan)

    lblSupportSummary.Caption = v.SupportSummary & vbCrLf & CSA_Tr("HINT_REBAR_TAB")
    If Not valid Then
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = msg
    ElseIf Len(mActionNotice) > 0 Then
        lblStatus.ForeColor = IIf(mActionIsError, CLR_ERR_RED, CLR_NAVY)
        lblStatus.Caption = mActionNotice
    Else
        lblStatus.ForeColor = CLR_TEXT_MUTED
        lblStatus.Caption = CSA_Tr("READY") & "  |  " & v.SupportSummary & "  |  DimStyle: " & v.DimStyleName
    End If
End Sub

Private Function ParseUiDouble(ByVal rawText As String) As Double
    Dim valNum As Double
    If CSA_TryParseDouble(rawText, valNum) Then
        ParseUiDouble = valNum
    Else
        ParseUiDouble = CDbl(rawText)
    End If
End Function

Private Function TryReadForm(ByRef v As CSAStairInput, ByRef message As String, _
                             ByVal autoDistribute As Boolean, _
                             Optional ByVal forPlanOnly As Boolean = False) As Boolean
    Dim totalSecSteps As Long
    On Error GoTo ParseError
    v = gCSAStair

    ' Tab 0: General
    v.StairName = Trim$(CStr(txtStairName.Value))
    v.SectionMark = Trim$(CStr(txtSectionMark.Value))
    v.StairType = IndexToStairType(cboStairType.ListIndex)
    v.BottomElevation = ParseUiDouble(CStr(txtBottomElev.Value))
    v.TopElevation = ParseUiDouble(CStr(txtTopElev.Value))
    v.FloorHeight = (v.TopElevation - v.BottomElevation) * 1000#
    v.LowerLandingLen = ParseUiDouble(CStr(txtLowerLandingLen.Value))
    v.FlightRunLen = ParseUiDouble(CStr(txtFlightRunLen.Value))
    v.UpperLandingLen = ParseUiDouble(CStr(txtUpperLandingLen.Value))
    v.LowerSteps = CLng(txtLowerSteps.Value)
    v.FlightSteps = CLng(txtFlightSteps.Value)
    v.TreadMode = IndexToTreadMode(cboTreadMode.ListIndex)
    v.FlightWidthMm = ParseUiDouble(CStr(txtFlightWidth.Value))
    v.LandingWidthMm = ParseUiDouble(CStr(txtLandingWidth.Value))
    v.DimStyleName = CSA_NormalizeDimStyleName(CStr(cboDimStyle.Value))
    v.ScaleText = CStr(cboScale.Value)

    ' Tab 1: Concrete Slabs, Support Beams & Stair Steps
    v.InclinedSlab = ParseUiDouble(CStr(txtInclinedSlab.Value))
    v.LowerSlab = ParseUiDouble(CStr(txtLowerSlab.Value))
    v.UpperSlab = ParseUiDouble(CStr(txtUpperSlab.Value))
    v.LowOuterBeamW = ParseUiDouble(CStr(txtLowOuterBeamW.Value))
    v.LowInnerBeamW = ParseUiDouble(CStr(txtLowInnerBeamW.Value))
    v.LowBeamClearSpan = ParseUiDouble(CStr(txtLowBeamClearSpan.Value))
    v.LowBeamDownstand = ParseUiDouble(CStr(txtLowBeamDownstand.Value))
    v.LowOuterBeamAlign = IndexToBeamAlign(cboLowOuterAlign.ListIndex)
    v.UpInnerBeamW = ParseUiDouble(CStr(txtUpInnerBeamW.Value))
    v.UpOuterBeamW = ParseUiDouble(CStr(txtUpOuterBeamW.Value))
    v.UpBeamDownstand = ParseUiDouble(CStr(txtUpBeamDownstand.Value))
    v.UpOuterBeamAlign = IndexToBeamAlign(cboUpOuterAlign.ListIndex)
    v.StepDrawMode = IndexToStepMode(cboStepMode.ListIndex)
    v.HatchScale = ParseUiDouble(CStr(txtHatchScale.Value))

    ' Tab 2: Rebar
    v.CoverMm = ParseUiDouble(CStr(txtCover.Value))
    v.FlightBotBar = Trim$(CStr(txtFlightBotBar.Value))
    v.FlightTopBar = Trim$(CStr(txtFlightTopBar.Value))
    v.LowerLandingBar = Trim$(CStr(txtLowerLandingBar.Value))
    v.UpperLandingBar = Trim$(CStr(txtUpperLandingBar.Value))
    v.DistBar = Trim$(CStr(txtDistBar.Value))
    v.NeckLongBar = Trim$(CStr(txtNeckLongBar.Value))
    v.NeckTieBar = Trim$(CStr(txtNeckTieBar.Value))
    v.RebarLayers = IIf(cboRebarLayers.ListIndex = 0, 1, 2)
    v.AnchorFactor = ParseUiDouble(CStr(txtAnchorFactor.Value))
    v.StartBarMark = CLng(txtStartBarMark.Value)
    v.MemberCount = CLng(txtMemberCount.Value)
    v.BarSymbol = CStr(cboBarSymbol.Value)
    v.LowerJointMode = IndexToLowerJoint(cboLowerJoint.ListIndex)
    v.UpperJointMode = IndexToUpperJoint(cboUpperJoint.ListIndex)
    v.HasUpperLandingBars = CBool(chkUpperLandBars.Value)
    v.HasLowerLandingBars = CBool(chkLowerLandBars.Value)
    v.HasUpperLandingDots = CBool(chkUpperLandDots.Value)
    v.HasLowerLandingDots = CBool(chkLowerLandDots.Value)
    v.DrawEndHooks = CBool(chkEndHooks.Value)
    v.DrawNeckStirrups = CBool(chkNeckStirrups.Value)
    v.FitAnchorToBeam = CBool(chkFitAnchorToBeam.Value)

    ' Tab 3: Display & Plan View
    v.TitleHeightMm = ParseUiDouble(CStr(txtTitleHeight.Value))
    v.DimSpacingMm = ParseUiDouble(CStr(txtDimSpacing.Value))
    v.DotBlankSizeMm = ParseUiDouble(CStr(txtDotBlankSize.Value))
    v.TickSizeMm = ParseUiDouble(CStr(txtTickSize.Value))
    v.DrawOverallWidth = CBool(chkOverallWidth.Value)
    v.DrawConcreteDetails = CBool(chkConcreteDetails.Value)
    v.DrawElevations = CBool(chkElevations.Value)
    v.DrawSectionSymbol = CBool(chkSectionSymbol.Value)
    v.DrawStepCounts = CBool(chkStepCounts.Value)
    v.DrawBeamSections = CBool(chkBeamSections.Value)
    v.DrawSectionGrids = CBool(chkSectionGrids.Value)
    v.HideSectionBeamDims = CBool(chkHideBeamDims.Value)

    ' Sync derived Plan View fields cleanly
    v.Width = v.FlightWidthMm
    v.Slab = v.InclinedSlab
    v.UpperLanding = v.UpperLandingLen
    v.SupportWidth = IIf(v.LowOuterBeamW > 0#, v.LowOuterBeamW, 200#)
    totalSecSteps = v.LowerSteps + v.FlightSteps
    If totalSecSteps > 0 And v.FloorHeight > 0# Then
        v.Riser = v.FloorHeight / CDbl(totalSecSteps)
    Else
        v.Riser = 0#
    End If
    If UCase$(v.TreadMode) = "FIXED" Then
        v.Tread = ParseUiDouble(CStr(txtStepTread.Value))
    Else
        v.Tread = ParseUiDouble(CStr(txtTread.Value))
    End If
    v.Landing = ParseUiDouble(CStr(txtLanding.Value))
    v.WellGap = ParseUiDouble(CStr(txtWellGap.Value))
    v.StartDirection = CStr(cboDirection.Value)
    v.PlanStepNumMode = IndexToPlanStepMode(cboPlanStepNum.ListIndex)
    v.PlanWallThicknessMm = ParseUiDouble(CStr(txtPlanWallThk.Value))
    If v.PlanWallThicknessMm < 0# Then v.PlanWallThicknessMm = 0#
    v.PlanWallLeft = CBool(chkPlanWallLeft.Value)
    v.PlanWallRight = CBool(chkPlanWallRight.Value)
    v.PlanShowHiddenSteps = CBool(chkPlanHiddenSteps.Value)
    v.PlanRotate90 = CBool(chkPlanRotate90.Value)
    v.PlanCutBothEnds = False
    v.PlanPickGridAxes = CBool(chkPlanPickGrids.Value)

    If autoDistribute Then
        CSA_DistributeRisers v
    Else
        v.Flight1Risers = CLng(txtFlight1.Value)
        v.Flight2Risers = CLng(txtFlight2.Value)
        v.Flight3Risers = CLng(txtFlight3.Value)
    End If

    ' Master options
    v.DrawDimensions = CBool(chkDimensions.Value)
    v.PreviewRebar = CBool(chkRebar.Value)
    v.CreateLayers = CBool(chkCreateLayers.Value)
    v.SupportSummary = CSA_SupportLabel(v)

    If forPlanOnly Then
        TryReadForm = CSA_ValidateInput(v, message)
    Else
        TryReadForm = CSA_ValidateSectionPreflight(v, message)
    End If
    Exit Function
ParseError:
    message = CSA_Tr("ERR_NUM")
    TryReadForm = False
End Function

Private Sub WriteForm(ByRef v As CSAStairInput)
    Dim prevUpdating As Boolean, treadShow As Double
    prevUpdating = mUpdating
    mUpdating = True

    ' Tab 0: General
    txtStairName.Value = v.StairName
    txtSectionMark.Value = v.SectionMark
    cboStairType.ListIndex = StairTypeToIndex(v.StairType)
    txtBottomElev.Value = Replace(Format$(v.BottomElevation, "0.000"), ",", ".")
    txtTopElev.Value = Replace(Format$(v.TopElevation, "0.000"), ",", ".")
    txtLowerLandingLen.Value = FormatTrim(v.LowerLandingLen)
    txtFlightRunLen.Value = FormatTrim(v.FlightRunLen)
    txtUpperLandingLen.Value = FormatTrim(v.UpperLandingLen)
    txtLowerSteps.Value = CStr(v.LowerSteps)
    txtFlightSteps.Value = CStr(v.FlightSteps)
    cboTreadMode.ListIndex = TreadModeToIndex(v.TreadMode)
    If UCase$(Trim$(v.TreadMode)) = "FIXED" And v.Tread > 0# Then
        treadShow = v.Tread
    ElseIf v.FlightSteps > 0 Then
        treadShow = v.FlightRunLen / CDbl(v.FlightSteps)
    Else
        treadShow = v.Tread
    End If
    txtStepTread.Value = FormatTrim(treadShow)
    txtFlightWidth.Value = FormatTrim(v.FlightWidthMm)
    txtLandingWidth.Value = FormatTrim(v.LandingWidthMm)
    SelectComboValue cboDimStyle, CSA_NormalizeDimStyleName(v.DimStyleName)
    SelectComboValue cboScale, v.ScaleText

    ' Tab 1: Concrete, Beams & Steps
    txtInclinedSlab.Value = FormatTrim(v.InclinedSlab)
    txtLowerSlab.Value = FormatTrim(v.LowerSlab)
    txtUpperSlab.Value = FormatTrim(v.UpperSlab)
    txtLowOuterBeamW.Value = FormatTrim(v.LowOuterBeamW)
    txtLowInnerBeamW.Value = FormatTrim(v.LowInnerBeamW)
    txtLowBeamClearSpan.Value = FormatTrim(v.LowBeamClearSpan)
    txtLowBeamDownstand.Value = FormatTrim(v.LowBeamDownstand)
    cboLowOuterAlign.ListIndex = BeamAlignToIndex(v.LowOuterBeamAlign)
    txtUpInnerBeamW.Value = FormatTrim(v.UpInnerBeamW)
    txtUpOuterBeamW.Value = FormatTrim(v.UpOuterBeamW)
    txtUpBeamDownstand.Value = FormatTrim(v.UpBeamDownstand)
    cboUpOuterAlign.ListIndex = BeamAlignToIndex(v.UpOuterBeamAlign)
    cboStepMode.ListIndex = StepModeToIndex(v.StepDrawMode)
    txtHatchScale.Value = FormatTrim(IIf(v.HatchScale > 0#, v.HatchScale, CSA_ParseScaleDenom(v.ScaleText) / 2#))
    lblSupportSummary.Caption = CSA_SupportLabel(v) & vbCrLf & CSA_Tr("HINT_REBAR_TAB")

    ' Tab 2: Rebar
    txtCover.Value = FormatTrim(v.CoverMm)
    txtFlightBotBar.Value = v.FlightBotBar
    txtFlightTopBar.Value = v.FlightTopBar
    txtLowerLandingBar.Value = v.LowerLandingBar
    txtUpperLandingBar.Value = v.UpperLandingBar
    txtDistBar.Value = v.DistBar
    txtNeckLongBar.Value = IIf(Len(Trim$(v.NeckLongBar)) > 0, v.NeckLongBar, "4d8")
    txtNeckTieBar.Value = IIf(Len(Trim$(v.NeckTieBar)) > 0, v.NeckTieBar, "8a200")
    cboRebarLayers.ListIndex = IIf(v.RebarLayers = 1, 0, 1)
    txtAnchorFactor.Value = FormatTrim(v.AnchorFactor)
    txtStartBarMark.Value = CStr(IIf(v.StartBarMark > 0, v.StartBarMark, 1))
    txtMemberCount.Value = CStr(IIf(v.MemberCount > 0, v.MemberCount, 1))
    SelectComboValue cboBarSymbol, v.BarSymbol
    cboLowerJoint.ListIndex = LowerJointToIndex(v.LowerJointMode)
    cboUpperJoint.ListIndex = UpperJointToIndex(v.UpperJointMode)
    chkUpperLandBars.Value = v.HasUpperLandingBars
    chkLowerLandBars.Value = v.HasLowerLandingBars
    chkUpperLandDots.Value = v.HasUpperLandingDots
    chkLowerLandDots.Value = v.HasLowerLandingDots
    chkEndHooks.Value = v.DrawEndHooks
    chkNeckStirrups.Value = v.DrawNeckStirrups
    chkFitAnchorToBeam.Value = v.FitAnchorToBeam

    ' Tab 3: Display & Plan View
    txtTitleHeight.Value = FormatTrim(v.TitleHeightMm)
    txtDimSpacing.Value = FormatTrim(v.DimSpacingMm)
    txtDotBlankSize.Value = FormatTrim(v.DotBlankSizeMm)
    txtTickSize.Value = FormatTrim(v.TickSizeMm)
    chkOverallWidth.Value = v.DrawOverallWidth
    chkConcreteDetails.Value = v.DrawConcreteDetails
    chkElevations.Value = v.DrawElevations
    chkSectionSymbol.Value = v.DrawSectionSymbol
    chkStepCounts.Value = v.DrawStepCounts
    chkBeamSections.Value = v.DrawBeamSections
    chkSectionGrids.Value = v.DrawSectionGrids
    chkHideBeamDims.Value = v.HideSectionBeamDims
    txtFlight1.Value = CStr(v.Flight1Risers)
    txtFlight2.Value = CStr(v.Flight2Risers)
    txtFlight3.Value = CStr(v.Flight3Risers)
    txtTread.Value = FormatTrim(treadShow)
    txtLanding.Value = FormatTrim(v.Landing)
    txtWellGap.Value = FormatTrim(v.WellGap)
    SelectComboValue cboDirection, v.StartDirection
    cboPlanStepNum.ListIndex = PlanStepModeToIndex(v.PlanStepNumMode)
    txtPlanWallThk.Value = FormatTrim(v.PlanWallThicknessMm)
    chkPlanWallLeft.Value = v.PlanWallLeft
    chkPlanWallRight.Value = v.PlanWallRight
    chkPlanHiddenSteps.Value = v.PlanShowHiddenSteps
    chkPlanRotate90.Value = v.PlanRotate90
    chkPlanPickGrids.Value = v.PlanPickGridAxes

    ' Master options
    chkDimensions.Value = v.DrawDimensions
    chkRebar.Value = v.PreviewRebar
    chkCreateLayers.Value = v.CreateLayers

    UpdateFlightEnableState
    mUpdating = prevUpdating
End Sub

Private Sub UpdateFlightEnableState()
    Dim st As String, isSingle As Boolean
    st = IndexToStairType(cboStairType.ListIndex)
    isSingle = (st = CSA_TYPE_SINGLE_FLIGHT)
    txtFlight2.Enabled = (Not isSingle)
    txtFlight3.Enabled = (st = CSA_TYPE_THREE_FLIGHT)
    txtWellGap.Enabled = (Not isSingle)
    txtLowerLandingLen.Enabled = (Not isSingle)
    txtLowOuterBeamW.Enabled = (Not isSingle)
    txtLowBeamClearSpan.Enabled = (Not isSingle)
    cboLowOuterAlign.Enabled = (Not isSingle)
    chkLowerLandBars.Enabled = (Not isSingle)
    chkLowerLandDots.Enabled = (Not isSingle)
    cboLowerJoint.Enabled = (Not isSingle)
    txtStepTread.Enabled = (cboTreadMode.ListIndex = 1)
    If Not lblLandSlabs Is Nothing Then
        lblLandSlabs.Caption = IIf(isSingle, CSA_Tr("LAND_SLABS_1F"), CSA_Tr("LAND_SLABS"))
    End If
    If Not lblLowBeamHdr Is Nothing Then
        lblLowBeamHdr.Caption = IIf(isSingle, CSA_Tr("HDR_LOW_BEAM_1F"), CSA_Tr("HDR_LOW_BEAM"))
    End If
End Sub

Private Sub SavePreferences(ByRef v As CSAStairInput)
    On Error Resume Next
    SaveSetting REG_APP, REG_SECTION, "Scale", v.ScaleText
    SaveSetting REG_APP, REG_SECTION, "DimStyle", CSA_NormalizeDimStyleName(v.DimStyleName)
    SaveSetting REG_APP, REG_SECTION, "Language", CSA_CurrentLang()
    CSA_SaveUserSettings v
End Sub

Private Function PickInsertionPoint(ByVal promptText As String, ByRef outX As Double, ByRef outY As Double) As Boolean
    Dim doc As Object, pt As Variant
    On Error GoTo Cancelled
    Set doc = CSA_CadDocument()
    pt = doc.Utility.GetPoint(, vbCrLf & promptText)
    outX = CDbl(pt(0))
    outY = CDbl(pt(1))
    PickInsertionPoint = True
    Exit Function
Cancelled:
    PickInsertionPoint = False
End Function

Private Function FormatTrim(ByVal num As Double) As String
    Dim s As String
    s = Replace(Format$(num, "0.##"), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    FormatTrim = s
End Function

Private Function StairTypeToIndex(ByVal stairType As String) As Long
    Select Case stairType
        Case CSA_TYPE_THREE_FLIGHT: StairTypeToIndex = 1
        Case CSA_TYPE_SINGLE_FLIGHT: StairTypeToIndex = 2
        Case Else: StairTypeToIndex = 0
    End Select
End Function

Private Function IndexToStairType(ByVal idx As Long) As String
    Select Case idx
        Case 1: IndexToStairType = CSA_TYPE_THREE_FLIGHT
        Case 2: IndexToStairType = CSA_TYPE_SINGLE_FLIGHT
        Case Else: IndexToStairType = CSA_TYPE_TWO_FLIGHT
    End Select
End Function

Private Function TreadModeToIndex(ByVal modeText As String) As Long
    If UCase$(Trim$(modeText)) = "FIXED" Then
        TreadModeToIndex = 1
    Else
        TreadModeToIndex = 0
    End If
End Function

Private Function IndexToTreadMode(ByVal idx As Long) As String
    If idx = 1 Then IndexToTreadMode = "FIXED" Else IndexToTreadMode = "AUTO"
End Function

Private Function BeamAlignToIndex(ByVal alignText As String) As Long
    If UCase$(Trim$(alignText)) = "BOTTOM" Then
        BeamAlignToIndex = 1
    Else
        BeamAlignToIndex = 0
    End If
End Function

Private Function IndexToBeamAlign(ByVal idx As Long) As String
    If idx = 1 Then IndexToBeamAlign = "BOTTOM" Else IndexToBeamAlign = "TOP"
End Function

Private Function StepModeToIndex(ByVal modeText As String) As Long
    Select Case UCase$(Trim$(modeText))
        Case "RC": StepModeToIndex = 1
        Case "BRICK": StepModeToIndex = 2
        Case Else: StepModeToIndex = 0
    End Select
End Function

Private Function IndexToStepMode(ByVal idx As Long) As String
    Select Case idx
        Case 1: IndexToStepMode = "RC"
        Case 2: IndexToStepMode = "BRICK"
        Case Else: IndexToStepMode = "NONE"
    End Select
End Function

Private Function LowerJointToIndex(ByVal modeText As String) As Long
    If UCase$(Trim$(modeText)) = "BEAMDROP" Then
        LowerJointToIndex = 1
    Else
        LowerJointToIndex = 0
    End If
End Function

Private Function IndexToLowerJoint(ByVal idx As Long) As String
    If idx = 1 Then IndexToLowerJoint = "BeamDrop" Else IndexToLowerJoint = "Crossed"
End Function

Private Function UpperJointToIndex(ByVal modeText As String) As Long
    Select Case UCase$(Trim$(modeText))
        Case "FLUSH", "STEPPEDNECK": UpperJointToIndex = 1
        Case "BEAMDROP": UpperJointToIndex = 2
        Case Else: UpperJointToIndex = 0
    End Select
End Function

Private Function IndexToUpperJoint(ByVal idx As Long) As String
    Select Case idx
        Case 1: IndexToUpperJoint = "Flush"
        Case 2: IndexToUpperJoint = "BeamDrop"
        Case Else: IndexToUpperJoint = "Auto"
    End Select
End Function

Private Function PlanStepModeToIndex(ByVal modeText As String) As Long
    Select Case UCase$(Trim$(modeText))
        Case "ODD": PlanStepModeToIndex = 1
        Case "OFF": PlanStepModeToIndex = 2
        Case Else: PlanStepModeToIndex = 0
    End Select
End Function

Private Function IndexToPlanStepMode(ByVal idx As Long) As String
    Select Case idx
        Case 1: IndexToPlanStepMode = "ODD"
        Case 2: IndexToPlanStepMode = "OFF"
        Case Else: IndexToPlanStepMode = "ALL"
    End Select
End Function

' --- Event handlers ---

Private Sub cboLanguage_Change()
    If mUpdating Then Exit Sub
    If cboLanguage.ListIndex = 1 Then
        CSA_SetLanguage CSA_LANG_VI
    Else
        CSA_SetLanguage CSA_LANG_EN
    End If
    mActionNotice = ""
    mActionIsError = False
    On Error Resume Next
    SaveSetting REG_APP, REG_SECTION, "Language", CSA_CurrentLang()
    On Error GoTo 0
    ApplyLanguage
    RefreshPreview
End Sub

Private Sub cboStairType_Change()
    Dim v As CSAStairInput, msg As String
    If mUpdating Then Exit Sub
    UpdateFlightEnableState
    If TryReadForm(v, msg, True, False) Then
        mUpdating = True
        txtFlight1.Value = CStr(v.Flight1Risers)
        txtFlight2.Value = CStr(v.Flight2Risers)
        txtFlight3.Value = CStr(v.Flight3Risers)
        mUpdating = False
    End If
    RefreshPreview
End Sub

Private Sub cboTreadMode_Change()
    Dim l2Val As Double, flStVal As Double, treadVal As Double
    If mUpdating Then Exit Sub
    UpdateFlightEnableState
    If cboTreadMode.ListIndex = 1 Then
        If CSA_TryParseDouble(CStr(txtStepTread.Value), treadVal) And _
           CSA_TryParseDouble(CStr(txtFlightSteps.Value), flStVal) Then
            If treadVal > 0# And flStVal >= 1# Then
                mUpdating = True
                txtFlightRunLen.Value = FormatTrim(treadVal * CLng(flStVal))
                txtTread.Value = FormatTrim(treadVal)
                mUpdating = False
            End If
        End If
    Else
        If CSA_TryParseDouble(CStr(txtFlightRunLen.Value), l2Val) And _
           CSA_TryParseDouble(CStr(txtFlightSteps.Value), flStVal) Then
            If l2Val > 0# And flStVal >= 1# Then
                mUpdating = True
                txtStepTread.Value = FormatTrim(l2Val / CDbl(CLng(flStVal)))
                txtTread.Value = FormatTrim(l2Val / CDbl(CLng(flStVal)))
                mUpdating = False
            End If
        End If
    End If
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboLowOuterAlign_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboUpOuterAlign_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboStepMode_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboScale_Change()
    Dim denom As Double, curDim As String, targetDim As String, i As Long
    If mUpdating Then Exit Sub
    denom = CSA_ParseScaleDenom(CStr(cboScale.Value))
    mUpdating = True
    txtHatchScale.Value = FormatTrim(denom / 2#)
    curDim = UCase$(Trim$(CStr(cboDimStyle.Value)))
    If Left$(curDim, 4) = "CSA " Or curDim = "CSA" Then
        targetDim = "CSA " & CStr(CLng(denom))
        For i = 0 To cboDimStyle.ListCount - 1
            If StrComp(CStr(cboDimStyle.List(i)), targetDim, vbTextCompare) = 0 Then
                cboDimStyle.ListIndex = i
                Exit For
            End If
        Next i
    End If
    mUpdating = False
    RefreshPreview
End Sub

Private Sub cboDirection_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub cboDimStyle_Change()
    If Not mUpdating Then RefreshPreview
End Sub

Private Sub cboBarSymbol_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboRebarLayers_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboLowerJoint_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboUpperJoint_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkUpperLandBars_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkLowerLandBars_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkUpperLandDots_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkLowerLandDots_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkEndHooks_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkNeckStirrups_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkFitAnchorToBeam_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkOverallWidth_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkConcreteDetails_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkElevations_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkSectionSymbol_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkStepCounts_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkBeamSections_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkSectionGrids_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkHideBeamDims_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub cboPlanStepNum_Change()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkPlanWallLeft_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkPlanWallRight_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkPlanHiddenSteps_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkPlanRotate90_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkPlanPickGrids_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "PLAN"
    RefreshPreview
End Sub

Private Sub chkDimensions_Click()
    If Not mUpdating Then RefreshPreview
End Sub

Private Sub chkRebar_Click()
    If mUpdating Then Exit Sub
    EnsurePreviewTabFor "SECTION"
    RefreshPreview
End Sub

Private Sub chkCreateLayers_Click()
    If Not mUpdating Then RefreshPreview
End Sub

Private Sub mpgPreview_Change()
    If Not mUpdating Then RefreshPreview
End Sub

Private Sub btnZoomFit_Click()
    SetSectionZoom "FIT"
End Sub

Private Sub btnZoomLower_Click()
    SetSectionZoom "LOWER"
End Sub

Private Sub btnZoomUpper_Click()
    SetSectionZoom "UPPER"
End Sub

Private Sub btnZoomOuter_Click()
    SetSectionZoom "OUTER"
End Sub

Public Sub RunPendingAction(ByVal actionName As String)
    Dim px As Double, py As Double, sx As Double, sy As Double
    Dim errNum As Long, errText As String
    On Error GoTo Failed
    Select Case UCase$(Trim$(actionName))
        Case "DRAW_SECTION"
            If Not PickInsertionPoint(CSA_Tr("PICK_SEC"), px, py) Then
                mActionNotice = CSA_Tr("MSG_CANCEL_PICK")
                mActionIsError = False
                Exit Sub
            End If
            gCSAStair.InsertX = px: gCSAStair.InsertY = py
            CSA_DrawSectionFinal gCSAStair
            mActionNotice = CSA_Tr("MSG_SEC_OK") & CSA_LAYER_CONCRETE
            mActionIsError = False
        Case "DRAW_PLAN"
            If Not PickInsertionPoint(CSA_Tr("PICK_PLAN"), px, py) Then
                mActionNotice = CSA_Tr("MSG_CANCEL_PICK")
                mActionIsError = False
                Exit Sub
            End If
            gCSAStair.InsertX = px: gCSAStair.InsertY = py
            CSA_DrawPlanFinal gCSAStair
            mActionNotice = CSA_Tr("MSG_PLAN_OK") & CSA_LAYER_PLAN
            mActionIsError = False
        Case "DRAW_BOTH"
            If Not PickInsertionPoint(CSA_Tr("PICK_PLAN"), px, py) Then
                mActionNotice = CSA_Tr("MSG_CANCEL_PICK")
                mActionIsError = False
                Exit Sub
            End If
            gCSAStair.InsertX = px: gCSAStair.InsertY = py
            CSA_DrawPlanFinal gCSAStair
            If Not PickInsertionPoint(CSA_Tr("PICK_SEC"), sx, sy) Then
                mActionNotice = CSA_Tr("MSG_PLAN_OK") & CSA_LAYER_PLAN
                mActionIsError = False
                Exit Sub
            End If
            gCSAStair.InsertX = sx: gCSAStair.InsertY = sy
            CSA_DrawSectionFinal gCSAStair
            mActionNotice = CSA_Tr("MSG_BOTH_OK")
            mActionIsError = False
    End Select
    If Not lblStatus Is Nothing Then
        lblStatus.ForeColor = IIf(mActionIsError, CLR_ERR_RED, CLR_NAVY)
        lblStatus.Caption = mActionNotice
    End If
    Exit Sub
Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    mActionNotice = errText
    mActionIsError = True
    If Not lblStatus Is Nothing Then
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = mActionNotice
    End If
    MsgBox errText, vbExclamation, CSA_Tr("DLG_TITLE")
End Sub

Private Sub cmdResetDefaults_Click()
    Dim savedDim As String
    mActionNotice = ""
    mActionIsError = False
    savedDim = CStr(cboDimStyle.Value)
    gCSAStair = CSA_DefaultInput()
    If Len(savedDim) > 0 Then gCSAStair.DimStyleName = savedDim
    mSectionZoom = "FIT"
    UpdateZoomButtons
    WriteForm gCSAStair
    SavePreferences gCSAStair
    mActionNotice = CSA_Tr("MSG_RESET_OK")
    mActionIsError = False
    RefreshPreview
End Sub

Private Sub cmdDrawSection_Click()
    Dim v As CSAStairInput, msg As String
    Dim errNum As Long, errText As String
    On Error GoTo Failed
    If Not TryReadForm(v, msg, False, False) Then
        mActionNotice = msg
        mActionIsError = True
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = msg
        MsgBox msg, vbExclamation, CSA_Tr("DLG_TITLE")
        Exit Sub
    End If
    gCSAStair = v
    SavePreferences gCSAStair
    gCSAPendingAction = "DRAW_SECTION"
    mForm.Hide
    Exit Sub
Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    mActionNotice = errText
    mActionIsError = True
    lblStatus.ForeColor = CLR_ERR_RED
    lblStatus.Caption = errText
    MsgBox errText, vbExclamation, CSA_Tr("DLG_TITLE")
End Sub

Private Sub cmdDrawPlan_Click()
    Dim v As CSAStairInput, msg As String
    Dim errNum As Long, errText As String
    On Error GoTo Failed
    If Not TryReadForm(v, msg, False, True) Then
        mActionNotice = msg
        mActionIsError = True
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = msg
        MsgBox msg, vbExclamation, CSA_Tr("DLG_TITLE")
        Exit Sub
    End If
    gCSAStair = v
    SavePreferences gCSAStair
    gCSAPendingAction = "DRAW_PLAN"
    mForm.Hide
    Exit Sub
Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    mActionNotice = errText
    mActionIsError = True
    lblStatus.ForeColor = CLR_ERR_RED
    lblStatus.Caption = errText
    MsgBox errText, vbExclamation, CSA_Tr("DLG_TITLE")
End Sub

Private Sub cmdDrawBoth_Click()
    Dim v As CSAStairInput, msg As String, planMsg As String
    Dim errNum As Long, errText As String
    On Error GoTo Failed
    If Not TryReadForm(v, msg, False, False) Then
        mActionNotice = msg
        mActionIsError = True
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = msg
        MsgBox msg, vbExclamation, CSA_Tr("DLG_TITLE")
        Exit Sub
    End If
    If Not CSA_ValidateInput(v, planMsg) Then
        mActionNotice = planMsg
        mActionIsError = True
        lblStatus.ForeColor = CLR_ERR_RED
        lblStatus.Caption = planMsg
        MsgBox planMsg, vbExclamation, CSA_Tr("DLG_TITLE")
        Exit Sub
    End If
    gCSAStair = v
    SavePreferences gCSAStair
    gCSAPendingAction = "DRAW_BOTH"
    mForm.Hide
    Exit Sub
Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    mActionNotice = errText
    mActionIsError = True
    lblStatus.ForeColor = CLR_ERR_RED
    lblStatus.Caption = errText
    MsgBox errText, vbExclamation, CSA_Tr("DLG_TITLE")
End Sub

Private Sub cmdClear_Click()
    Dim errNum As Long, errText As String
    On Error GoTo Failed
    CSA_ClearPreview
    mActionNotice = CSA_Tr("MSG_CLEAR_OK")
    mActionIsError = False
    lblStatus.ForeColor = CLR_NAVY
    lblStatus.Caption = mActionNotice
    Exit Sub
Failed:
    errNum = Err.Number
    errText = Trim$(Err.Description)
    If Len(errText) = 0 Then errText = CSA_Tr("ERR_ACAD_GENERIC") & CStr(errNum) & ")."
    mActionNotice = errText
    mActionIsError = True
    lblStatus.ForeColor = CLR_ERR_RED
    lblStatus.Caption = errText
    MsgBox errText, vbExclamation, CSA_Tr("DLG_TITLE")
End Sub

Private Sub cmdCancel_Click()
    Dim v As CSAStairInput, msg As String
    If TryReadForm(v, msg, False, True) Then
        gCSAStair = v
        SavePreferences gCSAStair
    End If
    gCSAPendingAction = ""
    Unload mForm
End Sub

' --- Control factory helpers ---

Private Function AddFrame(ByVal container As Object, ByVal name As String, _
                          ByVal l As Double, ByVal t As Double, _
                          ByVal w As Double, ByVal h As Double, _
                          ByVal bgColor As Long) As MSForms.Frame
    Dim f As MSForms.Frame
    Set f = container.Controls.Add("Forms.Frame.1", name, True)
    f.Left = l: f.Top = t: f.Width = w: f.Height = h
    f.Caption = ""
    f.SpecialEffect = 0
    f.BorderStyle = 1
    f.BorderColor = &HD8C8B8
    f.BackColor = bgColor
    Set AddFrame = f
End Function

Private Function AddSectionBanner(ByVal container As Object, ByVal name As String, _
                                  ByVal caption As String, ByVal widthPt As Double) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = container.Controls.Add("Forms.Label.1", name, True)
    lbl.Left = 0: lbl.Top = 0: lbl.Width = widthPt: lbl.Height = 20
    lbl.Caption = caption
    lbl.BackStyle = 1
    lbl.BackColor = CLR_NAVY
    lbl.ForeColor = &HFFFFFF
    lbl.Font.Name = "Segoe UI"
    lbl.Font.Size = 9.5
    lbl.Font.Bold = True
    Set AddSectionBanner = lbl
End Function

Private Function AddLabel(ByVal container As Object, ByVal name As String, _
                          ByVal caption As String, ByVal l As Double, ByVal t As Double, _
                          ByVal w As Double, ByVal h As Double, ByVal fontSize As Double, _
                          ByVal bold As Boolean, ByVal foreColor As Long) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = container.Controls.Add("Forms.Label.1", name, True)
    lbl.Left = l: lbl.Top = t: lbl.Width = w: lbl.Height = h
    lbl.Caption = caption
    lbl.BackStyle = 0
    lbl.ForeColor = foreColor
    lbl.Font.Name = "Segoe UI"
    lbl.Font.Size = fontSize
    lbl.Font.Bold = bold
    Set AddLabel = lbl
End Function

Private Function AddSmallText(ByVal container As Object, ByVal name As String, _
                              ByVal l As Double, ByVal t As Double, ByVal w As Double, _
                              ByVal watchKey As String) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = container.Controls.Add("Forms.TextBox.1", name, True)
    tb.Left = l: tb.Top = t: tb.Width = w: tb.Height = 19
    tb.Font.Name = "Segoe UI": tb.Font.Size = 8.5
    tb.BorderStyle = 1: tb.BorderColor = &HC0B0A0
    WatchField tb, watchKey
    Set AddSmallText = tb
End Function

Private Function AddLabeledText(ByVal container As Object, ByVal caption As String, _
                                ByVal name As String, ByVal topPt As Double, _
                                ByVal inputLeft As Double, ByVal inputWidth As Double, _
                                ByVal watchKey As String, _
                                ByRef outLabel As MSForms.Label) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set outLabel = AddLabel(container, "lbl_" & name, caption, 4, topPt + 2, inputLeft - 6, 16, 8.5, False, CLR_TEXT_DARK)
    Set tb = container.Controls.Add("Forms.TextBox.1", name, True)
    tb.Left = inputLeft: tb.Top = topPt: tb.Width = inputWidth: tb.Height = 19
    tb.Font.Name = "Segoe UI": tb.Font.Size = 8.5
    tb.BorderStyle = 1: tb.BorderColor = &HC0B0A0
    WatchField tb, watchKey
    Set AddLabeledText = tb
End Function

Private Function AddLabeledCombo(ByVal container As Object, ByVal caption As String, _
                                 ByVal name As String, ByVal topPt As Double, _
                                 ByVal inputLeft As Double, ByVal inputWidth As Double, _
                                 ByRef outLabel As MSForms.Label) As MSForms.ComboBox
    Dim cb As MSForms.ComboBox
    Set outLabel = AddLabel(container, "lbl_" & name, caption, 4, topPt + 2, inputLeft - 6, 16, 8.5, False, CLR_TEXT_DARK)
    Set cb = container.Controls.Add("Forms.ComboBox.1", name, True)
    cb.Left = inputLeft: cb.Top = topPt: cb.Width = inputWidth: cb.Height = 19
    cb.Font.Name = "Segoe UI": cb.Font.Size = 8.5
    cb.Style = 2 ' fmStyleDropDownList
    Set AddLabeledCombo = cb
End Function

Private Function AddCheck(ByVal container As Object, ByVal name As String, _
                          ByVal caption As String, ByVal l As Double, ByVal t As Double, _
                          ByVal w As Double) As MSForms.CheckBox
    Dim chk As MSForms.CheckBox
    Set chk = container.Controls.Add("Forms.CheckBox.1", name, True)
    chk.Left = l: chk.Top = t: chk.Width = w: chk.Height = 18
    chk.Caption = caption
    chk.BackColor = CLR_CARD_BG
    chk.ForeColor = CLR_TEXT_DARK
    chk.Font.Name = "Segoe UI": chk.Font.Size = 8.5
    Set AddCheck = chk
End Function

Private Function AddButton(ByVal container As Object, ByVal name As String, _
                           ByVal caption As String, ByVal l As Double, ByVal t As Double, _
                           ByVal w As Double, ByVal h As Double, _
                           ByVal bgColor As Long) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = container.Controls.Add("Forms.CommandButton.1", name, True)
    btn.Left = l: btn.Top = t: btn.Width = w: btn.Height = h
    btn.Caption = caption
    btn.BackColor = bgColor
    btn.ForeColor = CLR_TEXT_DARK
    btn.Font.Name = "Segoe UI": btn.Font.Size = 9
    Set AddButton = btn
End Function

Private Sub WatchField(ByVal tb As MSForms.TextBox, ByVal key As String)
    Dim w As clsCSAStairFieldWatcher
    Set w = New clsCSAStairFieldWatcher
    w.Bind tb, Me, key
    mWatchers.Add w
End Sub

Private Sub SelectComboValue(ByVal cb As MSForms.ComboBox, ByVal target As String)
    Dim i As Long
    For i = 0 To cb.ListCount - 1
        If StrComp(CStr(cb.List(i)), target, vbTextCompare) = 0 Then
            cb.ListIndex = i
            Exit Sub
        End If
    Next i
    If cb.ListCount > 0 Then cb.ListIndex = 0
End Sub
