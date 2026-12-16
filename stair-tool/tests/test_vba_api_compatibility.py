"""Source-contract guards; real VBA/COM tests are shipped as runnable macros.

These tests do not emulate VBA or certify any AutoCAD release.
"""
import re
import unittest
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
VBA = ROOT / 'vba'
UI = ROOT / 'ui'
TOOLS = ROOT / 'tools'


class VbaApiCompatibilityTests(unittest.TestCase):
    def test_release_contract_has_exact_ten_targets_2018_to_2027_and_primary_2022(self):
        source = (VBA / 'modCSAStairHost.bas').read_text()
        pairs = re.findall(r'Case "([0-9.]+)": CSA_AcadReleaseYear = (\d+)', source)
        expected = [('22.0', '2018'), ('23.0', '2019'), ('23.1', '2020'),
                    ('24.0', '2021'), ('24.1', '2022'), ('24.2', '2023'),
                    ('24.3', '2024'), ('25.0', '2025'), ('25.1', '2026'),
                    ('26.0', '2027')]
        self.assertEqual(pairs, expected)
        self.assertIn('CSA_PRIMARY_CAD_YEAR As Long = 2022', source)
        # Split("") produces an empty array in VBA: guard before UBound.
        self.assertLess(source.index('If Len(prefix) = 0'), source.index('parts = Split'))
        self.assertLess(source.index('If UBound(parts) < 1'), source.index('Select Case'))
        self.assertIn('If release = 0 Then', source)
        self.assertIn('#If VBA7 And Win64 Then', source)

    def test_host_does_not_attach_to_a_different_autocad_process(self):
        source = (VBA / 'modCSAStairHost.bas').read_text()
        code = '\n'.join(line for line in source.splitlines() if not line.lstrip().startswith("'"))
        self.assertIn('Set document = ThisDrawing', code)
        self.assertNotRegex(code, r'\b(?:CreateObject|GetObject)\s*\(')
        self.assertIn('Dim point(0 To 2) As Double', code)

    def test_pointer_width_and_gdi_resource_lifetime(self):
        source = (VBA / 'modCSAStairWinApi.bas').read_text()
        vba7 = source.split('#If VBA7 Then', 1)[1].split('#Else', 1)[0]
        declares = re.findall(r'Private Declare PtrSafe Function \w+', vba7)
        self.assertGreaterEqual(len(declares), 19)
        self.assertRegex(vba7, r'GetDC.*ByVal hwnd As LongPtr\) As LongPtr')
        self.assertRegex(vba7, r'ReleaseDC.*hwnd As LongPtr.*hdc As LongPtr\) As Long')
        self.assertRegex(vba7, r'GetDeviceCaps.*hdc As LongPtr.*index As Long\) As Long')
        self.assertRegex(vba7, r'GetOpenFileNameW.*CSA_OpenFileNameW\) As Long')
        self.assertRegex(vba7, r'OleCreatePictureIndirect.*CSA_PictDescBmp.*CSA_Guid.*ByVal fOwn As Long.*lplpvObj As Object\) As Long')
        # Ensure all VBA7 declares use PtrSafe
        self.assertNotRegex(vba7, r'Declare\s+Function')
        body = source.split('Public Function CSA_SystemDpiX', 1)[1].split('Public Function CSA_PixelsToFormPoints', 1)[0]
        success, failure = body.split('Failed:', 1)
        self.assertIn('ReleaseDC 0, hdc', success)
        self.assertIn('If hdc <> 0 Then ReleaseDC 0, hdc', failure)
        # Ensure GDI cleanup releases DCs and deletes bitmaps on discard / failure
        discard = source.split('Public Sub CSA_DiscardCanvas', 1)[1].split('End Sub', 1)[0]
        self.assertIn('DeleteObject canvas.hBitmap', discard)
        self.assertIn('DeleteDC canvas.memDC', discard)
        end_pic = source.split('Public Function CSA_EndCanvasToPicture', 1)[1].split('End Function', 1)[0]
        self.assertIn('If bmp <> 0 Then DeleteObject bmp', end_pic)

    def test_api_smoke_writes_only_to_disposable_document(self):
        source = (VBA / 'modCSAStairApiTests.bas').read_text()
        self.assertIn('"26.0"', source)
        self.assertIn('2027', source)
        self.assertIn('Public Sub CSA_TestFormPreviewApi()', source)
        active_x = source.split('Public Sub CSA_TestActiveXApi()', 1)[1].split('Public Sub CSA_TestFormPreviewApi()', 1)[0]
        self.assertIn('Set original = CSA_CadDocument()', active_x)
        self.assertIn('Set app = original.Application', active_x)
        self.assertIn('Set testDoc = app.Documents.Add', active_x)
        self.assertIn('Set space = testDoc.ModelSpace', active_x)
        self.assertNotRegex(active_x, r'original\.(?:Close|Save|SetVariable|ModelSpace|Layers|Blocks)')
        self.assertNotRegex(active_x, r'\b(?:SaveAs|SendCommand)\b')
        success, failure = active_x.split('Failed:', 1)
        for branch in (success, failure):
            self.assertIn('testDoc.Close False', branch)
            self.assertIn('original.Activate', branch)
        for api in ('AddLightWeightPolyline', 'AddDimAligned', 'GetBoundingBox',
                    'InsertBlock', 'GetAttributes', 'SetXData', 'GetXData'):
            self.assertIn(api, active_x)

    def test_host_guards_run_before_form_and_drawing_mutations(self):
        main = (VBA / 'modCSAStairMain.bas').read_text()
        self.assertLess(main.index('CSA_HostReady()'), main.index('Load frmCSAStair'))
        preview = (VBA / 'modCSAStairPreview.bas').read_text()
        for proc in ('CSA_RenderPreview', 'CSA_DrawSectionFinal', 'CSA_DrawPlanFinal'):
            body = preview.split('Public Sub ' + proc, 1)[1].split('End Sub', 1)[0]
            self.assertLess(body.index('CSA_HostReady()'), body.index('CSA_ClearPreview'))
        adapter = (VBA / 'modCSAStairAdapter.bas').read_text()
        for proc, mutation in [('CSA_InsertTaggedBlock', '.InsertBlock'),
                               ('CSA_AddAlignedDimension', '.AddDimAligned')]:
            body = adapter.split('Public Function ' + proc, 1)[1].split('End Function', 1)[0]
            self.assertLess(body.index('CSA_RequireSupportedHost'), body.index(mutation))

    def test_no_public_macro_collisions_with_compat_module(self):
        compat = (ROOT / 'CSA_StairCase_Compat.bas').read_text()
        compat_pubs = set(re.findall(r'^Public (?:Sub|Function) (\w+)', compat, re.M))
        project_pubs = set()
        for bas in VBA.glob('*.bas'):
            project_pubs.update(re.findall(r'^Public (?:Sub|Function) (\w+)', bas.read_text(), re.M))
        self.assertEqual(compat_pubs & project_pubs, set())

    def test_programmatic_userform_classes_and_ascii_safety(self):
        for path in list(VBA.glob('*.bas')) + list(UI.glob('*.cls')) + [UI / 'frmCSAStair.code.bas']:
            raw = path.read_text(encoding='utf-8')
            raw.encode('ascii')  # Must stay pure ASCII for VBAIDE across Windows locales.
        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        watcher = (UI / 'clsCSAStairFieldWatcher.cls').read_text()
        form_code = (UI / 'frmCSAStair.code.bas').read_text()
        self.assertIn('Attribute VB_Name = "clsCSAStairFormController"', ctrl)
        self.assertIn('Attribute VB_Name = "clsCSAStairFieldWatcher"', watcher)
        self.assertIn('clsCSAStairFormController', form_code)
        # Complete 4-tab UI controls (General, Beams, Rebar, Display & Plan); zero Excel UI & zero X/Y boxes
        for name in ('txtStairName', 'txtSectionMark', 'cboStairType', 'txtBottomElev', 'txtTopElev',
                     'txtLowerLandingLen', 'txtFlightRunLen', 'txtUpperLandingLen',
                     'txtLowerSteps', 'txtFlightSteps', 'txtFlightWidth', 'txtLandingWidth',
                     'cboDimStyle', 'cboScale',
                     'txtInclinedSlab', 'txtLowerSlab', 'txtUpperSlab',
                     'txtLowOuterBeamW', 'txtLowInnerBeamW', 'txtLowBeamClearSpan', 'txtLowBeamDownstand',
                     'txtUpInnerBeamW', 'txtUpOuterBeamW', 'txtUpBeamDownstand', 'lblSupportSummary',
                     'txtCover', 'txtFlightBotBar', 'txtFlightTopBar',
                     'txtLowerLandingBar', 'txtUpperLandingBar', 'txtDistBar',
                     'cboRebarLayers', 'txtAnchorFactor', 'txtStartBarMark', 'txtMemberCount',
                     'cboBarSymbol', 'cboLowerJoint', 'cboUpperJoint',
                     'chkUpperLandBars', 'chkLowerLandBars',
                     'chkUpperLandDots', 'chkLowerLandDots',
                     'chkEndHooks', 'chkNeckStirrups',
                     'txtTitleHeight', 'txtDimSpacing', 'txtDotBlankSize', 'txtTickSize',
                     'chkOverallWidth', 'chkConcreteDetails', 'chkElevations',
                     'chkSectionSymbol', 'chkStepCounts',
                     'txtFlight1', 'txtFlight2', 'txtFlight3', 'txtTread', 'txtLanding',
                     'txtWellGap', 'cboDirection', 'PickInsertionPoint',
                     'imgSectionPreview', 'imgPlanPreview', 'imgBothPreview',
                     'btnZoomFit', 'btnZoomLower', 'btnZoomUpper', 'btnZoomOuter',
                     'lblSummary', 'mForm.Repaint',
                     'chkDimensions', 'chkRebar', 'chkCreateLayers',
                     'cmdResetDefaults', 'cmdDrawSection', 'cmdDrawPlan',
                     'cmdClear', 'cmdCancel'):
            self.assertIn(name, ctrl)
        for removed in ('cmdPickPoint', 'cmdPreview', 'cmdLoadExcel', 'chkOpenExcel',
                        'CSA_LoadInputFromExcel', 'CSA_PickExcelFile'):
            self.assertNotIn(removed, ctrl)
        self.assertIn('CSA_RenderSectionBitmap', ctrl)
        self.assertIn('CSA_RenderPlanBitmap', ctrl)
        self.assertIn('CSA_RenderBothBitmap', ctrl)

    def test_vba_packages_have_crlf_line_endings(self):
        for zip_name in ('CSA_Stair_VBA_API_2018-2027.zip', 'CSA_Stair_VBA_UI_2018-2027.zip'):
            path = TOOLS / zip_name
            self.assertTrue(path.exists(), f'Missing package: {zip_name}')
            with ZipFile(path) as zf:
                for member in zf.namelist():
                    if member.endswith(('.bas', '.cls')):
                        raw = zf.read(member)
                        self.assertIn(b'\r\n', raw, member)
                        self.assertNotIn(b'\n', raw.replace(b'\r\n', b''), member)

    def test_no_vba_reserved_keywords_as_identifiers(self):
        forbidden = ('scale', 'line', 'circle', 'pset', 'input', 'print',
                     'write', 'open', 'close', 'lock', 'stop', 'step',
                     'sgn', 'abs', 'fix', 'int', 'len', 'mid', 'mod',
                     'spc', 'tab', 'cbool', 'cdbl', 'cint', 'clng', 'cstr')
        files = list(VBA.glob('*.bas')) + list(UI.glob('*.cls')) + [UI / 'frmCSAStair.code.bas']
        for path in files:
            for lineno, raw in enumerate(path.read_text().splitlines(), 1):
                code = raw.split("'", 1)[0]
                for kw in forbidden:
                    self.assertNotRegex(
                        code, rf'\b(?:ByVal|ByRef|Dim|Private|Public|For)\s+(?:WithEvents\s+)?{kw}\b',
                        f'Reserved VBA keyword "{kw}" used at {path.name}:{lineno}'
                    )
                    self.assertNotRegex(
                        code, rf',\s*{kw}\s+As\b',
                        f'Reserved VBA keyword "{kw}" used at {path.name}:{lineno}'
                    )

    def test_vba_layers_migrated_from_gb_to_csa(self):
        for path in (VBA / 'modCSAStairTypes.bas', VBA / 'modCSAStairAdapter.bas',
                     VBA / 'modCSAStairPlanGeom.bas', VBA / 'modCSAStairPlanDraw.bas',
                     VBA / 'modCSAStairSectionGeom.bas', VBA / 'modCSAStairSectionDraw.bas',
                     ROOT / 'CSA_StairCase_Compat.bas'):
            text = path.read_text()
            self.assertNotRegex(text, r'"\d{2}-GB-[^"]+"', f'Legacy GB layer found in {path.name}')
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for expected in ('04-CSA-Dim', '05-CSA-Hatch', '06-CSA-Slab-bor', '10-CSA-Text',
                         '11-CSA-Cao Do', '12-CSA-Ky hieu', '18-CSA-Reinf', '20-CSA-GC',
                         '21-CSA-BD', '22-CSA-NC'):
            self.assertIn(f'"{expected}"', types_src)

    def test_bilingual_language_module_and_form_toggle(self):
        lang_src = (VBA / 'modCSAStairLang.bas').read_text()
        lang_src.encode('ascii')  # Must stay pure ASCII using ChrW$
        en_block = lang_src.split('Private Function TranslateEn', 1)[1].split('End Function', 1)[0]
        vi_block = lang_src.split('Private Function TranslateVi', 1)[1].split('End Function', 1)[0]
        en_keys = set(re.findall(r'Case "([A-Z0-9_]+)":', en_block))
        vi_keys = set(re.findall(r'Case "([A-Z0-9_]+)":', vi_block))
        self.assertEqual(en_keys, vi_keys)
        self.assertGreaterEqual(len(en_keys), 60)
        ctrl_src = (UI / 'clsCSAStairFormController.cls').read_text()
        self.assertIn('cboLanguage', ctrl_src)
        self.assertIn('ApplyLanguage', ctrl_src)

    def test_phase3_plan_engine_separation_and_host_guard(self):
        geom = (VBA / 'modCSAStairPlanGeom.bas').read_text()
        self.assertLess(geom.rindex('End Type'), geom.index('Public Sub CSA_BuildPlanModel'))
        self.assertNotIn('ThisDrawing', geom)
        self.assertNotIn('ModelSpace', geom)
        draw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        self.assertIn('Public Sub CSA_DrawPlanModel', draw)
        self.assertLess(draw.index('CSA_HostReady()'), draw.index('CSA_BuildPlanModel'))
        preview = (VBA / 'modCSAStairPreview.bas').read_text()
        self.assertIn('CSA_DrawPlanModel', preview)

    def test_phase4_section_rebar_engine_and_dst_command(self):
        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        self.assertLess(geom.rindex('End Type'), geom.index('Public Sub CSA_BuildSectionModel'))
        self.assertNotIn('ThisDrawing', geom)
        self.assertNotIn('ModelSpace', geom)
        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        self.assertIn('Public Sub CSA_DrawSectionModel', draw)
        self.assertLess(draw.index('CSA_HostReady()'), draw.index('CSA_BuildSectionModel'))
        preview = (VBA / 'modCSAStairPreview.bas').read_text()
        self.assertIn('CSA_DrawSectionModel', preview)
        main = (VBA / 'modCSAStairMain.bas').read_text()
        self.assertIn('Public Sub DST()', main)
        dst_lsp = (TOOLS / 'CSA_DST.lsp').read_text()
        self.assertIn('(defun c:DST', dst_lsp)

    def test_v56_section_ui_only_zero_excel_parity_contracts(self):
        # 1. Zero Excel module or Excel.Application COM dependency anywhere in VBA/UI
        self.assertFalse((VBA / 'modCSAStairExcel.bas').exists())
        for path in list(VBA.glob('*.bas')) + list(UI.glob('*.cls')):
            self.assertNotIn('Excel.Application', path.read_text(), path.name)

        # 2. Pure math module stays ActiveX-free and provides unbounded line intersection
        math_src = (VBA / 'modCSAStairMath.bas').read_text()
        self.assertNotIn('ThisDrawing', math_src)
        self.assertNotIn('ModelSpace', math_src)
        for sym in ('CSA_LineIntersect', 'CSA_CleanPath', 'CSA_PolygonArea', 'CSA_SegIntersect',
                    'CSA_PointInPolygon', 'CSA_PathClearance', 'CSA_PathDistance',
                    'CSA_ParseBar', 'CSA_ParseYesNo', 'CSA_ParseLayerMode'):
            self.assertIn(sym, math_src)

        # 3. Section geometry v5.6 + joint detailing parity driven 100% by CSA_ComputeSection24Points
        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('CSA_ComputeSection24Points', 'CSA_SupportLabel',
                    'ResolveLowerJointMode', 'ResolveUpperJointMode', 'HasSteppedUpperNeck',
                    'CSA_ValidateConcreteDetails', 'CSA_ValidateStepOptions',
                    'CSA_ValidateRebarPreflight', 'CSA_ValidateSectionPreflight',
                    'AddSection15DetailDims', 'BuildBeamFlightEnd', 'BuildUpperBeamFlightEnd',
                    'BuildUpperBeamLandingEnd', 'JointTurnAt', 'HookPoint',
                    'CalcNeckBox', 'BuildRoundedBox', 'QUARTER_BULGE',
                    'BuildStations', 'FindCalloutTargets', 'overall_width'):
            self.assertIn(sym, geom)
        self.assertIn('If nh >= 150# Then', geom)
        self.assertIn('xBot = xTop + 15#', geom)
        self.assertIn('yHoriz = yUpBot + 20#', geom)
        self.assertIn('outerW >= (2# * cover + 15#)', geom)
        self.assertNotRegex(geom, r'\bIIf\s*\([^)]*(?:CSA_Pt\s*\(|body\.[AB]\b)')

        # 4. Section ActiveX draw v5.6 parity (rollback, bulges, solid dots, Arial DK-KC, 144 collision)
        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('StartUndoMark', 'EndUndoMark', 'CSA_FINAL_APP', 'SetBulge',
                    'DrawSolidRebarDot', 'ConstantWidth', 'FormatNoteArial',
                    'CSA_ResolveArialStyle', 'FindLabelShift', 'LabelOutsideShift',
                    'CollectModelSpaceObstacles', 'AddBoxEdgesAsSegments',
                    'DrawSecCaption', 'ARCH_HALF_FACTOR'):
            self.assertIn(sym, draw)

        # 5. FormPreview renders the exact 24-pt UI section model
        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        self.assertIn('DrawSection24Canvas', fp)
        self.assertIn('CSA_ComputeSection24Points', fp)

        # 6. Packaged UI ZIP has zero Excel module and includes all v5.6 modules
        with ZipFile(TOOLS / 'CSA_Stair_VBA_UI_2018-2027.zip') as zf:
            names = set(zf.namelist())
            self.assertNotIn('modCSAStairExcel.bas', names)
            for req in ('modCSAStairMath.bas', 'modCSAStairSectionGeom.bas',
                        'modCSAStairSectionDraw.bas', 'modCSAStairSectionTests.bas'):
                self.assertIn(req, names)

    def test_modal_dispatch_and_error_handler_safety(self):
        # 1. Form controller must never stack nested modal mForm.Show calls inside button clicks
        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        self.assertNotIn('mForm.Show', ctrl)
        self.assertIn('Public Sub RunPendingAction(', ctrl)
        self.assertIn('gCSAPendingAction = "DRAW_SECTION"', ctrl)
        self.assertIn('Set gCSAActiveController = Me', ctrl)
        # Never wipe Err.Description with On Error Resume Next before displaying an error
        self.assertNotRegex(ctrl, r'Failed:\s*\n\s*On Error Resume Next')

        # 2. Main entry dispatches pending form actions outside the modal .Show loop
        main = (VBA / 'modCSAStairMain.bas').read_text()
        self.assertIn('Public gCSAPendingAction As String', main)
        self.assertIn('Public gCSAActiveController As clsCSAStairFormController', main)
        self.assertIn('gCSAActiveController.RunPendingAction actionName', main)

        # 3. Section & plan renderers must not leak active VBA error-handler state without Resume
        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('TryAddEntityObstacle', 'TryInsertSectionBlock', 'TryGetBBox',
                    'doc.Regen CSA_AC_ACTIVE_VIEWPORT'):
            self.assertIn(sym, draw)
        self.assertNotIn('On Error GoTo NextEnt', draw)
        self.assertNotIn('On Error GoTo FallbackCallout', draw)
        self.assertNotIn('On Error GoTo FallbackLevel', draw)
        self.assertNotIn('On Error GoTo FallbackDaucat', draw)

        plan_draw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        self.assertIn('Resume FallbackVectorResume', plan_draw)

    def test_dot_block_tie_layer_native_leaders_and_live_preview(self):
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for expected in ('CSA_BLOCK_DOT As String = "CHAM THEP"',
                         'CSA_DOT_BLOCK_SCALE As Double = 0.65#',
                         'CSA_DOT_OFFSET_MM As Double = 10#',
                         'CSA_LEADER_SCALE As Double = 0.25#',
                         'CSA_LAYER_TIE As String = "19-CSA-Tie"',
                         'v.DotBlankSizeMm = 150#',
                         'v.TickSizeMm = 100#'):
            self.assertIn(expected, types_src)

        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        self.assertIn('AddRoundedRectPoly m, rBox, CSA_LAYER_TIE', geom)
        self.assertIn('rad = cover + CSA_DOT_OFFSET_MM', geom)
        self.assertIn('dotRad = cover + CSA_DOT_OFFSET_MM', geom)

        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for expected in ('AC_LINE_WITH_ARROW As Long = 2',
                         'AC_ARROW_ARCH_TICK As Long = 4',
                         'AC_ARROW_ORIGIN As Long = 7',
                         'SecBlockExists(doc, CSA_BLOCK_DOT)',
                         'CSA_DOT_BLOCK_SCALE',
                         'TryAddCalloutLeader',
                         'space.AddLeader(pts, annotObj, AC_LINE_WITH_ARROW)',
                         'space.AddLeader(pts2, annotObj, AC_LINE_WITH_ARROW)',
                         'ldr.ArrowheadType = IIf(isDot, AC_ARROW_ORIGIN, AC_ARROW_ARCH_TICK)',
                         'ldr.ScaleFactor = CSA_LEADER_SCALE',
                         'ldrLayer = IIf(isPreview, CSA_LAYER_PREVIEW, CSA_LAYER_DIM)'):
            self.assertIn(expected, draw)

        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        for expected in ('CLR_TIE As Long = &HD200D2',
                         'CSA_RenderBothBitmap',
                         'DrawClippedLine',
                         'ZoomBadgeText'):
            self.assertIn(expected, fp)

    def test_bilingual_validation_errors_and_autocad_window_centering(self):
        # 1. Expanded bilingual dictionary (EN & VI keys 1:1 paired, full non-abbreviated labels + error hints)
        lang_src = (VBA / 'modCSAStairLang.bas').read_text()
        en_block = lang_src.split('Private Function TranslateEn', 1)[1].split('End Function', 1)[0]
        vi_block = lang_src.split('Private Function TranslateVi', 1)[1].split('End Function', 1)[0]
        en_keys = set(re.findall(r'Case "([A-Z0-9_]+)":', en_block))
        vi_keys = set(re.findall(r'Case "([A-Z0-9_]+)":', vi_block))
        self.assertEqual(en_keys, vi_keys)
        self.assertGreaterEqual(len(en_keys), 150)

        # 2. All validation/error modules route diagnostics through CSA_Tr(...)
        geom_plan = (VBA / 'modCSAStairGeometry.bas').read_text()
        self.assertIn('CSA_Tr("ERR_NAME_REQ")', geom_plan)
        self.assertIn('CSA_Tr("ERR_RISER_SUM_1")', geom_plan)

        geom_sec = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for key in ('CSA_Tr("ERR_SPANS_POS")', 'CSA_Tr("ERR_BAR_FORMAT")',
                    'CSA_Tr("ERR_FIT_FLIGHT_TAIL")', 'CSA_Tr("ERR_FIT_LAND_TAIL")',
                    'CSA_Tr("ERR_NECK_TAIL")', 'CSA_Tr("ERR_LEADER_1")',
                    'CSA_Tr("SUP_BEAM_DROP")', 'CSA_Tr("ERR_BEAM_LT_SLAB")',
                    'CSA_Tr("ERR_LOW_BEAM_POS")'):
            self.assertIn(key, geom_sec)

        layers = (VBA / 'modCSAStairLayers.bas').read_text()
        for key in ('CSA_Tr("ERR_LAYER_MISSING")', 'CSA_Tr("ERR_LAYER_LOCKED")',
                    'CSA_Tr("ERR_PREV_LOCKED")', 'CSA_Tr("DLG_TITLE")'):
            self.assertIn(key, layers)

        draw_sec = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        self.assertIn('CSA_Tr("MSG_SEC_STOPPED")', draw_sec)

        # 3. Win32 AutoCAD window centering helpers and controller hooks (no edits to frmCSAStair.code.bas)
        winapi = (VBA / 'modCSAStairWinApi.bas').read_text()
        for sym in ('GetWindowRect', 'GetForegroundWindow', 'MonitorFromWindow', 'GetMonitorInfoW',
                    'CSA_SystemDpiY', 'CSA_PixelsToFormPointsY', 'CSA_GetWindowRectPoints'):
            self.assertIn(sym, winapi)

        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('Private mNeedsCenter As Boolean', 'Public Sub PrepareForShow()',
                    'Public Sub CenterOnAutoCAD()', 'CSA_GetWindowRectPoints(',
                    'mForm.StartUpPosition = 0', 'lblStatus.WordWrap = True',
                    'CSA_Tr("HINT_REBAR_TAB")', 'CSA_Tr("DLG_TITLE")',
                    'CSA_Tr("ERR_ACAD_GENERIC")'):
            self.assertIn(sym, ctrl)

        main = (VBA / 'modCSAStairMain.bas').read_text()
        self.assertIn('gCSAActiveController.PrepareForShow', main)

    def test_nine_cad_and_ui_enhancements(self):
        # 1. Types: FitAnchorToBeam, StepDrawMode, deterministic clear span & scale helpers
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for sym in ('FitAnchorToBeam As Boolean', 'StepDrawMode As String',
                    'CSA_ParseScaleDenom', 'CSA_FormatScaleSlash', 'CSA_AutoLowerClearSpan'):
            self.assertIn(sym, types_src)

        # 2. Section geometry: total beam height, beam hatches, beam-excluded landing dots,
        #    FitAnchorToBeam >= 50 mm soffit clearance, RC/BRICK steps, beamless miter, zero REBAR DRAFT
        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('EffectiveBeamDrop', 'CSASecBeamHatch', 'beamHatches()', 'stepHatches()',
                    'lower_beam_total', 'upper_beam_total', 'AddBeamHatch', 'AddStepHatchPoly',
                    'v.FitAnchorToBeam', 'v.StepDrawMode', 'CSA_ParseScaleDenom(v.ScaleText) / 2#'):
            self.assertIn(sym, geom)
        self.assertNotIn('REBAR DRAFT:', geom)
        self.assertNotIn('JOINT DETAIL DRAFT:', geom)

        # 3. Section draw: dashed linetype fallback, AR-CONC / ANSI31 hatches, underlined MText, AcDbHatch ignored
        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('ResolveDashedLinetype', 'DrawSecBeamHatch', 'DrawSecStepHatch',
                    '"DASHED"', '"DASHEDX2"', '"AR-CONC"', '"ANSI31"', 'space.AddHatch',
                    'space.AddMText', 'CAD_TITLE_SEC', 'CAD_SCALE_PREFIX', 'kind = "AcDbHatch"'):
            self.assertIn(sym, draw)
        self.assertNotIn('"Daucat"', draw)

        # 4. Plan view: underlined MText title + scale (no legacy "PLAN VIEW - " plain text)
        plan_geom = (VBA / 'modCSAStairPlanGeom.bas').read_text()
        self.assertIn('CAD_TITLE_PLAN', plan_geom)
        self.assertIn('CAD_SCALE_PREFIX', plan_geom)
        self.assertIn('CSA_CurrentLang()', plan_geom)
        self.assertNotIn('PLAN VIEW - ', plan_geom)
        plan_draw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        self.assertIn('DrawPlanTitleMText', plan_draw)
        self.assertIn('space.AddMText', plan_draw)

        # 5. Form preview: beam hatches, brick steps, L1=/L2=/L3=/H= annotations
        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        for sym in ('CLR_HATCH', 'm.beamHatchCount', 'm.stepHatchCount',
                    '"L1="', '"L2="', '"L3="', '"H="'):
            self.assertIn(sym, fp)

        # 6. Controller: ASCII title bar, cboStepMode, txtHatchScale, chkFitAnchorToBeam, deterministic CSA_AutoLowerClearSpan
        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('mForm.Caption = "CSA Stair Drawing  |  CSA Tools"',
                    'cboStepMode', 'txtHatchScale', 'chkFitAnchorToBeam',
                    'CSA_AutoLowerClearSpan', '"lowclear"'):
            self.assertIn(sym, ctrl)
        self.assertNotIn('mLastL1', ctrl)
        self.assertNotIn('Author: CoAnTran', ctrl)

        # 7. Latest CAD/UI refinements: exact steps on raw(2)->raw(3), equator bubble-touch leader,
        #    2-pt horizontal dot leaders, 4-bar lower-neck detailing, neck-excluded landing dots,
        #    'STEPS x mm = <>' dim text, 10 mm dot offset, unified compact callout spacing
        self.assertIn('HatchScale As Double', types_src)
        for sym in ('ERR_HATCH_SCALE', 'CalcNeckFilletRadius', 'LandingCalloutRight',
                    'treadN = v.FlightSteps - 1', 'hStep = (raw(3).Y - raw(2).Y) / CDbl(treadN)',
                    'BuildLowerNeckFlightEnd', 'BuildLowerNeckLandingEnd',
                    '" STEPS x "', 'ElseIf NeckHeight(raw, False) > 0.5 Then',
                    'pickFrac = IIf(isTop, 0.65, 0.35)', 'dyOff = IIf(isDotted, 370#, 160#)'):
            self.assertIn(sym, geom)
        for sym in ('ComputeBubbleTouchX', 'gridLtScale = CSA_ParseScaleDenom(v.ScaleText) / 100#',
                    'lnObj.LinetypeScale = gridLtScale', '"AR-B88"',
                    'moveDy = (origCy + margin) - tLy', 'farX = IIf(bubbleOnRight, finalCx - rad, finalCx + rad)',
                    'pts2(0 To 5)'):
            self.assertIn(sym, draw)

    def test_six_dst_updates_single_flight_upstand_tread_csa_dim(self):
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for sym in ('TreadMode As String', 'LowOuterBeamAlign As String',
                    'UpOuterBeamAlign As String', 'v.TreadMode = "AUTO"',
                    'v.LowOuterBeamAlign = "TOP"', 'v.UpOuterBeamAlign = "TOP"'):
            self.assertIn(sym, types_src)

        layers_src = (VBA / 'modCSAStairLayers.bas').read_text()
        for sym in ('Public Function CSA_NormalizeDimStyleName(',
                    'Public Function CSA_EnsureDimStyle(',
                    '"CSA " & Mid$(s, 4)'):
            self.assertIn(sym, layers_src)

        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('Private Function IsSingleFlight(',
                    'Private Function IsLowerOuterUpstand(',
                    'Private Function IsUpperOuterUpstand(',
                    'Private Sub BuildConcreteOutline(',
                    'Private Function BuildSingleFlightStarterEnd(',
                    'HasSteppedUpperNeck = False',
                    'If upper Then Exit Function',
                    'LandingCalloutRight = (Not isTop)',
                    'CSA_Tr("ERR_SPANS_1F")',
                    'CSA_Tr("SUP_SINGLE_BEAM")',
                    'CSA_Tr("SUP_SINGLE_SLAB")',
                    'If isUpstand Then'):
            self.assertIn(sym, geom)

        draw_sec = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        draw_plan = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        for src in (draw_sec, draw_plan):
            self.assertIn('CSA_NormalizeDimStyleName(', src)
            self.assertIn('CSA_EnsureDimStyle(doc, dimStyleUse)', src)

        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        self.assertIn('If v.StairType <> CSA_TYPE_SINGLE_FLIGHT And (rawCheck(1).X - rawCheck(0).X) > 1# Then', fp)
        self.assertIn('UCase$(Trim$(v.LowOuterBeamAlign)) = "BOTTOM"', fp)

        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('cboTreadMode', 'txtStepTread', 'cboLowOuterAlign', 'cboUpOuterAlign',
                    'CSA_Tr("TREAD_AUTO")', 'CSA_Tr("TREAD_FIXED")',
                    'CSA_Tr("ALIGN_TOP")', 'CSA_Tr("ALIGN_BOT")',
                    'CSA_NormalizeDimStyleName(', 'Private Sub cboTreadMode_Change()',
                    'Private Sub cboLowOuterAlign_Change()', 'Private Sub cboUpOuterAlign_Change()'):
            self.assertIn(sym, ctrl)
        self.assertNotIn('UP_JOINT_STEPPED', ctrl)
        self.assertNotIn('"GB 25"', ctrl)

        sec_tests = (VBA / 'modCSAStairSectionTests.bas').read_text()
        for sym in ('CSA_TYPE_SINGLE_FLIGHT', 'UpOuterBeamAlign = "BOTTOM"',
                    'CSA_NormalizeDimStyleName("GB 25") = "CSA 25"',
                    'm.callouts(2).isRight = True', 'foundNeckTie = 1'):
            self.assertIn(sym, sec_tests)

    def test_single_flight_wings_neck_width_150mm_and_tie_callout(self):
        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('SingleFlightHasStarterBeam', 'SingleFlightWingLen',
                    'SingleFlightWingBounds', 'BuildSingleFlightTopOutline',
                    'BuildSingleFlightBottomOutline', 'AddBreaklinePoly',
                    'CSA_LAYER_CUT', 'raw(15) = CSA_Pt(ao27, 0#)',
                    'remHoriz = ancLen - availVert',
                    'If nh >= 150# Then',
                    'b.bottomY = raw(1).Y + inset',
                    'botShelfY = tieTargetY'):
            self.assertIn(sym, geom)
        # Neck stirrup must NEVER penetrate downward into lower slab (raw(20).Y)
        self.assertNotIn('b.bottomY = raw(20).Y + inset', geom)

        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        self.assertIn('CLR_CUT As Long', fp)
        self.assertIn('m.polys(i).layerName = CSA_LAYER_CUT', fp)

        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        self.assertIn('CSA_Tr("LAND_SLABS_1F")', ctrl)
        self.assertIn('CSA_Tr("HDR_LOW_BEAM_1F")', ctrl)

    def test_neck_cover_spider_callout_defpoints_and_dt1_dt4_beams(self):
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for sym in ('NeckLongBar As String', 'NeckTieBar As String',
                    'DrawBeamSections As Boolean', 'v.NeckLongBar = "4d8"',
                    'v.NeckTieBar = "8a200"', 'v.DrawBeamSections = True'):
            self.assertIn(sym, types_src)

        math_src = (VBA / 'modCSAStairMath.bas').read_text()
        self.assertIn('Public Function CSA_ParseCountBar(', math_src)
        self.assertIn('Public Function CSA_FormatCountBar(', math_src)

        geom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('Public Type CSASecBeamDetail', 'AddBeamDetail',
                    '"DT1"', '"DT2"', '"DT3"', '"DT4"',
                    'inset = cover', 'If (raw(14).Y - inset) < b.topY',
                    'zigW = 28#', 'dyOff = IIf(isDotted, 470#, 230#)',
                    'AddSecLine m, nDots(0).X, nDots(0).Y, nDots(2).X, nDots(2).Y, CSA_LAYER_DIM',
                    'CSA_FormatCountBar(v.NeckLongBar', 'CSA_Tr("ERR_NECK_BAR")'):
            self.assertIn(sym, geom)

        draw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('markX = lv.xLeft + 180#', 'EnsureDefpointsLayer',
                    'ComputeCollectionBBox', 'DrawDefpointsFrame',
                    '"Defpoints"', 'DrawBeamDetailNote', 'DrawBeamCrossSection'):
            self.assertIn(sym, draw)

        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('txtNeckLongBar', 'txtNeckTieBar', 'chkBeamSections',
                    'CSA_Tr("NECK_BARS")', 'CSA_Tr("OPT_BEAM_SECS")',
                    'Private Sub chkBeamSections_Click()'):
            self.assertIn(sym, ctrl)

    def test_plan_v2_section_grids_beam_dot_085_and_red_scale_mtext(self):
        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for sym in ('CSA_BLOCK_MATCAT As String = "MATCATSAN1"',
                    'CSA_BLOCK_GRID_BUBBLE As String = "KH"',
                    'CSA_BEAM_DOT_BLOCK_SCALE As Double = 0.85#',
                    'CSA_SCALE_PAPER_TEXT_MM As Double = 2.5#',
                    'CSA_GRID_TEXT_PAPER_MM As Double = 3.5#',
                    'CSA_PLAN_SYM_SCALE_MULT As Double = 1.4#',
                    'Public Type CSAGridRef', 'gCSACachedSecGrids()',
                    'CSA_ScaleLineHeightMm', 'CSA_BuildTitleScaleMText',
                    r'\P\C1;\H', 'PlanStepNumMode As String',
                    'PlanShowHiddenSteps As Boolean', 'PlanPickGridAxes As Boolean',
                    'PlanWallThicknessMm As Double', 'DrawSectionGrids As Boolean',
                    'HideSectionBeamDims As Boolean',
                    'v.Flight1Risers = v.LowerSteps + v.FlightSteps', 'v.Flight2Risers = v.Flight1Risers',
                    'Public Sub CSA_SaveUserSettings(', 'Public Function CSA_LoadUserSettings('):
            self.assertIn(sym, types_src)

        pgeom = (VBA / 'modCSAStairPlanGeom.bas').read_text()
        for sym in ('Public Type CSAPlanGrid', 'Public Type CSAPlanArrow',
                    'Public Type CSAPlanLevel', 'BuildTwoFlightPlan',
                    'BuildSingleFlightPlan', 'BuildThreeFlightPlan',
                    'AddAngledBreakline', 'AddSectionCut', 'FormatBeamLabel',
                    '"DT1"', '"DT2"', '"DT3"', '"DT4"', '"ANSI32"',
                    'ARROW_HALF_RAD As Double = 0.174532925199433',
                    'AddFilledArrowHead', 'AddPlanLevel', 'yVisSplit', 'yVisL',
                    'CSA_Tr("CAD_STEPS_UNIT")', 'symScale = gridScale * CSA_PLAN_SYM_SCALE_MULT'):
            self.assertIn(sym, pgeom)
        # FFL text and lower-landing stair name removed in favor of Cao do blocks
        self.assertNotIn('"FFL "', pgeom)

        pdraw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        for sym in ('PickPlanGridAxesFromCad', 'CSA_SetCachedSecGrids',
                    'CSA_BLOCK_MATCAT', 'CSA_BLOCK_GRID_BUBBLE',
                    'DrawPlanLevelEntity', 'DrawArrowEntity',
                    'TryCreatePlanHatch', 'EntityTransparency',
                    'GetDynamicBlockProperties', 'tagU = "A"', 'tagU = "S-111"',
                    'att.Height = attH', 'DrawPlanDefpointsFrame',
                    'CSA_BuildTitleScaleMText', 'ent.TextOverride = d.overrideText'):
            self.assertIn(sym, pdraw)

        sgeom = (VBA / 'modCSAStairSectionGeom.bas').read_text()
        for sym in ('Public Type CSASecGrid', 'AddSecGrid',
                    'gCSACachedSecGridCount', 'grid_off_left', 'grid_span_',
                    'If Not v.HideSectionBeamDims Then'):
            self.assertIn(sym, sgeom)

        sdraw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('Private Sub DrawSecGrid(', 'CSA_BLOCK_GRID_BUBBLE',
                    'Array("TRUC")', 'att.Height = attH',
                    'CSA_BEAM_DOT_BLOCK_SCALE', 'rTie = 18#',
                    'mtxt.Height = 125# * scMult',
                    'CSA_BuildTitleScaleMText(titleLine',
                    'CSA_BuildTitleScaleMText(titleStr'):
            self.assertIn(sym, sdraw)

        fp = (VBA / 'modCSAStairFormPreview.bas').read_text()
        for sym in ('For i = 0 To m.gridCount - 1', 'CSA_BuildPlanModel vPrev, pm',
                    'PlanPtToPx', 'pm.stairMinX', 'Optional ByVal zoomMode As String = "FIT"'):
            self.assertIn(sym, fp)

        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('chkSectionGrids', 'chkHideBeamDims', 'cboPlanStepNum',
                    'txtPlanWallThk', 'chkPlanHiddenSteps', 'chkPlanPickGrids',
                    'cmdDrawBoth', 'Case "DRAW_BOTH"', 'CSA_LoadUserSettings',
                    'CSA_SaveUserSettings'):
            self.assertIn(sym, ctrl)
        self.assertNotIn('chkPlanBothCut', ctrl)

    def test_plan_single_flight_validation_rotate90_walls_matcat_and_beam_align(self):
        # 1. Plan validation checks Flight 1 only (Flight 2/3 are display-only)
        geom = (VBA / 'modCSAStairGeometry.bas').read_text()
        self.assertIn('totalRisers = v.Flight1Risers', geom)
        self.assertNotIn('totalRisers = v.Flight1Risers + v.Flight2Risers', geom)

        types_src = (VBA / 'modCSAStairTypes.bas').read_text()
        for sym in ('PlanWallLeft As Boolean', 'PlanWallRight As Boolean', 'PlanRotate90 As Boolean',
                    'SaveSetting APP_KEY, SEC_KEY, "PlanWallLeft"',
                    'SaveSetting APP_KEY, SEC_KEY, "PlanWallRight"',
                    'SaveSetting APP_KEY, SEC_KEY, "PlanRotate90"'):
            self.assertIn(sym, types_src)

        # 2-4, 6 & images 4/5/8: hidden steps continuation, Rotate 90, 05-CSA-Hatch X, left/right walls, dim legs, 1F 90-deg beam labels
        pgeom = (VBA / 'modCSAStairPlanGeom.bas').read_text()
        for sym in ('RotatePlanModel90', 'RotatePt90',
                    'wallL = IIf(v.PlanWallLeft', 'wallR = IIf(v.PlanWallRight',
                    'AddLine m, xF1R, yL1, xF2L, yL2, CSA_LAYER_HATCH',
                    'AddLine m, xF1R, yL2, xF2L, yL1, CSA_LAYER_HATCH',
                    'n2Loop = IIf(showHidden And n2 < n1, n1, n2)',
                    'yDimOrigin = IIf(v.UpOuterBeamW > 0.5',
                    'FormatBeamLabel("DT2", bW, bH), CSA_LAYER_TEXT, True, PI_HALF',
                    'FormatBeamLabel("DT4", bW, bH), CSA_LAYER_TEXT, True, PI_HALF'):
            self.assertIn(sym, pgeom)

        # 5: MATCATSAN1 exact Angle + Distance dynamic properties (never Position X/Y) + 87.5mm att height on A & S-111/S-1111
        pdraw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        for sym in ('isSecAlongY = ((v.StairType = CSA_TYPE_TWO_FLIGHT) Xor v.PlanRotate90)',
                    'propNameU = "ANGLE" Or propNameU = "ANGLE1"',
                    'propNameU = "DISTANCE" Or propNameU = "DISTANCE1"',
                    'tagU = "S-1111"',
                    'attH = CSA_GRID_TEXT_PAPER_MM * IIf(scaleDenom > 0#, scaleDenom, 25#)'):
            self.assertIn(sym, pdraw)

        # Images 9 & 10: DT1..DT4 beam dim extension lines touch beam + bubbles (1, 5, 2) vertically aligned
        sdraw = (VBA / 'modCSAStairSectionDraw.bas').read_text()
        for sym in ('ByVal targetBubbleCx As Double',
                    'shX = targetBubbleCx - origCx',
                    'DrawBeamDetailNote = targetBubbleCx - rad',
                    'dObj.ExtLine1Suppress = False',
                    'dObj.ExtLine2Suppress = False',
                    'dObj.ExtensionLineOffset = 0#'):
            self.assertIn(sym, sdraw)

        # UI controls & bilingual keys
        ctrl = (UI / 'clsCSAStairFormController.cls').read_text()
        for sym in ('chkPlanWallLeft', 'chkPlanWallRight', 'chkPlanRotate90',
                    'CSA_Tr("OPT_WALL_LEFT")', 'CSA_Tr("OPT_WALL_RIGHT")', 'CSA_Tr("OPT_PLAN_ROT90")',
                    'Private Sub chkPlanWallLeft_Click()', 'Private Sub chkPlanWallRight_Click()',
                    'Private Sub chkPlanRotate90_Click()'):
            self.assertIn(sym, ctrl)

    def test_plan_matcat_grid_span_step1_dot_hatch_hidden_and_62_5_text(self):
        pgeom = (VBA / 'modCSAStairPlanGeom.bas').read_text()
        for sym in ('AddSectionCut m, cutX, y0 - 650#, cutX, yTop + 1320# + 240# * scMult',
                    'AddSectionCut m, xSlabL - 1350# - 240# * scMult, cutY, xEnd + 750#, cutY',
                    'AddCircle m, wX1, yL1, 45#, CSA_LAYER_SYMBOL, True',
                    'AddCircle m, xStep0, wY, 45#, CSA_LAYER_SYMBOL, True',
                    'AddCircle m, xF, y0 + wFlight * 0.5, 45#, CSA_LAYER_SYMBOL, True',
                    'AddLine m, xF2L, yPos, xF2R, yPos, CSA_LAYER_HATCH, "DASHED", gridScale',
                    'AddLine m, xPos, y0, xPos, y0 + wFlight, CSA_LAYER_HATCH, "DASHED", gridScale',
                    '62.5 * scMult, FormatBeamLabel("DT1"',
                    '62.5 * scMult, FormatBeamLabel("DT4"',
                    '62.5 * scMult, CStr(i + 1)'):
            self.assertIn(sym, pgeom)
        # Ensure hidden dashed treads no longer draw on CSA_LAYER_PLAN
        self.assertNotIn('CSA_LAYER_PLAN, "DASHED", gridScale', pgeom)
        # Ensure no stale 90mm / 85mm beam or step text heights remain
        self.assertNotIn('90# * scMult', pgeom)
        self.assertNotIn('85# * scMult', pgeom)

        pdraw = (VBA / 'modCSAStairPlanDraw.bas').read_text()
        self.assertIn('targetDist = cutLenWorld', pdraw)
        self.assertNotIn('targetDist = cutLenWorld / IIf(sym.blkScale', pdraw)


if __name__ == '__main__':
    unittest.main()
