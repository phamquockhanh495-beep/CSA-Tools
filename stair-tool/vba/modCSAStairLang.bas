Attribute VB_Name = "modCSAStairLang"
Option Explicit

' Bilingual EN / VI UI localization helper for frmCSAStair and GDI previews.
' All Vietnamese Unicode characters are constructed via ChrW$ so this file
' remains 100% pure 7-bit ASCII and imports cleanly on any Windows locale.

Public Const CSA_LANG_EN As String = "EN"
Public Const CSA_LANG_VI As String = "VI"

Public gCSALanguage As String

Public Function CSA_CurrentLang() As String
    If gCSALanguage <> CSA_LANG_VI Then
        CSA_CurrentLang = CSA_LANG_EN
    Else
        CSA_CurrentLang = CSA_LANG_VI
    End If
End Function

Public Sub CSA_SetLanguage(ByVal langCode As String)
    If UCase$(Trim$(langCode)) = CSA_LANG_VI Then
        gCSALanguage = CSA_LANG_VI
    Else
        gCSALanguage = CSA_LANG_EN
    End If
End Sub

Public Function CSA_Tr(ByVal key As String) As String
    If CSA_CurrentLang() = CSA_LANG_VI Then
        CSA_Tr = TranslateVi(key)
    Else
        CSA_Tr = TranslateEn(key)
    End If
End Function

Private Function TranslateEn(ByVal key As String) As String
    Select Case key
        Case "EN_NAME": TranslateEn = "English"
        Case "VI_NAME": TranslateEn = "Ti" & ChrW$(&H1EBF) & "ng Vi" & ChrW$(&H1EC7) & "t"
        Case "TITLE": TranslateEn = "Stair Drawing"
        Case "SUBTITLE": TranslateEn = "CSA TOOLS  |  STAIR DRAWING"
        Case "HDR_PARAMS": TranslateEn = "  Stair Parameters"
        Case "HDR_PREVIEW": TranslateEn = "  Preview"
        Case "HDR_OPTIONS": TranslateEn = "  Options"
        Case "TAB_GENERAL": TranslateEn = "General"
        Case "TAB_BEAMS": TranslateEn = "Beams"
        Case "TAB_REBAR": TranslateEn = "Rebar"
        Case "TAB_DISPLAY": TranslateEn = "Display"
        Case "TAB_SECTION": TranslateEn = "Section View"
        Case "TAB_PLAN": TranslateEn = "Plan View"
        Case "STAIR_NAME": TranslateEn = "Stair Name:"
        Case "SEC_MARK": TranslateEn = "Section Mark:"
        Case "STAIR_TYPE": TranslateEn = "Stair Type:"
        Case "TYPE_2F": TranslateEn = "Two Flight (With Landing)"
        Case "TYPE_3F": TranslateEn = "Three Flight"
        Case "TYPE_1F": TranslateEn = "Single Flight"
        Case "ELEV_PAIR": TranslateEn = "Bot / Top Elev (m):"
        Case "L1_SPAN": TranslateEn = "Lower Land. L1:"
        Case "L2_SPAN": TranslateEn = "Flight Run L2:"
        Case "L3_SPAN": TranslateEn = "Upper Land. L3:"
        Case "STEPS_PAIR": TranslateEn = "Neck / Flight Steps:"
        Case "WIDTHS_PAIR": TranslateEn = "Flight / Land. W:"
        Case "DIMSTYLE": TranslateEn = "DimStyle:"
        Case "SCALE": TranslateEn = "Scale:"
        Case "INC_SLAB": TranslateEn = "Inclined Slab (mm):"
        Case "LAND_SLABS": TranslateEn = "Low / Up Slab:"
        Case "HDR_LOW_BEAM": TranslateEn = "Lower Landing Beams (0 = none)"
        Case "LOW_BEAM_W": TranslateEn = "Outer / Inner W:"
        Case "LOW_CLEAR": TranslateEn = "Lower Clear Span:"
        Case "LOW_DOWN": TranslateEn = "Lower Downstand:"
        Case "HDR_UP_BEAM": TranslateEn = "Upper Landing Beams (0 = none)"
        Case "UP_BEAM_W": TranslateEn = "Inner / Outer W:"
        Case "UP_DOWN": TranslateEn = "Upper Downstand:"
        Case "COVER": TranslateEn = "Cover (mm):"
        Case "FLIGHT_BOT": TranslateEn = "Flight Bot Bar:"
        Case "FLIGHT_TOP": TranslateEn = "Flight Top Bar:"
        Case "LOW_LAND_BAR": TranslateEn = "Lower Land. Bar:"
        Case "UP_LAND_BAR": TranslateEn = "Upper Land. Bar:"
        Case "DIST_BAR": TranslateEn = "Dist. Rebar:"
        Case "LAYER_ANC": TranslateEn = "Layers / Anchor (d):"
        Case "MARK_QTY": TranslateEn = "Start Mark / Qty:"
        Case "BAR_SYM": TranslateEn = "Bar Symbol:"
        Case "OPT_UP_BARS": TranslateEn = "Upper landing main bars"
        Case "OPT_LOW_BARS": TranslateEn = "Lower landing main bars"
        Case "OPT_UP_DOTS": TranslateEn = "Upper landing transverse dots"
        Case "OPT_LOW_DOTS": TranslateEn = "Lower landing transverse dots"
        Case "TITLE_GAP": TranslateEn = "Title / Dim Gap:"
        Case "DOT_TICK": TranslateEn = "Dot / Tick (mm):"
        Case "OPT_OVERALL_W": TranslateEn = "Overall width dimension"
        Case "OPT_CONC_DET": TranslateEn = "Concrete details (15 dims)"
        Case "OPT_ELEV": TranslateEn = "Elevations (Cao do)"
        Case "OPT_SYM": TranslateEn = "Section symbol (Daucat)"
        Case "OPT_STEPS": TranslateEn = "Step count x tread"
        Case "HDR_PLAN": TranslateEn = "Plan View Parameters"
        Case "FLIGHTS_123": TranslateEn = "Flights 1 / 2 / 3:"
        Case "PLAN_TREAD_L": TranslateEn = "Tread / Mid Land.:"
        Case "PLAN_GAP_DIR": TranslateEn = "Well Gap / Dir.:"
        Case "OPT_DIM": TranslateEn = "Draw Dimensions"
        Case "OPT_REBAR": TranslateEn = "Draw Reinforcement"
        Case "OPT_LAYERS": TranslateEn = "Create CSA Layers"
        Case "BTN_DEFAULTS": TranslateEn = "Defaults"
        Case "BTN_PREVIEW": TranslateEn = "Preview"
        Case "BTN_SECTION": TranslateEn = "Draw Section"
        Case "BTN_PLAN": TranslateEn = "Draw Plan"
        Case "BTN_CLEAR": TranslateEn = "Clear"
        Case "BTN_CANCEL": TranslateEn = "Cancel"
        Case "PV_SEC": TranslateEn = "SECTION"
        Case "PV_PLAN": TranslateEn = "PLAN VIEW"
        Case "PV_RISERS": TranslateEn = "STEPS"
        Case "PV_RISE": TranslateEn = "RISE"
        Case "PV_TREAD": TranslateEn = "TREAD"
        Case "PV_SPAN": TranslateEn = "SPAN"
        Case "DIR_UP": TranslateEn = "UP"
        Case "DIR_DN": TranslateEn = "DN"
        Case "READY": TranslateEn = "Ready"
        Case "ERR_NUM": TranslateEn = "Enter valid numeric stair parameters."
        Case "MSG_PREVIEW_OK": TranslateEn = "Preview updated on CSA-PREVIEW"
        Case "MSG_SEC_OK": TranslateEn = "Section drawn on "
        Case "MSG_PLAN_OK": TranslateEn = "Plan drawn on "
        Case "MSG_CLEAR_OK": TranslateEn = "CSA-PREVIEW cleared"
        Case "MSG_RESET_OK": TranslateEn = "Restored CSA v5.6 default parameters"
        Case "PICK_SEC": TranslateEn = "Pick stair section insertion point: "
        Case "PICK_PLAN": TranslateEn = "Pick stair plan insertion point: "
        Case "PICK_PREV": TranslateEn = "Pick stair preview insertion point: "
        Case "MSG_CANCEL_PICK": TranslateEn = "Point selection cancelled."
        Case Else: TranslateEn = key
    End Select
End Function

Private Function TranslateVi(ByVal key As String) As String
    Select Case key
        Case "EN_NAME": TranslateVi = "English"
        Case "VI_NAME": TranslateVi = "Ti" & ChrW$(&H1EBF) & "ng Vi" & ChrW$(&H1EC7) & "t"
        Case "TITLE": TranslateVi = "V" & ChrW$(&H1EBD) & " C" & ChrW$(&H1EA7) & "u Thang"
        Case "SUBTITLE": TranslateVi = "CSA TOOLS  |  V" & ChrW$(&H1EBC) & " C" & ChrW$(&H1EA6) & "U THANG"
        Case "HDR_PARAMS": TranslateVi = "  Th" & ChrW$(&H00F4) & "ng s" & ChrW$(&H1ED1) & " c" & ChrW$(&H1EA7) & "u thang"
        Case "HDR_PREVIEW": TranslateVi = "  Xem tr" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c"
        Case "HDR_OPTIONS": TranslateVi = "  T" & ChrW$(&H00F9) & "y ch" & ChrW$(&H1ECD) & "n"
        Case "TAB_GENERAL": TranslateVi = "C" & ChrW$(&H01A1) & " b" & ChrW$(&H1EA3) & "n"
        Case "TAB_BEAMS": TranslateVi = "BT & D" & ChrW$(&H1EA7) & "m"
        Case "TAB_REBAR": TranslateVi = "C" & ChrW$(&H1ED1) & "t th" & ChrW$(&H00E9) & "p"
        Case "TAB_DISPLAY": TranslateVi = "Hi" & ChrW$(&H1EC3) & "n th" & ChrW$(&H1ECB)
        Case "TAB_SECTION": TranslateVi = "M" & ChrW$(&H1EB7) & "t c" & ChrW$(&H1EAF) & "t"
        Case "TAB_PLAN": TranslateVi = "M" & ChrW$(&H1EB7) & "t b" & ChrW$(&H1EB1) & "ng"
        Case "STAIR_NAME": TranslateVi = "T" & ChrW$(&H00EA) & "n thang:"
        Case "SEC_MARK": TranslateVi = "K" & ChrW$(&H00FD) & " hi" & ChrW$(&H1EC7) & "u MC:"
        Case "STAIR_TYPE": TranslateVi = "Lo" & ChrW$(&H1EA1) & "i thang:"
        Case "TYPE_2F": TranslateVi = "2 v" & ChrW$(&H1EBF) & " (c" & ChrW$(&H00F3) & " chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & ")"
        Case "TYPE_3F": TranslateVi = "3 v" & ChrW$(&H1EBF) & " (2 chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & ")"
        Case "TYPE_1F": TranslateVi = "1 v" & ChrW$(&H1EBF) & " th" & ChrW$(&H1EB3) & "ng"
        Case "ELEV_PAIR": TranslateVi = "Cao " & ChrW$(&H0111) & ChrW$(&H1ED9) & " " & ChrW$(&H0111) & ChrW$(&H00E1) & "y / " & ChrW$(&H0111) & ChrW$(&H1EC9) & "nh:"
        Case "L1_SPAN": TranslateVi = "CN d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i L1:"
        Case "L2_SPAN": TranslateVi = "D" & ChrW$(&H00E0) & "i v" & ChrW$(&H1EBF) & " L2:"
        Case "L3_SPAN": TranslateVi = "CN tr" & ChrW$(&H00EA) & "n L3:"
        Case "STEPS_PAIR": TranslateVi = "B" & ChrW$(&H1EAD) & "c c" & ChrW$(&H1ED5) & " / B" & ChrW$(&H1EAD) & "c v" & ChrW$(&H1EBF) & ":"
        Case "WIDTHS_PAIR": TranslateVi = "R" & ChrW$(&H1ED9) & "ng v" & ChrW$(&H1EBF) & " / CN:"
        Case "DIMSTYLE": TranslateVi = "DimStyle:"
        Case "SCALE": TranslateVi = "T" & ChrW$(&H1EF7) & " l" & ChrW$(&H1EC7) & ":"
        Case "INC_SLAB": TranslateVi = "D" & ChrW$(&H00E0) & "y b" & ChrW$(&H1EA3) & "n nghi" & ChrW$(&H00EA) & "ng:"
        Case "LAND_SLABS": TranslateVi = "B" & ChrW$(&H1EA3) & "n d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i / tr" & ChrW$(&H00EA) & "n:"
        Case "HDR_LOW_BEAM": TranslateVi = "D" & ChrW$(&H1EA7) & "m chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i (0 = kh" & ChrW$(&H00F4) & "ng)"
        Case "LOW_BEAM_W": TranslateVi = "D" & ChrW$(&H1EA7) & "m ngo" & ChrW$(&H00E0) & "i / trong:"
        Case "LOW_CLEAR": TranslateVi = "Th" & ChrW$(&H00F4) & "ng th" & ChrW$(&H1EE7) & "y d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i:"
        Case "LOW_DOWN": TranslateVi = "Cao d" & ChrW$(&H1EA7) & "m d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i:"
        Case "HDR_UP_BEAM": TranslateVi = "D" & ChrW$(&H1EA7) & "m chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " tr" & ChrW$(&H00EA) & "n (0 = kh" & ChrW$(&H00F4) & "ng)"
        Case "UP_BEAM_W": TranslateVi = "D" & ChrW$(&H1EA7) & "m trong / ngo" & ChrW$(&H00E0) & "i:"
        Case "UP_DOWN": TranslateVi = "Cao d" & ChrW$(&H1EA7) & "m tr" & ChrW$(&H00EA) & "n:"
        Case "COVER": TranslateVi = "BTBV (mm):"
        Case "FLIGHT_BOT": TranslateVi = "Th" & ChrW$(&H00E9) & "p d" & ChrW$(&H1ECD) & "c d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i:"
        Case "FLIGHT_TOP": TranslateVi = "Th" & ChrW$(&H00E9) & "p d" & ChrW$(&H1ECD) & "c tr" & ChrW$(&H00EA) & "n:"
        Case "LOW_LAND_BAR": TranslateVi = "Th" & ChrW$(&H00E9) & "p CN d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i:"
        Case "UP_LAND_BAR": TranslateVi = "Th" & ChrW$(&H00E9) & "p CN tr" & ChrW$(&H00EA) & "n:"
        Case "DIST_BAR": TranslateVi = "Th" & ChrW$(&H00E9) & "p c" & ChrW$(&H1EA5) & "u t" & ChrW$(&H1EA1) & "o:"
        Case "LAYER_ANC": TranslateVi = "L" & ChrW$(&H1EDB) & "p / Neo (x d):"
        Case "MARK_QTY": TranslateVi = "SH " & ChrW$(&H0111) & ChrW$(&H1EA7) & "u / S" & ChrW$(&H1ED1) & " CK:"
        Case "BAR_SYM": TranslateVi = "K" & ChrW$(&H00FD) & " hi" & ChrW$(&H1EC7) & "u th" & ChrW$(&H00E9) & "p:"
        Case "OPT_UP_BARS": TranslateVi = "V" & ChrW$(&H1EBD) & " th" & ChrW$(&H00E9) & "p chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " tr" & ChrW$(&H00EA) & "n"
        Case "OPT_LOW_BARS": TranslateVi = "V" & ChrW$(&H1EBD) & " th" & ChrW$(&H00E9) & "p chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i"
        Case "OPT_UP_DOTS": TranslateVi = "Ch" & ChrW$(&H1EA5) & "m th" & ChrW$(&H00E9) & "p chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " tr" & ChrW$(&H00EA) & "n"
        Case "OPT_LOW_DOTS": TranslateVi = "Ch" & ChrW$(&H1EA5) & "m th" & ChrW$(&H00E9) & "p chi" & ChrW$(&H1EBF) & "u ngh" & ChrW$(&H1EC9) & " d" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "i"
        Case "TITLE_GAP": TranslateVi = "Cao ch" & ChrW$(&H1EEF) & " / C" & ChrW$(&H00E1) & "ch dim:"
        Case "DOT_TICK": TranslateVi = "Ch" & ChrW$(&H1EA5) & "m / G" & ChrW$(&H1EA1) & "ch xi" & ChrW$(&H00EA) & "n:"
        Case "OPT_OVERALL_W": TranslateVi = "K" & ChrW$(&H00ED) & "ch th" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c t" & ChrW$(&H1ED5) & "ng"
        Case "OPT_CONC_DET": TranslateVi = "Chi ti" & ChrW$(&H1EBF) & "t b" & ChrW$(&H00EA) & " t" & ChrW$(&H00F4) & "ng (15 dim)"
        Case "OPT_ELEV": TranslateVi = "Cao " & ChrW$(&H0111) & ChrW$(&H1ED9) & " (Cao do)"
        Case "OPT_SYM": TranslateVi = "K" & ChrW$(&H00FD) & " hi" & ChrW$(&H1EC7) & "u MC (Daucat)"
        Case "OPT_STEPS": TranslateVi = "S" & ChrW$(&H1ED1) & " b" & ChrW$(&H1EAD) & "c x r" & ChrW$(&H1ED9) & "ng b" & ChrW$(&H1EAD) & "c"
        Case "HDR_PLAN": TranslateVi = "Th" & ChrW$(&H00F4) & "ng s" & ChrW$(&H1ED1) & " M" & ChrW$(&H1EB7) & "t b" & ChrW$(&H1EB1) & "ng"
        Case "FLIGHTS_123": TranslateVi = "B" & ChrW$(&H1EAD) & "c v" & ChrW$(&H1EBF) & " 1 / 2 / 3:"
        Case "PLAN_TREAD_L": TranslateVi = "R" & ChrW$(&H1ED9) & "ng b" & ChrW$(&H1EAD) & "c / CN gi" & ChrW$(&H1EEF) & "a:"
        Case "PLAN_GAP_DIR": TranslateVi = "Khe thang / H" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "ng:"
        Case "OPT_DIM": TranslateVi = "V" & ChrW$(&H1EBD) & " k" & ChrW$(&H00ED) & "ch th" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c"
        Case "OPT_REBAR": TranslateVi = "V" & ChrW$(&H1EBD) & " c" & ChrW$(&H1ED1) & "t th" & ChrW$(&H00E9) & "p"
        Case "OPT_LAYERS": TranslateVi = "T" & ChrW$(&H1EA1) & "o layer CSA"
        Case "BTN_DEFAULTS": TranslateVi = "M" & ChrW$(&H1EB7) & "c " & ChrW$(&H0111) & ChrW$(&H1ECB) & "nh"
        Case "BTN_PREVIEW": TranslateVi = "Xem tr" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c"
        Case "BTN_SECTION": TranslateVi = "V" & ChrW$(&H1EBD) & " m" & ChrW$(&H1EB7) & "t c" & ChrW$(&H1EAF) & "t"
        Case "BTN_PLAN": TranslateVi = "V" & ChrW$(&H1EBD) & " m" & ChrW$(&H1EB7) & "t b" & ChrW$(&H1EB1) & "ng"
        Case "BTN_CLEAR": TranslateVi = "X" & ChrW$(&H00F3) & "a nh" & ChrW$(&H00E1) & "p"
        Case "BTN_CANCEL": TranslateVi = ChrW$(&H0110) & ChrW$(&H00F3) & "ng"
        Case "PV_SEC": TranslateVi = "M" & ChrW$(&H1EB6) & "T C" & ChrW$(&H1EAE) & "T"
        Case "PV_PLAN": TranslateVi = "M" & ChrW$(&H1EB6) & "T B" & ChrW$(&H1EB0) & "NG"
        Case "PV_RISERS": TranslateVi = "B" & ChrW$(&H1EAC) & "C"
        Case "PV_RISE": TranslateVi = "CAO B" & ChrW$(&H1EAC) & "C"
        Case "PV_TREAD": TranslateVi = "R" & ChrW$(&H1ED8) & "NG B" & ChrW$(&H1EAC) & "C"
        Case "PV_SPAN": TranslateVi = "T" & ChrW$(&H1ED4) & "NG D" & ChrW$(&H00C0) & "I"
        Case "DIR_UP": TranslateVi = "L" & ChrW$(&H00CA) & "N"
        Case "DIR_DN": TranslateVi = "XU" & ChrW$(&H1ED0) & "NG"
        Case "READY": TranslateVi = "S" & ChrW$(&H1EB5) & "n s" & ChrW$(&H00E0) & "ng"
        Case "ERR_NUM": TranslateVi = "Vui l" & ChrW$(&H00F2) & "ng nh" & ChrW$(&H1EAD) & "p gi" & ChrW$(&H00E1) & " tr" & ChrW$(&H1ECB) & " s" & ChrW$(&H1ED1) & " h" & ChrW$(&H1EE3) & "p l" & ChrW$(&H1EC7) & "."
        Case "MSG_PREVIEW_OK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " c" & ChrW$(&H1EAD) & "p nh" & ChrW$(&H1EAD) & "t xem tr" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c tr" & ChrW$(&H00EA) & "n CSA-PREVIEW"
        Case "MSG_SEC_OK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " v" & ChrW$(&H1EBD) & " m" & ChrW$(&H1EB7) & "t c" & ChrW$(&H1EAF) & "t tr" & ChrW$(&H00EA) & "n layer "
        Case "MSG_PLAN_OK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " v" & ChrW$(&H1EBD) & " m" & ChrW$(&H1EB7) & "t b" & ChrW$(&H1EB1) & "ng tr" & ChrW$(&H00EA) & "n layer "
        Case "MSG_CLEAR_OK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " x" & ChrW$(&H00F3) & "a c" & ChrW$(&H00E1) & "c n" & ChrW$(&H00E9) & "t xem tr" & ChrW$(&H01B0) & ChrW$(&H1EDB) & "c tr" & ChrW$(&H00EA) & "n CSA-PREVIEW"
        Case "MSG_RESET_OK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " kh" & ChrW$(&H00F4) & "i ph" & ChrW$(&H1EE5) & "c th" & ChrW$(&H00F4) & "ng s" & ChrW$(&H1ED1) & " m" & ChrW$(&H1EB7) & "c " & ChrW$(&H0111) & ChrW$(&H1ECB) & "nh CSA v5.6"
        Case "PICK_SEC": TranslateVi = "Chon diem chen mat cat cau thang: "
        Case "PICK_PLAN": TranslateVi = "Chon diem chen mat bang cau thang: "
        Case "PICK_PREV": TranslateVi = "Chon diem xem truoc cau thang: "
        Case "MSG_CANCEL_PICK": TranslateVi = ChrW$(&H0110) & ChrW$(&H00E3) & " h" & ChrW$(&H1EE7) & "y ch" & ChrW$(&H1ECD) & "n " & ChrW$(&H0111) & "i" & ChrW$(&H1EC3) & "m."
        Case Else: TranslateVi = TranslateEn(key)
    End Select
End Function
