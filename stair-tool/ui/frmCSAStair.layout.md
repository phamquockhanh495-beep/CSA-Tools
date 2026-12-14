# `frmCSAStair` setup (Zero-drag programmatic UserForm)

`frmCSAStair` now builds all controls at runtime via [`clsCSAStairFormController.cls`](clsCSAStairFormController.cls) and [`clsCSAStairFieldWatcher.cls`](clsCSAStairFieldWatcher.cls). You **do not** need to drag controls manually or ship a binary `.frx` file across AutoCAD 2018–2027.

## 1-minute setup in AutoCAD VBAIDE

1. Import the standard `.bas` modules and `.cls` class modules in order (or double-click `Update_CSA_Staicase_DVB.vbs` while AutoCAD is open):
   - `vba/modCSAStairHost.bas`
   - `vba/modCSAStairWinApi.bas`
   - `vba/modCSAStairLang.bas`
   - `vba/modCSAStairTypes.bas`
   - `vba/modCSAStairMath.bas`
   - `vba/modCSAStairLayers.bas`
   - `vba/modCSAStairGeometry.bas`
   - `vba/modCSAStairPlanGeom.bas`
   - `vba/modCSAStairPlanDraw.bas`
   - `vba/modCSAStairSectionGeom.bas`
   - `vba/modCSAStairSectionDraw.bas`
   - `vba/modCSAStairFormPreview.bas`
   - `vba/modCSAStairAdapter.bas`
   - `vba/modCSAStairPreview.bas`
   - `vba/modCSAStairMain.bas`
   - `vba/modCSAStairApiTests.bas`
   - `vba/modCSAStairSectionTests.bas`
   - `ui/clsCSAStairFieldWatcher.cls`
   - `ui/clsCSAStairFormController.cls`
2. In VBAIDE, choose **Insert → UserForm**.
3. In the Properties window, change `(Name)` to **`frmCSAStair`**. Leave the form blank.
4. Double-click the blank form, replace all code with [`ui/frmCSAStair.code.bas`](frmCSAStair.code.bas) (excluding the first `Attribute VB_Name` line).
5. Run **Debug → Compile**. If VBA reports `User-defined type not defined` on `MSForms.TextBox` and `Microsoft Forms 2.0 Object Library` is not visible in **Tools → References**:
   - Click **Browse…** in **Tools → References** and open `C:\Program Files\Microsoft Office\Root\VFS\System\FM20.DLL` (Office x64 Click-to-Run) or `C:\Windows\System32\FM20.DLL`.
   - Or open `frmCSAStair` in Design view, drop one temporary control from the Toolbox onto the form and delete it; VBA will bind `Microsoft Forms 2.0 Object Library` automatically.
6. Run macro **`DST`** or **`CSA_STAIRDRAW`** (or APPLOAD `CSA_DST.lsp` and type `DST` on the AutoCAD command line).

## Layout built at runtime (100% UI-configured, zero Excel)

- **Header:** CSA stair vector emblem, `Stair Drawing`, `CSA TOOLS | STAIR DRAWING`, EN/VI language switcher.
- **Left panel (`Stair Parameters` — 4 tabs):**
  - **General / Cơ bản:** `Stair Name`, `Section Mark`, `Stair Type` (2-Flight, 3-Flight, Single Flight), `Bottom / Top Elev. (m)`, `Lower Landing L1`, `Flight Run L2`, `Upper Landing L3`, `Neck / Flight Steps`, `Tread Mode / Width (mm)` (`Auto` / `Fixed`), `Flight / Landing Width`, `Dimension Style` (`CSA 25`, `CSA 50`, `CSA 75`, `CSA 100`), `Drawing Scale`.
  - **Beams / BT & Dầm:** `Inclined Slab`, `Lower / Upper Slab`, `Lower Outer / Inner Beam W`, `Lower Clear Span`, `Lower Beam Height`, `Lower Outer Beam Level` (`Top flush` / `Bottom flush`), `Upper Inner / Outer Beam W`, `Upper Beam Height`, `Upper Outer Beam Level` (`Top flush` / `Bottom flush`), `Stair Steps Drawing` (`None` / `RC` / `Brick`), `Hatch Pattern Scale`, and live joint summary indicator.
  - **Rebar / Cốt thép:** `Cover (mm)`, `Flight Bot Bar`, `Flight Top Bar`, `Lower Landing Bar`, `Upper Landing Bar`, `Dist. Rebar`, `Layers (1/2)`, `Anchor (x d)`, `Start Mark`, `Member Qty`, `Bar Symbol (%%C / T)`, `Lower Joint` (`Crossed (Alternate)` / `Drop into beam`), `Upper Joint` (`Auto` / `Flush (No step)` / `Support beam`), and switches (`Upper/Lower landing bars & dots`, `30 deg hooks (2d)`, `R4 neck stirrups`, `Fit anchor to beam`).
  - **Display / Hiển thị:** `Title Height`, `Dim Spacing`, `Dot Blank`, `Arch Tick`, 5 toggles (`Overall width`, `Concrete details (15 dims)`, `Elevations`, `Section symbol`, `Step count x tread`), plus Plan View parameters (`Flights 1/2/3`, `Tread`, `Mid Landing`, `Well Gap`, `Start Direction`).
- **Right panel (`Live Preview`):**
  - `MultiPage` with **Section View**, **Plan View**, and **Section + Plan** split view via Win32 GDI (`modCSAStairFormPreview.bas`), plus zoom presets (`Fit All`, `Lower Joint`, `Upper Joint`, `Outer Beams`).
  - Summary bar and live preflight status line.
- **Bottom bar:** `Options` (`Draw Dimensions`, `Draw Reinforcement`, `Create CSA Layers`) and direct pick-and-draw buttons (`Defaults`, `Draw Section`, `Draw Plan`, `Clear Draft`, `Close`).
