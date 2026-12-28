# FAIR-y

Desktop tool for ballooning engineering drawings and preparing First Article Inspection Reports (FAIR). The Windows release also produces a Technical Feasibility worksheet in the same Excel workbook.

Original project by Karthik, [Kart8ik/FAIR-y_report-tool](https://github.com/Kart8ik/FAIR-y_report-tool). This README records the changes in this workspace compared with the public master branch. The exact commit originally downloaded was not recorded.

![FAIR-y application](image.png)

## Windows release

Build the Windows EXE using the instructions below, or extract a separately shared `FAIR-y-Windows.zip` and run `FAIR-y.exe`. The packaged app includes the report templates and Python dependencies. Generated builds are excluded from this repository.

The EXE is built for Windows. To use the app on macOS, run the Python source with compatible dependencies or build a separate macOS application on a Mac. The Windows EXE does not run natively on macOS.

## Changes from the original project

### Drawing entry and automatic values

- Place a balloon immediately with a right-click. Add several balloons first and enter their details later by opening each row.
- The app reads the nearest numeric dimension in the PDF text and fills Requirement. Decimal commas are converted to decimal points. Multiplier callouts such as `4X Ø10` use the dimension rather than the quantity.
- The requirement detector no longer discards all whole numbers near the top and bottom of a page. It filters short grid numbers close to the border so dimensions such as 1947 can be selected.
- Zone labels use a hyphen, such as `A-1`, `A-2` and `B-1`. The app reads each page's grid independently.
- Grid detection supports numbers across the top and letters down the sides, as well as letters across the top and numbers down the sides. It looks for sequences along the borders to avoid treating drawing dimensions as grid labels.
- If the grid cannot be identified or opposing borders disagree, Zone is left blank for manual entry. Grid boundaries are estimated from label positions. Review balloons near boundaries.
- Positive and negative tolerances are filled using the supplied DIN ISO 2768 class **m (medium)** table for supported nominal sizes and characteristics. Class c is not used.
- Radius and chamfer values use the applicable ranges in the implementation. Angular, geometric and other unsupported characteristics are left for manual tolerance entry. Editing a tolerance manually stops automatic replacement for that balloon.
- Tolerance inputs accept digits and one decimal point. The list and FAIR report show calculated lower and upper limits.

### Editing and navigation

- Characteristic Designator, Equipment Used and Feasibility support typing and completion. Enter accepts a matching choice. The fields remain editable after a pause, including Backspace.
- Prefix completion appears in the field without opening the native dropdown automatically. The dropdown arrow remains available for browsing. Enter also accepts a matching keyword when there is no prefix match.
- Characteristic and equipment catalogs are available in the editor. Enter moves from Characteristic to Requirement and from Equipment to Feasibility.
- Balloon numbers start in sequence. Edit Balloon No. to change it. Later balloons continue from the edited number, and duplicate numbers are allowed.
- The balloon list scrolls to its newest rows. Double-click a row or press Enter on the selected row to edit it.
- The dimension editor stays open while the drawing canvas can be panned with a left-button drag. Existing zoom, rotation and two-point placement controls remain available.

### Feasibility and appearance

- Each balloon has a Feasibility choice of Feasible or Not Feasible.
- Feasible balloons are green. Not Feasible balloons are red and show an outward arrow. Balloons without a decision retain their selected color.
- Feasibility is saved and restored with the project and is written to the Technical Feasibility sheet.

### Excel reports and export

- Save Report creates one workbook containing `FAIR` and `Technical Feasibility` for the current Windows build.
- The FAIR sheet uses `FAIR_REPORT_TEMPLATE.xlsx` and includes balloon number, page, zone, characteristic, requirement, positive and negative tolerances, lower and upper limits, and equipment.
- The Technical Feasibility sheet uses `TECHNICAL_FEASIBILITY_TEMPLATE.xlsx`. It fills the balloon number, characteristic, nominal value, tolerance, limits, feasibility decision and measurement technique. It copies template formatting, images and page settings and extends rows when needed.
- The export handles symmetric and asymmetric tolerances. The feasibility sheet uses formulas for limits and requests recalculation when opened in Excel.
- Report headers are mapped into the templates. The FAIR sheet grows to accommodate additional balloons while preserving the footer layout.
- The report is assembled in memory before saving. Export failures display the underlying error and avoid leaving a newly created empty workbook at the chosen path.
- Copying the template uses the worksheet views collection. This fixes the export error caused by trying to assign the read-only worksheet view property.
- Ballooned PDF export includes balloon colors and feasibility markings. Project files retain the new fields, tolerance mode and optional connector coordinates.

### Build and housekeeping

- The Windows build includes both Excel templates and the application icon through `FAIR-y.spec`.
- The Windows release can be packaged as one EXE and one ZIP in `dist`. Generated builds and temporary PyInstaller folders are excluded from version control.
- The current Windows build uses `test2.py`. `test.py` remains a separate company workflow in the source tree.

## Using the app

1. Select **Open PDF** and choose a drawing.
2. Right-click near each dimension to place a balloon. You can place all balloons before entering details.
3. Double-click a list row to edit its Zone, Characteristic Designator, Requirement, tolerances, Equipment Used, Feasibility or Balloon No. Check the automatically detected values against the drawing.
4. Select **Headers** to enter report metadata.
5. Select **Save Project** to keep the editable `.fairy` project. Keep the source PDF available for reopening it.
6. Select **Save PDF** for the ballooned drawing or **Save Report** for the Excel workbook.

Left-drag to pan, use the mouse wheel to zoom, and use the toolbar to change pages or rotate the view. Two-point mode connects a start point to a balloon end point.

## Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| Ctrl+O | Open PDF |
| Ctrl+P | Open project |
| Ctrl+Shift+P | Save project as |
| Ctrl+S | Save ballooned PDF |
| Ctrl+Shift+S | Save report |
| Ctrl+H | Edit headers |
| Shift+C | Pick balloon color |
| Ctrl+T | Toggle two-point mode |
| Ctrl+Z | Undo last balloon on the current page |
| Shift+Left / Shift+Right | Rotate view |
| Ctrl+= / Ctrl+- | Zoom in / out |
| Shift+Up / Shift+Down | Change balloon size |
| Enter / Delete | Edit / delete selected list row |
| Ctrl+/ | Show shortcuts |
| Ctrl+Q | Close app |
| Esc | Close active editor |

## Run from source

Install Python for Windows with Tcl/Tk, then open PowerShell in `SourceCode` and run

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install pymupdf pillow openpyxl
.\.venv\Scripts\python.exe test2.py
```

Keep `FAIR_REPORT_TEMPLATE.xlsx`, `TECHNICAL_FEASIBILITY_TEMPLATE.xlsx` and `app-icon.ico` beside the source. The `test.py` variant uses its own company report template and may require additional template files.

## Build the Windows EXE

From the same folder, install PyInstaller and run

```powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean FAIR-y.spec
```

The build produces `dist\FAIR-y.exe`. To share it, place the EXE in a ZIP. The spec includes the two report templates and icon.

## Projects and limitations

Projects are JSON files with the `.fairy` extension. They store the PDF path, page count, view rotation, default color, headers and balloon data. The app remembers the last saved project in `%APPDATA%\FAIR-y\state.json` and can ask for a replacement PDF if the original path is missing.

Automatic dimension and zone detection depend on searchable PDF text. Scanned drawings, unusual grids and crowded callouts can require manual entry. Review requirements, tolerances and zones before issuing an inspection report. General tolerances apply only where the drawing specifies the relevant standard and class.
