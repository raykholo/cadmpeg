# Run the Fixture Builder in FreeCAD

FreeCAD is free, so you can run this yourself on any machine with FreeCAD 1.0 or newer (built and tested on 1.1.4). You do not need the FreeCAD window: the script runs headless with `FreeCADCmd` and builds the booklet recipes FreeCAD can make, with real PartDesign, Sketcher and Assembly features. Recipes it cannot make are listed with a reason, not silently left out.

## Download and run

1. Download [build_freecad.py](https://fixtures.dutchmancad.xyz/builders/freecad/build_freecad.py).
2. Run it with FreeCAD's command-line program: `FreeCADCmd build_freecad.py` (on macOS the program is `FreeCAD.app/Contents/Resources/bin/freecadcmd`; on Windows `FreeCADCmd.exe` in the `bin` folder). A full batch takes a few minutes.
3. Look in `FixtureBuilder/out` inside your home folder for the new `build_freecad-FreeCAD-<builder version>` folder; the last line the script prints and the first line of `run.log` give its full path.

Choices, as environment variables: `FIXTURE_OUTPUT` picks the parent folder (default `~/FixtureBuilder/out`); `FIXTURE_FILTER=P01a,P02a` builds only those designs.

Downloads come from **fixtures.dutchmancad.xyz/builders/**.

## What it makes

Every run creates a brand-new folder; an existing folder is never reused, emptied or overwritten. Inside it, per part or assembly design: `<id>.FCStd` (the native FreeCAD document with its feature tree) and `<id>.step` (AP214); per drawing: `<id>.FCStd` and `<id>.pdf` (plus the DXF where the recipe asks), plus `results.json`, `run.log` (one `START <id>` line per design), and a zip named `FreeCAD-<version>-<build>.zip` of the files.

`results.json` rows: `{id, status, error, files, app: "FreeCAD", version, build, seconds, output_folder}`. `status` is `ok`, `failed` (with FreeCAD's own error text, or a geometry check against the recipe's expected volume and bounding box) or `not_scripted` (with the reason). A design is only `ok` when its shape passes the recipe's expected volume and bounding box.

## Which families it scripts

The builder chooses recipes from its own capability table (`builders/gen/emit_freecad.py`), not from the booklet's program lists.

- **P, X, E (parts):** sketches (rectangle, circle, line, arc, spline, dimensioned), Pad, Pocket, Revolution, Hole (simple, counterbore, countersink), Fillet, variable-radius fillet (Part workbench), Chamfer, Thickness (shell), linear and polar patterns, Mirrored, Loft, Pipe (sweep), Helix (coil), datum planes, a spreadsheet parameter, an extra body combined with Boolean.
- **A (assemblies):** components are linked from the part bodies into an Assembly object and placed to satisfy the mate, flush, angle, insert and tangent recipes. Model states and view representations do not exist in FreeCAD.
- **S (sheet metal):** not scripted. FreeCAD has no sheet-metal workbench of its own, and the SheetMetal add-on is not installed on the machines this was built on.
- **D (drawings):** all 20 are scripted: the two model recipes (D04a, D06a) and the 18 drawing recipes. Each drawing is a real TechDraw page in the `.FCStd` next to the model it shows (F01a, F04a, F10a, D04a, D06a, the D09 part are built inside the drawing file). The builder makes: a page from FreeCAD's own template (A4 landscape and A3 from the ISO set, A4 portrait ISO 5457, US Letter landscape; there is no A3 portrait template, so D01d is A3 landscape and says so), base views, projection groups (first angle, ISO), views at their own scale, section views, detail views, linear, aligned, radius and angle dimensions, a note with a leader, title-block fields, a parts list with balloons, centre lines, and two sheets in one file. D05a also writes a `.dxf`; D07a writes `D07a.zip` with one DXF per sheet. D09b edits the part (Pad length) and updates the drawing; the views' extent before and after is in the row's `observations`.
- **Drawing check:** a drawing is `ok` only when the saved `.FCStd`, reopened, has the sheets, the view types and counts, the dimensions (values read back from TechDraw) and the note, parts list or centre lines the recipe asks for, and the PDF is not empty. `observations` lists each dimension value, and each view's centre on its sheet and scale.
- **The PDF:** TechDraw's own PDF export needs FreeCAD's window (the `TechDrawGui` module cannot load under `FreeCADCmd`), so the builder writes the PDF itself: the template's lines and title block (with the filled fields), the views' edges, dimensions, notes and tables as plain vector graphics. It is a faithful drawing but not TechDraw's exact line styles; the `.FCStd` is the master. Open the `.FCStd` in FreeCAD's TechDraw to print or export with its own styles.
- Not scripted either: split solid (no PartDesign equivalent), surface bodies, flat spirals, a face-only appearance.

## Privacy

FreeCAD stores author, company and account fields in `Document.xml` and in the STEP header; TechDraw templates add title-block fields (author, checked by, company). The builder sets those to `Fixture Builder` too, keeping only the values a recipe gives (D01h's title, number and designer). The builder sets the document creator and last editor to a neutral `Fixture Builder`, blanks company and comment, rewrites the STEP `FILE_NAME` and `FILE_DESCRIPTION`, then scans both files for your home folder, user name and machine name and fails the design if any remain. Error text in `results.json` has paths and names removed. The portal's own privacy scan still runs on upload.

Open your private contributor page on the portal and use the **bulk upload** page for the generated zip, or send a Google Drive / Dropbox link to Dutchy in a DM. Say "FreeCAD Fixture Builder" and give the FreeCAD version from Help, About.
