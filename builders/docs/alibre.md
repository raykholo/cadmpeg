# Alibre Design Fixture Builder

Generated script: [build_alibre.ps1](https://fixtures.dutchmancad.xyz/builders/alibre/build_alibre.ps1).

The script builds the part recipes it can express exactly, saves each as `<id>.AD_PRT` with `<id>.step` (AP214) next to it, checks volume and bounding box against the answer key before saving, and writes `results.json` and `FixtureBuilder.log`. The source is `builders/gen/emit_alibre.py` and `builders/gen/alibre_runtime.ps1`; regenerate with `python3 builders/gen/generate.py`. Do not edit the distribution script.

Run it with Windows PowerShell 5.1 on a PC with Alibre Design installed and licensed (measured on Alibre Design Expert 28.1.1; Alibre does not have to be running):

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\build_alibre.ps1 -OutputFolder C:\Users\Public\AlibreOut\run1
```

The output folder must not exist or must be empty; nothing existing is deleted or overwritten.

## It never touches an Alibre window you have open

Alibre's API (`AlibreX.AutomationHook`, Program\AlibreX.dll) loads Alibre's own engine into the calling process in standalone mode. The script starts that engine inside its own PowerShell process (the process id is written to `FixtureBuilder.log`), builds in documents it creates itself, closes only those, and ends. It does not attach to a running Alibre, does not send it any call, and does not change any Alibre option. The log ends with the number of Alibre windows before and after, which must match. A second licence seat is not asked for: it ran next to an open Alibre on the same single licence.

Alibre registers its COM helpers (the D-Cubed constraint solver among them) only in the manifest of its own `Alibre Design.exe`, so the script activates that manifest for its thread (CreateActCtx on the exe, no registry change). Without that, the first part fails with a null-reference inside the constraint solver.

## What is scripted

Fourteen designs: P01a, P01b, P02a, P02b, P03a, P04a, P04b, P04c, P05a, P05b, P05c, P13a, P13b, P16a. Lengths are metres in the API; the script converts from the recipes' millimetres. Measured on a real install, every one matches its answer key (volume to 1e-4 relative, bounds to 0.01 mm). The calls used are in `builders/mock/alibre_com.py` (`SIGNATURES`), with their argument counts as read from the installed library; the tests count the arguments of every call in the script against that table.

Facts measured on Alibre Design 28.1.1:

- The sketch axes of the ZX plane are world X and minus world Z, so P02's rectangle at z 0 to 40 is sketched at v = minus z.
- `PhysicalProperties(AD_VERY_HIGH).Volume` is in m3 and `GetExtents` returns the part's bounding box in metres.
- `ExportAP214` appends `.stp` to the name it is given; the script renames the file to `<id>.step`.
- Part sessions must be reached by index (`Faces.Item(i)`); enumerating the collections with `foreach` returns objects without geometry.

## What is not scripted, and why

Every other design appears in `results.json` as `not_scripted` with its reason: feature patterns and mirror (the API has no call to create them), the shell (the call was probed and gave no correct inward shell), counterbore holes, variable fillet, sweep, loft, parameters, 3D sketch and colours (not probed yet), and all sheet-metal and assembly recipes (the API has the features and constraints, but their calls have not been probed on a real install yet). A09 is listed as not scripted: the booklet leaves it out for Alibre Design.

## Privacy

Before each save the part number and description are blanked. The `.AD_PRT` file is an OLE compound file; its `VERSION` stream records the folder it was saved in and two GUIDs (the volume and the document), and `PROP_DATA` records the save time. The STEP header has blank author and organization. Keep the CAD files private; share results only.
