# SOLIDWORKS CAM fixture set (draft SW-M)

DRAFT for owner review. Nothing here is published or sent. Version scheme: `2026.12.01.1-cam-draft`.

Purpose: one saved SolidWorks 2026 part per recipe, carrying SOLIDWORKS CAM data (machine, stock, setup, tools, operations, feeds and speeds, generated toolpaths), so cadmpeg/Dutchman can later read SOLIDWORKS CAM data into SolidCraft's CAM side (CamCraft), and so files compare across CAD systems. The set mirrors Fusion's family M (`portal/cam-recipes.json`, `builders/spec/recipes/fusion.json`): same ids with an `SW-` prefix, same parts, same values, same "a is the base, b changes one value" twins.

Honest state: SolidWorks publishes no SOLIDWORKS CAM API reference that could be found (see API-COVERAGE.md), so the macro builds the part, STEP and manifest with the documented SolidWorks API and drives the CAM only through steps a person maps from SolidWorks' own CAM help. Unmapped CAM steps are finished by hand (BY-HAND.md). The answer key below is the same either way.

## Files per recipe

| File | Always | Notes |
|---|---|---|
| `SW-<id>.sldprt` | yes | the part, with the CAM data saved in it after the CAM steps (Ctrl+S after any by-hand step) |
| `SW-<id>.step` | yes | the part as STEP (geometry only) |
| `SW-<id>.tools` | when the recipe has tools | tool library export, same role as Fusion's `M02a.tools`; the format is SOLIDWORKS CAM's own, `.tools` is only the name |
| `SW-<id>__fanuc.nc`, `SW-M11b__haas.nc` | optional | posted program, M11 only |
| `results.json`, `FixtureBuilder-CAM.log` | yes | manifest and log |

One setup per file, except `SW-M10a` which has two. Output folder `C:\Users\Public\Documents\FixtureBuilder\FixtureBuilder-SolidWorksCAM-<version>`; a personal folder is refused; the zip sits beside the folder.

## Parts (both are built with the regular SolidWorks API, on the Front plane so the part spans +Z)

- CAM plate (M01 family, M02 to M06, M10, M11, and the SolidWorks-only M12, M13): 60 (X) x 40 (Y) rectangle centred on the origin, extruded 15 up (+Z); a 30 x 20 pocket centred on the top face, corners R5, 5 deep; four dia 6 holes through all at (22,14), (-22,14), (-22,-14), (22,-14). Bounds x -30..30, y -20..20, z 0..15. Volume 33500 - 665 pi = 31410.84 mm3 (same as expect.json).
- CAM dome (M07 family): 60 x 40 rectangle centred, extruded 20, R10 fillets on the four top edges. Bounds z 0..20. Volume 104000/3 + 3000 pi = 44091.44 mm3 (expect.json).
- M12 (SolidWorks-only): the plate with a 1 mm x 45 degree chamfer on the four top outer edges. Bounds as the plate; no volume check (not in expect.json).
- M13 (SolidWorks-only): the plate with the four holes made as Hole Wizard holes (ISO, drill sizes, 6.0, through all) so Recognize Features sees Hole Wizard holes. If Hole Wizard refuses, plain cut holes are made and `hole_wizard` in the row says so.

## Common to every recipe with CAM

| Item | Value |
|---|---|
| Machine | Mill, metric (a 3-axis mill). The machine's name in the library is the volunteer's choice and is not part of the key. |
| Stock | bounding-box stock with offsets: sides 2, top 1 (M01b: top 2), bottom 0. Stock size = 64 x 44 x (part height + top offset): plate 64 x 44 x 16, dome 64 x 44 x 21, M01b 64 x 44 x 17. Stock z range 0 .. (height + top). |
| Setup | `Setup1`, Mill setup, part (setup) origin and tool-approach direction as below. |
| Tools | one of each type used: T1 flat end mill dia 6, 3 flutes; T2 ball end mill dia 6, 2 flutes; T3 drill dia 6, tip 118; T4 chamfer mill dia 6, 90 degree tip (M12 only). Lengths as in `cam-recipes.json` M01 tools (flute 15, shoulder 20, overall 50, shaft 6, below holder 25; drill 30 / 60 / 6 / 40). |
| Feeds and speeds | spindle 10000 rpm everywhere; feed per operation below. |
| Toolpaths | generated for every operation and saved in the part. |
| Origin conventions | part coordinates in mm, +Y is "back", -Y is "front", +X right. The Fusion "stock box point" names carry over. |

## Setup origins and approach (answer key)

| Recipe | Setup | Origin point | Origin xyz (mm) | Approach |
|---|---|---|---|---|
| SW-M01a and every other recipe except below | Setup1 | stock top face centre | 0, 0, top (16; dome 21) | +Z (tool comes from above) |
| SW-M01b | Setup1 | stock top face centre | 0, 0, 17 | +Z |
| SW-M01c | Setup1 | stock top face front-left corner | -32, -22, 16 | +Z |
| SW-M01d | Setup1 | stock top face back-right corner | 32, 22, 16 | +Z |
| SW-M01e | Setup1 | stock bottom face front-left corner | -32, -22, 0 | +Z |
| SW-M01f | Setup1 | stock top face front-right corner | 32, -22, 16 | +Z |
| SW-M10a | Setup2 | stock bottom face centre, Z flipped to point down out of the bottom | 0, 0, 0 | -Z |

## Recipes

Status column is what the macro does when SOLIDWORKS CAM members are mapped; with none mapped, every CAM column becomes "by hand" (BY-HAND.md) and the row status is `partly`.

| SW id | Fusion id | Part | Setups | Operations, in order (tool; rpm; feed mm/min; detail) | Macro |
|---|---|---|---|---|---|
| SW-M01a | M01a | plate | 1 | none (setup and stock only) | scripted |
| SW-M01b to SW-M01f | M01b..f | plate | 1 | none; M01b top offset 2; c..f origin as in the table | scripted |
| SW-M02a | M02a | plate | 1 | 1 Face (T1; 10000; 1000; stepover 4.5); tool library exported | scripted |
| SW-M02b | M02b | plate | 1 | as a with Face stepover 3 | scripted |
| SW-M03a, b | M03a, b | plate | 1 | 2D Adaptive Clearing: no SOLIDWORKS CAM equivalent named by the recipe | not scripted, reason in row |
| SW-M04a | M04a | plate | 1 | 1 Pocket (T1; 10000; 800; pocket floor loop, stepover 2.4, stepdown 2) | scripted |
| SW-M04b | M04b | plate | 1 | as a with stepover 3 | scripted |
| SW-M05a | M05a | plate | 1 | 1 Contour (T1; 10000; 1000; outer loop, bottom 1 below the contour, stepdown 3, no tabs) | scripted |
| SW-M05b | M05b | plate | 1 | as a with rectangular tabs 5 wide, 2 high, every 50 | partly (tabs step C15 is an extra unconfirmed step) |
| SW-M06a | M06a | plate | 1 | 1 Drill (T3; 10000; 200; the four dia 6 holes, break-through 1, drilling - rapid out) | scripted |
| SW-M06b | M06b | plate | 1 | as a with cycle deep drilling - full retract, peck 3 | scripted |
| SW-M07a | M07a | dome | 1 | none: 3D Adaptive Clearing has no recipe-named SOLIDWORKS CAM equivalent; part, stock, setup and tools are built | partly by design |
| SW-M07b | M07b | dome | 1 | as M07a (the stepdown 3 twin cannot be expressed) | partly by design |
| SW-M08a, b, SW-M09a, b | M08, M09 | dome | | Parallel and Scallop finishing: no equivalent | not scripted, reason in row |
| SW-M10a | M10a | plate | 2 | Setup1: 1 Pocket as M04a. Setup2: 1 Face (T1; 10000; 1000; stepover 4.5) | scripted |
| SW-M11a | M11a | plate | 1 | as M05a (Contour), post Fanuc; optional posted program | scripted |
| SW-M11b | M11b | plate | 1 | as M11a with post Haas | scripted |
| SW-M12a | new | plate + chamfer | 1 | 1 Chamfer (T4; 10000; 600; 1 x 45 degree on the four top outer edges) | scripted |
| SW-M13a | new | plate, Hole Wizard holes | 1 | 1 Drill (T3; 10000; 200) on holes found by Recognize Features | scripted |

Operation names in SOLIDWORKS CAM (as the product words them, not confirmed from API documentation): Face -> face mill; Pocket -> rough mill on a pocket feature; Contour -> contour mill on the part perimeter; Drill -> drill on a hole feature; Chamfer -> chamfer mill. The macro's neutral names are `face`, `pocket`, `contour`, `drill`, `chamfer`.

## Answer key: what a reader must extract from each saved file

For each `SW-<id>.sldprt` (CAM data) the reader must find, and the manifest row `expected` already states:

1. Part geometry: bounds and volume (the STEP and the part both carry it; `geometry` in the row reports what SolidWorks measured).
2. Machine: Mill, mm.
3. Stock: bounding-box type, offsets side 2 / top 1 (or 2) / bottom 0, resulting size 64 x 44 x h.
4. Per setup: name, origin point name and xyz, tool-approach direction (+Z, or -Z for SW-M10a Setup2).
5. Per operation, in order: operation kind, tool number, geometry it machines (feature), spindle rpm, feed, and the detail column above (stepover, stepdown, break-through, peck, tabs).
6. Tool library: tool number, type, diameter, flutes (tip angle for drill and chamfer).
7. Post processor (M11 only): Fanuc or Haas.
8. That toolpaths exist and are valid for every operation.

Manifest row fields (`results.json`): `id`, `fusion_id`, `status` (`ok` all CAM steps by API; `partly` part and STEP saved, some CAM steps by hand; `failed` with the step named in `error`; `not_scripted` with a reason), `files`, `by_hand_steps`, `cam_steps` (each step with `ok`, `by_hand` or `failed`), `expected` (this key), `readback` (values read from CAM when the read-back steps R1 stock, R2 setups, R3 operations are mapped, else "unavailable"), `geometry` (volume and bounding box measured with the documented mass-property and part-box calls), `no_equivalent`, `hole_wizard`, `version`, `solidworks_revision`, `seconds`. This follows the Fusion row (setup WCS origin and Z axis, per-operation strategy, tool number and applied parameters read back).

## Open points for the owner

- Native `.sldprt` files hold the Windows user name; text files and STEP are scrubbed, native cannot be. The Fusion/SolidWorks builder sends native files only after a check; here the native file is the deliverable. Decide whether volunteers run under a neutral Windows account or the zip goes to a private folder first.
- The CAM member names are the gap (API-COVERAGE.md). Someone with SOLIDWORKS CAM 2026 installed can read its own API help and fill `cam-members.ini`; no code change is needed.
