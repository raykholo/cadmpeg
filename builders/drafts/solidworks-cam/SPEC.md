# SOLIDWORKS CAM fixture set (draft SW-M)

DRAFT for owner review. Nothing here is published or sent. Version scheme: `2026.12.01.2-cam-draft`.

Purpose: one saved SolidWorks 2026 part per recipe, carrying SOLIDWORKS CAM data (machine, stock, setup, tools, operations, feeds and speeds, generated toolpaths), so cadmpeg/Dutchman can later read SOLIDWORKS CAM data into SolidCraft's CAM side (CamCraft), and so files compare across CAD systems. The set mirrors Fusion's family M (`portal/cam-recipes.json`, `builders/spec/recipes/fusion.json`): same ids with an `SW-` prefix, same parts, same values, same "a is the base, b changes one value" twins.

State: the macro is fully scripted. Builder 2026.12.01.8-cam-draft adds a preflight self-test before recipe 1 (API-COVERAGE.md, "Preflight"): it logs, for every CAM interface and member the recipes use, whether late binding reaches it (ok / missing / error with the HRESULT), so one field run shows every gap at once. It builds the part with the documented SolidWorks API and drives SOLIDWORKS CAM through the CAM API members in the type-library listing a volunteer's SolidWorks 2026 install gave (`CamApiProbe.bas`; see API-COVERAGE.md). Nobody makes or finishes a file by hand: the volunteer runs one macro and sends one zip. Where the listing does not settle a value's meaning, the macro tries the candidates and keeps the one CAM's read-back confirms; a step no candidate satisfies fails that recipe with the step named, and the run goes on.

## Files per recipe

| File | Always | Notes |
|---|---|---|
| `SW-<id>.sldprt` | yes | the part, with the CAM data saved in it after the CAM steps |
| `SW-<id>.step` | yes | the part as STEP (geometry only) |
| `SW-<id>__fanuc.nc`, `SW-M11b__haas.nc` | optional | posted program, M11 only |
| `results.json`, `FixtureBuilder-CAM.log` | yes | manifest (with the tool table read back from CAM: the CAM API has no tool-library file export, see API-COVERAGE.md C13) and log |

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
| Tools | every recipe with an operation or a post: T1 flat end mill dia 6, 3 flutes; T2 ball end mill dia 6, 2 flutes; T3 drill dia 6, tip 118; plus T4 chamfer mill dia 6, 90 degree tip (a countersink tool in SOLIDWORKS CAM) in M12a only. Lengths as in `cam-recipes.json` M01 tools (flute 15, shoulder 20, overall 50, shaft 6, below holder 25; drill 30 / 60 / 6 / 40). |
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

The Macro column is what `FixtureBuilder-CAM.bas` does; the CAM step ids are in API-COVERAGE.md.

| SW id | Fusion id | Part | Setups | Operations, in order (tool; rpm; feed mm/min; detail) | Macro |
|---|---|---|---|---|---|
| SW-M01a | M01a | plate | 1 | none (setup and stock only) | scripted |
| SW-M01b to SW-M01f | M01b..f | plate | 1 | none; M01b top offset 2; c..f origin as in the table | scripted |
| SW-M02a | M02a | plate | 1 | 1 Face (T1; 10000; 1000; stepover 4.5); tool library exported | scripted |
| SW-M02b | M02b | plate | 1 | as a with Face stepover 3 | scripted |
| SW-M03a | M03a | plate | 1 | 1 2D Adaptive as a Rough Mill with the adaptive pocket method (T1; 10000; 1000; pocket floor loop, optimal load 1 = stepover, stock to leave radial 0.3 axial 0.2, stepdown 2) | scripted |
| SW-M03b | M03b | plate | 1 | as a with optimal load 1.5 | scripted |
| SW-M04a | M04a | plate | 1 | 1 Pocket (T1; 10000; 800; pocket floor loop, stepover 2.4, stepdown 2) | scripted |
| SW-M04b | M04b | plate | 1 | as a with stepover 3 | scripted |
| SW-M05a | M05a | plate | 1 | 1 Contour (T1; 10000; 1000; outer loop, bottom 1 below the contour, stepdown 3, no tabs) | scripted |
| SW-M05b | M05b | plate | 1 | as a with rectangular tabs 5 wide, 2 high, every 50 (4 tabs on the 200 mm perimeter) | scripted |
| SW-M06a | M06a | plate | 1 | 1 Drill (T3; 10000; 200; the four dia 6 holes, break-through 1, drilling - rapid out) | scripted |
| SW-M06b | M06b | plate | 1 | as a with cycle deep drilling - full retract, peck 3 | scripted |
| SW-M07a | M07a | dome | 1 | 1 3D Adaptive as an Area Clearance with the adaptive pattern on a multi-surface feature (T1; 10000; 1000; optimal load 1, stepdown 2, stock to leave radial 0.5 axial 0.5) | scripted |
| SW-M07b | M07b | dome | 1 | as M07a with stepdown 3 | scripted |
| SW-M08a | M08a | dome | 1 | M07a's Area Clearance, then 1 3D Parallel as a Pattern Project, slice pattern (T2; 10000; 1200; stepover 0.5, angle 0) | scripted |
| SW-M08b | M08b | dome | 1 | as a with angle 90 | scripted |
| SW-M09a | M09a | dome | 1 | M07a's Area Clearance, then 1 3D Scallop as a Constant Stepover, 3D (T2; 10000; 1200; stepover 0.3) | scripted |
| SW-M09b | M09b | dome | 1 | as a with stepover 0.5 | scripted |
| SW-M10a | M10a | plate | 2 | Setup1: 1 Pocket as M04a. Setup2: 1 Face (T1; 10000; 1000; stepover 4.5) | scripted |
| SW-M11a | M11a | plate | 1 | as M05a (Contour), post Fanuc; optional posted program | scripted |
| SW-M11b | M11b | plate | 1 | as M11a with post Haas | scripted |
| SW-M12a | new | plate + chamfer | 1 | 1 Chamfer (T4; 10000; 600; 1 x 45 degree on the four top outer edges) | scripted |
| SW-M13a | new | plate, Hole Wizard holes | 1 | 1 Drill (T3; 10000; 200; break-through 1) on holes found by Extract Machinable Features | scripted |

Operation types in SOLIDWORKS CAM (CWOperationTypes_e in the CAM API): Face -> Face Mill on a face feature; Pocket and 2D Adaptive -> Rough Mill on the pocket feature; Contour and Chamfer -> Contour Mill on the part perimeter feature (chamfer machining on for Chamfer); Drill -> Drill on the hole features; 3D Adaptive -> Area Clearance, Parallel -> Pattern Project, Scallop -> Constant Stepover, all three on a multi-surface feature of the dome's top faces. The macro's neutral names are `face`, `pocket`, `adaptive2d`, `contour`, `chamfer`, `drill`, `adaptive3d`, `parallel`, `scallop`.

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

Manifest row fields (`results.json`): `id`, `fusion_id`, `status` (`ok` every CAM step by the API; `failed` with the step named in `error`, the part and STEP still saved when a CAM step failed, and the later CAM steps still run when the failed step was an origin, the post, one operation, a feed or an operation parameter; `not_scripted` with a reason), `files`, `cam_route` (how the macro reached SOLIDWORKS CAM), `cam_steps` (each step: `step`, `state` `ok` / `failed` / `not_done` for an optional step, `what`, `members` called, `note` with the candidate that worked or the refusal), `expected` (this key), `readback` (step C13: stock box, per setup name / origin / part-setup axis, per operation name / tool station and diameter / rpm / feeds / toolpath, the tool table, the post; lengths in CAM's unit, `cam_units_per_mm` says which, 1 = mm), `notes` (optional steps not done), `geometry` (volume and bounding box measured with the documented mass-property and part-box calls), `hole_wizard`, `builder`, `solidworks_revision`, `seconds`. This follows the Fusion row (setup WCS origin and Z axis, per-operation strategy, tool number and applied parameters read back).

## Open points for the owner

- Native `.sldprt` files hold the Windows user name; text files and STEP are scrubbed, native cannot be. The Fusion/SolidWorks builder sends native files only after a check; here the native file is the deliverable. Decide whether volunteers run under a neutral Windows account or the zip goes to a private folder first.
- The CAM members come from the type library only (no API help text); the values whose meaning it does not settle are listed in API-COVERAGE.md with how the macro checks them. The first volunteer run's `FixtureBuilder-CAM.log` says which candidate won; fixing the order afterwards is a one-line change per step.
- Fusion's 2D / 3D Adaptive, Parallel and Scallop are mapped to the nearest SOLIDWORKS CAM operations (table above); a reader comparing across systems should compare strategy family and the parameters, not the operation name.

## Controlled pairs

| Pair id | Base | ONE changed value (from -> to) | Open item |
|---|---|---|---|
| SW-P01-stock | SW-P01-base | top: 1 -> 2 | EV-80/81 |
| SW-P01-originX | SW-P01-base | originX: 0 -> 1 | EV-80/81 |
| SW-P01-originY | SW-P01-base | originY: 0 -> 1 | EV-80/81 |
| SW-P01-originZ | SW-P01-base | originZ: 8 -> 9 | EV-80/81 |
| SW-P02-axisX | SW-P02-base | axisX: 0 -> 1 | EV-81 |
| SW-P02-axisY | SW-P02-base | axisY: 0 -> 1 | EV-81 |
| SW-P02-axisZ | SW-P02-base | axisZ: 1 -> -1 | EV-81 |
| SW-P03-diameter | SW-P03-base | diameter: 6 -> 7 | EV-82 |
| SW-P03-flutes | SW-P03-base | flutes: 3 -> 4 | EV-82 |
| SW-P03-station | SW-P03-base | station: 1 -> 5 | EV-82 |
| SW-P04-contour | SW-P04-base | geometry: pocket -> contour | EV-83 |
| SW-P04-feed | SW-P04-base | feed: 800 -> 900 | EV-83 |
| SW-P05-post | SW-P05-base | post: M3AXIS-TUTORIAL -> second installed post | EV-87 |

All series request the same plate, box stock, one setup, machine, crib and tutorial post. Each base is rebuilt identically; compare readback before treating a pair as controlled. Whole-part planning may choose different tools automatically. Operation type pocket vs contour comes from geometry: the contour profile extends outside the plate, making an open perimeter cut. No operations are inserted. ActiveDocGOP and GenerateToolpath remain the only planning route.

Origin coordinates target the stock centre (0,0,8 mm), then one component moves 1 mm. Explicit coordinate origin mode and axis property writes are experimental, not field proven. Direction variants change one direction component; these are direction probes, not a verified complete orthonormal frame rotation. All new origin, axis, existing planned tool diameter/flutes/station, feed and post mutations run under Risky/RiskyDone. The existing cam-crash-marker.txt and cam-crash-skips.txt protect restarts. Each step records optional=true and not_done or applied_unverified in results.json; a successful setter is not proof of persistence. Readback is the evidence. The first planned operation supplies the existing tool and feed target. No new tool or operation is inserted by the pair mutation. A missing second post records not_done without failing the run. Requested fields are in controlled-pairs.json and pair_requested in results.json.
