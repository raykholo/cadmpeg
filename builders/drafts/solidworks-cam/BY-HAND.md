# By hand: the SOLIDWORKS CAM steps (draft SW-M)

For a volunteer with SolidWorks 2026 and SOLIDWORKS CAM. The macro makes the part, the STEP and the manifest. Where `results.json` lists a recipe as `partly` (or the log says `by hand`), do the steps below on that recipe's file. Button names are from Tools > SOLIDWORKS CAM and the CAM tab; yours may be worded slightly differently.

First, once: Tools > Add-Ins, tick SOLIDWORKS CAM (left box), OK. The CAM tab (CAMManager) appears beside the FeatureManager tab.

Each file: open `SW-<id>.sldprt` from the output folder. When done press Ctrl+S, then File > Save As, type STEP, same name, so the STEP stays in step. Then right-click the output folder > Send to > Compressed (zipped) folder, and send that zip. All values are in mm.

## The steps (step ids match the log and `cam_steps` in results.json)

**C02 CAM data on the part**
1. With SOLIDWORKS CAM on and the part open, click the CAM tab (CAMManager) beside the FeatureManager tab.
2. If it asks to start CAM data for this part, accept; the part now has CAM data to fill.

**C03 Machine**
1. Tools > SOLIDWORKS CAM > Define Machine.
2. Machine tab: choose a Mill (metric, 3-axis). Click OK.

**C04 Stock**
1. Tools > SOLIDWORKS CAM > Stock Manager.
2. Stock type: Bounding box.
3. Offsets: sides (X+, X-, Y+, Y-) 2; top (Z+) 1; bottom (Z-) 0. Exceptions: SW-M01b top 2.
4. OK. The stock should read 64 x 44 x 16 (dome 64 x 44 x 21; SW-M01b 64 x 44 x 17).

**C05 and C06 Mill setup, origin, approach**
1. Tools > SOLIDWORKS CAM > New Mill Setup (the setup command on the CAM tab).
2. Name it `Setup1`.
3. Origin: use the point named for your recipe (table below); the origin box shows its xyz. Tool-approach direction: +Z, up from the table.
4. OK.

**C07 Tool library (one tool of each type used)**
1. Tools > SOLIDWORKS CAM > Tool Library (or Tool Crib), pick the metric library, New tool.
2. Tool 1: flat end mill, diameter 6, 3 flutes, tool number 1.
3. Tool 2: ball end mill, diameter 6, 2 flutes, tool number 2.
4. Tool 3: drill, diameter 6, tip angle 118, tool number 3.
5. Tool 4 (SW-M12a only): chamfer mill, diameter 6, tip angle 90, tool number 4.
6. Add them to the part's tool crib. Only the tools your recipe uses need to be in the crib.

**C13 Tool library export** (every recipe that has tools)
1. In the Tool Library, select the tools above.
2. Export (Save library as...) to `SW-<id>.tools` in the output folder.

**C08 Post processor** (SW-M11a Fanuc, SW-M11b Haas)
1. In the machine definition (Define Machine, Post Processor tab), choose Fanuc (SW-M11a) or Haas (SW-M11b). OK.

**C09 Recognize the features**
1. Tools > SOLIDWORKS CAM > Extract Machinable Features. Wait for it to finish.
2. Check that the CAM tab lists a pocket (30 x 20, floor 10 below the top), a perimeter, and four holes of diameter 6. For SW-M13a they should come up as Hole Wizard holes.

**C10 and C11 Operations, with feeds and speeds**
1. Tools > SOLIDWORKS CAM > Generate Operation Plan, or right-click the feature > Create Operation, and pick the operation from the table below.
2. Tool: the number from the table. In the operation: spindle speed 10000 rpm, feed as in the table.
3. Set the detail values from the table (stepover, stepdown, break-through, peck).
4. Delete any operation the plan added that is not in the table for your recipe, and put the rest in the table's order.

**C12 Toolpaths**
1. Tools > SOLIDWORKS CAM > Generate Toolpath (all operations).
2. Every operation must show a toolpath with no error flag.

**C14 NC program (SW-M11a, SW-M11b; optional)**
1. Tools > SOLIDWORKS CAM > Post Process, Fanuc (or Haas), save `SW-M11a__fanuc.nc` (or `SW-M11b__haas.nc`) in the output folder.

**C15 Tabs (SW-M05b)** On the contour operation, turn Tabs on, shape rectangular, width 5, height 2, spacing every 50. Regenerate (C12).

**C16 Drill cycle (SW-M06b)** On the drill operation, set the cycle to Deep drilling with full retract (peck), peck depth 3. Regenerate (C12).

## Per recipe

| Recipe | Do these steps | Setup origin (xyz) and approach | Operations (tool; rpm; feed; detail) |
|---|---|---|---|
| SW-M01a | C02 C03 C04 C05 C06 | stock top face centre (0, 0, 16), +Z | none |
| SW-M01b | C02 C03 C04 C05 C06 | stock top face centre (0, 0, 17), +Z; stock top offset 2 | none |
| SW-M01c | C02 C03 C04 C05 C06 | top face front-left corner (-32, -22, 16), +Z | none |
| SW-M01d | C02 C03 C04 C05 C06 | top face back-right corner (32, 22, 16), +Z | none |
| SW-M01e | C02 C03 C04 C05 C06 | bottom face front-left corner (-32, -22, 0), +Z | none |
| SW-M01f | C02 C03 C04 C05 C06 | top face front-right corner (32, -22, 16), +Z | none |
| SW-M02a | C02 C03 C04 C05 C06 C07 C09 C10 C11 C12 C13 | top centre (0, 0, 16), +Z | Face (T1; 10000; 1000; stepover 4.5) |
| SW-M02b | as SW-M02a | same | Face stepover 3 |
| SW-M03a, SW-M03b | not scripted and not by hand: 2D Adaptive Clearing has no SOLIDWORKS CAM equivalent named by the recipe. If the owner picks the nearest operation (Area Clearance), values are T1; 10000; 1000; pocket floor loop, radial stock 0.3, axial 0.2, stepdown 2 (b: load 1.5, no equivalent). | | |
| SW-M04a | as SW-M02a | same | Pocket (T1; 10000; 800; pocket floor loop, stepover 2.4, stepdown 2) |
| SW-M04b | as SW-M04a | same | stepover 3 |
| SW-M05a | as SW-M02a | same | Contour (T1; 10000; 1000; outer loop, bottom 1 below, stepdown 3, no tabs) |
| SW-M05b | as SW-M05a, plus C15 | same | as SW-M05a with tabs |
| SW-M06a | as SW-M02a | same | Drill (T3; 10000; 200; the four dia 6 holes, break-through 1, drilling - rapid out) |
| SW-M06b | as SW-M06a, plus C16 | same | deep drilling - full retract, peck 3 |
| SW-M07a, SW-M07b | C02 C03 C04 C05 C06 C07 | dome top centre (0, 0, 21), +Z; stock 64 x 44 x 21 | none: 3D Adaptive Clearing has no recipe-named equivalent (b: stepdown 3, same) |
| SW-M08a, SW-M08b, SW-M09a, SW-M09b | not scripted and not by hand: Parallel and Scallop finishing have no SOLIDWORKS CAM equivalent named by the recipe. | | |
| SW-M10a | as SW-M04a for Setup1, then Setup2 below | Setup1 as M04a. Setup2: stock bottom face centre (0, 0, 0), approach -Z | Setup1 Pocket as SW-M04a; Setup2 Face (T1; 10000; 1000; stepover 4.5) |
| SW-M11a | as SW-M05a plus C08 C14 | same | Contour as SW-M05a, post Fanuc |
| SW-M11b | as SW-M11a | same | post Haas |
| SW-M12a | C02 C03 C04 C05 C06 C07 (with tool 4) C09 C10 C11 C12 C13 | top centre (0, 0, 16), +Z | Chamfer (T4; 10000; 600; 1 x 45 degree on the four top outer edges) |
| SW-M13a | as SW-M02a | same | Drill (T3; 10000; 200; the four holes found by Extract Machinable Features) |

### Setup2 of SW-M10a (C05 and C06 again)
1. New Mill Setup, name `Setup2`.
2. Tool-approach direction: -Z (flip Z so it points down, out of the bottom of the plate; select the plate's bottom face).
3. Origin: stock bottom face centre, (0, 0, 0).
4. Stock as in C04. OK. Then add its Face operation (C10 and C11) and run C12.
