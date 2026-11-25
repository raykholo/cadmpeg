# Run the Fixture Builder in SolidWorks

Please use a licensed copy.

For volunteers with SolidWorks 2018 or newer on Windows. You do not need to write code. Windows PowerShell must be available to pack the zip. The builder makes the supported booklet recipes with real SolidWorks features, then saves native files and matching STEP copies. Recipes it cannot make are listed with a reason, not silently left out.

## Launcher (recommended)

Install one small macro, once, and from then on your part is "run it". The launcher downloads the current builder, checks it, runs it and (if you agree) uploads the zip.

1. Download [FixtureLauncher.bas](https://fixtures.dutchmancad.xyz/builders/solidworks/FixtureLauncher.bas). In SolidWorks click **Tools > Macro > New**, save it as `FixtureLauncher.swp`, then in the editor choose **File > Import File…** and pick the `.bas`. You only do this once.
2. Click inside `main` in the `FixtureLauncher` module and press **Run**. It does not ask about uploading: when the builder finishes it shows where the zip is, and you post it in the thread as usual. That is the normal route.
3. It downloads `latest.json` and the builder into `%LOCALAPPDATA%\DutchmanFixtures\`, compares the SHA-256, and only runs a builder whose checksum matches. If the checksum does not match it stops and keeps the previous good copy. Offline, it uses the last verified copy and says so. If the server has no `latest.json` yet it still downloads the builder and logs "no manifest, checksum not verified".
4. It imports the builder into the open VBA project and runs `FixtureBuilder.main`. If SolidWorks refuses access to the VBA project (some setups need "Trust access to the VBA project object model" turned on) it tells you the exact file to import by hand (**File > Import File…**) and to run `FixtureBuilder.main`.
5. When the builder finishes, the launcher shows the zip path. Posting that zip in the thread by hand is the normal route. Automatic upload exists but is **off unless you turn it on** in `settings`: it asks whether to upload after each run and, if you say yes, for your private portal link (like `https://fixtures.dutchmancad.xyz/v/...`), which stays on this computer. With it on, the launcher sends the zip with `curl.exe` (part of Windows 10 and later) to your link plus `/builder` and shows the receipt.

Other macros in the same module: `settings` (change run mode and output folder, turn automatic upload on, or turn it off again, which also clears the stored link) and `upload` (send the last zip again; it works only when you have turned upload on in `settings`, otherwise it explains how). Your answers are kept in the Windows registry under `DutchmanFixtures` / `SolidWorksBuilder`; `OutputRoot` replaces the builder's default output folder.

Everything the launcher does is written to `%LOCALAPPDATA%\DutchmanFixtures\launcher.log` (times, versions, which route worked, results). Your private link is never written whole: only its last four characters appear.

## Download and run (manual, without the launcher)

Save and close your own work first. Start SolidWorks with the default metric templates available. Allow roughly 10–30 minutes for a batch; older machines and large sets may take longer. This is an estimate, not a measured promise. Leave SolidWorks alone while it runs.

One macro serves every SolidWorks version: it uses the same calls and the same fallbacks on each one. Volunteer runs so far are on SolidWorks 2021, 2023 and 2026. Only the several-edge flanges need SolidWorks 2022 or newer; on older versions they report that and the rest of the batch continues.

1. Download [FixtureBuilder.bas](https://fixtures.dutchmancad.xyz/builders/solidworks/FixtureBuilder.bas).
2. In SolidWorks, click **Tools > Macro > New**. Save the new macro as `FixtureBuilder.swp` anywhere you like. The Visual Basic editor opens.
3. In that editor, click **File > Import File…** (File > Import), and select the downloaded `.bas` file. Use the imported builder module, not the empty starter macro.
4. The macro writes into `Documents\FixtureBuilder` (it makes that folder if needed); to use another existing folder, set `OUTPUT_FOLDER` near the top of the module. Inside it the macro makes its own new folder, `FixtureBuilder-SolidWorks-<version>`; if that name is already taken (a run from earlier), it uses `-2`, then `-3`, and so on. It never deletes, empties or reuses a folder, so you do not need to prepare one. Click inside the imported module's `main` procedure, then **Run > Run Sub/UserForm**. The macro runs without an output-folder prompt. If asked which macro to run, choose `FixtureBuilder.main`.

If your templates live elsewhere, set `TEMPLATE_PART` to the full `.prtdot` path at the top of the imported macro (or Python script).

Downloads come from **fixtures.dutchmancad.xyz/builders/**. Use the SolidWorks guide and builder files there. Keep the downloaded `.bas` separate from the `.swp` you create.

## What happens on your machine

The builder makes a new output folder named `FixtureBuilder-SolidWorks-<version>` (`-2`, `-3` ... when that name is taken), opens documents to make the fixtures, saves them, and closes the documents it created. It never changes, deletes or overwrites your existing files or an earlier run's folder. It writes native files, `.step` copies, `results.json`, and one zip named after the folder; the first line of `FixtureBuilder.log` gives the full folder path and the SolidWorks revision. Keep assembly parts with their assemblies.

Open `results.json` in a text editor when it finishes. `ok` means that recipe was saved; `failed` includes the app's error; `not_scripted` explains what still needs making by hand or a newer app. Partial batches help too. A saved file still needs the portal's checks.

## Assemblies A11 to A26 (placements, nesting, motions, mirror, patterns, links, flexible, configurations)

The builder makes all of these assemblies for you: A11 (the same part twice, with turns), A12 and A13 (an assembly inside an assembly, two and three levels), A14 to A19 (a rigid joint, a turning motion with limits, a slide with limits, a slide and a turn, a motion on a plane, a turn about a point), A20 (a mirrored component), A21 and A22 (a linear and a circular pattern of a whole subassembly), A23 (linked parts, Make Virtual, editing the source part), A24 (a flexible subassembly), A25 (suppressed parts, and a suppressed mate) and A26 (a part configuration). SolidWorks has no slider, cylindrical, planar or ball mate, so each motion is made from Coincident, Distance and Angle mates, and the travel limits are the Max and Min values of the Distance and Angle mates. Each part you place is the part's own file from the same run folder.

Where an assembly sits inside another (A12, A13, A21, A22, A24), the builder first makes the inner one in its own file, named as the booklet names it (`A12-sub.sldasm`, `A13-pair.sldasm`, `A13-mid.sldasm`, `A21-pair.sldasm`, `A24-pair.sldasm`), saves it in the same folder as the top assembly, and then places it. Those extra files go into the zip too; leave them next to the top file when you open it.

Some recipes change a part. The builder never changes `P01a.sldprt` or any other part file of the run, because other recipes use it: A23c works on a copy named `A23c-P01a.sldprt` (it makes the copy, edits it to 12 high, rebuilds the assembly and checks that the block is 12 high), and A26a and A26b each use a copy with two configurations (`A26a-P01a.sldprt`, `A26b-P01a.sldprt`: Default 10 high, Tall 12 high), with the pin mated to the block's top face. A20c saves the new mirrored part as `P04a-mirrored.sldprt` beside the top file. These copies go into the zip as well.

What the builder does for the new kinds, in SolidWorks words: A20 Mirror Components about a reference plane at the recipe's offset (an instance of the same file for a and b, a new part file for c; the log says which component orientation put the rounded corner on the mirror image, and the builder tries the four orientations in turn until one does); A21 and A22 Linear Component Pattern and Circular Component Pattern with the subassembly picked as one component (the log lists the instances it found); A23a places both parts from their own files (a file link) and checks they are links, A23b Make Virtual on the pin, A23c the edit and the update; A24 Solve as Flexible on the instance, then the pin dragged by 6 mm inside that instance; A26 Configure Component with Tall active.

After each of these assemblies the builder reads the position and turn of every part back from SolidWorks and compares them with the answer key. The result is one line in `FixtureBuilder.log` (step `placement check`) and a `placements` entry in `results.json`: `pass` or `fail`, and for a fail which part is where. It also checks what the answer key says besides position: which configuration a part references (A26), whether a part is a link or a virtual copy (A23), whether a subassembly instance is flexible (A24), which file the mirrored part is (A20c) and, for the mirror (where position and turn are not compared), the overall box. A fail does not stop the file being saved, so you still get it (it is in the zip), but the recipe is then reported as `failed` with the text `placement check: fail (N of M): ...` as its error, never as `ok`, and the line tells us whether the placement or the way the builder asked for it was wrong. The same goes while the mates are made: after each mate (after the last one, for a part that was placed away from its pose) the builder reads the part's position and turn, and a part that is off its pose is undone and mated once more with the other Flip or alignment (`mate-flip-retry`); wrong again, the recipe fails and says where the part ended up. A component pattern whose instances are mirrored or swapped is undone and made once more with the direction reversed (`pattern-direction-reversed`). The mirrored part of A20c is checked against its own geometry (the axis of its rounded corner), like an instance. The edited part of A23c and the configured copy of A26 are saved by the builder and read back from the saved file. The limit mates are the least proven part: if SolidWorks refuses a limit, the builder makes NO mate for that motion (a plain distance or angle mate would lock it): the motion is left free at the saved pose, the row says "limits ... not stored" (`limits` and `degraded` in `results.json`) and the card should say "no limit". Where a limit mate is made, its limits are read back (`IMate2.MinimumVariation` / `MaximumVariation`) and put on the row, or the row says "limits not read back". In the same way the log names every other step where the first way did not work and another was used (for example `mirror-orientation-next`, `pattern-feature-data`, `flexible-move-transform2`, `make-virtual-selected`, `config-dimension-this-configuration`); the line `mitigations:` of each recipe counts them.

If SolidWorks refuses a step that has no other way, the recipe shows `failed` with the step and what was tried; send the zip and the log as usual. Nothing in A11 to A26 needs to be made by hand any more.

### 2026.11.24.5

A fix only: 2026.11.24.4 stopped with "Compile error: Variable not defined" at `zipMade = MakeZip(folder)`, because `main` never declared
`zipMade`. It is declared now. A new lint test fails the build for any assignment to a name that is declared nowhere.

### New log lines in 2026.11.24.4

The first real run showed six things; the builder now says what it did about each in `FixtureBuilder.log` (steps `zip` and `option`):

- **`zip:` lines and `<folder>-zip-error.txt`.** The builder now checks that the zip exists. If it does not, it closes every document and tries again (`zip-verify-retry`, the error text goes to `FixtureBuilder-SolidWorks-<version>-zip-error.txt` beside the folder), then writes the zip a second way (`zip-shell-application`). An old zip of the same name is deleted first, and a zip counts only if it is complete. The zip steps log their own `mitigations:` line. If both fail the finish message tells you to right-click the folder, choose Send to > Compressed (zipped) folder and send that.
- **`limits ... stored (read back relative to the pose ...)`.** SolidWorks reports a limit relative to the mate's own value; the builder adds the value back, so a limit is `degraded` only when it really differs. `limit-mate-negative-flip` means a negative distance was made as its size with Flip toggled (SolidWorks refuses a negative value).
- **`MirrorComponents3 form N (...) returned ...`.** One line for each way the mirror was asked: what came back (nothing, an empty array, an object), whether a new component appeared, and the last feature in the tree. A form that answers an empty array is not a success; the next form is tried (`mirror-empty-array-nothing`, `mirror-empty-variant`, `mirror-plane-selected`, `mirror-refplane-object`).
- **`move ... Transform2 (...), GetTotalTransform (...), box centre (...)`.** After each way of dragging the pin the builder logs three readings of where it is; the box centre decides whether it moved (`flexible-move-world-transform` first, then `flexible-move-transform2`). For a part that was dragged, the final placement check compares `GetTotalTransform` with where the box says it is (its position before the move plus how far its box moved); if they differ the line `GetTotalTransform misreports a flexible child; X/Y judged by the box centre` says so (`placement-flexible-box`). Other parts are judged by `GetTotalTransform` as before.
- **`configuration X depth: geometry ..., GetSystemValue3 ..., SystemValue ...`.** The depth of each configuration is read from the part's geometry; the two dimension readings are logged beside it and marked when they disagree. `SetSystemValue3(...) returned N` gives SolidWorks' answer to each write; `config-dimension-this-configuration` and `config-dimension-fresh-handle` are the other ways of writing it.
- **`base flange attempt failed` (SolidWorks 2021 sheet metal).** On SolidWorks 2021 every sheet-metal recipe failed because `InsertSheetMetalBaseFlange2` made nothing and `IBaseFlangeFeatureData` has no `Initialize` (Err 438), and the log did not say why. Now every failed way of making the base flange is logged as it happens, with its inputs, what is selected and the profile sketch (feature type, name, segment count). The ways are: the corrected call; the API Help example's call (`baseflange-doc-example`); the feature-data route (`baseflange-featuredata`), which sets the members directly when `Initialize` raises and puts the K-factor on the Sheet-Metal feature afterwards (`baseflange-featuredata-no-initialize`, default relief); and the corrected call again with the profile sketch selected by name with `SelectByID2` (`baseflange-selectbyid`). The older `InsertSheetMetalBaseFlange` is not tried (its arguments are not documented). If all four fail, the recipe's error carries every reason.

### New log lines in 2026.11.24.6

- **`k-factor` (SolidWorks 2021).** The base flange built without `Initialize` kept the default K-factor 0.5: `ModifyDefinition` on the Sheet-Metal feature returned and changed nothing, and nothing was logged. Now every step is logged with its return and read back at once (`GetCustomBendAllowance().Type` and `.KFactor`): the allowance put on the base flange data before `CreateFeature` (`baseflange-kfactor-on-data`), the two members on the Sheet-Metal data, the allowance object from `GetCustomBendAllowance` put back with `SetCustomBendAllowance` (`sheetmetal-kfactor-allowance-object`), and the base flange feature's own definition (`baseflange-kfactor-modify`). If none takes, the error says which were tried and what each read back.
- **`edge flange` (SolidWorks 2021).** `CreateFeature` answered nothing for every edge flange. Now the data setup is logged (`AddEdges` result, any member that raised), and the flange is tried three ways: the data as before; the data again with the members set directly in the API Help example's order after a rebuild (`edgeflange-featuredata-no-initialize`; `IEdgeFlangeFeatureData` has no `Initialize`); and the older `InsertSheetMetalEdgeFlange2` (`edgeflange-legacy-insert`, argument list from the SolidWorks API Help, single-edge flanges only). Each failure is logged as it happens with its inputs and what is selected.
- **`locate` (A24).** The pin to drag is found through the top assembly: the instance's children, the instance found again by name, `GetComponentByName` with the path form (`pair2-1/pin-1`), the top assembly's component tree. Each handle's `GetTotalTransform`, `Transform2` and box centre are logged before the move, with whether it reads where the top assembly has the part. A route other than the first is `flexible-child-from-top-instance`. After each try a `kept handle` line shows what the handle the move was made on reads.
- **A20.** `Name2` reads on component handles are guarded: a handle whose name cannot be read, an empty answer or a 1-based array no longer ends the recipe with Err 9; the handle is skipped and logged (`have no readable Name2`).

### New log lines in 2026.11.25.1

A SolidWorks 2023 run of 2026.11.24.6 made 142 recipes and failed six (A05a, A20a, b, c, A24a, b). What the builder says and does about each now:

- **Every step names its procedure.** A failing step used to read `A20a: Name2`, and many helpers read a name, so the line could not say where. It reads `A20a: ComponentNames Name2` now (the procedure, then the call).
- **`mirror <name>: <part> about X = 20 mm, N top-level component(s) before, M orientation(s) to try` and `MirrorComponents3 form N (...): calling` (A20).** The two lines before the first mirror call, which the failed run did not have. The typed empty arrays of one form of the call are no longer made with a zero-length `ReDim` (VBA raises Err 9 on it, which is what the failed run's error fits); where an array of the answer is empty, 1-based or short the builder logs it and carries on.
- **`move ... IDragOperator: AddComponent returned ..., BeginDrag returned ..., Drag returned ..., EndDrag called` (A24).** The first way the pin is dragged is now the assembly's drag operator (`flexible-move-drag-operator`); on 2023 every `SetTransformAndSolve2` answered True and moved nothing. After every way the builder finds the pin again through the top assembly and judges from that, never from the handle it held before the move; the `kept handle of ...` line still shows what the old handle reads.
- **`locate ... it should read (50,0,10) mm` (A24).** Where the pin must be is the instance's position carried onto the pin's own position in its subassembly. The 2023 run added the instance's position twice (100 mm) and called every handle wrong.
- **`mate-align-retry: AddMate5 with Align N answered error E` (A05a).** On 2023 the edge coincident mate was refused with error 5 for the anti-aligned form. On error 3, 4 or 5 the builder asks again with Align closest, then aligned, selecting both edges again each time, and counts `mate-align-retry`.

### New log lines in 2026.11.25.2

A SolidWorks 2026 run of 2026.11.25.1 made 143 recipes and failed five (A20a, b, c, A24a, b). What the builder says and does about each now:

- **A20 (the mirror plane).** The mirror made nothing ("returned an array (UBound -1, 0 object(s)); no new component; last feature MateGroup"): the plane was taken as the newest feature after the offset plane was made, and in an assembly that is the Mates folder, because a new reference plane goes above it. The builder now takes the newest reference plane (`reference plane N mm from YZ: RefPlane... (RefPlane)` in the log).
- **`drag handle of ...: selected as ...` (A24).** On 2026 the drag operator answered False from `AddComponent` for the pin found through the top assembly's component tree and moved nothing. The builder now selects the pin by its full component path and gives the operator the component the selection manager answers for it (the pin as the top assembly sees it). If that selection gives nothing the line lists every form tried, and the handle used before is the fallback; the `move ...` line shows `AddComponent returned False (selected handle) and ... (current handle)` when both were asked.
- **`move ... temporary Concentric mate to the axis (...)` (A24, `flexible-move-temporary-mate`).** On 2026 `SetTransformAndSolve2` (with the world and with the local transform) and a `Transform2` put answered True and put the pin at the pose it has inside its own subassembly, (0,0,10), for every handle. So right after the drag operator fails the builder makes a temporary reference axis (a 3D sketch line, then Insert Axis) through the place the pin must go, a Concentric mate between the pin's cylindrical face and that axis, and reads where the pin is. Then it deletes the mate, the axis and the sketch, rebuilds, and reads the pin again (`... deleted and the assembly rebuilt`): it must still be at the place, and the assembly must have the mates it had. If the pin goes back when the mate is deleted, or something is left over, the recipe fails and the error gives both readings. The transform rungs only run if this one does not move the pin (in the field `SetTransformAndSolve2` never moved the pin on SolidWorks 2021, 2023 or 2026, and on 2026 it reset it, which is why this rung is before it). Before and after the rung the builder compares the mates and the features of the assembly: if a mate, axis or 3D sketch it made is still there, the recipe stops with what is left, so a stray one is never saved and no later rung runs on it. The axis must be a new one, and a 3D sketch left open by an error is closed first.

### 2026.11.25.2

New and optional: the **drawings package**, a second macro (`FixtureDrawings.bas`, section "Drawings package (optional)" below) that draws the parts an earlier builder run left in its folder. The Fixture Builder itself is unchanged: its recipes, calls, fallbacks and files are exactly those of 2026.11.25.1, and only its version number moves, because both macros carry the same version.

## Making S04d and S04e by hand

The builder can't script these two hems, because the SolidWorks API has no way to create a Teardrop or Rolled hem with its default values. Each takes about 5 minutes by hand in SolidWorks. You start from the S02a part the builder already made, so you don't draw anything new. (S02i and S04c are skipped in SolidWorks; no file is needed for them.)

1. Find **S02a.SLDPRT** from your last builder run. It is in `Documents\FixtureBuilder\FixtureBuilder-SolidWorks-<version>\`, or inside the zip the builder made (unzip it first).
2. Open S02a.SLDPRT in SolidWorks. You see a flat plate 100 × 60 with one wall 20 high standing up along its long top edge.
3. Straight away, choose **File → Save As**, type the name **S04d** (type: Part, `.SLDPRT`), and save it in the same folder. From now on you are editing S04d, and S02a stays as it was.
4. Choose **Insert → Sheet Metal → Hem**. Alternatively, on the **Sheet Metal** tab, click **Hem**.
5. Click the **free top edge of the wall**: the 100 mm long edge at the very top of the upright wall, furthest from the plate. It turns blue and appears in the **Edges** box.
6. Under **Type and Size**, click **Tear Drop**. Leave every number as SolidWorks shows it.
7. Look at the yellow preview. The hem must curl **back over the plate** (toward the inside of the part), not away from it. If it curls outward, click the **Reverse Direction** button next to the Edges box.
8. Click the green ✓. A Hem1 feature appears at the bottom of the FeatureManager tree.
9. Press **Ctrl+S** to save S04d.SLDPRT.
10. For **S04e**, repeat steps 2–9 from S02a again, but name it **S04e** in step 3 and click **Rolled** in step 6.
11. Put S04d.SLDPRT and S04e.SLDPRT in one zip, and send it to **Dutchy in a Discord direct message** (or post it in your builder thread). Say which SolidWorks version you used, and that these two were made by hand. If you changed any value or clicked Reverse Direction, say so too.

## Drawings package (optional)

A second macro for volunteers who have already run the builder: `FixtureDrawings.bas` draws the parts that run made, using the same drawing code the builder's D05a uses (every call and fallback of D05a is kept), with more of what the booklet's drawing recipes ask for: the base view at its scale, the views projected from it, an isometric view at a scale of its own, a section view with its label, the sheet size, drawing standard and units, the title block text, and linear dimensions. It makes the companion drawing recipes **D10a to D19a** (D10 F04a, D11 D04a, D12 D06a, D13 P03a, D14 P03b, D15 P07a, D16 P08a, D17 P06a, D18 P06b, D19 F10a), and the main builder never tries them: it lists them as not scripted, "made by the drawings package (FixtureDrawings.bas)". Today the macro's list holds **D11a**, a drawing of D04a (the L-shaped bracket): Front base view at 1:1, the Right view beside it, the Top view above it, an isometric view at 1:2, section A-A through the hole's centre at x = 25 mm, and D05a's four dimensions 40, 30, 5 and 25, on an A4 landscape ISO sheet. The list grows as the recipes are added. A recipe whose model is not a SolidWorks builder recipe (D10a F04a, D12a D06a, D19a F10a, which also needs a parts list) is `not_scripted` with that reason.

1. Run the Fixture Builder first (the launcher or the manual way above), and keep the folder it made, `FixtureBuilder-SolidWorks-<version>`: the macro draws the parts that are in it (`D04a.sldprt` and so on).
2. Download [FixtureDrawings.bas](https://fixtures.dutchmancad.xyz/builders/solidworks/FixtureDrawings.bas).
3. In SolidWorks, click **Tools > Macro > New**. Save the new macro as `FixtureDrawings.swp` anywhere you like. In the editor that opens, click **File > Import File…** and select the downloaded `.bas`. Use the imported `FixtureDrawings` module, not the empty starter macro. This is the same as importing the builder.
4. Click inside the imported module's `main` procedure, then **Run > Run Sub/UserForm**. If asked which macro to run, choose `FixtureDrawings.main`.
5. A box asks for the folder of the earlier builder run. It already holds the newest `FixtureBuilder-SolidWorks-*` folder under your builder output folder (`Documents\FixtureBuilder`, or the folder you chose in the launcher's `settings`). Press **OK**, or replace it with the folder of another run. **Cancel** (or an empty box) does nothing at all.
6. Wait, and leave SolidWorks alone: for each part the macro opens the part, makes a new drawing from your default drawing template, builds the views and dimensions, saves the drawing, a PDF and a DXF, and closes both. Allow about a minute for each drawing; that is an estimate, not a measured promise.
7. When it finishes it shows how many drawings were made, failed, not scripted or skipped, and the path of the zip. Post that zip in your builder thread as usual (or send it to Dutchy in a Discord direct message).

What it makes: a **new** folder `FixtureDrawings-SolidWorks-<version>` (`-2`, `-3` ... when that name is taken) in the folder that holds the run folder, with, for each drawing, `<recipe>.slddrw`, `<recipe>.pdf` and `<recipe>.dxf` (for D11a: `D11a.slddrw`, `D11a.pdf`, `D11a.dxf`; DXF version R2000, like D05a's), plus `FixtureDrawings.log`, `results.json` and one zip named after the folder. Each `results.json` row has the usual shape: `id` (the recipe, D11a), `status`, `error`, `files`, `app`, `version`, `build`, `mitigations` and `seconds`. `ok` means the drawing was saved and read back; `failed` gives the step and the call inputs, and the next part carries on; `not_scripted` says why the drawing is not scripted (the model is not a SolidWorks builder recipe; or detail views, parts lists, several sheets, a dimension with no points to measure between are not scripted yet): it never makes a drawing with less in it; `skipped` means "the part file is not in this folder" (the part the drawing is of, for D11a `D04a.sldprt`).

**It never changes the run folder.** The parts are opened read-only and silently, and closed without saving; nothing is written, renamed, deleted or locked in that folder, and nothing private is copied: the log names folders, not paths. Before saving, the macro blanks Author, Company, DrawnBy, CheckedBy and the summary fields, as the builder does; a fixed, non-personal title block text from the recipe is set after that, so it stays.

What it reads back from SolidWorks, and fails on precisely: the sheet's size, standard, units and scale; the axis every view looks along (the base view, each projected view, the isometric view must not be axis-aligned, the section view must look along the cut plane's normal); the section view's label; every dimension's measured value and the full list of dimensions in the drawing; the title block text as drawing custom properties; and that the PDF and the DXF hold data.

The mitigation names in `results.json` and `FixtureDrawings.log` (each counts how often the first way failed and the second worked):

- `drawing-projection-opposite-side`: a projected view came out looking along the wrong axis (the template's projection sends it the other way), so the macro deleted it, placed it on the opposite side of the base view and checked again; still wrong on both sides is a failure.
- `drawing-view-scale-explicit`: a view was not at the sheet's scale, so the macro set that view's scale itself and read it back. (The isometric view's own 1:2 is not a mitigation: it is always set on that view and read back.)
- `drawing-select-entity-via-view`: `Select4` could not select an edge of a view for a dimension, so the view's own `SelectEntity` did.
- `drawing-section-line-reselect`: the section line was not left selected after it was drawn, so the macro selected it again.
- `drawing-sheet-size-set`, `drawing-standard-set`, `drawing-units-set`: your template's sheet size, drawing standard or units differed from the recipe's (for D04a: A4 landscape, ISO, millimetres), so the macro set them and read them back; a setting that does not stay is a failure.
- `drawing-sheet-scale-from-views`: SolidWorks would not report the sheet's scale, so every view's own scale was checked instead.
- `title-block-property-only`: the title block text was set as drawing custom properties and read back, but your template's title block notes do not show it (no title block, or one that does not link those properties). The macro logs this and never says the text is on the sheet.
- `zip-verify-retry`, `zip-shell-application`: the same zip fallbacks as the builder.

## Privacy and sending the zip

Before saving, the builder blanks author information and related summary fields, plus Author, Company, DrawnBy, and CheckedBy custom properties. Template lookup errors include every path tried so you can fix the template configuration. Other errors omit personal paths. The portal's own privacy scan still runs; blank properties do not replace that scan. Files stay private unless you choose **CC0** when uploading.

Native CAD files (.sldprt, .sldasm, .slddrw…) carry your Windows user and computer name inside them; we keep native files private and publish only STEP and files we've checked clean.

Open your private contributor page on the portal, go to its **bulk upload** page, and choose the generated zip. Say “SolidWorks Fixture Builder” and give your SolidWorks version and build in the note. Read the receipt and any rejected-file reasons. If the page cannot accept your batch, use the link option below.

If you turned automatic upload on in the launcher's `settings` (it is off by default), it sends the same zip straight to your private contributor page (your link stays on your machine) and shows the receipt: how many recipes were built, failed, not scripted, or skipped because they already built on this version. Sending the same run twice records it once. Files stay private unless you choose **CC0**.

Alternatively, upload the zip to **Google Drive or Dropbox** and send the sharing link to **Dutchy in a DM**, with the same version and builder note. Keep your portal link private. Do not describe a scripted batch as made by hand or agree to a statement that does not describe your run.


API dispatch audit: `builders/solidworks-api-audit.md` in the repository.
The macro uses the standard **SOLIDWORKS type library** reference supplied by a
normal SolidWorks VBA macro project for explicit PartDoc, AssemblyDoc and Entity
interface conversions. Other automation remains late bound. If importing into a
blank VBA project, enable that installed reference under Tools > References.
Failures include the design/API step and a numbered VBA source location. The
Python front end includes the same design/API step in its failure message.

Both front ends rewrite `results.json` after each recipe, before closing its document. Failures append to `FixtureBuilder.log` in the same run folder before the failed result is saved. The log is included in the zip when present; only the final VBA completion/error message is interactive.
