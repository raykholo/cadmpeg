# Run the Fixture Builder in Fusion

Please use a licensed copy.

For volunteers with a current Fusion installation on Windows or macOS. You do not need to write code or install Python separately. The builder makes the supported booklet recipes with real Fusion features and a timeline, then exports local `.f3d` files and matching STEP copies. Recipes it cannot make are listed with a reason, not silently left out.

Coverage: the Fusion-only recipes (F, M and the Fusion drawings in D) and the common recipes Fusion can make exactly, 193 of the 228 common designs: all 47 part designs (P), 39 of 47 sheet-metal designs (S: the base, edge and contour flanges, hems, corner rounds, mirrored flanges, through-all cuts and flat patterns, through Fusion's sheet-metal rules and flange, hem and flat-pattern calls; the corner round is a plain fillet on the thickness edge, because the sheet-metal fillet is refused on the builder account), 38 of 39 extra-feature designs (X: the coil is a circle swept along a helix wire, because Fusion's API can read coils but not create them), all 16 extent and split designs (E: a trim split is Split Body plus removing the other half, a surface tool is a surface extrude), 51 of 67 assembly designs (A: placing parts, grounding, hiding, suppressing, a component pattern, an appearance override, and mates, flushes and inserts as joints) and 2 of 12 shared part/drawing designs (D). Fusion cannot make the other 35 exactly, so `results.json` lists each as `not_scripted` with its reason: the 8 sheet-metal designs without a matching Fusion call or result (S02i has no bend-transition setting, S03f comes out identical to S03a, S09 needs an edge-attached contour flange with edge extents and failed-feature preservation, S10 needs a bend joining two existing faces, and S11/S12 need selective unfold/refold calls whose public API contracts we have not verified), the flat spiral coil (X10f), angle and tangent constraints (A04, A06), model states and view representations (A08, A09: configurations are refused on the builder account), the ball joint cone limit (A19c), a linked part (A23), a flexible subassembly (A24), configurations (A26), and the drawings (D05, D07 and D11 to D18: the public API cannot create drawing documents or views).

Sheet metal: the flange calls (FlangeFeatures.createBaseFlangeInput, createEdgeFlangeInput, createContourFlangeInput and add) are marked as a preview in Fusion 2706.1.17's own API help ("do not use in distributed programs"); they were built and read back on that build, and a Fusion that lacks one makes the recipe fail with the call's own message. The hem, rule, flat-pattern and DXF-export calls are released. The bend position that matches the recipes is Inside (the flange stays inside the plate edge, as in Inventor); the other Fusion builders' "default" is not Fusion's own default (StartEdge).

Assembly recipes A11 to A26: Fusion makes A11 to A22 (placements with turns, the same part twice as true instances, nested subassemblies grounded at every level, rigid, revolute, slider, cylindrical, planar and ball joints with their limits and poses, mirror, linear and circular patterns of a subassembly) and A25 (suppressed components and a suppressed joint). Every joint value, limit and placement is read back, and a recipe fails if Fusion kept a different value (it rejects an out-of-limit value without an error). These are listed `not_scripted` with their reason: A19c (the ball joint has no cone limit and cannot tilt about Y from a point), A23 (a linked part needs a cloud upload; this account is at its editable-file limit), A24 (no flexible subassembly) and A26 (configurations are refused on this account). Mirror: A20a and A20b use Fusion's Mirror, which makes a new component "(Mirror)"; A20c is a new component built from the mirrored recipe.

## Download and run

Save and close your own work first. Each recipe takes a few seconds; the full set takes about 10–30 minutes (10 recipes took about 20 seconds on one test machine; older machines and large sets may take longer). This is an estimate, not a promise. Leave Fusion alone while it runs.

1. Download [FixtureBuilder.zip](https://fixtures.dutchmancad.xyz/builders/fusion/FixtureBuilder.zip) and unzip it. Keep the extracted `FixtureBuilder` folder together: it holds `FixtureBuilder.py` and `FixtureBuilder.manifest`.
2. Optional: to build only some recipes, make a plain text file named `recipes.txt` inside that `FixtureBuilder` folder, next to `FixtureBuilder.py`, and type the recipe ids in it, for example `P01a M01a` (one line, or one per line). No `recipes.txt` means every recipe. A misspelt id stops the run before anything is built and says which one.
3. In Fusion, open the **Design** workspace, then **Utilities > Scripts and Add-Ins** (shortcut: **Shift+S**). There is one **Scripts and Add-Ins** list, not separate tabs. Click **+**, choose **Script or add-in from device** in the menu, and pick the `FixtureBuilder` folder you unzipped (the file chooser opens in Documents, so go to where you unzipped it, for example Downloads).
4. Click the **play triangle** in the **Run** column of the **FixtureBuilder** row (selecting the row only shows its details). Use it once for the whole batch, not once per recipe. When it finishes, Finder or Explorer opens with the zip selected, and a box says how it went, for example:

   > 10 recipes: 9 built, 1 failed, 0 not scripted (details in FixtureBuilder.log).
   > Next: send this zip to Dutchy in a Discord direct message:
   > ~/FixtureBuilder/out/FixtureBuilder-Fusion-2026.11.23.1/Fusion-2706.1.17-17.zip

   Click **OK** to close the box.
5. The box and the Explorer (Windows) or Finder (macOS) window show the zip **on your Desktop**, with the line `Attach this file in the DM:` and its full path. That Desktop copy is the file to send; the builder only copies the finished zip after checking that it opens and every file in it is intact. The builder itself works in a neutral folder, `C:\Users\Public\FixtureOut` (Windows) or `FixtureBuilder/out` in your home folder (macOS `~/FixtureBuilder/out`), because Fusion writes the save path into its files; the original zip stays there too. The newest folder there is `FixtureBuilder-Fusion-<builder version>`, for example `FixtureBuilder-Fusion-2026.11.23.1`; if a folder for the same version already exists, the builder adds `-2`, `-3` and so on (for example `FixtureBuilder-Fusion-2026.11.23.1-2`). The finish box gives the exact path. The zip to send is inside it, named for your Fusion build: for Fusion 2706.1.17 that is `Fusion-2706.1.17-17.zip`.
6. Send the zip from your Desktop to **Dutchy**: in Discord, send Dutchy a direct message with the zip attached (or post it in your volunteer thread). Say you used the Fusion Fixture Builder and give your Fusion build. Dutchy reads the builder version, your Fusion build and every recipe's result from the zip, and replies with a receipt.

**Short runs, in parts.** If your machine resets when it is switched off, or a full run is too long, run it in parts of about 20 recipes (roughly 5 minutes each). Make a plain text file named `part.txt` in the `FixtureBuilder` folder, next to `recipes.txt`, containing just `1`, and run the builder as in step 4; send the zip. Then change `part.txt` to `2` and run again, and so on. Each part has its own run folder and its own zip (its name ends `-part-2-of-5`), `results.json` says `part 2 of 5` in every row, and the finish box says which part to run next and when you are done. With no `part.txt`, or with `all` in it, you get one run with every recipe. Building only some recipes with `recipes.txt` works together with parts.

**Time budget.** Each recipe gets 120 seconds, checked between its steps. A recipe that goes over is stopped at the next step, marked `failed` with `skipped: over the 120 s time budget`, and the run carries on with the next one; the finish box lists the skipped ids. Be aware that a single Fusion call that hangs cannot be interrupted by a script, so a hang still needs you to close Fusion: parts limit the damage, because everything finished in earlier parts is already in its zip.

**Checks before the first recipe.** The builder checks once, before recipe 1, that it can write to the output folder and, if you are building any M (Manufacture) recipe, that Fusion's **Manufacture** workspace is available. If not, it stops with one box that says what to change: check that **Manufacture** appears in the workspace menu at the top left of Fusion; otherwise this Fusion has no Manufacture access, and you can list the other recipes in `recipes.txt` instead. Fusion needs no template file for a new design, so there is no template to find.

**API members to verify.** Not yet run on a real Fusion: `Application.userInterface.workspaces.itemById('CAMEnvironment')` returning nothing when Manufacture is not available (used by the preflight), and the Desktop hand-off (the Windows known-folder call, `osascript` on macOS) while the add-in runs. If the Desktop copy fails, the box says so and the zip stays in the run folder.

This route needs nothing but Fusion and the unzipped folder. Downloads come from **fixtures.dutchmancad.xyz/builders/**.

Our own test machines also run the same builder through a private queue add-in as `fixture_job.py` (download [fixture_job.py](https://fixtures.dutchmancad.xyz/builders/fusion/fixture_job.py); there `RECIPE_FILTER = ['P01a', 'M01a']` picks recipes). You do not need it.

## What happens on your machine

The builder picks its own output folder: every run makes a brand-new folder named `FixtureBuilder-Fusion-<builder version>` (for the queue job, `fixture_job-Fusion-<builder version>`); if that name is already taken it uses `-2`, `-3` and so on, so an earlier batch is never reused, emptied or overwritten. You do not create or choose that folder; only the parent location can be chosen. The builder opens documents to make the fixtures, exports them locally, and closes the documents it created. It writes `.f3d` files, `.step` copies, `results.json`, `FixtureBuilder.log`, a `run.log` and one zip named for the Fusion version and build, all inside that new folder.

The zip holds the designs, the STEP copies, `results.json` and `FixtureBuilder.log`. `FixtureBuilder.log` says which builder version made the run and has one line per recipe; it holds no folder paths or names. `run.log` stays on your computer: its first line is the full output folder path, so it is never put in the zip.

Open `results.json` in a text editor when it finishes. `ok` means that recipe was exported; `failed` includes the app's error; `not_scripted` explains what still needs making by hand or another API feature. Partial batches help too. A saved file still needs the portal's checks.

## Manufacture recipes (M01 to M11)

The M recipes (a plate and a dome, a setup with a stock box and work coordinate system, a three-tool set, and one operation per recipe) need Fusion's Manufacture workspace. For each one the builder builds the part, switches to Manufacture, makes the setup and the operations, generates every toolpath, then switches back to your workspace and exports the design. It makes its three tools from its own definitions and never reads, imports or changes your tool library. A recipe is `ok` only when every toolpath generated and every value it set reads back as the recipe says, and each work coordinate origin is where the recipe says; otherwise it is `failed` with the reason. M02a also writes `M02a.tools`, and M11a and M11b write the posted program (`M11a__fanuc.nc`, `M11b__haas.nc`) with the post processor that ships inside the Fusion application folder.

## Privacy and sending the zip

The builder exports new, unsaved designs locally instead of saving them to a Fusion cloud project. It leaves author/company fields blank where available and clears editable descriptions and STEP author details. It does not collect your account name. The builder waits a moment before each export so that Fusion's default material asset is written without your Fusion account id, and its NC program uses a copy of the post processor and a work folder outside your home folder. One exception: the M recipes' designs still carry Fusion's own toolpath message log, which names Fusion's install folder (a path under your home folder, so with your operating-system account name); the API has no way to clear it. Designs can also hold that install path in their graphics scene (the display cache inside the .f3d); there the builder replaces the `Users\<your folder>` step with `Public\xxx…` of the same length, so the cache keeps its layout and the design opens as before. The portal's own privacy scan still runs; blank properties do not replace that scan. Files stay private unless you choose **CC0** when uploading.

Native CAD files (.f3d…) carry your Windows user and computer name inside them; we keep native files private and publish only STEP and files we've checked clean.

Send the zip to Dutchy as step 6 above says, or, if you prefer, upload it yourself from your private link: `curl -F bundle=@FIXTUREZIP -F consent=private https://fixtures.dutchmancad.xyz/v/YOUR-PRIVATE-TOKEN/builder` (the zip in the `bundle` field; `consent` is `private`, the default, or `cc0`). It answers with a JSON receipt listing the batch, the counts and each recipe's upload, the same records Dutchy's receipt is made from. Keep the link private. Files stay private unless you tell us you want them public (CC0). Read the receipt and any rejected-file reasons. The portal's own **bulk upload** address is only for CAM design files and does not take a builder zip. The receipt lists your recipes. Every built recipe the portal's Fusion list asks for (F, the common P, X, E, S and A, D and M) becomes an upload row. A built recipe the list has no step for (one the booklet marks for another app only) is kept with your batch's files; the receipt says so in plain words and nothing is lost.

If Discord is not an option, upload the zip to **Google Drive or Dropbox** and send the sharing link to Dutchy in a DM, with the same build and builder note. Keep your portal link private. Do not describe a scripted batch as made by hand or agree to a statement that does not describe your run.

**Unattended runs.** For the queue job (`fixture_job.py`), or when `FIXTURE_UNATTENDED=1` is set, no message box opens and Finder or Explorer is not touched; the same message goes to Fusion's text log and `run.log`.

Privacy: the builder writes your home folder, and everything below it, as `%USERPROFILE%\<path>` (Windows) or `~/<path>` in every log and JSON file inside the zip (a path in a network-share form (backslashes, forward slashes or `smb://`) likewise; a path ends at the end of its line or at a quote, so a sentence after a path on the same line can be lost), sets the name properties of a saved document (CreatedBy, LastModifiedBy, Company, Author and so on) to "Fixture Builder", scrubs any text in the .f3d, gives the STEP header the bare file name and "Fixture Builder" as author and organization, and then scans every file in the run folder (also inside the zips and compressed streams) for your user folder path, your user name, your profile folder name, your computer name and OneDrive, as ASCII, UTF-8 and UTF-16. The scan looks for UTF-8 and UTF-16 only: both builders write UTF-8, and legacy ANSI code pages are not searched. A file that still has a hit, cannot be checked, or is too big to check in time (a binary part over 64 MB, or a compressed stream that unpacks to over 64 MB) is not kept: its row says "a file still contains your user folder path; it was not kept", and the run goes on. An output folder whose path has your user name, profile folder name or OneDrive is refused before anything is built. An account display name such as "John Smith" is removed only from the document properties named above and from paths, not from anywhere else in a file. Fusion's own archives compress some parts with zstd; a Python older than 3.14 cannot open those parts, so those parts are not scrubbed and are checked only in their packed form, and the row says so. The parts it can read are still scrubbed.

F46a–c build Extrude, Fillet and Hole, then assign only the body's appearance, physical material or name. We preserve the requested body name during export. These property assignments leave Hole as the last geometry feature; they do not insert timeline features. The material lookup fails explicitly if Steel is unavailable. Public API references: [BRepBody.material](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/BRepBody_material.htm), [BRepBody.name](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/BRepBody_name.htm), [BRepBody.appearance](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/BRepBody_appearance.htm), and [Materials.itemByName](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Materials_itemByName.htm).

### Sketch insertion at Current (F50)

We create the block and fillet before rolling back, insert the top-face sketch before
the fillet, restore the marker to the end, then extrude the named sketch profile.
The marker's end position is read again after insertion because the timeline has grown.
We use the documented read/write [Timeline.markerPosition](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Timeline_markerPosition.htm),
[Timeline.count](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Timeline_count.htm)
and [TimelineObject.index](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/TimelineObject_index.htm).
The index locates the fillet in the current timeline rather than assuming its creation number.
We check the marker position after each write. Native Fusion validation must confirm
the sketch support, final feature order and healthy recomputation.

### Sketch without a timeline entry (F50b)

We set the documented read/write [Design.designType](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Design_designType.htm)
to `adsk.fusion.DesignTypes.DirectDesignType` before drawing the XY rectangle,
then to `ParametricDesignType` before extruding its named profile. This property
supports switching programmatically; no confirmation dialog is required by the API.
We read the property back after both writes and fail if the mode did not hold.
Native Fusion validation must confirm that the saved sketch has no timeline entry,
the Extrude does, and the profile remains usable after the switch. F50a still has
a timeline entry for its inserted sketch.
F49 keeps design history: we split the earlier extruded block with an XY offset plane at 5 mm, keep both bodies, then chamfer only the upper half’s top edge. We use the public [SplitBodyFeatures.createInput](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/SplitBodyFeatures_createInput.htm) and [SplitBodyFeatures.add](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/SplitBodyFeatures_add.htm) calls, followed by the equal-distance chamfer. The split target is selected while the block is still the sole solid, before the later feature exists.
P20 uses NewBodyFeatureOperation for each block, ThroughAllExtentDefinition
for the cut and [ExtrudeFeatureInput.participantBodies](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/ExtrudeFeatureInput_participantBodies.htm)
to supply both bodies or only the positive-X block. We select before adding
the cut, and reject an ambiguous body count.

P17d/e select the numbered inch table entry #10-32 UNF (nominal diameter
0.190 inch), modeled/cosmetic respectively. P17f creates a standalone
`thread_len = 8 mm` user parameter and uses its name as the partial thread
length expression. We retain the dependency when saving, so editing the
parameter updates the thread. The native API is documented under
[ThreadFeatureInput.threadLength](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/ThreadFeatureInput_threadLength.htm)
and [UserParameters.add](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/UserParameters_add.htm).

## F44: sheet-metal Face

We keep F44a and F44b as `not_scripted`: Fusion Face creation with rule thickness and Side One/Side Two has no verified public API mapping in this builder. The existing FlangeFeatures.createBaseFlangeInput path creates a base flange and does not map a Face command or its material-side choice; we cannot preserve the requested Face history with that path. We do not substitute an Extrude or a Flange for the requested Face. This is a mapping limitation, not a claim that every Fusion release lacks the UI command. We need public documentation for Face creation, rule selection and material-side control before enabling either variant.
## F47: assembly Constraint feature

We make F47a–c manually with Assemble > Constraint on existing occurrences: one feature containing a plane mate, then an axis align, then a 5 mm offset distance. We do not substitute Joint or As-Built Joint. Coverage remains not yet: we have not verified a public creation API for this feature and its constraint rows. The reference pages to check are [Features](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Features.htm) and [Component](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Component.htm). This is not a claim that the API has no such collection; creation support needs verification before scripting. The booklet gives the complete manual procedure and analytic geometry.

## F43: nested external archive

Fusion can insert a cloud DataFile with Occurrences.addByInsert, but this local builder does not create cloud designs. ExportManager.createFusionArchiveExportOptions exports .f3d and does not support external references; it cannot produce the required nested .f3z. Build P01a with the builder, then save, insert three times and export .f3z manually as in F43.

Public API references: [Occurrences.addByInsert](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Occurrences_addByInsert.htm) takes a DataFile, transform and isReferenced flag. [ExportManager.createFusionArchiveExportOptions](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/ExportManager_createFusionArchiveExportOptions.htm) creates a local .f3d export, with external references unsupported. We keep F43 not scripted rather than label a local component tree as a linked archive. The booklet gives the complete manual procedure.

We script F45a/b using ToEntityExtentDefinition.create(face, False), zero offset and setOneSideExtent. F45a selects the slab bottom; F45b selects the cylindrical face through its occurrence proxy (BRepFace.createForAssemblyContext), keeping the source and target in separate components. Start remains the profile plane and Operation is New Body. API references: https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/ToEntityExtentDefinition_create.htm and https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/BRepFace_createForAssemblyContext.htm. Native Fusion validation remains required.

F48 selects one atomic region of two shared-edge loops. We use the public `Profile.areaProperties(CalculationAccuracy.HighCalculationAccuracy)` and `AreaProperties.area` / `centroid`, transform the sketch centroid with `Sketch.sketchToModelSpace`, and pass the unique matching `Profile` to `RevolveFeatures.createInput`. References: https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/Profile_areaProperties.htm and https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/AreaProperties.htm. We fail if no region or multiple regions match; we never select the union.

For the shared sheet-metal recipes, we use the existing `FlangeFeatures.createContourFlangeInput`
path for S08a/b, `MirrorFeatures.createInput` for S14a, and
`ThroughAllExtentDefinition.create` with an extrude cut for S15b. Their public reference pages are
[contour flange input](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/FlangeFeatures_createContourFlangeInput.htm),
[mirror input](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/MirrorFeatures_createInput.htm), and
[through-all extent](https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/ThroughAllExtentDefinition_create.htm).
We leave S09a/b, S10a, S11a/b and S12a unscripted until we can verify public contracts for
edge-attached contour flanges, two-edge joining bends and selective unfold/refold. These are
unverified API mappings, not evidence that the interactive commands or API members do not exist.

P33 splits the top face with a sketch line, then with an offset YZ plane. The builder reuses native face splits; real CAD execution remains to be checked.
