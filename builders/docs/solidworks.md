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

## Assemblies A11 to A19 and A25 (placements, nesting, motions, a suppressed mate)

The builder makes these assemblies for you: A11 (the same part twice, with turns), A12 and A13 (an assembly inside an assembly, two and three levels), A14 to A19 (a rigid joint, a turning motion with limits, a slide with limits, a slide and a turn, a motion on a plane, a turn about a point) and A25 (suppressed parts, and a suppressed mate). SolidWorks has no slider, cylindrical, planar or ball mate, so each motion is made from Coincident, Distance and Angle mates, and the travel limits are the Max and Min values of the Distance and Angle mates. Each part you place is the part's own file from the same run folder.

Where an assembly sits inside another (A12, A13), the builder first makes the inner one in its own file, named as the booklet names it (`A12-sub.sldasm`, `A13-pair.sldasm`, `A13-mid.sldasm`), saves it in the same folder as the top assembly, and then places it. Those extra files go into the zip too; leave them next to the top file when you open it.

After each of these assemblies the builder reads the position and turn of every part back from SolidWorks and compares them with the answer key. The result is one line in `FixtureBuilder.log` (step `placement check`) and a `placements` entry in `results.json`: `pass` or `fail`, and for a fail which part is where. A fail does not stop the file being saved, so you still get it, and the line tells us whether the placement or the way the builder asked for it was wrong. The limit mates are the least proven part: if SolidWorks refuses a limit, the builder makes the plain mate instead and the log says "limits not stored" (the file then has the right pose but no limit).

## Making A20 to A23 and A26 by hand

The builder does not script these yet (the mirror, the patterns of a whole assembly, the linked and virtual parts, and the part configuration). They are not skipped: please make them, each takes a few minutes. The numbers are in the booklet row; the clicks are these.

1. **A20 (mirrored part).** Make a new assembly, place P04a "fillet" at the origin and fix it. Choose **Insert → Reference Geometry → Plane**, pick the Right Plane, offset 20 mm, so you have a plane at x = 20 (A20b: pick the Top Plane, offset 40 mm). Choose **Insert → Mirror Components**, pick that plane as the Mirror Plane, pick P04a in **Components to Mirror**, click **Next**. Leave it as a copy of the same file for A20a and A20b; for A20c choose **Create opposite hand version** and name the new part **P04a-mirrored**. Rename the new component **fillet_m**. Check the rounded corner is at x = 30 (A20a, A20c) or y = 65 (A20b).
2. **A21 (linear pattern of a subassembly).** Make **A21-pair** first: a new assembly, place P01a "block" at the origin and P16a "pin" at (0, 0, 10), and save it as **A21-pair.sldasm**. In a new assembly, place A21-pair at the origin (it is fixed), choose **Insert → Component Pattern → Linear Component Pattern**, pick A21-pair as the component to pattern, direction +X (A21c: +Y), spacing 40 mm (A21b: 25), instances 3 (A21b: 2). Save as A21a, A21b or A21c.
3. **A22 (circular pattern of a subassembly).** Place A21-pair (the same file) at (40, 0, 0), fixed. Choose **Insert → Component Pattern → Circular Component Pattern**, the axis is the Z axis of the Origin (view the temporary axes, or pick the Front Plane's normal axis), 360 degrees, equal spacing, 3 instances (A22b: 2). Every copy must turn with the pattern, not stay parallel to the first (choose the pattern's orientation option so that it does; look at the preview). Save as A22a or A22b.
4. **A23 (linked parts).** Place P01a at the origin (fixed) and P16a at (40, 0, 0) from their own files, save as A23a. A23b: right-click P16a in the tree, **Make Virtual**; that part is now a copy inside the assembly. A23c: open P01a, change its height to 12 (the same as P01b), save it, go back to the assembly and rebuild; the block is now 12 high.
5. **A26 (part configurations).** Open P01a, **ConfigurationManager**, add a configuration named **Tall** and make its height 12. In a new assembly place P01a at the origin (fixed), right-click it, **Configure Component**, choose **Tall**. Place P16a at (0, 0, 12) and add a Coincident mate between the pin's bottom face and the block's top face. Save as A26a with Tall active; for A26b switch the block to Default (the pin drops to z = 10) and save as A26b.

Send these files the same way as the others, and say they were made by hand.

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

## Privacy and sending the zip

Before saving, the builder blanks author information and related summary fields, plus Author, Company, DrawnBy, and CheckedBy custom properties. Template lookup errors include every path tried so you can fix the template configuration. Other errors omit personal paths. The portal's own privacy scan still runs; blank properties do not replace that scan. Files stay private unless you choose **CC0** when uploading.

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
