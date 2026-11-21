# Run the Fixture Builder in Solid Edge

Please use a licensed copy.

For Windows with a running licensed Solid Edge install, 64-bit Windows PowerShell 5.1 and .NET Framework 4.x. Target: Solid Edge 2026; the previous real run saved 42 of 51 scripted designs, but S02a/b contained only their base tabs. Corrections for the remaining nine await a new real run. The builder attaches to your running application and makes Ordered (history) features in metres internally. It scripts 51 of 97 designs: 32 parts, seven sheet-metal designs and 12 assemblies. Parts include ordered extrusions, revolutions, holes, constant/variable rounds, chamfers, patterns, mirrors, thinwalls, sweeps and lofts. Sheet metal includes tabs, basic full-width flanges, holes and patterns. Assemblies include occurrences, grounding, visibility, planar and angular relations. Every remaining design appears in results.json with a specific not_scripted reason.

## Download and run

Save and close your own work first. Leave Solid Edge idle while the builder runs. Allow roughly 10–20 minutes for the batch; this is an unmeasured estimate.

1. Start Solid Edge with its standard metric part template available.
2. Download [build_solidedge.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/build_solidedge.ps1) to a folder of your choice.
3. Open Windows PowerShell in that folder and run `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\build_solidedge.ps1`.
4. For a different output location, append `-OutputFolder D:\FixtureRuns\new-batch` to that command. Choose a fresh folder for each run.

The single script compiles its embedded original VB.NET module with the Framework compiler. No Python, CAD SDK or extra download is needed. The module discovers the running application’s Program folder through its ProcessID and executable path. It imports Part.tlb and constant.tlb with LoadTypeLibEx and TypeLibConverter, recursively imports references, and discovers additional installed .tlb files as needed. Each COM array argument is held in a local typed interface or numeric array. It uses explicit fixed sketch geometry and reference dimensions to preserve the written coordinates. Review the resulting history and sketch constraints on your install.

## Loft diagnostic and dispatch logging

Download [diagnose_loft.ps1](https://fixtures.dutchmancad.xyz/builders/solidedge/diagnose_loft.ps1) alongside the builder. With Solid Edge running, use `powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\diagnose_loft.ps1 -OutputFolder D:\FixtureRuns\loft-diagnostic`. This standalone script creates an unsaved ordered part with two circles on offset planes, tries the same loft argument shapes as the batch, prints each rejection and the first accepted shape, and closes its part. It writes FixtureBuilder.log in the chosen folder.

Loft/sweep try Profile[] and Object[] sections, Int32[] / Object[] of Int32 / imported enum[] section types, Object[] of Double[2] / Double[n,2] / Nothing origins, and Nothing / empty Object[] segment maps. Sweeps also vary trace arrays independently. The original Object[] of Double[2] origins and Nothing segment maps remain the first choices. Only type-mismatch and invalid-argument errors permit another attempt. The log explains shape numbers and prints the installed method parameter list on those failures. The first accepted shape ends that call's search; no shape is cached across recipes.

## Flange correction and feature checks

Every solid feature is checked immediately after creation. A failed, warned, missing or unreadable status, unchanged body volume, or additive feature that removes material fails the recipe before saving. Base tabs and the other base features are included. S02 selects the actual upper X edge through (50,60,2) mm, passes heights 0.020/0.025 metres, uses explicit igLeft for +Z and full-edge flange type, and checks growth in the requested Z direction. This projection mapping and the remaining optional defaults still need a real Solid Edge 2026 geometry check: S02a/b should measure 15428.32/16428.32 mm³ with upper Z bounds 20/25 mm. The previous 12000 mm³ base-only result must fail.

A flange failure logs its chosen edge endpoints in metres and its call arguments to FixtureBuilder.log. The running installation's Flanges.Add parameter names and side/length types are checked before the call. Include this log with real-run observations if the flange is rejected or grows in the wrong direction.

## Flange diagnostic matrix

With Solid Edge running, run the generated `diagnose_flange.ps1` using Windows PowerShell 5.1:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\diagnose_flange.ps1 -OutputFolder D:\FixtureRuns\flange-diagnostic
```

Return `FixtureBuilder.log` from that folder. The script lists installed flange signatures, then runs each discovered creation method against fresh 100×60×2 mm tabs: four top and four bottom perimeter edges, igLeft/igRight projection, igLeft/igRight/Missing thickness side, and recompute on/off. Each case logs endpoints, arguments, separate volume readings and the returned feature range. It closes unsaved documents and restores alerts. There are 192 cases per discovered creation method; let it reach the END marker. Unknown required inputs are marked UNBOUND, so those exploratory failures can be distinguished from supported edge/face calls.

The z87 two-circle loft diagnostic passed; P11 now uses a boundary corner as the square's traversal origin instead of its centre. P11 still needs a real rerun. S02's unchanged-volume failures remain failures while the flange diagnostic gathers evidence.

## Output and privacy

The default destination is `Documents\FixtureBuilder`. Inside it, a folder such as `SolidEdge-226.00.01.04-Build-01.04` holds each saved .par, .psm or .asm and matching .step, plus results.json. The zip beside that folder has the same name. Existing run folders are refused. Only documents created by the builder are closed. DisplayAlerts is disabled during the batch and restored even on error; no completion dialog appears.

Before each save, the builder blanks Author, Company and Manager through SummaryInfo and clears Last Author through the file property sets. It also clears personal fields present in ProjectInformation and extended summary properties. A privacy-write error fails the recipe before saving. Solid Edge may maintain some fields during save: the real run and the portal privacy scan must confirm the saved bytes. Errors redact personal paths, user and machine names. results.json contains file names only.

Solid Edge also records your Windows user name and computer name inside each native file (not only in its properties). Your files stay private unless you choose CC0; if you do, we replace those names in every stream before anything is published, and check that the file still opens with the same geometry. The STEP copies do not contain them.

results.json is rewritten after every design, including failures and unsupported designs. Failed recipes log the recipe, API step and numbered VB source line to FixtureBuilder.log before their result is recorded. Partial native/STEP pairs are removed on a recipe error. The zip includes the log if present. Assembly dependencies must have succeeded earlier in the same batch; a missing native dependency fails the assembly with a logged reason. `ok` now requires each solid feature to report igFeatureOK and change body volume (increase for additive operations) before files are saved. Portal geometry checks are still required. The verified 2026 facts are Ordered=2, closed Profile.End(1), line start/end keypoints 0/1, and feature left/right/symmetric=1/2/3. Open sweep paths use End(8) to check self-intersection.

## Send the zip

Open your private contributor page and use the portal's **bulk upload** with the zip. Add “Solid Edge Fixture Builder”, your version and build, and any observations about feature history or metadata. Check the receipt for rejected files. Alternatively upload the zip to Google Drive or Dropbox and send the sharing link to Dutchy in a DM. Keep your private portal link private. Files remain private unless you choose CC0. Describe the batch as scripted.
