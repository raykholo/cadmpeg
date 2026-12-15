# NX Fixture Builder

Please use a licensed copy.

Download [FixtureBuilderNX.py](https://fixtures.dutchmancad.xyz/builders/nx/FixtureBuilderNX.py). In NX choose File > Execute > NX Open (Ctrl+U), select the Python journal, and run it once. Allow about 5–15 minutes. Everything runs inside NX: no terminal or command window is needed, and nothing else is installed. The journal writes its own zip with Python's built-in zip support.

When it finishes, NX's Information window and a message box show the result and end with `Attach this file in the DM:` and the full path of the zip, which the journal has copied to your **Desktop** (the Desktop folder as the operating system names it) and shown in Explorer or Finder. Send that file. No extra Python packages are needed. This version has been tested with a recording mock only, never on a real NX; please note your NX release when returning results. NX (any listed release; note which). No release is refused.

## NX 2512 follow-up

Sketch curves are created while the sketch is active, with line coordinates projected onto the requested plane and arc axes in that plane. Assembly dependency filenames now include the owning design ID, and existing native files are never overwritten. Two-distance chamfers fail explicitly pending confirmation of `NXOpen.Features.ChamferBuilder.ChamferOption.AsymmetricOffsets`. Missing face read-back names both recorded UF calls in the failure message. See LANE-NOTES.md for volunteer probes; these changes still require a real NX run.

## 2026.12.10.2

We explicitly import the NXOpen submodules we use, select the existing sketch plane and create curves on that plane. We try both UF modelling namespaces for read-back and log the available bounding and face members once when a binding is missing. Edge-vertex bounds are labelled approximate in results, including assemblies that use them; unavailable face data is reported explicitly. We track saved native files separately from verified measurements so a failed read-back cannot cause a second save of a component.

## What it makes

49 scripted and 100 not expressible, out of 149 designs. The journal makes millimeter parts and assemblies, one `.prt` and one AP214 `.stp` each, with fixed (not dimension-driven) sketches:

We build native hole packages and assembly positioning constraints for mate, flush, angle, insert and tangent steps. Constraint limits, point mates and datum constraints remain declined.

- Parts: P01a/b, P02a/b (revolve about Z), P04a to P04c (constant radius edge blend), P05a/b (symmetric chamfer), P06a/b (shell, top face removed), P10a/b (sweep along a guide), P11a/b (loft), P13a/b, P14a/b (spatial polyline sweep guides), P15a/b (appearance), P16a.
- Assemblies: components placed by position and turn only, in A01a, A11a to A11c, A12a, A12c, A13a, A13b, A20a, A20b and A23a. A subassembly is saved as its own `.prt` named after the design (for example `A12a-A12-sub.prt`). No constraints are made, so the first part is not fixed in place: the journal records placement, not degrees of freedom.

Every recipe measures the actual solid volume and bounding box (minimum XYZ followed by maximum XYZ) and writes them to `results.json`; the recipe expectations are never substituted. An assembly row sums the measured volumes of its parts and moves each part's measured box by its placement (exact for the 90 and 180 degree turns the recipes use).

## NOT EXPRESSIBLE

The other 100 designs are written to `results.json` as `not_scripted` with their reason; no approximate replacement feature is made.

- Variable-radius blends need the edge blend builder variable-radius point members, which are not confirmed in public NX Open documentation.
  *2:* P04d P04e
- suppressing a feature (left in the tree) is not in this builder yet
  *3:* P04f P04g P04h
- Two-distance chamfer unavailable: unconfirmed NXOpen.Features.ChamferBuilder.ChamferOption.AsymmetricOffsets.
  *2:* P05c P05d
- Flipped, edge-set and distance-and-angle chamfers need chamfer builder members (flip, reference face) not confirmed in public NX Open documentation.
  *2:* P05e P05f
- Feature patterns need NXOpen.Features.PatternFeatureBuilder; its member names are not confirmed in public NX Open documentation.
  *4:* P07a P07b P08a P08b
- Sketches on a model face need face selection; only datum planes are made.
  *2:* P09a P09b
- A user parameter that drives a sketch dimension needs sketch dimension builders, not confirmed in public NX Open documentation; the journal makes fixed sketches only.
  *3:* P12a P12b P17f
- Thread features need NXOpen.Features.ThreadBuilder; its member names are not confirmed in public NX Open documentation.
  *5:* P17a P17b P17c P17d P17e
- Only a new body extruded a distance in the positive sketch normal direction is made.
  *1:* P18a
- Sheet Metal is a separate NX application (NXOpen.Features.SheetMetal builders); its member names are not confirmed in public NX Open documentation.
  *36:* S01a S01b S02a S02b S02c S02d S02e S02f S02g S02h S02i S03a S03b S03c S03d S03e S03f S04a S04b S04c S04d S04e S04f S04g S05a S06a S06b S06c S06d S07a S07b S07c S13a S13b S13c S13d
- Grounding, visibility and suppression changes after placement need member names not confirmed in public NX Open documentation.
  *7:* A01b A01c A01d A01e A12b A25b A25c
- Component patterns need the component pattern builders, not confirmed in public NX Open documentation.
  *7:* A07a A07b A21a A21b A21c A22a A22b
- Model states (suppressing a feature in a named state) need member names not confirmed in public NX Open documentation.
  *2:* A08a A08b
- View representations (per-view component visibility) are not covered by this journal.
  *2:* A09a A09b
- Part and face colour overrides are display modifications (NXOpen.DisplayModification), whose use here is not confirmed in public NX Open documentation.
  *2:* A10a A10b
- Constraint limits, point mates and datum axis/plane constraints are not covered by the NX positioning journal.
  *14:* A15a A15b A15c A16a A16b A16c A17a A17b A18a A18b A18c A19a A19b A19c
- Mirrored part files, breaking an external link and editing a source part are not covered by this journal.
  *6:* A20c A23b A23c A25d A26a A26b

## Uncertain NX Open names

These are used by the scripted designs and written from the public NX Open reference and recorded journals as I know them, but were not run against NX. If a recipe fails with `NX operation failed`, check these first (the failure message deliberately carries no detail, so no path can leak):

- `Features.CreateEdgeBlendBuilder` with `AddChainset(collector, radius_text)`, `Features.CreateChamferBuilder` with `Option`, `FirstOffset`, `SecondOffset`, `SmartCollector`, and `Features.CreateShellBuilder` with `RemovedFacesCollector` and `DefaultThickness`.
- `Features.CreateThroughCurvesBuilder` with `SectionsList.Append`, and `Features.CreateSweepAlongGuideBuilder` with `Section` and `Guide`.
- Edge and face selection: `Body.GetEdges`, `Body.GetFaces`, `Edge.GetVertices`, and `UF.Modl.AskFaceData` (the journal reads the plane normal and its flip flag from the tuple it returns).
- `ComponentAssembly.AddComponent` with a `Matrix3x3` whose X, Y and Z rows are the component's axes in world coordinates, and `Parts.OpenBase`.
- Loft: how NX pairs the four sides of the square with the circle is its default; the recipe only checks the bounding box.

## Short runs, in parts

If your machine resets when it is switched off, or a full run is too long, run the journal in parts of about 20 designs that need building (the designs NX cannot make are listed in part 1 only). Open `FixtureBuilderNX.py` in a text editor and change the line `RUN_PART = 'all'` to `RUN_PART = 1`, save, and run it as above; then send the zip. Change it to 2 and run again, and so on. (A file named `part.txt` holding the number, next to the journal, or the environment variable `FIXTURE_PART`, does the same.) Each part has its own run folder and its own zip, `results.json` says `part 2 of 2` in every row, and the finish box says which part comes next. The default, `all`, builds everything in one run.

Each design gets a 120 second budget, checked between its steps (every feature, and the save). A design that goes over is stopped at the next step and recorded as `failed` with `skipped: over the 120 s time budget`; the run carries on, and the finish box lists the skipped ids. A single NX call that hangs cannot be interrupted by a journal, so a hang still needs NX to be closed; parts limit the damage, because earlier parts are already in their own zips.

## Checks before the first design

Before design 1 the journal makes one empty test part and closes it. If NX cannot, it stops with one box and builds nothing: check that this NX has a licence for the Modeling application (Help > Licensing in NX lists the licences in use; ask whoever installed NX). It then checks that it can write to the output folder. NX Open's `Parts.NewDisplay` makes a part without any template file, so there is no template or default document to look for.

## API members to verify

The journal's finish step and its preflight call NX Open members that have not been run on a real NX: `Session.ListingWindow` (`Open`, `WriteLine`), `UI.GetUI().NXMessageBox.Show` with `NXMessageBox.DialogType` (`Information`, `Error`), and `Part.Close` on the empty test part. If the Information window or the box does not appear, the zip is still copied to your Desktop, so look there. Please tell us which of these failed.

## Where results go

Set FIXTURE_OUTPUT to a neutral output parent folder outside your home directory if needed. Windows defaults to C:\Users\Public\FixtureOut; Linux defaults to /var/tmp/FixtureOut. Each execution atomically creates FixtureBuilderNX-NX-<builder version>, then -2, -3 on collision. It never reuses an existing run folder. A folder whose path carries your user name or a cloud-synced folder is refused before anything is written, and the message does not repeat the path. For unattended execution set FIXTURE_UNATTENDED=1 and launch the journal using your NX installation's journal runner; it shows no prompts in either mode.

Send back only the zip (the copy on your Desktop, or the one beside the run folder, whose name includes the NX release). It contains the scanned .prt and AP214 .stp files, results.json and the run log. Send it to **Dutchy**: in Discord, send Dutchy a direct message with the zip attached (or post it in your volunteer thread), say you used the NX Fixture Builder and give your NX release. Dutchy reads the builder version, your NX release and every recipe's result from the zip, and replies with a receipt. Leave your other files private.

## Privacy

NX may store your account and machine in internal saved-by history. The journal sets neutral Author and Company attributes, but cannot promise to reset internal history. Every output is scanned with the shared privacy byte scanner, including compressed streams and UTF-16. A match or unreadable file is moved into a sibling -private folder, preserved there, and excluded from the zip. The matching field kind is logged, never its value. Those recipes are failed with privacy hold. Do not send the -private folder. Internal NX encodings are not fully documented; please inspect files before sharing. Unexpected NX failures are recorded with generic messages so local paths cannot enter the log.

The generated source is maintained in builders/gen/emit_nx.py and nx_runtime.py. Regenerate with python3 builders/gen/generate.py.

P15a and P15b use guarded, unverified DisplayModification calls (red index 186, blue index 211). The journal reads back the body and face colour after applying it. Palette meaning and display members still need validation on real NX; failures are recorded per recipe and the run continues.

P14a/b use spatial model lines as the sweep guide, rather than a planar sketch.
They reuse the public NX Open members already used for P10: `CurveCollection.CreateLine(Point3d, Point3d)`,
`ScRuleFactory.CreateRuleCurveDumb`, `Section.AddToSection`, and `SweepAlongGuideBuilder.Section` / `Guide`.
Reference: [CurveCollection](https://nxopencsdocumentation.thescriptingengineer.com/NX2022_1/NXOpen.CurveCollection.html),
[Section](https://nxopencsdocumentation.thescriptingengineer.com/NX2022_1/NXOpen.Section.html), and
[SweepAlongGuideBuilder](https://nxopencsdocumentation.thescriptingengineer.com/NX2022_1/NXOpen.Features.SweepAlongGuideBuilder.html).
No new NX Open member is introduced. Part read-back now raises on volume, body count, supplied bounding-box
or size mismatches; a recipe without a specified box still requires a finite, positive box.
P14 only specifies volume (299.43 / 318.09 mm³); no exact box is invented.
Real NX execution remains unverified.
