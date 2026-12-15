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
