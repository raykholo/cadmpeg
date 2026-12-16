## v1.93 — 2026-12-10
- Add Solid Edge-only P38: rectangular, circular and fill hole patterns, plus manual along-curve and suppressed-occurrence variants.
- Add A27 r1, nested subassembly placements, for Fusion, SolidWorks, Inventor, Onshape and Solid Edge, with a shared Pin helper and analytic world positions and volume.
- P19 now lists Solid Edge: the Ø8 cut runs From-To up to the cylinder's opposite end face through the native terminal-face reference, never a finite-distance stand-in.

## v1.92 — 2026-12-10

- We add P33: split a top face with a sketch line and an offset plane. Fusion and Inventor reuse native face splits; SolidWorks and Onshape report missing emitter paths.
- Add Inventor-only S16–S17 and P21–P32 (40 variants): each isolates one setting of sheet-metal Face and Contour Flange, Fillet, Chamfer, Coil, Extrusion, Rectangular and Circular Pattern, Revolution, Shell, Mirror, Split, Sweep and Loft, with analytic answer keys. Twins whose API route the builder lacks are not scripted and name the missing call.

## v1.91 — 2026-12-10
- Add Fusion-only F63–F70: thin walls, revolve extents, entity targets, Through All operations, moves, Remove and projected-edge profiles with analytic answer keys. Unsupported API cases name their manual-build reason. The PDF is not rebuilt yet.

## v1.90 — 2026-12-10
- P04 r6: three new twins f, g and h are P04a, b and c with the fillet suppressed (left in the tree, not deleted), so a reader can tell a suppressed feature from a missing one. The part is the plain 20 × 30 × 10 block (6000 mm³).

## v1.89 — 2026-12-09
- New Fusion-only sheet-metal family F52 to F62, each recipe a tiny part with exact dimensions: Face from an L profile and from a profile with a hole (F52), Edge Flange height datum Outer, Inner and Tangent (F53), bend position and partial width (F54), two edges in one feature versus two features (F55), Unfold and Refold (F56), Bend from a sketch line (F57), Flat Pattern (F58), a rule with its own bend radius and K-factor (F59), corner relief in the flange and Corner Closure (F60), Hem closed, open and teardrop (F61), Contour Flange from an open Z and U profile (F62). Analytic volumes, bounding boxes and flat sizes are in expect.json; values that depend on a Fusion option we cannot derive stay manual.

## v1.88 — 2026-12-06
- The booklet's program list says we build the standard Onshape and FreeCAD sets ourselves, and that Onshape users can still send their own designs.

## v1.87 — 2026-12-05
- P19: we cut a concentric circle along a cylinder’s axis up to its opposite end face, retaining a terminal-face end condition. Exact dimensions and analytic geometry checks accompany the recipe.
- We ask Onshape volunteers for bundles of their own problem designs; our builder makes the fixtures. Keep the O recipes as reference.

# Changelog

## v1.86 — 2026-12-04
- Program chips: Inventor and SolidWorks accept any year the portal lists, like the other programs (Inventor 2025+ stays ideal). The Fixture Builders section adds Solid Edge and its guide. Send them: large files wait in a queue, and a format we cannot read yet is kept and marked "not checkable yet".

## v1.85 — 2026-12-02
- F50 r2 preserves F50a and adds F50b: an XY sketch drawn with history off, then extruded after enabling history. We specify exact geometry and distinguish the absent sketch timeline entry from F50a’s inserted entry. Fusion scripts both variants; FreeCAD reports the history limitation. The PDF awaits rebuilding.
- We extend P17 to r2 with modeled and cosmetic #10-32 UNF rods (d/e), and a cosmetic thread driven by the standalone thread_len = 8 mm user parameter (f). Fusion scripts d/e/f; Inventor scripts e/f and reports its cosmetic-only limitation for d.
- The booklet PDF has not been rebuilt.
- Extend F43 to three linked insertion levels (top → component → subcomponent → part), with rotation and translation on every occurrence and updated analytic placements and bounds. Correct its manual-check text so the portal can load the answer key. The PDF is not rebuilt yet.

## v1.84 — 2026-12-02
- New Fusion-only F50: sketch insertion at Current (a) and history-off sketch creation (b), followed by extrusion. Fusion scripts both; FreeCAD reports the history limitation.
- New P17a/b/c: cosmetic 1/4-20 UNC, modeled standard-table M6x1, and cosmetic M6x1 on a hole wall. We record the selected table and keep table-dependent geometry checks manual, as for F17. Fusion scripts all three; Inventor scripts a/c. Other adapters report precise not-yet reasons.
- The booklet PDF has not been rebuilt.
- Add F43: a three-design Fusion .f3z with two nested external references, each rotated and translated, with analytic placement, volume, face count and bounds. Our Fusion builder supplies P01a; cloud insertion and .f3z export remain manual. The PDF is not rebuilt yet; the updated recipe is in the booklet HTML.

## v1.84 — 2026-12-02
- We add F46a–c: Extrude, Fillet and Hole followed only by a body appearance, physical material or name change. Fusion scripts all three; their analytic geometry is identical. The booklet PDF still needs rebuilding.
- Add Fusion-only F49: split a block at z = 5 mm, then chamfer only the upper half. We keep both solids and record the analytic volume, face counts and bounding boxes. The Fusion builder scripts Split Body before the later chamfer. The PDF is not rebuilt yet.
- We add P20: two separate blocks with a through-all cut, scoped to both bodies or only the second. Analytic volumes, face counts and bounds distinguish the twins. SolidWorks, Inventor, Fusion and Onshape script it; Solid Edge reports its missing multi-model body-scope adapter. The booklet PDF and generated builder distributions still need rebuilding.
- Add P18: a three-instance linear feature pattern of a plate cut made after a separate new-body block exists. We specify both solids, the history order and analytic geometry.
- Script P18 for Inventor, SolidWorks, Fusion, Onshape and FreeCAD; Solid Edge reports the missing earlier-body target mapping, and Alibre and NX retain their precise unsupported-operation reasons.
- We add F42: a split top face with a pocket whose sketch uses the left split face. Analytic volume is 7700 mm³, with twelve final faces. Inventor, Fusion, Solid Edge and Onshape script it; SolidWorks reports the missing documented Split Line adapter.
- The booklet PDF awaits rebuilding.
- We add F44, a synthetic Fusion sheet-metal Face on a 60 × 40 mm rectangle with 2 mm rule thickness: Side One (a) and Side Two (b). Both have analytic volume 4800 mm³ and six faces; their bounding boxes distinguish the material sides. We record both variants as not yet scripted because we have no verified public Face creation and material-side mapping. The PDF still needs rebuilding.
- We add F47a–c: two block components with one Assemble > Constraint feature containing one, two or three constraints. We include exact placement, analytic geometry and manual steps. Fusion coverage is not yet scripted pending verification of the public constraint-feature creation API. The PDF needs rebuilding.

## v1.84 — 2026-12-02
- We add F45a/b: one-sided Extrude from the profile plane To Object, ending on another body’s planar face in the same component or a cylinder’s side face in another component. Exact geometry and analytic expectations accompany both. The Fusion builder scripts both with ToEntityExtentDefinition and a component-context face proxy. The PDF still needs rebuilding.

## v1.84 — 2026-12-02
- We add F48: a full revolve about a sketch line using only one atomic region of two loops sharing an edge segment. The Fusion builder selects by area and centroid, with an explicit uniqueness check. The analytic answer is 12000π mm³, four faces, and bounds (20, −20, 0) to (60, 20, 40). The booklet PDF still needs rebuilding.

## v1.84 — 2026-12-02
- Add F51a–d: Fusion two-sided All extrudes, independent 5°/5° and 5°/10° tapers, New Body and Join with empty participants. The Fusion builder attempts all four and reports a refused Join with its exact error. Final geometry requires manual verification; no finite endpoint is assumed. The PDF is not rebuilt yet.

## v1.83 — 2026-11-25
- D13 to D18 are also marked for Onshape ("Inventor, SolidWorks, FreeCAD, Solid Edge and Onshape only"). The Onshape builder makes them: it builds the part (P03a, P03b, P07a, P08a, P06a, P06b) in a Part Studio, makes the drawing with its four views, section A-A and linear dimensions, sets the title block, and exports the PDF, the DXF and the drawing JSON. The Onshape spec mirror (`builders/spec/recipes/onshape.json`) and the generated files follow. The builder hardening follows (`builders/docs/onshape.md`): a 429 stops the whole run, status polls back off from 1 s to 15 s for at most 180 s, a drawing needs a call reserve of 162 or is not started (a not_scripted row that names the --max-calls it needs), a throttle error names no Onshape id, a failed drawing design deletes its drawing and Part Studio (leftovers of a stopped run are listed in `leftovers.json` and deleted at the next run), a refused request names the fields it sent, and the DRAWING_JSON export is taken once per drawing state. The PDF of this version is rebuilt.

## v1.82 — 2026-11-25
- New drawing companion recipes D10 to D19, in the Drawings table after D09: a standard drawing of one part each, so a drawings converter gets a test file per part. D10 F04a, D11 D04a, D12 D06a, D13 P03a, D14 P03b, D15 P07a, D16 P08a, D17 P06a, D18 P06b, D19 F10a (with a parts list). Each is one A4 landscape ISO sheet in millimetres: a Front base view at 1:1, Right and Top views projected from it, an isometric view at 1:2, a section A-A through the hole or pocket centre when the part has one, 4 to 6 linear dimensions, the title block title "<part> drawing" with designer "Fixture Builder", and a PDF and a DXF of the sheet. D10 and D19 are marked for Fusion, FreeCAD and Solid Edge; D12 for Inventor, FreeCAD and Solid Edge; the others for Inventor, SolidWorks, FreeCAD and Solid Edge.
- The spec mirrors (`builders/spec/recipes`), the schema notes (`builders/spec/schema.md`: the new `iso` view type and the companion rules), the FreeCAD and Solid Edge builders and the generated files follow. The PDF of this version is not rebuilt yet (no Chrome on the machine that made the change).

## v1.81 — 2026-11-24
- Alibre's assembly rows for A11 to A26 follow the Alibre builder 2026.11.24.1 (#389): A19c and A20a to c are now built, so they leave Alibre's skips. A19c is made at its pose with no cone limit stored, A15c is built but its 0 to 180 degree limit is not stored (an Alibre angle limit spans at most 180 degrees on a plane pair); both say "no limit stored" on the card. A20a and A20b are made as rotated copies, A20c as a newly built mirrored part.
- Alibre's skips for A11 to A26 are now A21a to c, A22a/b (no component pattern call in Alibre's API), A23b (every component is its own part file) and A24a/b (no API call moves a Mated child inside a flexible instance). A24 still names Alibre Design in its "only" mark, and its How line now says Alibre skips it.

## v1.80 — 2026-11-24
- New assembly recipes A11 to A26 (44 files), in the Assemblies table after A10: the same part placed twice (A11), nested subassemblies of two and three levels (A12, A13), a rigid joint (A14), the five motions with limits (A15 turn, A16 slide, A17 slide and turn, A18 planar, A19 ball), a mirrored component (A20), linear and circular patterns of a subassembly (A21, A22), a linked part (A23), a flexible subassembly (A24, Inventor, SolidWorks, Solid Edge, Alibre, Onshape and Creo only), suppressed components and mates (A25) and a part configuration switched in the assembly (A26).
- A short placement-language paragraph under the Assemblies intro says how a placement and a turn are written, and that each moving recipe lists its free motion per component. The motion recipes say what may move, not which joint to use: each program's table says how it builds it.
- Each program's tool table gets three rows (same part and nesting, joints, and the mirror, pattern, link, flexible, suppress and configuration group); FreeCAD gets a small assembly table. Steps not yet proven on a real machine say "to verify in the builder run" and are still attempted.
- Machine-readable skips (v1.78 format) for what a program cannot make: Fusion A19c, A24a/b (Fusion's A23 and A26 are not skips: only the Fusion builder's own account cannot upload or use configurations, so those come from volunteers); Inventor A23b; FreeCAD A24a/b; Solid Edge A23b; Alibre A19c, A20a to c, A21a to c, A22a/b, A23b; Onshape A23b; Creo A19c, A23b. A limit a program cannot store (Inventor and FreeCAD A18 limits and A19c cone, Solid Edge A15, A18 and A19c) is a card note, not a skip.
- expect.json gets a top-level `assemblies` key keyed by file id (instances with t and R, bbox, solids, dof and free axes per component, joint, pose, limits, probes, pattern, mirror, external and configuration), explained in its `_note`. No existing entry changed.

## v1.79 — 2026-11-23
- New SolidWorks-only twin S02j (S02 is r7): the Edge Flange keeps its own bend radius 2 and K-factor 0.3 (untick Use default radius; Custom Bend Allowance, type K Factor) while the Sheet-Metal feature keeps radius 1 and K 0.44. Every other program skips it (`skip` marks). It is for cadmpeg, which needs one SolidWorks part whose edge flange carries its own radius and K-factor (DI-93).
- The SolidWorks tool table gets a row for it. Answer key: volume 15342.48 (the folded shape of S02a with the 2 mm inside radius), bbox as S02a; the sheet check reads the flange's values (thickness 2, bend radius 2, K 0.3).

## v1.78 — 2026-11-23
- The booklet's per-program "skip it" lines are now machine-readable: each is wrapped in `<span class="skip" data-app="solidworks" data-ids="S02i">…</span>` (the visible text is unchanged; `data-app` is the portal's app key, `data-ids` the twin ids, comma separated). The portal and the scoreboard grid read them, so a twin a program cannot make is no longer asked for or counted as a missing file. Marked: SolidWorks S02i and S04c.
- Two new Solid Edge skips: S02i (Solid Edge's flange has no bend-transition choice) and S03f (its default bend relief is already round at full width, so it would equal S03a).
- No recipe's steps or expected values changed; only the skip marks and the version.

## v1.77 — 2026-11-23
- Solid Edge is added to the "only" marks of the drawing recipes its Fixture Builder now makes through Draft documents: D01, D02, D03, D05, D08 and D09 (D04 and D06 already had it). D07 keeps its mark.
- Onshape's Fixture Builder makes P01a, P01b, P02a, P02b, P03a, P03b, P04a to P04c, P05a to P05d and P16a. The P recipes carry no "only" marks (an unmarked recipe is for every program, with the tool table), so they stay unmarked and the portal's Onshape flow now lists exactly those files (`portal/src/onshape-files.txt`, generated from the builder's spec).
- No recipe's steps or expected values changed; only the marks and the version. Spec files carry the new marks, the portal tests expect 1.77, and Solid Edge drawings are `.dft` files in the portal.

## v1.76 — 2026-11-23
- "Only" marks now name the programs whose Fixture Builder makes the recipe and reads it back (results ok, never not scripted). Solid Edge is added to D04, D06, S08, S11, S12, S14 and S15, and to the Fusion recipes whose parts its drawing builds use (F01, F04, F10). FreeCAD is added to D05, D07, S11, S12, S14 and S15, and Fusion to S15. Other F recipes that had no mark now say "Fusion only", which is what they already meant, so adding the F recipes to Solid Edge's column does not list them as missing.
- No recipe's steps or expected values changed; only the marks and the version. Spec files carry the new marks, the portal test expects 1.76.

## v1.75 — 2026-11-23
- The Fusion drawing recipes D01, D02, D03, D08 and D09 now say "Fusion and FreeCAD only". The FreeCAD Fixture Builder makes all of them through TechDraw (views, dimension values, notes, the parts list and the update after a part edit were read back), so its results count on the scoreboard. D05 and D07 keep their marks. The portal's Fusion flow is unchanged.
- Builder spec only, booklet text unchanged: the hem's edge point in the S04 spec (and the Inventor and FreeCAD builders generated from it) is the flange's free edge at z = 20, not 22. The flange height is measured from the base's far face, as in S02a's expected values. Generated builder files regenerated.

## v1.74 — 2026-11-22
- "Only" marks now follow what the Fixture Builders make. S08 and S09 (contour flanges) say "Inventor and FreeCAD only", D04 (the L bracket) "Inventor, SolidWorks, FreeCAD and Fusion only", and D06 (the plate with a sloped corner) "Inventor, FreeCAD and Fusion only". The D05 and D07 drawings keep their marks. The portal's Fusion flow now asks for D04a and D06a too (after D03, tracked by file ID so nobody's done files move), and the Fusion table has a row for them.
- SolidWorks wording: W01 checks the helix start as the circle's angle 0 point in the program's own Top plane coordinates, not always (10, 0, 0); SolidWorks 2026 starts it at (0, 0, 10) because its Top plane is XZ. W01 is r2.

## v1.73 — 2026-11-22
- The common recipes now have tool tables for more programs. Fusion and Onshape each get "The common recipes" table for the P, S, A, X, and E recipes (not the ones marked Inventor only), besides their own F and O recipes. Solid Edge's table now covers the X and E recipes too, so it makes P, S, A, X, and E. No recipe changes.

## v1.72 — 2026-11-22
- New SolidWorks-only recipe W01: a Ø2 tube swept along a helix (a to e), a spiral (f), a tapered helix (g), and a variable-pitch helix (h), under a new Curves heading in the SolidWorks section. The Ø2 circle goes on a plane perpendicular to the curve at its start point. SolidCraft can't take f, g, and h directly yet, and the recipe says so. Expected values are worked out from the curve lengths; g and h are checked by hand.

## v1.71 — 2026-11-21
- Fusion wording, same file: F30a's second Move/Copy of Owner B says the pivot is still turned 180°, so X and Y run the other way: enter X -110, Y -130, Z 170, and Inspect → Measure then reads Owner B's corner at (100, 130, 170) and Owner A's at (10, 0, 0). A volunteer found that Fusion keeps the turned pivot, so the old X 110, Y 130 put the corner at (-120, -130, 170). F30 is r2.

## v1.70 — 2026-11-20
- Guided twins now copy and open the copy before editing, then save, in every app.
- The booklet and every additional-release guided screen require fresh files and twins from that release’s own base.
- P05 uses app-neutral unequal-distance chamfer wording; Creo maps D x D and D1 x D2. P05 is r5.
- Creo hole placement names RIGHT and TOP references with zero offsets instead of a sketch point.
- Creo instructions say to check and flip the extrude/thickness arrow toward +Z.
- The booklet, the builder guides and the agent guide ask volunteers to use a licensed copy.
- SolidWorks wording: a twin that changes a sheet-metal default (S01b thickness 2.5) changes it on the Sheet-Metal feature, not as an override in Base Flange; and where S02h's bend relief depth is (Edge Flange, Custom Relief Type, Use relief ratio off).

## v1.69 — 2026-11-20
- Added Fixture Builders as a scripted option for Inventor, SolidWorks, and Fusion, with one-page run guides and instructions for volunteers’ AI agents.
- Fusion wording: F17e's thread on the hole uses Class 6H, an internal class (6g is external, and Fusion doesn't offer it on a hole). F17 is r2.

## v1.68 — 2026-11-20
- Licence wording, same recipes: files you send stay private, and are CC0 1.0 only if you tick the public dedication (the booklet's dedication line is now marked optional). The booklet itself stays CC BY 4.0.

## v1.67 — 2026-11-20
- SolidWorks wording, same geometry: P03b's counterbore says to tick Show custom sizing (Ø5 through, counterbore Ø9, depth 3), since a standard M5 counterbore makes the through hole 5.5. P03 is r4.

## v1.66 — 2026-11-20
- SolidWorks wording, same geometry: the Hole Wizard row names Type "Drill sizes" (Standard any metric). Dowel Holes is another Type under the same Hole type, not a separate hole type as the row implied. P03 is r3.

## v1.65 — 2026-11-20
- Same geometry. The check that an XZ sketch points up (+Z), repeated as a warning sentence in nine places, is now one rule under How to make them, plus a short "XZ: z up?" mark at the step in each recipe that sketches on XZ: P02 r5, X11 r2, X13 r2, S08 r2, F06 r4, F15 r2, F39 r2. A volunteer pointed out that the repeated sentence read as boilerplate and got skipped where it mattered.

## v1.64 — 2026-11-20
- Same geometry: S04 states the hem's Length 8, which the expected volumes always assumed (SolidWorks starts at 10). The SolidWorks row names the hem types (Open with Gap Distance 1, b 1.5; d Tear Drop; e Rolled) and says to skip S04c, since SolidWorks has no Double hem. S04 is r3.

## v1.63 — 2026-11-20
- The booklet is now licensed CC BY 4.0 (credit: "Dutchman CAD fixture recipes, dutchmancad.xyz, CC BY 4.0"), stated on its first and last page, in the portal footer, and in LICENSE-booklet.md. Files volunteers send stay CC0 1.0. Same recipes.

## v1.62 — 2026-11-20
- Public CAM recipe data (/cam-recipes.json) and a plain-text agent guide (/agents.txt) describe every M recipe and the shared file naming rule, now also in the CAM introduction; M11's posted program is named M11a__fanuc.nc.
- Private bulk ZIP uploads return a receipt for every file and one batch notice. NC programs are optional for every CAM file, and shared post processors are kept with the batch.

## v1.61 — 2026-11-20
- SolidWorks wording, same geometry: S03f's round bend relief ("the Bend tab" in other programs) is named, the Edge Flange's Custom Relief Type, Obround, sizes as they come, with the Corner Relief feature untouched. S03 is r7.

## v1.60 — 2026-11-20
- SolidWorks wording, same geometry: the S03 corner gap is named, the Edge Flange's Gap distance (Flange Parameters, shown once two edges that meet are picked; Corners → Closed Corner also has it), 0.5, and 0.8 for S03e. S03 is r6.

## v1.59 — 2026-11-20
- SolidWorks wording, same geometry: the S03 corner relief is its own Corner Relief feature (Sheet Metal → Corners, 2 Bend Corner: a Circular, b Rectangular, c Tear, size 4, d 5), not a setting inside the Edge Flange, which has none for a corner where two walls meet. S03 is r5.

## v1.58 — 2026-11-20
- SolidWorks wording, same geometry: A08 and A09 each have their own steps (A09 is Save As A09a with a Display State View1 hiding P02a, not "Save As A08a"), the row says Display State, and the assemblies introduction no longer tells SolidWorks users that "Inventor grounds the first part".

## v1.57 — 2026-11-20
- CAM: every operation step names Spindle Speed 10000 rpm beside its feed (it was only in the section introduction, and Fusion's default is 5000).
- New M01 twins d, e, and f put the WCS origin at three more stock corners (top back-right, bottom front-left, top front-right), with each corner's coordinates.

## v1.56 — 2026-11-19
- SolidWorks wording only, same geometry: the Hole command row now says P03a, P07, P08, and D04 use the Hole Wizard with Hole type "Hole" (not Dowel), with the diameter and end condition the recipe gives (P03a: Ø5, Through All); only P03b uses Counterbore (Ø9, depth 3).
- Revisions bumped (wording): P03 r2.

## v1.55 — 2026-11-19
- Links only: the portal and reference drawings are at portal.dutchmancad.xyz, and progress pages at progress.dutchmancad.xyz. Old fixtures.dutchmancad.xyz links keep working.

## v1.54 — 2026-11-19
- SolidWorks wording only, same geometry: P02 says how to make a Z axis and to write which quarter P02b removes; P04d and e are made by deleting the fillet and adding a Variable Size fillet; P05d swaps the two distances because there is no Flip, and the chamfer type is named; P14 allows a volume up to about 299.5; S01 says where to set thickness, K-factor, and bend radius, and that round relief 4 and gap 0.5 are not available; S02e gets a picture map and S02i is skipped; A06 says which side a and b are; A07 and A08 start with Save As, and A08 says how to make the configuration.
- Revisions bumped (wording): P02 r4, P04 r5, P05 r4, P14 r2, S01 r2, S02 r6, A06 r2, A07 r2, A08 r2.

## v1.53 — 2026-11-19
- New CAM section, Fusion Manufacture only, high priority: M01 to M11. Two small parts (the CAM plate and the CAM dome) with a setup (stock box and WCS), a three-tool library exported as a .tools file, and one recipe per operation family with exact values: Face, 2D Adaptive Clearing, 2D Pocket, 2D Contour, Drilling, 3D Adaptive Clearing, Parallel, Scallop, two setups, and an NC Program with a post processor chosen. Each has a twin that changes one value.

- The portal tracks CAM recipes in Fusion, accepts required tool libraries and optional NC exports, compares known part geometry, and records setups, tools, and operations for hand checking.

## v1.52 — 2026-11-17
- New Onshape section with its own recipes, O01 to O09: a sketch, extrudes, extents, revolves, fillets and chamfers, holes, variables, a shell with a loft, and a small bracket, each made as its own document with one Part Studio. A note says how to send each one as an .onshape-bundle made by Dutchman.

## v1.51 — 2026-11-17
- F17 says Fusion makes the cylinder about Ø9.85 once the cosmetic thread is on, even with Modeled unticked, and the check now expects that size for F17a and F17d; the twins whose size depends on the thread (c, e, f, and g) are compared by hand.

## v1.50 — 2026-11-15
- S09 says what to do when Inventor can't create the Contour Flange: try the material on the other side once, then save it with the failed feature and say so on the card.

## v1.49 — 2026-11-14
- S08 and S09 say up front to use the Contour Flange command, not Flange, and describe the finished part; new Fig. 7 shows S09 from the end, with the wrong plain-wall result beside it.
- S09 (r2) starts on the edge at y = 0 with the lip folded back over the plate, the version that builds in Inventor; the start at y = 60 failed there.
- S12 says the rectangle is drawn on the flat sheet from S11a, which runs to about y = 80, so it straddles the bend line, and describes the result: a 20 wide notch through the bent corner.

## v1.48 — 2026-11-14
- F36b is written as steps from a: delete the Fillet feature, then add the R2 top fillet, and then the R3 vertical fillet.

## v1.47 — 2026-11-14
- F36b says plainly that its shape matches a on purpose and only the timeline differs (two Fillet features instead of one).

## v1.46 — 2026-11-13
- Clearer wording, same geometry: F03a gives its radius as 2 mm; F10 asks for both components in one design; F14b and F14d say what to do when the box or cylinder won't snap to the sketch point; and F30 makes Owner B beside Owner A under the root, says to unground the owners if they won't move, and says what to do when Fusion has no Capture Position.

## v1.45 — 2026-11-13
- New, Fusion only, high priority: F38, two flanges at different angles; F39, a flange from an open sketch; F40, a hem; F41, a flat pattern exported as a DXF; D08, an assembly drawing with a parts list and balloons; and D09, a drawing updated after its part changed.
- New twins: F07c (K-factor 0.3), F08d (flange angle 60°), F08e to F08h (bend and corner relief shapes), and D03c (a centerline in the section view).

## v1.44 — 2026-11-09
- New, Inventor only, high priority: X15, a fillet on a corner edge that an earlier chamfer has cut short, with b the same fillet without the chamfer.

## v1.43 — 2026-11-09
- New, Inventor only, high priority: X12, a rectangular pattern of a hole, with b and c flipping one direction each; X13, a revolve of 270°, with b in the other direction; X14, a mirror of a boss and its fillet, with b mirroring the boss alone; S14, a flange mirrored across a work plane; and S15, a corner round on two corners, with b cutting one of them away afterwards.

## v1.42 — 2026-11-08
- F37, new twins: d, a later fillet in A that changes the face the cylinder starts on; e, a second copy of A, with the start left on the first; f, the start moved to the second copy's top face; and g, a Combine (Join) in B whose tool body is A's box.

## v1.41 — 2026-11-08
- New, Fusion only, high priority: F37, two components where B's cylinder is extruded From Object on a face of A's box. b starts it on A's bottom face instead, and c on B's own plate.

## v1.40 — 2026-11-08
- New, Inventor only, high priority: X11, a D shape with a square post extruded To its curved face. b ends the same post on the D's flat face instead.

## v1.39 — 2026-11-08
- Inventor sheet metal, new twin: S02i, the S02a flange with only its bend transition changed (Arc, or Straight Line if Arc is already set).

## v1.38 — 2026-11-05
- New, Fusion only, high priority: F32, a box with flanges extruded from its bottom face, then R4 corners and a chamfered top; F33, a plate and two walls from one sketch with split strips; F34, an X-braced window cut through all, symmetric; F35, four countersunk holes with a 118° drill point; and F36, one fillet with two radius groups meeting at a corner.

## v1.37 — 2026-11-05
- New, Inventor only: X10, a coil around the Y axis. Twins flip its direction and its rotation, use each other Coil Size type (Revolution and Height, Pitch and Height, and Spiral), and tilt the axis to a known direction.

## v1.36 — 2026-11-03
- New, Fusion only: F30, an inserted L-shaped part below two components, one of them turned and moved. b moves the other component by a known amount. Send each as an `.f3z`.

## v1.35 — 2026-10-30
- New, Fusion only: F29, two overlapping circles in one sketch (Ø40 at the origin and Ø12 at (0, −20)), with one region extruded 10: a the part of A outside B, b the lens, c the part of B outside A, and d all of A.

## v1.34 — 2026-10-29
- New, Fusion only: F27, the F03a fillet (R2 on the same vertical edge) with Curvature (G2) continuity: a with Tangency Weight 0.5, b with 1.5, and c with the default weight.

## v1.33 — 2026-10-29
- New, Fusion only: F26, a sketch in each of three places: the root, a component Bracket (a 40 × 20 × 5 block), and a component Pin (a cylinder Ø6 × 15). Each component's block comes from its own sketch.

## v1.32 — 2026-10-29
- P05: four new twins that show which face a chamfer measures from. c: two distances, 1 and 2, as Inventor places them; d: the same, flipped. e: distance 2 and angle 30°, as it comes; f: the same, flipped. Each card says which face got the 2.
- F03: new twins, c: a variable-radius fillet on the same vertical edge, R1 at its bottom end (z = 0) and R3 at its top end (z = 10); d: the same fillet flipped, R3 at the bottom and R1 at the top.
- P04: the same variable-radius fillet in Inventor, as d; e: the same fillet flipped, R3 at the bottom and R1 at the top.
- New, Fusion only: F25, the same four chamfers in Fusion, on the same edge of F01a: a and b two distances (1 and 2), as it comes and flipped; c and d distance 2 and angle 30°, as it comes and flipped.

## v1.31 — 2026-10-28
- Solid Edge and Alibre Design: make the part, sheet-metal, and assembly recipes in either, with a table of the matching tools. Solid Edge sets are per year (2019 to 2026, `.par`, `.psm`, and `.asm`, in ordered modeling); Alibre Design sets are per release (23 to 28, `.AD_PRT`, `.AD_SMP`, and `.AD_ASM`). Alibre Design omits A09. Both are checked by hand.

## v1.30 — 2026-10-28
- New: a FreeCAD section (N series), made by us in FreeCAD 0.21.2, 1.0.2, and 1.1.4 from the scripting API, so there is nothing to send. N01 to N09: sketch curves (ellipse, arc of ellipse, open and periodic B-splines, hyperbola and parabola arcs, a curve mixed with lines, circle, circular segment). N10 to N18: an expression-driven pad, a spreadsheet alias, a Body in a Part container, a group of two Bodies, a link to a Body, two Parts in one document, Mirrored, MultiTransform, and a hidden SubShapeBinder. N30 to N40: every Sketcher constraint type, with twins that flip one sign or direction.

## v1.29 — 2026-10-28
- New for Fusion, high priority: F28, two components without joints, the second holding two bodies. The twins hide the second component, and hide one body inside it while the component stays shown.
- Drawings: the PDF is optional everywhere. Send each drawing with a DXF of each sheet (or one .zip of them); a PDF is still welcome.
- NX: make the part, sheet-metal, and assembly recipes in NX, any release from NX 12 to NX 2506, with a table of the matching NX tools. Each release is its own set. Save parts and assemblies as `.prt`. A09 is omitted because it has no plain equivalent.

## v1.28 — 2026-10-28
- New for Inventor, high priority: E03, Split on a 100 × 60 × 10 block at x = 30. a splits the solid into two bodies; the twins trim away the +X side, trim away the −X side, split only the top face, and split with a surface instead of the work plane.

## v1.27 — 2026-10-28
- S03f: the two-edge flange with only the Bend tab's relief shape set to round.

## v1.26 — 2026-10-28
- New for Inventor, high priority: D06, a plate with a sloped corner and a hole, and D07, its drawing on two sheets (A4 portrait and Letter landscape), each with a base view and two projected views at 1:1, 1:2, and 2:1, labels on, plus linear, aligned, radial, and angular dimensions. Send the drawing with a PDF and a DXF of each sheet (or one .zip), and note the dimension values.
- Inventor sheet metal, new twins: S02h (bend relief depth 1), S04c to S04g (double, teardrop, and rolled hems; the hem folded toward +Y; a hem 12 long), and S06c and S06d (the relief width alone, the round shape alone).

## v1.25 — 2026-10-27
- D05, the Inventor and SolidWorks drawing: send its sheet as a DXF too, beside the PDF. Every drawing's DXF: scale 1:1, millimetres, text kept as text (not exploded), AutoCAD 2000 or 2018 DXF.
- Your own files: send a drawing with the part or assembly it shows and a DXF of each sheet (or one .zip); a PDF is optional.

## v1.24 — 2026-10-27
- New: Drawings. Fusion, high priority: D01, a drawing of F01a with one Front view and twins for projected views, an isometric view, an A3 sheet, a detail view, dimensions, a note, and a filled title block; D02, a second sheet; D03, a section view through F04a's hole, with a twin that dimensions it. Send each as a Fusion Archive (`.f3z`) with its sheets as a PDF and a DXF.
- Inventor and SolidWorks: D04, a small L-shaped bracket, and D05, its drawing with two projected views and four dimensions, saved beside the bracket (`.idw` or `.slddrw`) with a PDF of the sheet.

## v1.23 — 2026-10-24
- CATIA: a tool table for the part, sheet-metal, and assembly recipes, saved as `.CATPart` and `.CATProduct`. Export CATIA V5 files from 3DEXPERIENCE and choose the target V5 release in the portal; each release from V5-6R2012 through V5-6R2026 is its own set, checked by hand. P14, A08, and A09 are omitted because they have no plain equivalent.

## v1.20 — 2026-10-23
- Creo: make the part, sheet-metal, and assembly recipes in Creo, any release, with a table of the matching Creo tools. Each release is its own set. Save as `.prt` and `.asm`; Creo's numbered saves (`p01a.prt.3`) are fine.

## v1.19 — 2026-10-22
- X07: Center Point Rectangle already adds both diagonals as construction lines. Keep them as they come; b turns the one from (−10, −15) to (10, 15) back into a normal line.

## v1.18 — 2026-10-22
- Sheet Metal Defaults: the relief size 4 is the corner relief. Leave the bend relief (shape, width, and depth) as it comes.

## v1.17 — 2026-10-22
- F04, now high priority: three new twins for the Hole's extent. c: a blind hole 6 deep with a flat bottom, d: a hole To the bottom face, and e: the blind hole with Fusion's 118° drill tip.

## v1.16 — 2026-10-22
- New, high priority: S13, holes in a sheet-metal face: a Hole, a Rectangular Pattern of it, a Mirror of both, and the Flat Pattern.
- S02: two new twins, flanges that cover only part of the edge (f: Width Extents Width, g: Width Extents Offset).
- S07: a new twin, c: Corner Round on all four corners.

## v1.15 — 2026-10-22
- New section, Fusion only: Feature history, one feature per file. F15 Revolve (one side, two sides, symmetric, about a sketch line, a solid profile, and To an object), F16 construction planes (offset from a plane and from a face, at an angle, midplane, tangent, through three points, and along a path), F17 Thread (cosmetic, modeled, partial length, left hand, internal, offset, and fine pitch), F18 Joint Origin (on a face, on a sketch point, with offset and angle, two at once, and between two faces), F19 Base Feature, F20 Extrude (two sides, To an object, taper, and thin), F21 Emboss (emboss, deboss, and text), F22 Align and Move, F23 a pattern of faces, and F24 a pattern of bodies. F15–F22 are high priority.
- Leave every option a recipe doesn't name as Fusion shows it, and write any you had to change on the card.

## v1.14 — 2026-10-21
- New section, Inventor only: Feature history. X01–X09 show which regions of a sketch an extrude takes: two profiles in one extrude, a profile with an island, overlapping regions, a profile closed by a projected edge, a shared sketch, arc, construction, sketch-fillet, and spline profiles. E01 covers the extents (symmetric, asymmetric, To, Between, and taper), and E02 the operations (New Solid, Join, Cut, Intersect, and Through All). X01–X03, X06, and E01 are high priority.
- Sheet metal, Inventor only: S08 Contour Flange as the first feature (high priority), S09 Contour Flange on an edge, S10 Bend between two faces, S11 Unfold and Refold (high priority), and S12 a cut across a bend made while flat.
- The portal shows the values each file is checked against before you save it, including the flat-pattern size for S05 and S11a.
- If you also have Inventor 2022 or older, make P01a there too.

## v1.13 — 2026-10-21
- Each recipe that has changed shows its own revision under its ID (r2, r3), and a note explains it. A change to one recipe no longer makes files from the others look out of date. No recipe changed.

## v1.12 — 2026-10-21
- F13 rewritten so the two hands can't be mixed up: F13a is the right-hand coil (looking down from above, the wire turns counter-clockwise as it climbs, like a standard screw), F13b the left-hand one. Each names Fusion's rotation checkbox (as it comes for a, ticked for b), and a new Fig. 6 shows both.

## v1.11 — 2026-10-21
- F10h, high priority: F10a's rigid joint with Offset Z 5 mm and Angle 30°, to show the order Fusion applies a fixed joint's offset and angle.
- F13: says plainly that the wire is 2 mm thick (Section Size 2). Fusion's default section is thicker than the pitch, so the turns collide.

## v1.10 — 2026-10-21
- New, high priority: F14, Fusion's Box and Cylinder primitives: a box at the origin, the same box on a sketch point at (5, −7), the same box on XZ, and a cylinder centred at (5, −7, 3). Each says the extents it should span. b–d are new designs, not edits of a.

## v1.9 — 2026-10-21
- New, high priority: F13, a right-hand coil and its left-hand twin (Fusion Coil), with every value given, so the two hands can be told apart.
- F10, high priority: two new twins. F10f drives the slider of F10c 5 mm up, and F10g turns the revolute of F10b 90° (Drive Joints, position not captured), to show where Fusion keeps a moved joint.

## v1.8 — 2026-10-21
- New, high priority: F12, Fusion joint types and limits. Twelve files from F10a, each changing only the joint's motion (revolute, slider, cylindrical, pin-slot, planar, ball) or its limits. Export .f3z, and .f3d if you can.

## v1.7 — 2026-10-20
- P12 / F02 / SolidWorks: the user parameter is now `plate_w` (some apps reject `W`, the unit symbol for watts). Same values: 20, b: 25, extrude `plate_w/2`. Files already made with another name are fine; note the name on the card.

## v1.6 — 2026-10-20
- Pictures: our own simple drawings for the block orientation (Fig. 1), the ring above XY (Fig. 2), the flange height datum (Fig. 3), the bend position (Fig. 4) and the S03 corner (Fig. 5); recipes point to them.
- S02d/e: say in plain words what the height datum and bend position change; note the option for both.
- Sheet metal: set bend radius 1 in every S file (a new rule may default it to the thickness); S03 states it.
- F01: the 30 runs along Y. F03: the fillet edge is the vertical corner edge. F08c starts from a. P09b: the 6 is along X.

## v1.5 — 2026-10-20
- P02 / F06: the ring sits above the XY plane (z 0 to 40); the XZ sketch's vertical can point to −Z, so check before revolving.
- P09: the How line now names the XZ plane, matching the recipe.

## v1.4 — 2026-10-20
- New SolidWorks section: the P, S, and A recipes with the SolidWorks tool for each step, saved as .sldprt / .sldasm. Any SolidWorks year; note which on the card.

## v1.3 — 2026-10-20
- Twins: every twin starts from **a** (open a, change one thing, Save As); not a chain a→b→c. Chained sets already made are still useful; note them on the card.
- New rule card: fully constrain sketches, including the points holes and features sit on.
- S02d: change only Height Extents → Measurement, keep height 20 and 90°; note which option.

## v1.2 — 2026-10-19
- Every edge, face, and position is named by coordinates (block x −10…10, y −15…15, z 0…10; sheet x 0…100, y 0…60), so every volunteer picks the same geometry.
- P09 mirror plane corrected to XZ to match the +Y boss.

## v1.1 — 2026-10-19
- Every recipe now names the exact tool and steps ("How:"); the method is recorded in the history, so it matters as much as the result.
- New rule card: use the named tool, note any deviation on the card.

## v1.0 — 2026-10-19
- First version: 16 Inventor part recipes, 7 sheet-metal, 10 assembly, 11 Fusion; sending card with CC0 dedication.
