# STEP patch diagnosis

The Dutchman route reproduces eight imported bodies in SolidCraft 0.61.0. Seven bodies are closed. Defect ownership remains undetermined. No codec change is justified by these checks.

The private input and all derived CAD files stayed on aurora. Returned data contains counts, structure, entity identifiers, and diagnostic text. Dutchman reports version 0.5.2. Its convert help lists no option to retain STEP. The saved `.sc` contains a STEP blob. `cadmpeg inspect extract` extracts that member by its exact name.

| Route | Imported faces per body | Closed bodies |
| --- | --- | ---: |
| Installed cadmpeg, previous pass | 102, 1, 24 | 1 of 3 |
| Dutchman fast preset, saved design | 9, 9, 9, 209, 102, 566, 9, 36 | 7 of 8 |
| Dutchman embedded STEP, direct import | 9, 9, 9, 209, 102, 566, 9, 36 | 7 of 8 |
| Dutchman STEP with surface-curve pcurve associations removed | 9, 9, 9, 209, 102, 566, 9, 36 | 7 of 8 |

The embedded STEP has seven manifold solids. Their shell face counts are 9, 566, 9, 9, 9, 213, and 36. A further imported body has 102 faces. The open body comes from solid #54598, shell #54597, with 213 source faces. Isolating each solid removes warning truncation from other solids. SolidCraft reports:

> solid #54598: imported as surfaces: pcurves failed on 4 of 213 faces (face #43040, face #43167, face #43254, face #43403)

Each of these four faces also fails as a separate surface model. The diagnostic reports an edge off the face surface. Each surface has degrees (3, 2), two endpoint knots in each direction, u multiplicities (4, 4), and v multiplicities (3, 3). Their u domains are non-unit intervals; their v domains are (0, 1). Other rational faces in the same shell import as separate one-face surface models. This establishes the four dropped faces. It does not establish whether their carriers or boundaries are invalid, or whether SolidCraft constructs incorrect pcurves.

Removing the STEP surface-curve pcurve associations preserves the failure and body counts. A synthetic planar rational patch with degrees (3, 2), endpoint multiplicities (4, 4) and (3, 3), and matching line boundaries imports as one face with both a unit u domain and u domain (2, 4). Neither variant has an import warning. Non-unit knots alone do not reproduce the failure. The generator and probe scripts remain under `.lane/`; they are diagnostic controls, not a failing regression test.

## Orientation checks

The previous cadmpeg STEP import reports 204 edges against same_sense, 85 faces with loop orientation against same_sense, an inward shell, and an open revolved face #3805 with one bound. The Dutchman STEP follows a different structure: 2,154 edge curves have same_sense true; advanced faces have 430 false and 523 true flags; face bounds have 96 false and 940 true flags. The displayed per-solid warnings do not report the earlier orientation counts. Some per-solid warning lists still truncate messages, so absence from these lists does not exclude orientation defects.

In `crates/cadmpeg-codec-step/src/export.rs`, `emit_edge_segments` writes EDGE_CURVE.same_sense as true. `emit_loop` takes oriented-edge orientation from coedge sense. `emit_face` combines IR face sense, shell reversal, and surface-normal mapping for ADVANCED_FACE.same_sense. Bound orientation is false for a reversed face use and true otherwise. `emit_shell` passes shell reversal to faces. Region export leaves the outer shell unreversed and reverses closed void-shell faces before writing a false ORIENTED_CLOSED_SHELL use. Source inspection alone does not establish whether the prior warnings originate in the writer or the decoded IR.

## Runs

All remote jobs used buildq and the private input dependency. Each submitted job reached an exit result before this pass ended.

- Dutchman conversion, saved-design evaluation, direct STEP evaluation, per-solid isolation, rational-face isolation, and pcurve-removal control completed with exit 0.
- The synthetic domain control completed with exit 0; both variants imported one open face.
- Initial transport probes failed because ignored `.lane` files do not transfer, because remote jobs have separate output directories, or because aurora lacks `rg`. Subsequent jobs passed scripts in command arguments and kept each conversion and inspection in one job.
- One synthetic probe was cancelled before execution with exit 130; its replacement completed with exit 0.
- The previous pass's build job `1797026834.634737-a6b4e52d` ended with exit 2: buildq refused to copy programs from xps because its glibc version exceeds the client's version. It did not provide a runnable lane binary.
- No Rust test ran. No before/after codec measurement exists because no codec change was made.

## Third-pass checks

The current brief supplies the carrier-versus-boundary criteria. The missing-criteria blocker from the preceding pass is resolved.

An aurora conversion completed with exit 0. Its text log contains `step/geometry.procedural-reduced-to-carrier`. The matching line supplies no entity identifier. The log search found no `step/geometry.carrier-not-written` code. This establishes a carrier reduction in the conversion, but does not associate that reduction with any of the four dropped faces. It does not establish boundary error.

The installed cadmpeg reports version 0.6.1. Its source dump contains 8 model bodies, 134 model faces, 278 model edges, and 278 model curves. The prior Dutchman STEP contains 953 faces. The installed decoder's dump therefore does not establish the source-to-STEP face correspondence. The expected release and debug executable paths in the aurora main checkout contained no executable.

A lane build with `sldprt,step` features reached exit 2 on xps because buildq refused binary transport across the library-version mismatch. A replacement with `--avoid xps` reached exit 130 without execution after a 45-minute wait returned 124. Its wait log lists aurora memory limits, occupied slots, and worker eligibility constraints. Neither build supplied a usable lane binary.

The remote help and installed-decoder probes completed with exit 0. One detached conversion probe reached exit 130 without execution. A foreground conversion probe reached exit 127 on gd90-1. Requiring `dutchman,solidcraft-cli` routed the replacement to aurora; conversion and loss-code inspection completed with exit 0. A final aurora executable-path and loss-identifier probe also completed with exit 0. All submitted jobs have terminal results. No Rust test ran.

## Outstanding work

1. Blocked: map each dropped STEP face to a source surface with a matching decoder. The installed decoder returns a different face set; the lane build produced no runnable binary.
2. Blocked: establish whether each written surface is approximate, sample each boundary curve, compute its maximum surface distance, and establish the import tolerance. The reduction loss alone does not supply this evidence.
3. Blocked: select and implement a writer correction and a synthetic regression test after the boundary measurement establishes ownership. No codec change is proposed from the current evidence.
4. Blocked: obtain before/after open-body and dropped-face counts after a correction. The baseline remains 1 open body of 8 and 4 dropped faces.
5. Conditional: produce a synthetic SolidCraft reproducer if exact surfaces and in-tolerance boundaries establish importer ownership. Neither condition has been established. No reproducer has been written.

## Fourth-pass checks

No codec code changed. Building and running the pinned decoder in one aurora job completed with exit 0. This resolves the executable-transport blocker. A second combined decode, STEP export, and import job completed with exit 0 and returned a counts-only structure summary.

The pinned source contains 8 bodies, 953 faces, 953 surfaces, 2,154 edges, 2,154 curves, 1,036 loops, and 4,308 coedges. The geometry arena contains zero procedural-surface records and 539 procedural-curve records. Zero procedural-surface records does not establish the surface kinds held by the surface geometry union.

The import has 8 bodies; 7 are closed. Face counts are 9, 9, 9, 209, 102, 566, 9, and 36. The open body has 209 faces. This reproduces the previous baseline. All four target STEP face records exist and reference separate surface records. The conversion log search returned zero matching reduction-code strings; the job did not request a structured report, so this does not establish that export losses are absent.

The source-kind probe failed twice: first because remote scratch artifacts do not persist between jobs, then because a text search for a spline kind returned no match. Neither failure measures surface accuracy. The corrected probe was cancelled while queued at the owner's stop request. All submitted jobs have terminal results.

Source-face mapping, boundary distances, import tolerance, the conditional writer correction and synthetic test, before/after counts, and the conditional importer reproducer remain incomplete. No Rust test ran. Next: run one job that builds, decodes, exports with a structured report, and analyzes its own outputs. Enumerate the serialized surface geometry union kinds before selecting rational surfaces. Match the four written surfaces to source surfaces by their control nets and topology; return only identifiers, kinds, count summaries, and maximum boundary distances. Keep all derived geometry on the worker. Select a correction only after those measurements establish ownership.

## Fifth-pass finding

The STEP NURBS writer emits the IR pole grid, weights, degrees, and compressed knot vectors directly. This path does not fit a replacement surface. A solved NURBS in the IR can already contain a decoder approximation. A carrier-reduction loss alone does not identify the stage that introduced a boundary error.

Surface correspondence requires comparison of pole order, weights, knots, placement, and face topology. A match of sorted pole positions identifies a candidate source surface; it does not prove surface equality. A sampled nearest-surface estimate gives an upper bound on the distance unless the minimizer has a global error bound. These checks must precede a correction to the writer.

The fifth-pass diagnostic job reached exit 0. Its counts-only output and measurement limits are recorded in `.lane/REPORT.md`. No codec change or regression test was made. Defect ownership remains unresolved.
