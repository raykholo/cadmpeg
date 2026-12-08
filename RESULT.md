# Lane result

## PR 1: BC-04 — https://github.com/cadmpeg/cadmpeg/pull/3066 (draft)

Branch `raykholo:sldprt-bc04-duplicate-topology`, commit 8ccb9b657f.

Proved / done:
- `sldprt.md` §4 states the duplicate-identity rule for FACE, LOOP, FIN, VERTEX, POINT (partition current; equal frames in one section are one record; different frames leave the index unresolved) with the loss per family.
- Fixed a silent drop: a FACE with conflicting complete frames was withheld with no loss. It now reports `topology.face-record-ambiguous` (new `SldprtLossCode::TopologyFaceRecordAmbiguous`).
- Synthetic CC0 tests: decode-level (conflict → 1 loss, no face; identical repeat → no loss; deltas under partition → no loss) and table-level count test.
- Local checks pass: cargo fmt, check-source-policy, check-codec-facade, check-doc-anchors, preflight (0 FAIL; loss-codes PASS).

Left:
- Rust tests and goldens NOT run: buildq refuses worktrees outside ~/Documents/GitHub, and fork CI shows `action_required` (needs maintainer approval, which we must not give).
- BC-04 narrowed to EDGE: the decoder keeps the last-offset EDGE record with no loss; a decision on that rule is still open.

## PR 2: GC-02 — https://github.com/cadmpeg/cadmpeg/pull/3069 (draft)

Branch `raykholo:sldprt-gc02-missing-intersection-witness`, commit baac14ebd1.

Proved / done:
- An INTERSECTION composite with an absent terminator record now decodes: the chart endpoint (on both supports, within `chordal_error`) stands for the exact end, with new loss `geometry.intersection-terminator-absent` naming the curve. Before, the edge lost its curve with no loss.
- Absent terminators do not pick a chart stride (tie stays unresolved).
- `sldprt.md` §7.3 states the rule; GC-02 Known/Need updated. GC-02 stays open (authoritative storage location still unknown).
- 4 synthetic CC0 tests in `brep/intersection.rs`. Local checks: fmt, source-policy, doc-anchors, preflight 0 FAIL.

Left:
- Rust tests/goldens not run (same buildq/CI limits as PR 1). A corpus file with an absent terminator would change its golden.

## PR 3: GC-09 — https://github.com/cadmpeg/cadmpeg/pull/3070 (draft)

Branch `raykholo:sldprt-gc09-surface-carrier-conflict`, commit fe1edc1f6f.

Proved / done:
- Two different analytic/B-surface readings of one index in one stream no longer let the later one win silently: the index has no typed surface (spec §7 rule) and `geometry.surface-carrier-ambiguous` names it. Equal readings are one surface; partition beats deltas.
- Spec §7 and GC-09 Known updated. GC-09 stays open for the swept/spun map (first occurrence kept, no loss).
- Synthetic CC0 tests: decode-level (conflict named; identical repeat no loss) and index unit tests (conflict, merge, removal). Local checks pass, preflight 0 FAIL.

Left:
- Rust tests/goldens not run (buildq refuses this worktree path; fork CI needs maintainer approval).
- Swept/spun in-map conflicts (SweepKind has no equality) still unreported.

## PR 4: GC-13 — https://github.com/cadmpeg/cadmpeg/pull/3072 (draft)

Branch `raykholo:sldprt-gc13-chart-offsets`, commit b5c8859a8b.

Proved / done:
- GC-13 was stale: spec §7.3, layout table `chart_00_28`, and decoder all count chart fields from the byte after `attr` (+28 seventh f64, +36/+44 sentinels, +52 points); no overlap, no declared discrepancy. Item deleted; §7.3 states the offset base and the wide-`attr` shift.
- Synthetic test pins the layout for narrow and wide `attr`. No decoder change.

Left:
- Rust test not run locally (same limits).

## Lane items not taken (positions ≡ 1 mod 4, list from #3026 branch)

- CM-02, CM-14, CM-18, AL-05, DI-01, DI-05, DI-09, DI-111, DI-21, DI-25, DI-30 and every later lane item (DI-35 … EV-190): each asks a producer/format question that needs real SolidWorks saves or corpus decodes. A synthetic CC0 test cannot answer it, and this host has no cargo or cadmpeg binary to decode the committed corpus.
- DI-15: the open #3063/#3064 stack works the same up-to-vertex corpus parts; left to it.

## Common blocker

Rust tests and goldens did not run for any PR: buildq refuses worktrees outside ~/Documents/GitHub, cargo is blocked on this host, and fork CI on cadmpeg/cadmpeg is `action_required` (maintainer approval, which we must not give).
