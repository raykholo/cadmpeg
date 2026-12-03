# Decoder findings

The archive was decoded with the supplied binary. The check read the decoded CADIR. Counts below describe that run. They count report entries, not the record totals embedded in messages. Coverage is empty in both the check report and decode sidecar.

## Check errors by rule

| Rule | Count |
| --- | ---: |
| geometry_consistency.edge-curve-endpoints-miss-edge-vertex | 2 |

## Decode losses by code

| Code | Count |
| --- | ---: |
| decode/record.undecoded | 69 |
| f3d/assembly.component-body-owner-fallback | 2 |
| f3d/assembly.local-component-path-native | 2 |
| f3d/assembly.local-occurrence-path-pose | 1 |
| f3d/assembly.local-occurrence-path-pose-unresolved | 1 |
| f3d/assembly.operation-table-pose | 2 |
| f3d/assembly.operation-table-pose-native | 4 |
| f3d/assembly.stored-frame-occurrence | 1 |
| f3d/design.history-only-body-omitted | 1 |
| f3d/design.sketch-dimension-unbound | 24 |
| f3d/design.sketch-relation-native | 51 |
| f3d/dimension.companion-untyped | 1 |
| f3d/feature.body-history-incomplete | 1 |
| f3d/feature.combine-middle-list-omitted-assumed | 29 |
| f3d/feature.combine-operand-list-refused | 5 |
| f3d/feature.construction-name-composed | 20 |
| f3d/feature.definition-incomplete | 1 |
| f3d/feature.design-operand-native | 208 |
| f3d/feature.design-operand-omitted | 18 |
| f3d/feature.extrude-profile-face-set-disputed | 3 |
| f3d/feature.extrude-symmetric-distance-assumed | 1 |
| f3d/feature.loft-settings-assumed | 10 |
| f3d/feature.move-transform-assumed | 9 |
| f3d/feature.native-value-omitted | 11 |
| f3d/feature.output-body-unbound | 7 |
| f3d/feature.output-state-chain-unbound | 5 |
| f3d/feature.profile-coincident-direction-assumed | 1 |
| f3d/feature.profile-cut-regions-assumed | 1 |
| f3d/feature.profile-piece-partition-assumed | 1 |
| f3d/feature.profile-region-hole-inferred | 1 |
| f3d/feature.revolve-frame-unmatched | 2 |
| f3d/feature.revolve-layout-assumed | 5 |
| f3d/feature.scope-payload-uninterpreted | 3 |
| f3d/feature.split-body-face-tool-group-assumed | 2 |
| f3d/feature.split-tool-extension-assumed | 9 |
| f3d/feature.split-tool-extension-unresolved | 8 |
| f3d/feature.sweep-result-mode-inferred | 10 |
| f3d/feature.work-axis-rule-unassigned | 1 |
| f3d/geometry.nurbs-curve-carrier | 3 |
| f3d/geometry.nurbs-surface-carrier | 2 |
| f3d/geometry.solved-record-untyped | 1 |
| f3d/history.edge-history-inferred | 1 |
| f3d/history.edge-recipe-history-inferred | 2 |
| f3d/history.edge-selection-first-side-pair-assumed | 1 |
| f3d/history.member-component-unstated | 8 |
| f3d/history.rollback-unread | 2 |
| f3d/history.state-body-omitted | 3 |
| f3d/history.state-inferred | 8 |
| f3d/history.state-poses-assumed | 1 |
| f3d/history.state-tail-assumed | 3 |
| f3d/history.state-unread | 5 |
| f3d/parameter.owner-unrecognized | 1 |
| f3d/parameter.owner-unresolved-omitted | 1 |
| f3d/parameter.unprojected | 1 |
| f3d/scope.output-owner-unresolved | 9 |
| f3d/settings.up-axis-unrecognized | 8 |
| f3d/sketch.curve-region-boundary | 42 |
| f3d/sketch.curve-unprofiled | 112 |
| f3d/sketch.curve-unprofiled-selected | 44 |
| f3d/sketch.curve-unprojected | 1 |
| f3d/sketch.dimension-native | 1 |
| f3d/sketch.name-composed-from-feature-ordinal | 4 |
| f3d/sketch.relation-native | 1 |
| f3d/sketch.relation-owner-unresolved | 6 |
| f3d/sketch.relation-unprojected | 1 |
| f3d/source.unindexed-records-retained | 2 |
| f3d/work-plane.inferred-axis-assumed | 18 |

## Features without an evaluation by operation kind

| Kind | Count |
| --- | ---: |
| chamfer | 1 |
| datum | 20 |
| delete_bodies | 30 |
| extrude | 6 |
| native | 15 |
| sketch | 50 |

These counts include suppressed operations, sketches, and datums. Absence of an evaluation alone does not identify a decode failure.

## First independent blocker

The first Shell in the main timeline retains its result state but loses its operation controls. The preceding Extrude and two Fillets retain their operation readings. The Shell failure is local to its scope parser.

Record form: compact Shell prefix, inside wall present, outside wall absent, inline-typed local references for the wall scalar and construction group, followed by a counted GUID, zero separator, and ordered reference table. The parser consumes eleven bytes for each wall and group reference. An inline type extends each reference, so the parser reads the next field inside the reference.

The change consumes complete local-reference envelopes for wall slots, groups, and counted auxiliary references. It retains the slot order and the existing table and scalar checks. Synthetic tests cover all four prefix forms with typed references. No controlled save is required for this reference-width rule.

## Validation

The archive dump and check completed. The check reports two errors under the rule above. The probe's final schema query used an arena name that the CLI rejects; findings, losses, coverage, and counts completed before that query. A later byte inspection completed.

Rust formatting completed. The source-policy check passed. The diff whitespace check passed. Cargo tests were not run, as required by the task. CI must run the Shell slot tests and the F3D codec checks. The archive must be decoded again with a rebuilt binary to confirm the operation reading and compare findings.
