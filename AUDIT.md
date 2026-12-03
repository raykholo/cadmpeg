# Fork change audit

Main: `a3d7b38602dd67c3850857c9a9400503f2f0136b`. Fork: `c6c00419763914cc879c4a5d4cf526d44819e567`. Pin: `8460f16016`.

Selection uses positive `git cherry` entries against the pin, then excludes any subject found by `git log --fixed-strings --grep=<subject> origin/main`. These refs produce 69 commits, not 65. All 69 are included. Evidence paths and line numbers refer to main. Classification covers the change in each commit; later fixes in the same group define the port target.

| SHA | Subject | Class | Evidence |
|---|---|---|---|
| `23122a2fe60f` | f3d: resolve manifest references of a bundle member by lineage and version | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1000` and `f3z/archive.rs::classify_members`: no lineage-member index or identity fallback. Port absent-table admission, listed-path precedence, and ambiguous-pair loss together. |
| `5d96a6579ea4` | f3d: place leading-matrix occurrence placements that carry the three-property attribute block | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1838` rejects a leading placement unless its attribute run is empty; the three-property form still needs admission. |
| `bd3d511a9e57` | f3d: apply the lineage fallback only to references outside the archive | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1000` and `f3z/archive.rs::classify_members`: no lineage-member index or identity fallback. Port absent-table admission, listed-path precedence, and ambiguous-pair loss together. |
| `968301dc14d3` | f3d: count listed members as lineage candidates and charge ambiguous matches | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1000` and `f3z/archive.rs::classify_members`: no lineage-member index or identity fallback. Port absent-table admission, listed-path precedence, and ambiguous-pair loss together. |
| `5ca64c6c1fdd` | f3d: name an external instance by its identity in a joint operand | MISSING | `crates/cadmpeg-codec-f3d/src/tree.rs:802` indexes native keys and writes those keys into nested operand paths. It has no final-identity-segment mapping or joint-path validator. Update `validate/assembly.rs` and `writer/primitives.rs` with the tree change. |
| `4c7d166230b1` | f3d: name nested occurrences in a joint operand path by identity | MISSING | `crates/cadmpeg-codec-f3d/src/tree.rs:802` indexes native keys and writes those keys into nested operand paths. It has no final-identity-segment mapping or joint-path validator. Update `validate/assembly.rs` and `writer/primitives.rs` with the tree change. |
| `8bed1629cce0` | f3d: state joint connector frames in the outer insertion's space | MISSING | `crates/cadmpeg-codec-f3d/src/tree.rs:853` rewrites the operand path but leaves the connector frame unchanged. Compose the nested placements here. |
| `78751840730e` | f3d: name the native namespace by codec id in the joint operand tree test | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `1c1fa3ceef06` | f3d: take the sketch frame origin from one placement source for every reader | ON MAIN | `crates/cadmpeg-codec-f3d/src/design/face_resolve.rs:1836` derives the origin from the foot-origin set; `design_v11/records.rs:205` derives that set from native placements. #2781 replaces the old projection callers. |
| `d037bd54756f` | f3d: keep the placement scale doc comment on its function | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `69626eed1a99` | f3d: format the mesh operations test imports | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `83f3655f9acb` | f3d: close a Revolve profile region through one unlisted joining arc | MISSING | `crates/cadmpeg-codec-f3d/src/design/profile_select/region_members.rs:18` resolves counted rings and unnamed curves, but has no unique joining-arc bridge or bridge-assumption loss. Adapt the recovery to native region selections. |
| `2328945c4c7e` | f3d: restrict the Revolve profile arc bridge to a unique joining arc | MISSING | `crates/cadmpeg-codec-f3d/src/design/profile_select/region_members.rs:18` resolves counted rings and unnamed curves, but has no unique joining-arc bridge or bridge-assumption loss. Adapt the recovery to native region selections. |
| `b3a3995b862b` | f3d: admit compact legacy insert scopes and retain carrier placements | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1746` reads compact placements, but the insertion-frame fallback and its specific assumption loss are absent. `decode/scopes/component_constructions.rs` remains the insert admission owner. Port the final rule from 9a25f2bbfa, not the earlier operation-table requirement. |
| `22058f4ed71e` | f3d: read Manufacture setups and operation definitions | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `0966d85bf480` | f3d: derive the foot-origin sketch set from the native arenas at projection | ON MAIN | `crates/cadmpeg-codec-f3d/src/design/face_resolve.rs:1836` derives the origin from the foot-origin set; `design_v11/records.rs:205` derives that set from native placements. #2781 replaces the old projection callers. |
| `3c3dcde899d2` | f3d: place a member instance's occurrences in their owner's source order | MISSING | `crates/cadmpeg-codec-f3d/src/f3z/merge.rs:582` visits instance roots in their stored order and appends the instance occurrences at line 603. The owner-order counterpart pass from this commit is absent. |
| `b8551932db75` | f3d: read a local occurrence whose path terminator replaces the attribute run | MISSING | `design/decode/components.rs` lacks the unmarked-prefix admission and `lacks_attribute_run` branch. Add the path-terminator form there and its fixed layout in `docs/layouts/f3d.toml`; include the expanded omission diagnostic. |
| `c4dcd1b19d3e` | f3d: leave an attribute-only body update out of the body history tail | MISSING | `crates/cadmpeg-codec-f3d/src/history/body_history_tail.rs:52` still collects post-feature changes, but has no attribute-only transition filter. The body-tail consumer remains after #2781; this exclusion still applies. |
| `a130be011171` | f3d: name the topology delta default in the attribute-only check | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `94e54ff16837` | f3d: pin the body key, pattern and wire links as body changes | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `cc39747b639a` | f3d: name frames without an attribute run in the superseded-envelope loss | MISSING | `design/decode/components.rs` lacks the unmarked-prefix admission and `lacks_attribute_run` branch. Add the path-terminator form there and its fixed layout in `docs/layouts/f3d.toml`; include the expanded omission diagnostic. |
| `ccfc083d4583` | f3d: decode Thread records with standalone scalar owners and numbered inch sizes | MISSING | `design/decode/parameters.rs` has linked owner grammars but no standalone scalar-owner scan. `records/feature/thread.rs:376` accepts decimal and fraction sizes, not numbered inch sizes. Add standalone admission, trailer accounting, ordinal bounds, and numbered-size parsing; omit the deleted legacy feature projector. |
| `a332a2c73dec` | f3d: count the trailer flag of linked standalone scalar owners | MISSING | `design/decode/parameters.rs` has linked owner grammars but no standalone scalar-owner scan. `records/feature/thread.rs:376` accepts decimal and fraction sizes, not numbered inch sizes. Add standalone admission, trailer accounting, ordinal bounds, and numbered-size parsing; omit the deleted legacy feature projector. |
| `c4e02e1d017d` | f3d: admit a Thread standalone scalar owner only at local ordinal 0 or 1 | MISSING | `design/decode/parameters.rs` has linked owner grammars but no standalone scalar-owner scan. `records/feature/thread.rs:376` accepts decimal and fraction sizes, not numbered inch sizes. Add standalone admission, trailer accounting, ordinal bounds, and numbered-size parsing; omit the deleted legacy feature projector. |
| `7aedeaf45732` | f3d: name the Thread owner ordinal bound as a format bound, not a resource cap | TEST/FORMAT ONLY | Renames the Thread ordinal bound and its explanation; it preserves the numeric bound and admission rule. |
| `f4a7f8657839` | f3d: map tool overall_length from the overall-length attribute | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `016fef29bd73` | f3d: build the region-member test operands through cadmpeg_core::json | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `1b42dcfb06ab` | f3d: read CAM records in one pass, keep operation toolpaths, read units from expressions | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `cb646b35bbdf` | f3d: bind setup and operation choices and technology to process parameters | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `da5883fb6934` | f3d: keep unstated CAM forms, strategies and unit suffixes native | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `5a965b6e2d68` | f3d: a CAM parameter value is canonical whatever unit suffix its expression types | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `e2bd7ce2edd7` | f3d: build the bundle-manifest test JSON with cadmpeg_core::json | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `4c81794f62ff` | f3d: read the hand of a modeled Thread from its helical result faces | MISSING | `crates/cadmpeg-codec-f3d/src/design_v11/thread.rs:232` reads hand only from the extended record. It does not infer hand from modeled helical result surfaces. Adapt the helix resolver to native scope inputs. |
| `f399f7d8d5ed` | f3d: report a v11 Thread that keeps its native construction, with the reason | ON MAIN | `crates/cadmpeg-codec-f3d/src/design_v11/thread.rs:90` (`detail`) reports native Thread details through `ThreadDetailNative`. #2781 projects native constructions directly and removes the intermediate legacy-feature pairing failure. |
| `f7fb4d8b350a` | f3d: project a Thread item that the timeline left unpaired from its scope record | OBSOLETE | #2781 deletes the legacy-feature-to-v11 pairing pass. `design_v11/thread.rs:27` projects the stored construction with its native Source; there is no unpaired intermediate Thread item to recover. |
| `9a25f2bbfaf4` | f3d: keep compact legacy placements at the insertion frame without an operation table | MISSING | `crates/cadmpeg-codec-f3d/src/xref.rs:1746` reads compact placements, but the insertion-frame fallback and its specific assumption loss are absent. `decode/scopes/component_constructions.rs` remains the insert admission owner. Port the final rule from 9a25f2bbfa, not the earlier operation-table requirement. |
| `143de4a19f24` | f3d: round-trip the unmarked occurrence test through serde_erase | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `ac18daff37c9` | docs: number the stock-box origin selector open item DR-1080 | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `ab08ba90fce1` | f3d: keep the wide reading of a legacy placement that also closes as compact | ON MAIN | `crates/cadmpeg-codec-f3d/src/xref.rs:1539` tries the wide legacy occurrence before compact admission; `legacy_external_placement_details` at line 1712 applies the same precedence. The wide record retains its frame. The fixture correction preserves this rule. |
| `f4d68758ab04` | docs: number the external-occurrence pose open item DR-1083 | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `8c618ff51e56` | f3d: place the timeline rollback marker from the items that state their flags | MISSING | `crates/cadmpeg-codec-f3d/src/design_v11/timeline.rs:156` has rollback reduction, but `design/decode/scopes/parameter_scope.rs:2422` reads fixed-tail flags only through `plain_scope_tail`. End-anchored fixed tails still leave the marker unstated. Preserve the current reducer and add the missing flag source. |
| `b29195f035e2` | docs: number the stock-box origin selector open item DR-1084 | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `8fe38eb57825` | f3d: correct legacy placement regression fixtures | ON MAIN | `crates/cadmpeg-codec-f3d/src/xref.rs:1539` tries the wide legacy occurrence before compact admission; `legacy_external_placement_details` at line 1712 applies the same precedence. The wide record retains its frame. The fixture correction preserves this rule. |
| `43e9bdc4b0d4` | f3d: name the unprojected Thread loss without digits and use an array in its test | OBSOLETE | #2781 removes `ThreadV11Unprojected` with the legacy pairing pass. Its renamed loss contract has no remaining producer; native detail diagnostics use `ThreadDetailNative`. |
| `0eb1ad3b4006` | f3d: pass the scope histories to the body history tail in its tests | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `9f3b5abfbda8` | f3d: use core JSON helpers in external joint operand test | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `c13e085cba4d` | f3d: recover CAM scope and projection defects as losses | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `4f24626bc0de` | f3d: move the component insert selection tests into their own module | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `7b32a5530713` | f3d: use shared JSON adapters in thread tests | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `c3d98f2a7ccf` | f3d: record the typed occurrence-path pose question and test both reference spellings | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `fce004797ad6` | f3d: validate end-anchored scope tails and cover rollback markers | MISSING | `crates/cadmpeg-codec-f3d/src/design/decode/scopes/parameter_scope.rs:2422` has no end-anchored fixed-tail fallback. Port suffix validation, marked-reference rejection, and plain-tail precedence as one admission change. |
| `30a6c42cd4fe` | f3d: declare CAM arena dispositions in source-less generation | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `bdedd75635e5` | f3d: move rollback tests into a child module | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `2e9313c8c14a` | f3d: preserve ACT and mesh omission diagnostics | ON MAIN | `crates/cadmpeg-codec-f3d/src/writer/generate/reduce.rs:610` retains the ACT/mesh omission diagnostic. Its text at line 613 names the retained registry and ASM record requirements. CAM-specific disposition belongs with the absent CAM reader. |
| `8b9f49d0183c` | f3d: keep the rollback marker tests of this change after the test split | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `13758d64b49a` | f3d: resolve sketch regions for offset blind extrusions | ON MAIN | `crates/cadmpeg-codec-f3d/src/design/profile_select/cap_regions/compact.rs:665` selects the two-plane path for `TravelSides::Two` or `TravelStart::Offset`; `travel_interval` at line 986 handles offset blind travel. The older ExtrudeExtent branch has been replaced. |
| `fc05f4afff6a` | f3d: fix CAM dimensions, descriptors, and exponent literals | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `783373f21b5c` | f3d: resolve thread nominal units before CADIR projection | OBSOLETE | #2781 removes `design/feature_project.rs::thread_nominal_diameter`. `design_v11/thread.rs:219` projects explicit major, minor and pitch diameters in native centimetres and retains the designation as standard size. No current numeric diameter is derived from decimal nominal-size text; do not add a nominal-unit guess to these explicit diameters. |
| `421e638359c8` | f3d: resolve decimal thread units through designation agreement | OBSOLETE | #2781 removes `design/feature_project.rs::thread_nominal_diameter`. `design_v11/thread.rs:219` projects explicit major, minor and pitch diameters in native centimetres and retains the designation as standard size. No current numeric diameter is derived from decimal nominal-size text; do not add a nominal-unit guess to these explicit diameters. |
| `a85455d0716b` | f3d: retain Thread input surface geometry before live face binding | OBSOLETE | #2781 removes the legacy Thread face binder and feature-input topology cache. `decode/design_intent.rs:1212` binds native input states before history projection caches are discarded at line 1228. There is no live-face binding pass to reorder. |
| `251dff652543` | f3d: expect the retained legacy frame of a wide placement reading | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `46013111ed8b` | f3d: reject marked-reference endings in end-anchored scope tails | MISSING | `crates/cadmpeg-codec-f3d/src/design/decode/scopes/parameter_scope.rs:2422` has no end-anchored fixed-tail fallback. Port suffix validation, marked-reference rejection, and plain-tail precedence as one admission change. |
| `2965a22052b6` | f3d: fix CAM decode depth and loss vocabulary checks | MISSING | Main has no `src/cam.rs` or `src/cam/`. Add CAM admission and process projection at `decode.rs`, F3Z member decoding, `native.rs`, and `writer/generate/reduce.rs`; adapt process fields to the current IR. Each later commit corrects this absent reader or its projection. |
| `b044ef25e7b6` | f3d: preserve plain tail flags in end-anchored admission | MISSING | `crates/cadmpeg-codec-f3d/src/design/decode/scopes/parameter_scope.rs:2422` has no end-anchored fixed-tail fallback. Port suffix validation, marked-reference rejection, and plain-tail precedence as one admission change. |
| `72838622e201` | f3d: declare thread test tolerance before statements | TEST/FORMAT ONLY | Changes tests, test placement, formatting, a default spelling, or documentation only; no decoded value or admission rule changes. |
| `b4e64c095f3f` | f3d: reject an ambiguous Extrude start geometry fallback | ON MAIN | `crates/cadmpeg-codec-f3d/src/design/face_resolve.rs:1576` (`extrude_start_plane_candidate`) filters by sketch coincidence and converts the candidate vector to a one-element array. Multiple matching faces cannot select a start face. |
| `5a9688f87c7e` | f3d: derive selected profile regions from loop nesting | OBSOLETE | #2781 removes projection from legacy `SketchProfiles` indices. `design_v11/read.rs:1282` copies explicit native region boundaries and holes; `design_v11/records.rs:194` builds sketches without legacy profiles. Region construction belongs upstream of this projection; the deleted loop-index conversion needs no nesting helper. |
| `c6c004197639` | f3d: select the bounded-face Extrude start cap from its prefix references | MISSING | `design/face_resolve.rs` has no `extrude_start_prefix_face`; `history/face_operand_history.rs` has no start-role prefix override. Port the three-reference face/edge/support proof and withdrawal check into those native operand owners. |

## Missing feature groups

### Archive identity resolution

`23122a2fe60f`, `bd3d511a9e57`, `968301dc14d3`.

Add the lineage/version index to member scans in container.rs and f3z/archive.rs. Resolve only manifest targets outside the archive when the redirection entry is absent. Count every listed candidate, preserve exact paths, and report ambiguous identity pairs.

### External placement admission

`5d96a6579ea4`, `b3a3995b862b`, `9a25f2bbfaf4`.

Extend xref.rs and component insert scope admission for the three-property leading matrix and compact carrier forms. Retain carrier bytes. Use the final insertion-frame fallback when no direct or component-path pose exists, with its assumption loss. Keep the wide-before-compact precedence already on main.

### Joint operand identities and frames

`5ca64c6c1fdd`, `4c7d166230b1`, `8bed1629cce0`.

Change tree.rs operand paths to final occurrence identity segments and compose nested connector transforms into the outer insertion space. Update writer/primitives.rs and validate/assembly.rs with the same path contract; preserve current IR field structure.

### Revolve joining-arc recovery

`83f3655f9acb`, `2328945c4c7e`.

Add a unique unlisted joining-arc recovery to design/profile_select/region_members.rs. Require a single closing choice and retain the assumption loss. Adapt the result to native selected regions rather than restoring the deleted legacy projector.

### Manufacture definitions

`22058f4ed71e`, `f4a7f8657839`, `1b42dcfb06ab`, `cb646b35bbdf`, `da5883fb6934`, `5a965b6e2d68`, `c13e085cba4d`, `30a6c42cd4fe`, `fc05f4afff6a`, `2965a22052b6`.

Port the CAM reader, native arenas, merge handling, recoverable losses, and source-less dispositions as one feature. Use the final single-pass reader, canonical values, exponent parsing, explicit forms and strategies, toolpath retention, and corrected dimensions. Bind to current process records and schema; do not restore an older wire version.

### Member occurrence order

`3c3dcde899d2`.

Add the counterpart owner-order pass in f3z/merge.rs before roots are placed. Preserve the source order within each owner and the existing instance identity mapping.

### Unmarked local occurrences

`b8551932db75`, `cc39747b639a`.

Add the path-terminator envelope to design/decode/components.rs, its layout table entries, and its loss wording. Preserve indexed-envelope selection and typed-reference admission.

### Attribute-only history tails

`c4dcd1b19d3e`.

Add the attribute-only comparison in history/body_history_tail.rs before a transition becomes a body change. Compare topology, body keys, pattern and wire links; retain actual geometry changes. Adapt to the current native scope/history interfaces.

### Standalone Thread scalar owners

`ccfc083d4583`, `a332a2c73dec`, `c4e02e1d017d`.

Extend design/decode/parameters.rs to scan standalone Thread scalar owners, count trailer flags, and enforce local ordinals zero and one. Extend records/feature/thread.rs for numbered inch sizes. Keep native v11 projection and omit the removed legacy diameter derivation.

### Modeled Thread hand

`4c81794f62ff`.

Add helical result-surface hand inference to design_v11/thread.rs with the helper from this commit. Bind surfaces through the current native construction and scope read interface; retain an absent hand when the geometry cannot settle it.

### End-anchored scope flags

`8c618ff51e56`, `fce004797ad6`, `46013111ed8b`, `b044ef25e7b6`.

Add the end-anchored suffix grammar to design/decode/scopes/parameter_scope.rs and docs/layouts/f3d.toml. Validate the complete suffix, reject marked-reference endings, and preserve plain-tail flags. Feed the current timeline rollback reducer rather than replacing it.

### Bounded-face Extrude start selection

`c6c004197639`.

Add the selected-face, boundary-edge, support-face prefix proof to design/face_resolve.rs and apply it in history/face_operand_history.rs for start operands. Require the unique historical context, edge ownership and withdrawal admission before setting resolved_face_slots.

## Checks

Read-only Git selection and source inspection completed. No build, test, generator, fetch, index change, commit, or push was run. Runtime verification of proposed ports remains to be done when each port is implemented.

Classes: MISSING: 34, OBSOLETE: 6, ON MAIN: 8, TEST/FORMAT ONLY: 21.
