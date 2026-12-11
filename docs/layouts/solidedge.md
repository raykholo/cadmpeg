<!-- Generated from docs/layouts/solidedge.toml by
     crates/cadmpeg-layout-tables/tests/layout_tables/generate.rs. Do not edit by hand;
     run `UPDATE_LAYOUT_DOCS=1 cargo test -p cadmpeg-layout-tables`. -->

# `solidedge` record layouts

Source of truth: [`docs/formats/solidedge.md`](../../docs/formats/solidedge.md).
Table source: `docs/layouts/solidedge.toml`.

## `property_set_header`

Spec §2.1 · layout: byte offsets · size: 16 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/settings.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `zero` | `u32` | little | spec | \| 0 \| `u32` zero word \| `0` \| · value `0` |
| 4 | 2 | `tag` | `u16` | little | spec | \| 4 \| `u16` set tag \| `0x5151` \| · value `20817` |
| 6 | 2 | `form` | `u16` | little | spec | \| 6 \| `u16` set form \| \| |
| 8 | 4 | `index` | `u32` | little | spec | \| 8 \| `u32` set index \| \| |
| 12 | 4 | `count` | `u32` | little | spec | \| 12 \| `u32` record count `N` \| \| |

## `space_map_header`

Spec §3.1 · layout: byte offsets · size: 12 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `magic` | `bytes[4]` | little | spec | \| 0 \| ASCII `sseg` \| · value `"sseg"` |
| 4 | 2 | `item_count` | `u16` | little | spec | \| 4 \| `u16` item count `A` \| |
| 6 | 2 | `bodyless_count` | `u16` | little | spec | \| 6 \| `u16` count of items without a body \| |
| 8 | 2 | `next_serial` | `u16` | little | spec | \| 8 \| `u16` next free serial \| |
| 10 | 2 | `free_count` | `u16` | little | spec | \| 10 \| `u16` free-list count `F` \| |

## `space_map_item`

Spec §3.1 · layout: byte offsets · size: 18 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 2 | `length` | `u16` | little | spec | \| 0 \| `u16` length `L` \| |
| 2 | 4 | `object_offset` | `u32` | little | spec | \| 2 \| `u32` object offset in the cluster stream \| |
| 6 | 4 | `object_id` | `u32` | little | spec | \| 6 \| `u32` object identifier \| |
| 10 | 2 | `form_word` | `u16` | little | spec | \| 10 \| `u16` form word; bits 6 and above are the object's form \| |
| 12 | 2 | `word_a` | `u16` | little | spec | \| 12 \| `u16` \| |
| 14 | 2 | `word_b` | `u16` | little | spec | \| 14 \| `u16` \| |
| 16 | 2 | `flags` | `u16` | little | spec | \| 16 \| `u16` flags; bit `0x2000` selects the class rule in §3.3 \| |

## `cluster_header`

Spec §3.1 · layout: byte offsets · size: 8 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `magic` | `u32` | little | spec | A cluster stream starts with the `u32` value `0x6C90F544` · value `1821439300` |
| 4 | 4 | `object_count` | `u32` | little | spec | and a `u32` object |

## `object_frame`

Spec §3.1 · layout: byte offsets · size: 8 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 2 | `tag` | `u16` | little | spec | \| 0 \| `u16` `0x5151` \| · value `20817` |
| 2 | 2 | `form` | `u16` | little | spec | \| 2 \| `u16` form, equal to the item's form word shifted right by 6 \| |
| 4 | 4 | `object_id` | `u32` | little | spec | \| 4 \| `u32` object identifier, equal to the item's identifier \| |

## `type_table_section_header`

Spec §3.2 · layout: byte offsets · size: 20 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `magic` | `bytes[4]` | little | spec | header that starts with ASCII `ePyT`. · value `"ePyT"` |
| 10 | 2 | `count` | `u16` | little | spec | The `u16` values at header offsets 10 |
| 14 | 2 | `count_repeat` | `u16` | little | spec | and 14 are equal and give the section's record count. |

Unstated regions:

- `4..10` (6 B): §3.2 states no field between the magic and the count.
- `12..14` (2 B): §3.2 states no field between the two counts.
- `16..20` (4 B): §3.2 states no field after the second count.

## `type_declaration`

Spec §3.2 · layout: byte offsets · size: 30 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 16 | `class_guid` | `bytes[16]` | little | spec | \| 0 \| 16-byte class GUID \| |
| 16 | 4 | `index` | `u32` | little | spec | \| 16 \| `u32` declaration index |
| 20 | 2 | `marker_one` | `u16` | little | spec | \| 20 \| `u16` `1` \| · value `1` |
| 22 | 2 | `relation_word` | `u16` | little | spec | \| 22 \| `u16` relation word \| |
| 24 | 4 | `metadata` | `u32` | little | spec | \| 24 \| `u32` metadata word \| |
| 28 | 2 | `name_len` | `u16` | little | spec | \| 28 \| `u16` class-name byte count `n` \| |

## `type_compact_record`

Spec §3.2 · layout: byte offsets · size: 26 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/psm.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 16 | `guid` | `bytes[16]` | little | spec | a 16-byte GUID and ten bytes |
| 18 | 2 | `link` | `u16` | little | spec | `u16` value `V` at record offset 18 |

Unstated regions:

- `16..18` (2 B): §3.2 states no field before the value.
- `20..26` (6 B): §3.2 states no field after the value.

## `part_feature_object`

Spec §4.3 · layout: byte offsets · size: 12 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 4 | `state` | `u32` | little | spec | The `u32` at object offset 8 of a `CLSID_JMPart` object is its state word. |

Unstated regions:

- `0..8` (8 B): The object frame (§3.1).

## `group_feature_object`

Spec §4.3 · layout: byte offsets · size: 16 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 12 | 4 | `suppressed` | `u32` | little | spec | The `u32` at object offset 12 of a `CLSID_JMGroup` object is its suppressed state. |

Unstated regions:

- `0..8` (8 B): The object frame (§3.1).
- `8..12` (4 B): §4.3 states no field before the suppressed state.

## `folder_object`

Spec §4.3 · layout: byte offsets · size: 12 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 4 | `member_count` | `u32` | little | spec | The `u32` at object offset 8 is the member count `c`. |

Unstated regions:

- `0..8` (8 B): The object frame (§3.1).

## `profile`

Spec §5.1 · layout: byte offsets · size: 304 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 26 | 24 | `origin` | `f64[3]` | little | spec | \| 26 \| three `f64`: origin in model space \| |
| 50 | 24 | `normal` | `f64[3]` | little | spec | \| 50 \| three `f64`: vector `A`, the plane normal \| |
| 74 | 24 | `x_axis` | `f64[3]` | little | spec | \| 74 \| three `f64`: vector `B`, the local x axis \| |
| 127 | 4 | `profile_2d` | `u32` | little | spec | \| 127 \| `u32` identifier of the `CLSID_JProfile2d` object \| |
| 292 | 4 | `plane_marker_a` | `u32` | little | spec | \| 292 \| `u32` `0x10`, `u32` `0x80000000`, `u32` identifier of the plane \| · value `16` |
| 296 | 4 | `plane_marker_b` | `u32` | little | spec | \| 292 \| `u32` `0x10`, `u32` `0x80000000`, `u32` identifier of the plane \| · value `2147483648` |
| 300 | 4 | `plane` | `u32` | little | spec | \| 292 \| `u32` `0x10`, `u32` `0x80000000`, `u32` identifier of the plane \| |

Unstated regions:

- `0..26` (26 B): §5.1 states no field before the origin.
- `98..127` (29 B): §5.1 states no field between the local x axis and the profile-2d identifier.
- `131..292` (161 B): §5.1 states no field between the profile-2d identifier and the plane reference.

## `profile_2d`

Spec §5.1 · layout: byte offsets · size: 16 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 4 | `member_count` | `u32` | little | spec | offset 8 is the member count `n` |
| 12 | 4 | `first_member` | `u32` | little | spec | and `n` `u32` member identifiers follow |

Unstated regions:

- `0..8` (8 B): §5.1 states no field before the member count.

## `line_2d`

Spec §5.2 · layout: byte offsets · size: 42 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 10 | 8 | `x0` | `f64` | little | spec | object offsets 10, 18, 26 and 34 are x0, y0, x1 and y1 in the profile |
| 18 | 8 | `y0` | `f64` | little | spec | object offsets 10, 18, 26 and 34 are x0, y0, x1 and y1 in the profile |
| 26 | 8 | `x1` | `f64` | little | spec | object offsets 10, 18, 26 and 34 are x0, y0, x1 and y1 in the profile |
| 34 | 8 | `y1` | `f64` | little | spec | object offsets 10, 18, 26 and 34 are x0, y0, x1 and y1 in the profile |

Unstated regions:

- `0..10` (10 B): §5.2 states no field before the start x.

## `circle_2d`

Spec §5.2 · layout: byte offsets · size: 34 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 10 | 8 | `center_x` | `f64` | little | spec | object offsets 10 and 18 are the centre x and y in the profile frame |
| 18 | 8 | `center_y` | `f64` | little | spec | object offsets 10 and 18 are the centre x and y in the profile frame |
| 26 | 8 | `radius` | `f64` | little | spec | `f64` at offset 26 is the radius. |

Unstated regions:

- `0..10` (10 B): §5.2 states no field before the centre x.

## `arc_2d`

Spec §5.2 · layout: byte offsets · size: 51 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 10 | 8 | `center_x` | `f64` | little | spec | object offsets 10, 18 and 26 are the centre x, y and the radius. |
| 18 | 8 | `center_y` | `f64` | little | spec | object offsets 10, 18 and 26 are the centre x, y and the radius. |
| 26 | 8 | `radius` | `f64` | little | spec | object offsets 10, 18 and 26 are the centre x, y and the radius. |
| 35 | 8 | `start_angle` | `f64` | little | spec | offsets 35 and 43 are the start and end angles, measured from the local x |
| 43 | 8 | `end_angle` | `f64` | little | spec | offsets 35 and 43 are the start and end angles, measured from the local x |

Unstated regions:

- `0..10` (10 B): §5.2 states no field before the centre x.
- `34..35` (1 B): §5.2 states no field between the radius and the start angle.

## `double_value`

Spec §6.1 · layout: byte offsets · size: 16 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/extents.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 8 | `value` | `f64` | little | spec | as the `f64` at object offset 8. |

Unstated regions:

- `0..8` (8 B): §6.1 states no field before the value.

## `dimension`

Spec §7.1 · layout: byte offsets · size: 210 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 144 | 4 | `marker` | `u32` | little | spec | A `CLSID_JDim` object stores the `u32` value `1`, then the identifier `T` of · value `1` |
| 148 | 4 | `target` | `u32` | little | spec | the object it dimensions at offset `p`, then a `u32` type code. The `u32` at |
| 198 | 4 | `target_repeat` | `u32` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |
| 202 | 8 | `value` | `f64` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |

Unstated regions:

- `0..144` (144 B): §7.1 states no field before the marker.
- `152..198` (46 B): §7.1 states a type code at this offset and no value between the target and its repeat; the type code is not read.

## `dimension_compact`

Spec §7.1 · layout: byte offsets · size: 206 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 140 | 4 | `marker` | `u32` | little | spec | A `CLSID_JDim` object stores the `u32` value `1`, then the identifier `T` of · value `1` |
| 144 | 4 | `target` | `u32` | little | spec | the object it dimensions at offset `p`, then a `u32` type code. The `u32` at |
| 194 | 4 | `target_repeat` | `u32` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |
| 198 | 8 | `value` | `f64` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |

Unstated regions:

- `0..140` (140 B): §7.1 states no field before the marker.
- `148..194` (46 B): §7.1 states a type code at this offset and no value between the target and its repeat; the type code is not read.

## `dimension_short`

Spec §7.1 · layout: byte offsets · size: 402 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 112 | 4 | `marker` | `u32` | little | spec | The short dimension form has 402 bytes. · value `1` |
| 116 | 4 | `target` | `u32` | little | spec | The short dimension form has 402 bytes. |
| 166 | 4 | `target_repeat` | `u32` | little | spec | The short dimension form has 402 bytes. |
| 170 | 8 | `value` | `f64` | little | spec | The short dimension form has 402 bytes. |

Unstated regions:

- `0..112` (112 B): Fields before the marker.
- `120..166` (46 B): Fields before the repeated target.
- `178..402` (224 B): Fields after the scalar.

## `dimension_short_extended`

Spec §7.1 · layout: byte offsets · size: 186 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 120 | 4 | `marker` | `u32` | little | spec | A `CLSID_JDim` object stores the `u32` value `1`, then the identifier `T` of · value `1` |
| 124 | 4 | `target` | `u32` | little | spec | the object it dimensions at offset `p`, then a `u32` type code. The `u32` at |
| 174 | 4 | `target_repeat` | `u32` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |
| 178 | 8 | `value` | `f64` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |

Unstated regions:

- `0..120` (120 B): §7.1 states no field before the marker.
- `128..174` (46 B): §7.1 states a type code at this offset and no value between the target and its repeat; the type code is not read.

## `dimension_short_padded`

Spec §7.1 · layout: byte offsets · size: 190 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 124 | 4 | `marker` | `u32` | little | spec | A `CLSID_JDim` object stores the `u32` value `1`, then the identifier `T` of · value `1` |
| 128 | 4 | `target` | `u32` | little | spec | the object it dimensions at offset `p`, then a `u32` type code. The `u32` at |
| 178 | 4 | `target_repeat` | `u32` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |
| 182 | 8 | `value` | `f64` | little | spec | `p` + 50 is `T` again, and the `f64` at `p` + 54 is the value. `p` is 148 in |

Unstated regions:

- `0..124` (124 B): §7.1 states no field before the marker.
- `132..178` (46 B): §7.1 states a type code at this offset and no value between the target and its repeat; the type code is not read.

## `hole_prop_data`

Spec §7.2 · layout: byte offsets · size: 100 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dressup.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 4 | `hole_type` | `u32` | little | spec | \| 8 \| `u32` hole type: `0` simple, `1` countersink, `2` counterbore, `3` tapped \| |
| 12 | 8 | `diameter` | `f64` | little | spec | \| 12 \| `f64` hole diameter; the tap drill diameter of a tapped hole \| |
| 20 | 8 | `head_diameter` | `f64` | little | spec | \| 20 \| `f64` counterbore or countersink diameter \| |
| 28 | 8 | `head_depth` | `f64` | little | spec | \| 28 \| `f64` counterbore depth \| |
| 36 | 8 | `sink_angle` | `f64` | little | spec | \| 36 \| `f64` countersink angle, in degrees \| |
| 72 | 8 | `depth` | `f64` | little | spec | \| 72 \| `f64` hole depth \| |
| 92 | 8 | `thread_depth` | `f64` | little | spec | \| 92 \| `f64` thread depth, in millimetres \| |

Unstated regions:

- `0..8` (8 B): §7.2 states no field before the hole type.
- `44..72` (28 B): §7.2 states no field between the countersink angle and the hole depth.
- `80..92` (12 B): §7.2 states no field between the hole depth and the thread depth.

## `hole_2d`

Spec §7.2 · layout: byte offsets · size: 24 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dressup.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 8 | `x` | `f64` | little | spec | values at object offsets 8 and 16 are the position x and y in the profile |
| 16 | 8 | `y` | `f64` | little | spec | values at object offsets 8 and 16 are the position x and y in the profile |

Unstated regions:

- `0..8` (8 B): §7.2 states no field before the position x.

## `hole_thread`

Spec §7.2 · layout: byte offsets · size: 1073 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dressup.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 1053 | 8 | `minor_diameter` | `f64` | little | spec | \| 1053 \| `f64` thread minor diameter, in millimetres \| |
| 1061 | 8 | `major_diameter` | `f64` | little | spec | \| 1061 \| `f64` thread major diameter, in millimetres \| |
| 1069 | 4 | `designation_length` | `u32` | little | spec | \| 1069 \| `u32` thread designation length `k`, in UTF-16 code units \| |

Unstated regions:

- `0..1053` (1053 B): §7.2 states the fields before the thread in the hole_prop_data record.

## `ref_axis`

Spec §6.4 · layout: byte offsets · size: 61 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/extents.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 12 | 1 | `marker` | `u8` | little | spec | object offset 12 is `3`. · value `3` |
| 13 | 24 | `point` | `f64[3]` | little | spec | The three `f64` at offset 13 are a point on the |
| 37 | 24 | `direction` | `f64[3]` | little | spec | axis in model space, and the three `f64` at offset 37 are the unit axis |

Unstated regions:

- `0..12` (12 B): §6.4 states no field before the axis marker.

## `pattern_group`

Spec §8.1 · layout: byte offsets · size: 341 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/patterns.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 106 | 4 | `fast_pattern_part` | `u32` | little | spec | \| 106 \| `u32` identifier of the `CLSID_JMPart` object with function `JMFastPatternFunction` \| |
| 337 | 4 | `seed` | `u32` | little | spec | \| 337 \| `u32` identifier of the seed feature \| |

Unstated regions:

- `0..106` (106 B): §8.1 states no field before the fast-pattern part identifier.
- `110..337` (227 B): §8.1 states no field between the fast-pattern part identifier and the seed.

## `mirror_group`

Spec §8.2 · layout: byte offsets · size: 329 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/patterns.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 92 | 4 | `seed_count` | `u32` | little | spec | \| 92 \| `u32` seed count `c` \| |
| 96 | 4 | `first_seed` | `u32` | little | spec | \| 96 \| `c` `u32` seed feature identifiers \| |

Unstated regions:

- `0..92` (92 B): §8.2 states no field before the seed count.
- `100..329` (229 B): §8.2 states the mirror plane identifier at 325 + 4·c, after the seed list, and no other field.

## `reference_plane`

Spec §8.2 · layout: byte offsets · size: 61 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/construction.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 13 | 24 | `point` | `f64[3]` | little | spec | is mirrored. Its object stores three `f64` at offset 13, a point on the plane, |
| 37 | 24 | `normal` | `f64[3]` | little | spec | and three `f64` at offset 37, the unit plane normal. |

Unstated regions:

- `0..13` (13 B): §8.2 states no field before the plane point.

## `references_collection`

Spec §9.1 · layout: byte offsets · size: 20 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/assembly.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 16 | 4 | `count` | `u32` | little | spec | The `u32` at object offset 16 is the |

Unstated regions:

- `0..16` (16 B): §9.1 states no field before the occurrence count.

## `assembly_reference`

Spec §9.2 · layout: byte offsets · size: 229 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/assembly.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 16 | 4 | `state` | `u32` | little | spec | \| 16 \| `u32` state word; bit `0x04` set states that the occurrence is suppressed \| |
| 113 | 4 | `site` | `u32` | little | spec | \| 113 \| `u32` identifier of the `CLSID_JSite` object of the referenced document \| |
| 125 | 72 | `rotation` | `f64[9]` | little | spec | \| 125 \| nine `f64`: the rotation `R`, row-major \| |
| 197 | 24 | `translation` | `f64[3]` | little | spec | \| 197 \| three `f64`: the translation `t`, in metres \| |
| 221 | 8 | `unit` | `f64` | little | spec | \| 221 \| `f64` `1` \| · value `1.0` |

Unstated regions:

- `0..16` (16 B): §9.2 states no field before the state word.
- `20..113` (93 B): §9.2 states no field between the state word and the site identifier.
- `117..125` (8 B): §9.2 states no field between the site identifier and the rotation.

## `file_moniker`

Spec §9.3 · layout: byte offsets · size: 22 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/assembly.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 16 | `clsid` | `bytes[16]` | little | spec | \| 0 \| the file moniker CLSID `{00000303-0000-0000-C000-000000000046}` \| · value `[3, 3, 0, 0, 0, 0, 0, 0, 192, 0, 0, 0, 0, 0, 0, 70]` |
| 16 | 2 | `up_level` | `u16` | little | spec | \| 16 \| `u16` up-level count, `0` \| |
| 18 | 4 | `path_len` | `u32` | little | spec | \| 18 \| `u32` byte count `n` \| |

## `variable_table_header`

Spec §10.1 · layout: byte offsets · size: 8 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `count` | `u32` | little | spec | It starts with a `u32` record count `n` and a `u32` |
| 4 | 4 | `version` | `u32` | little | spec | version `1`. `n` records of 24 bytes follow: · value `1` |

## `variable_record`

Spec §10.1 · layout: byte offsets · size: 24 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `key` | `u32` | little | spec | \| 0 \| `u32` key \| |
| 4 | 4 | `index` | `u32` | little | spec | \| 4 \| `u32` index \| |
| 8 | 4 | `object` | `u32` | little | spec | \| 8 \| `u32` identifier of the cluster-0 `Double Value Object` that holds the variable \| |
| 12 | 2 | `unit` | `u16` | little | spec | \| 12 \| `u16` unit type: `1` length in metres, `16` density, `58` unitless \| |
| 14 | 2 | `reserved` | `u16` | little | spec | \| 14 \| `u16` zero \| · value `0` |
| 16 | 8 | `value` | `f64` | little | spec | \| 16 \| `f64` value, equal to the value of the referenced object \| |

## `standard_relation`

Spec §10.3 · layout: byte offsets · size: 161 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 99 | 4 | `own_object` | `u32` | little | spec | Relation implementation` object of 161 bytes. The `u32` at object offset 99 |
| 127 | 4 | `variable_object` | `u32` | little | spec | is the identifier of the flange object. The `u32` at object offset 127 is |

Unstated regions:

- `0..99` (99 B): §10.3 states no field before the flange object identifier.
- `103..127` (24 B): §10.3 states no field between the flange object identifier and the document variable identifier.
- `131..161` (30 B): §10.3 states no field after the document variable identifier.

## `parts_lite_body_entry`

Spec §13.2 · layout: byte offsets · size: 32 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/parts_lite.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `magic` | `bytes[4]` | little | spec | \| 0 \| ASCII `QQQQ` \| · value `"QQQQ"` |
| 4 | 4 | `marker_word` | `u32` | little | spec | \| 4 \| `u32` `8` \| · value `8` |
| 8 | 4 | `flags` | `u32` | little | spec | \| 8 \| `u32` flag word \| |
| 12 | 4 | `word_a` | `u32` | little | spec | \| 12 \| `u32` \| |
| 16 | 4 | `kind` | `u32` | little | spec | \| 16 \| `u32` entry kind: `1` design body, `2` construction body \| |
| 20 | 4 | `body_id` | `u32` | little | spec | \| 20 \| `u32` body identifier \| |
| 24 | 4 | `ordinal` | `u32` | little | spec | \| 24 \| `u32` entry ordinal \| |
| 28 | 4 | `name_count` | `u32` | little | spec | \| 28 \| `u32` name count `n` \| |

## `helix_options`

Spec §6.5 · layout: byte offsets · size: 524 B

Offsets are relative to the end of the function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/helix.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 352 | 4 | `taper_angle` | `u32` | little | spec | \| 352 \| `Double Value Object` |
| 408 | 4 | `end_pitch` | `u32` | little | spec | \| 408 \| `Double Value Object` |
| 436 | 4 | `pitch_increment` | `u32` | little | spec | \| 436 \| `Double Value Object` |
| 464 | 4 | `start_radius` | `u32` | little | spec | \| 464 \| `Double Value Object` |
| 492 | 4 | `end_radius` | `u32` | little | spec | \| 492 \| `Double Value Object` |
| 520 | 4 | `option_selector` | `u32` | little | spec | \| 520 \| `Double Value Object` |

Unstated regions:

- `0..352` (352 B): Other feature fields.
- `356..408` (52 B): Other feature fields.
- `412..436` (24 B): Other feature fields.
- `440..464` (24 B): Other feature fields.
- `468..492` (24 B): Other feature fields.
- `496..520` (24 B): Other feature fields.

## `extrude_profiles`

Spec §6.1 · layout: byte offsets · size: 68 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 64 | 4 | `count` | `u32` | little | spec | For an extruded feature, the `u32` 64 bytes after the name is the profile entry |

Unstated regions:

- `0..64` (64 B): Name-relative prefix.

## `keypoint_extent`

Spec §6.3 · layout: byte offsets · size: 288 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/extents.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 280 | 8 | `distance` | `f64` | little | spec | The keypoint extent distance is the `f64` at object offset `280`. |

Unstated regions:

- `0..280` (280 B): Reference fields before the distance.

## `proxy_plane`

Spec §7.6 · layout: byte offsets · size: 73 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 1 | `kind` | `u8` | little | spec | `76 E3 FE 7C 16 3A` · value `14` |
| 1 | 24 | `point` | `f64[3]` | little | spec | `76 E3 FE 7C 16 3A` |
| 25 | 24 | `normal` | `f64[3]` | little | spec | `76 E3 FE 7C 16 3A` |
| 49 | 24 | `u_axis` | `f64[3]` | little | spec | `76 E3 FE 7C 16 3A` |

## `extrude_planes`

Spec §6.1 · layout: byte offsets · size: 300 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/extents.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 268 | 4 | `first` | `u32` | little | spec | 268 and 296 bytes after the function name, in start and end order. |
| 296 | 4 | `second` | `u32` | little | spec | 268 and 296 bytes after the function name, in start and end order. |

Unstated regions:

- `0..268` (268 B): Name-relative prefix.
- `272..296` (24 B): Fields between the plane references.

## `fast_mirror_slots`

Spec §8.2 · layout: byte offsets · size: 72 B

Offsets start after the function name, including its zero byte.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/patterns.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 68 | 4 | `plane` | `u32` | little | spec | stores the `ReferencePlaneObject` identifier 68 bytes after the end of its |

Unstated regions:

- `0..68` (68 B): Other function slots are not read.

## `profile_list_header`

Spec §5.3 · layout: byte offsets · size: 12 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `marker` | `u32` | little | spec | contains the `u32` marker `0x80000010`, the `u32` count, and the `u32` · value `2147483664` |
| 4 | 4 | `count` | `u32` | little | spec | contains the `u32` marker `0x80000010`, the `u32` count, and the `u32` |
| 8 | 4 | `references` | `u32` | little | spec | marker `0x80000000`. Each entry is a profile identifier · value `2147483648` |

## `construction_feature_object`

Spec §4.2 · layout: byte offsets · size: 140 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 136 | 4 | `function_block` | `u32` | little | spec | with its block byte count at object offset 136. |

Unstated regions:

- `0..136` (136 B): The enclosing record stores other fields in this span.

## `derived_curve_slots`

Spec §5.4 · layout: byte offsets · size: 92 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/native_curves.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 88 | 4 | `edges` | `u32` | little | spec | stores its selected-edge list header 88 bytes |

Unstated regions:

- `0..88` (88 B): The enclosing record stores other fields in this span.

## `sketch_3d_slots`

Spec §5.4 · layout: byte offsets · size: 426 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/native_curves.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 422 | 4 | `curve_cache` | `u32` | little | spec | stores its straight-curve cache 422 bytes after |

Unstated regions:

- `0..422` (422 B): The enclosing record stores other fields in this span.

## `line_cache_header`

Spec §5.4 · layout: byte offsets · size: 4 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `count` | `u32` | little | spec | A cache is a `u32` curve count followed by that many |

## `line_cache_record`

Spec §5.4 · layout: byte offsets · size: 71 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 6 | `prefix` | `bytes[6]` | little | spec | 71-byte records. A line record has a six-byte prefix followed by the |
| 6 | 65 | `geometry` | `bytes[65]` | little | spec | 71-byte records. A line record has a six-byte prefix followed by the |

## `plane_boolean_slots`

Spec §6.6 · layout: byte offsets · size: 188 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/body_ops.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 72 | 4 | `plane` | `u32` | little | spec | `JMBooleanFunction` stores these slots after the function name: |
| 100 | 4 | `method` | `u32` | little | spec | `JMBooleanFunction` stores these slots after the function name: |
| 128 | 4 | `option` | `u32` | little | spec | `JMBooleanFunction` stores these slots after the function name: |
| 156 | 4 | `side` | `u32` | little | spec | `JMBooleanFunction` stores these slots after the function name: |
| 184 | 4 | `target` | `u32` | little | spec | `JMBooleanFunction` stores these slots after the function name: |

Unstated regions:

- `0..72` (72 B): The enclosing record stores other fields in this span.
- `76..100` (24 B): The enclosing record stores other fields in this span.
- `104..128` (24 B): The enclosing record stores other fields in this span.
- `132..156` (24 B): The enclosing record stores other fields in this span.
- `160..184` (24 B): The enclosing record stores other fields in this span.

## `feature_reference`

Spec §8.1 · layout: byte offsets · size: 12 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 4 | `marker` | `u32` | little | spec | `u32` triples of `0x10`, `0x80000000` and an object identifier. · value `16` |
| 4 | 4 | `flags` | `u32` | little | spec | `u32` triples of `0x10`, `0x80000000` and an object identifier. · value `2147483648` |
| 8 | 4 | `object` | `u32` | little | spec | `u32` triples of `0x10`, `0x80000000` and an object identifier. |

## `proxy_line`

Spec §7.6 · layout: byte offsets · size: 65 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 0 | 1 | `kind` | `u8` | little | spec | straight edge \| `u8` `3`, `f64` start point (3) · value `3` |
| 1 | 24 | `start` | `f64[3]` | little | derived | The point follows the one-byte geometry kind. |
| 25 | 24 | `direction` | `f64[3]` | little | derived | The direction follows the three start-point reals. |
| 49 | 8 | `reserved` | `f64` | little | derived | The reserved real follows the direction. |
| 57 | 8 | `length` | `f64` | little | derived | The length follows the reserved real. |

## `sweep_proxy_slots`

Spec §5.4 · layout: byte offsets · size: 476 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sweeps.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 472 | 4 | `source` | `u32` | little | spec | section list entry names its trace construction 472 bytes after the function |

Unstated regions:

- `0..472` (472 B): The trace and section lists precede other sweep operands.

## `split_face_slots`

Spec §6.8 · layout: byte offsets · size: 248 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/body_ops.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 72 | 4 | `faces` | `u32` | little | derived | Field order and widths follow the stated geometry or slot grammar. |
| 104 | 4 | `tool` | `u32` | little | derived | Field order and widths follow the stated geometry or slot grammar. |
| 244 | 4 | `target` | `u32` | little | derived | Field order and widths follow the stated geometry or slot grammar. |

Unstated regions:

- `0..72` (72 B): The enclosing record stores other fields in this span.
- `76..104` (28 B): The enclosing record stores other fields in this span.
- `108..244` (136 B): The enclosing record stores other fields in this span.

## `proxy_design_body_name`

Spec §7.6 · layout: byte offsets · size: 25 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/body_names.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 21 | 4 | `identifier` | `u32` | little | spec | identifier of §13.1 as a little-endian `u32` at object offset 21. |

Unstated regions:

- `0..21` (21 B): The enclosing record stores other fields in this span.

## `multibody_slots`

Spec §6.7 · layout: byte offsets · size: 240 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/body_ops.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 72 | 4 | `first_body` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 104 | 4 | `second_input` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 124 | 4 | `operation` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 152 | 4 | `option` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 180 | 4 | `flag_a` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 208 | 4 | `flag_b` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |
| 236 | 4 | `part` | `u32` | little | spec | `JMMultibodyBooleanFunction` stores these object references |

Unstated regions:

- `0..72` (72 B): The enclosing record stores other fields in this span.
- `76..104` (28 B): The enclosing record stores other fields in this span.
- `108..124` (16 B): The enclosing record stores other fields in this span.
- `128..152` (24 B): The enclosing record stores other fields in this span.
- `156..180` (24 B): The enclosing record stores other fields in this span.
- `184..208` (24 B): The enclosing record stores other fields in this span.
- `212..236` (24 B): The enclosing record stores other fields in this span.

## `sketch_relation`

Spec §5.2 · layout: byte offsets · size: 20 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 4 | `first` | `u32` | little | spec | \| 8 \| `u32` first curve identifier \| |
| 12 | 4 | `second` | `u32` | little | spec | \| 12 \| `u32` second curve identifier \| |
| 16 | 4 | `selector` | `u32` | little | spec | \| 16 \| `u32` endpoint selector \| |

Unstated regions:

- `0..8` (8 B): Object frame.

## `sketch_dimension`

Spec §5.2 · layout: byte offsets · size: 210 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 2 | `kind` | `u16` | little | spec | A sketch `CLSID_JDim` has a `u16` measurement kind at offset 8 |
| 144 | 4 | `marker` | `u32` | little | spec | `u32` marker `1` at offset 144 · value `1` |
| 148 | 4 | `target` | `u32` | little | spec | `u32` curve identifier at offset 148 |
| 202 | 8 | `value` | `f64` | little | spec | and an `f64` value at offset 202. |

Unstated regions:

- `0..8` (8 B): Object frame.
- `10..144` (134 B): Unstated dimension properties.
- `152..202` (50 B): Unstated dimension properties.

## `sketch_dimension_radius`

Spec §5.2 · layout: byte offsets · size: 206 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 8 | 2 | `kind` | `u16` | little | spec | It uses a `u16` kind at offset 8 |
| 140 | 4 | `marker` | `u32` | little | spec | a `u32` marker `1` at offset 140 · value `1` |
| 144 | 4 | `target` | `u32` | little | spec | a `u32` hole identifier at offset 144 |
| 198 | 8 | `value` | `f64` | little | spec | and an `f64` radius at offset 198. |

Unstated regions:

- `0..8` (8 B): Object frame.
- `10..140` (130 B): Unstated dimension properties.
- `148..198` (50 B): Unstated dimension properties.

## `sketch_hole_radius`

Spec §5.2 · layout: byte offsets · size: 74 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 66 | 8 | `radius` | `f64` | little | spec | as an `f64` at offset 66, in metres. |

Unstated regions:

- `0..66` (66 B): Position and unstated hole properties.

## `hem_loop_slots`

Spec §10.4 · layout: byte offsets · size: 324 B

Offsets start after the function name. Fields name Double Value Objects.

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 264 | 4 | `second_radius` | `u32` | little | spec | \| 264 \| |
| 292 | 4 | `second_length` | `u32` | little | spec | \| 292 \| |
| 320 | 4 | `sweep_angle` | `u32` | little | spec | \| 320 \| |

Unstated regions:

- `0..264` (264 B): Other feature fields.
- `268..292` (24 B): Other feature fields.
- `296..320` (24 B): Other feature fields.

## `close_corner_overlap_slot`

Spec §10.7 · layout: byte offsets · size: 276 B

Offsets start after the function name. Fields name Double Value Objects.

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 272 | 4 | `overlap_ratio` | `u32` | little | spec | \| 272 \| |

Unstated regions:

- `0..272` (272 B): Other feature fields.

## `flange_dimension_side_slot`

Spec §10.3 · layout: byte offsets · size: 272 B

Offsets start after the function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal/flange.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 268 | 4 | `dimension_side` | `u32` | little | spec | \| 268 \| `Double Value Object` dimension side \| |

Unstated regions:

- `0..268` (268 B): Other feature fields.

## `flange_option_slots`

Spec §10.3 · layout: byte offsets · size: 528 B

Offsets start after the function name; extent kind 134.

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 440 | 4 | `relief_extension` | `u32` | little | spec | \| 440 \| `Double Value Object` |
| 460 | 4 | `option_mask` | `u32` | little | spec | \| 460 \| `Double Value Object` |
| 524 | 4 | `corner_relief` | `u32` | little | spec | \| 524 \| `Double Value Object` |

Unstated regions:

- `0..440` (440 B): Other feature fields.
- `444..460` (16 B): Other feature fields.
- `464..524` (60 B): Other feature fields.

## `early_navigator_view`

Spec §4.1.1 · layout: byte offsets · size: 186 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 107 | 4 | `name_count` | `u32` | little | spec | 107 counts the 31 bytes at offset 111 |
| 111 | 31 | `name` | `bytes[31]` | little | spec | `JMFeatureNavigatorPartModified` and one zero byte. · value `[74, 77, 70, 101, 97, 116, 117, 114, 101, 78, 97, 118, 105, 103, 97, 116, 111, 114, 80, 97, 114, 116, 77, 111, 100, 105, 102, 105, 101, 100, 0]` |
| 174 | 4 | `reference_marker` | `u32` | little | spec | 174 and 178 are `16` and `0x80000000`. |
| 178 | 4 | `reference_scope` | `u32` | little | spec | 174 and 178 are `16` and `0x80000000`. |
| 182 | 4 | `graphic_support` | `u32` | little | spec | The `u32` at 182 identifies the |

Unstated regions:

- `0..107` (107 B): Object fields before the navigator name.
- `142..174` (32 B): Object fields before the graphic-support reference.

## `early_part_function`

Spec §4.1.1 · layout: byte offsets · size: 136 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 132 | 4 | `block_count` | `u32` | little | spec | A `PartObject` stores a `u32` block byte count at offset 132 |

Unstated regions:

- `0..132` (132 B): Fields before the counted block.

## `early_construction_function`

Spec §4.1.1 · layout: byte offsets · size: 140 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 136 | 4 | `block_count` | `u32` | little | spec | 136 and its block at 140. |

Unstated regions:

- `0..136` (136 B): Fields before the counted block.

## `early_group_function`

Spec §4.1.1 · layout: byte offsets · size: 327 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/features/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 224 | 4 | `first_count` | `u32` | little | spec | The `GrouFeatureObject` function-name count lies at object offsets 224 |
| 323 | 4 | `last_count` | `u32` | little | spec | through 323, inclusive; its name starts four bytes later. |

Unstated regions:

- `0..224` (224 B): Fields before the first admitted count position.
- `228..323` (95 B): Intermediate candidate count positions; the fields mark scan bounds.

## `early_dimension`

Spec §6.1 · layout: byte offsets · size: 332 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 142 | 8 | `value` | `f64` | little | spec | a form of 296 bytes stores it at offset 130. Both values are `f64` metres. |

Unstated regions:

- `0..142` (142 B): The early dimension prefix.
- `150..332` (182 B): The early dimension suffix.

## `early_dimension_compact`

Spec §6.1 · layout: byte offsets · size: 296 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 130 | 8 | `value` | `f64` | little | spec | a form of 296 bytes stores it at offset 130. Both values are `f64` metres. |

Unstated regions:

- `0..130` (130 B): The early dimension prefix.
- `138..296` (158 B): The early dimension suffix.

## `early_dimension_short`

Spec §6.1 · layout: byte offsets · size: 325 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 142 | 8 | `value` | `f64` | little | spec | a form of 289 bytes stores it at offset 130. |

Unstated regions:

- `0..142` (142 B): The early dimension prefix.
- `150..325` (175 B): The early dimension suffix.

## `early_dimension_short_compact`

Spec §6.1 · layout: byte offsets · size: 289 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/dimension.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 130 | 8 | `value` | `f64` | little | spec | a form of 289 bytes stores it at offset 130. |

Unstated regions:

- `0..130` (130 B): The early dimension prefix.
- `138..289` (151 B): The early dimension suffix.

## `early_profile_members`

Spec §6.1 · layout: byte offsets · size: 152 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 148 | 4 | `members` | `u32` | little | spec | at offset 127 or 148. |

Unstated regions:

- `0..148` (148 B): The profile prefix includes the frame.

## `early_base_tab_operands`

Spec §10.2 · layout: byte offsets · size: 128 B

Offsets are relative to the end of the counted function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches.rs`
- `crates/cadmpeg-codec-solidedge/src/sheet_metal.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 68 | 4 | `profile` | `u32` | little | spec | at 68, 96 and 124 bytes after the counted function name. |
| 96 | 4 | `thickness` | `u32` | little | spec | at 68, 96 and 124 bytes after the counted function name. |
| 124 | 4 | `side` | `u32` | little | spec | at 68, 96 and 124 bytes after the counted function name. |

Unstated regions:

- `0..68` (68 B): Fields before the profile reference.
- `72..96` (24 B): Fields between the profile and thickness references.
- `100..124` (24 B): Fields between the thickness and side references.

## `early_mirror_operands`

Spec §8.2 · layout: byte offsets · size: 72 B

Offsets are relative to the end of the counted function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/patterns/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 40 | 4 | `seed` | `u32` | little | spec | 40 and 68 bytes after its counted function name. |
| 68 | 4 | `plane` | `u32` | little | spec | 40 and 68 bytes after its counted function name. |

Unstated regions:

- `0..40` (40 B): Fields before the seed reference.
- `44..68` (24 B): Fields between the seed and plane references.

## `early_base_contour_operands`

Spec §10.8 · layout: byte offsets · size: 212 B

Offsets are relative to the end of the counted function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal/contour/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 68 | 4 | `profile` | `u32` | little | spec | 208 bytes after its counted name. |
| 96 | 4 | `thickness` | `u32` | little | spec | 208 bytes after its counted name. |
| 124 | 4 | `material_side` | `u32` | little | spec | 208 bytes after its counted name. |
| 152 | 4 | `extent_kind` | `u32` | little | spec | 208 bytes after its counted name. |
| 180 | 4 | `extent_side` | `u32` | little | spec | 208 bytes after its counted name. |
| 208 | 4 | `depth` | `u32` | little | spec | 208 bytes after its counted name. |

Unstated regions:

- `0..68` (68 B): Fields before the next operand reference.
- `72..96` (24 B): Fields before the next operand reference.
- `100..124` (24 B): Fields before the next operand reference.
- `128..152` (24 B): Fields before the next operand reference.
- `156..180` (24 B): Fields before the next operand reference.
- `184..208` (24 B): Fields before the next operand reference.

## `early_attached_contour_operands`

Spec §10.8 · layout: byte offsets · size: 212 B

Offsets are relative to the end of the counted function name.

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sheet_metal/contour/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 68 | 4 | `profile` | `u32` | little | spec | 208 bytes after its counted name. |
| 96 | 4 | `edge` | `u32` | little | spec | 208 bytes after its counted name. |
| 124 | 4 | `material_side` | `u32` | little | spec | 208 bytes after its counted name. |
| 152 | 4 | `thickness` | `u32` | little | spec | 208 bytes after its counted name. |
| 180 | 4 | `extent_kind` | `u32` | little | spec | 208 bytes after its counted name. |
| 208 | 4 | `extent_side` | `u32` | little | spec | 208 bytes after its counted name. |

Unstated regions:

- `0..68` (68 B): Fields before the next operand reference.
- `72..96` (24 B): Fields before the next operand reference.
- `100..124` (24 B): Fields before the next operand reference.
- `128..152` (24 B): Fields before the next operand reference.
- `156..180` (24 B): Fields before the next operand reference.
- `184..208` (24 B): Fields before the next operand reference.

## `early_pattern_members`

Spec §5.3 · layout: byte offsets · size: 16 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 12 | 4 | `count` | `u32` | little | spec | An early `Pattern Profile Object` stores a `u32` member count at offset 12 |

Unstated regions:

- `0..12` (12 B): Fields before the cached member count.

## `early_pattern_first_member`

Spec §5.3 · layout: byte offsets · size: 20 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/sketches/early.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 16 | 4 | `members` | `u32` | little | spec | and that many `u32` curve identifiers at offset 16. |

Unstated regions:

- `0..16` (16 B): The prefix before the first cached member.

## `early_pattern_parameters`

Spec §8.1 · layout: byte offsets · size: 42 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/patterns.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 6 | 4 | `kind` | `u32` | little | spec | The kind is at 6, the first and second counts are at 18 and 22 |
| 18 | 4 | `first_count` | `u32` | little | spec | The kind is at 6, the first and second counts are at 18 and 22 |
| 22 | 4 | `second_count` | `u32` | little | spec | The kind is at 6, the first and second counts are at 18 and 22 |
| 26 | 8 | `first_step` | `f64` | little | spec | and the first and second steps are at 26 and 34 bytes after that GUID. |
| 34 | 8 | `second_step` | `f64` | little | spec | and the first and second steps are at 26 and 34 bytes after that GUID. |

Unstated regions:

- `0..6` (6 B): Fields after the last parameter GUID.
- `10..18` (8 B): Fields before the counts.

## `straight_edge_proxy`

Spec §7.6 · layout: byte offsets · size: 559 B

Parsed by:
- `crates/cadmpeg-codec-solidedge/src/proxy.rs`

| Offset | Size | Field | Type | Endian | Src | Meaning |
| -----: | ---: | ----- | ---- | ------ | --- | ------- |
| 360 | 4 | `marker` | `u32` | little | spec | a `u32` marker `16` at offset 360 |
| 364 | 4 | `flags` | `u32` | little | spec | offset 364 |
| 368 | 4 | `creating_feature` | `u32` | little | spec | object identifier at offset 368 |

Unstated regions:

- `0..360` (360 B): Geometry and selection data.
- `372..559` (187 B): Other selection data.
