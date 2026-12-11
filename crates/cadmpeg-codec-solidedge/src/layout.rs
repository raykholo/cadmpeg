// SPDX-License-Identifier: Apache-2.0
//! Byte-offset and value constants generated from `docs/layouts/solidedge.toml`.
//!
//! Do not edit by hand. Regenerate with:
//! `UPDATE_LAYOUT_CODE=1 cargo test -p cadmpeg-layout-tables`.

/// Byte offsets for the `property_set_header` record.
///
/// Spec §2.1. Record length 16 B.
pub(crate) mod property_set_header {
    /// Record length in bytes. Spec §2.1.
    pub(crate) const LEN: usize = 16;
    /// Stated value of `tag` (`u16`). Spec §2.1.
    pub(crate) const TAG_VALUE: u16 = 0x5151;
    /// Offset of `index` (`u32`, little-endian). Spec §2.1.
    pub(crate) const INDEX: usize = 8;
    /// Offset of `count` (`u32`, little-endian). Spec §2.1.
    pub(crate) const COUNT: usize = 12;
}

/// Byte offsets for the `space_map_header` record.
///
/// Spec §3.1. Record length 12 B.
pub(crate) mod space_map_header {
    /// Record length in bytes. Spec §3.1.
    pub(crate) const LEN: usize = 12;
    /// Stated value of `magic` (`bytes[4]`). Spec §3.1.
    pub(crate) const MAGIC_VALUE: [u8; 4] = *b"sseg";
    /// Offset of `item_count` (`u16`, little-endian). Spec §3.1.
    pub(crate) const ITEM_COUNT: usize = 4;
    /// Offset of `free_count` (`u16`, little-endian). Spec §3.1.
    pub(crate) const FREE_COUNT: usize = 10;
}

/// Byte offsets for the `space_map_item` record.
///
/// Spec §3.1. Record length 18 B.
pub(crate) mod space_map_item {
    /// Record length in bytes. Spec §3.1.
    pub(crate) const LEN: usize = 18;
    /// Offset of `length` (`u16`, little-endian). Spec §3.1.
    pub(crate) const LENGTH: usize = 0;
    /// Offset of `object_offset` (`u32`, little-endian). Spec §3.1.
    pub(crate) const OBJECT_OFFSET: usize = 2;
    /// Offset of `object_id` (`u32`, little-endian). Spec §3.1.
    pub(crate) const OBJECT_ID: usize = 6;
    /// Offset of `form_word` (`u16`, little-endian). Spec §3.1.
    pub(crate) const FORM_WORD: usize = 10;
    /// Offset of `flags` (`u16`, little-endian). Spec §3.1.
    pub(crate) const FLAGS: usize = 16;
}

/// Byte offsets for the `cluster_header` record.
///
/// Spec §3.1. Record length 8 B.
pub(crate) mod cluster_header {
    /// Record length in bytes. Spec §3.1.
    pub(crate) const LEN: usize = 8;
    /// Offset of `magic` (`u32`, little-endian). Spec §3.1.
    pub(crate) const MAGIC: usize = 0;
    /// Stated value of `magic` (`u32`). Spec §3.1.
    pub(crate) const MAGIC_VALUE: u32 = 0x6c90_f544;
    /// Offset of `object_count` (`u32`, little-endian). Spec §3.1.
    pub(crate) const OBJECT_COUNT: usize = 4;
}

/// Byte offsets for the `object_frame` record.
///
/// Spec §3.1. Record length 8 B.
pub(crate) mod object_frame {
    /// Record length in bytes. Spec §3.1.
    pub(crate) const LEN: usize = 8;
    /// Offset of `tag` (`u16`, little-endian). Spec §3.1.
    pub(crate) const TAG: usize = 0;
    /// Stated value of `tag` (`u16`). Spec §3.1.
    pub(crate) const TAG_VALUE: u16 = 0x5151;
    /// Offset of `form` (`u16`, little-endian). Spec §3.1.
    pub(crate) const FORM: usize = 2;
    /// Offset of `object_id` (`u32`, little-endian). Spec §3.1.
    pub(crate) const OBJECT_ID: usize = 4;
}

/// Byte offsets for the `type_table_section_header` record.
///
/// Spec §3.2. Record length 20 B.
pub(crate) mod type_table_section_header {
    /// Record length in bytes. Spec §3.2.
    pub(crate) const LEN: usize = 20;
    /// Stated value of `magic` (`bytes[4]`). Spec §3.2.
    pub(crate) const MAGIC_VALUE: [u8; 4] = *b"ePyT";
    /// Offset of `count` (`u16`, little-endian). Spec §3.2.
    pub(crate) const COUNT: usize = 10;
    /// Offset of `count_repeat` (`u16`, little-endian). Spec §3.2.
    pub(crate) const COUNT_REPEAT: usize = 14;
}

/// Byte offsets for the `type_declaration` record.
///
/// Spec §3.2. Record length 30 B.
pub(crate) mod type_declaration {
    /// Record length in bytes. Spec §3.2.
    pub(crate) const LEN: usize = 30;
    /// Offset of `index` (`u32`, little-endian). Spec §3.2.
    pub(crate) const INDEX: usize = 16;
    /// Offset of `marker_one` (`u16`, little-endian). Spec §3.2.
    pub(crate) const MARKER_ONE: usize = 20;
    /// Stated value of `marker_one` (`u16`). Spec §3.2.
    pub(crate) const MARKER_ONE_VALUE: u16 = 0x0001;
    /// Offset of `relation_word` (`u16`, little-endian). Spec §3.2.
    pub(crate) const RELATION_WORD: usize = 22;
    /// Offset of `name_len` (`u16`, little-endian). Spec §3.2.
    pub(crate) const NAME_LEN: usize = 28;
}

/// Byte offsets for the `type_compact_record` record.
///
/// Spec §3.2. Record length 26 B.
pub(crate) mod type_compact_record {
    /// Record length in bytes. Spec §3.2.
    pub(crate) const LEN: usize = 26;
    /// Offset of `link` (`u16`, little-endian). Spec §3.2.
    pub(crate) const LINK: usize = 18;
}

/// Byte offsets for the `part_feature_object` record.
///
/// Spec §4.3. Record length 12 B.
pub(crate) mod part_feature_object {
    /// Offset of `state` (`u32`, little-endian). Spec §4.3.
    pub(crate) const STATE: usize = 8;
}

/// Byte offsets for the `group_feature_object` record.
///
/// Spec §4.3. Record length 16 B.
pub(crate) mod group_feature_object {
    /// Offset of `suppressed` (`u32`, little-endian). Spec §4.3.
    pub(crate) const SUPPRESSED: usize = 12;
}

/// Byte offsets for the `folder_object` record.
///
/// Spec §4.3. Record length 12 B.
pub(crate) mod folder_object {
    /// Offset of `member_count` (`u32`, little-endian). Spec §4.3.
    pub(crate) const MEMBER_COUNT: usize = 8;
}

/// Byte offsets for the `profile` record.
///
/// Spec §5.1. Record length 304 B.
pub(crate) mod profile {
    /// Offset of `origin` (`f64[3]`, little-endian). Spec §5.1.
    pub(crate) const ORIGIN: usize = 26;
    /// Offset of `normal` (`f64[3]`, little-endian). Spec §5.1.
    pub(crate) const NORMAL: usize = 50;
    /// Offset of `x_axis` (`f64[3]`, little-endian). Spec §5.1.
    pub(crate) const X_AXIS: usize = 74;
    /// Offset of `profile_2d` (`u32`, little-endian). Spec §5.1.
    pub(crate) const PROFILE_2D: usize = 127;
}

/// Byte offsets for the `profile_2d` record.
///
/// Spec §5.1. Record length 16 B.
pub(crate) mod profile_2d {
    /// Offset of `member_count` (`u32`, little-endian). Spec §5.1.
    pub(crate) const MEMBER_COUNT: usize = 8;
    /// Offset of `first_member` (`u32`, little-endian). Spec §5.1.
    pub(crate) const FIRST_MEMBER: usize = 12;
}

/// Byte offsets for the `line_2d` record.
///
/// Spec §5.2. Record length 42 B.
pub(crate) mod line_2d {
    /// Offset of `x0` (`f64`, little-endian). Spec §5.2.
    pub(crate) const X0: usize = 10;
    /// Offset of `x1` (`f64`, little-endian). Spec §5.2.
    pub(crate) const X1: usize = 26;
}

/// Byte offsets for the `circle_2d` record.
///
/// Spec §5.2. Record length 34 B.
pub(crate) mod circle_2d {
    /// Offset of `center_x` (`f64`, little-endian). Spec §5.2.
    pub(crate) const CENTER_X: usize = 10;
    /// Offset of `radius` (`f64`, little-endian). Spec §5.2.
    pub(crate) const RADIUS: usize = 26;
}

/// Byte offsets for the `arc_2d` record.
///
/// Spec §5.2. Record length 51 B.
pub(crate) mod arc_2d {
    /// Offset of `center_x` (`f64`, little-endian). Spec §5.2.
    pub(crate) const CENTER_X: usize = 10;
    /// Offset of `radius` (`f64`, little-endian). Spec §5.2.
    pub(crate) const RADIUS: usize = 26;
    /// Offset of `start_angle` (`f64`, little-endian). Spec §5.2.
    pub(crate) const START_ANGLE: usize = 35;
    /// Offset of `end_angle` (`f64`, little-endian). Spec §5.2.
    pub(crate) const END_ANGLE: usize = 43;
}

/// Byte offsets for the `double_value` record.
///
/// Spec §6.1. Record length 16 B.
pub(crate) mod double_value {
    /// Offset of `value` (`f64`, little-endian). Spec §6.1.
    pub(crate) const VALUE: usize = 8;
}

/// Byte offsets for the `dimension` record.
///
/// Spec §7.1. Record length 210 B.
pub(crate) mod dimension {
    /// Offset of `marker` (`u32`, little-endian). Spec §7.1.
    pub(crate) const MARKER: usize = 144;
    /// Stated value of `marker` (`u32`). Spec §7.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET: usize = 148;
    /// Offset of `target_repeat` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET_REPEAT: usize = 198;
    /// Offset of `value` (`f64`, little-endian). Spec §7.1.
    pub(crate) const VALUE: usize = 202;
}

/// Byte offsets for the `dimension_compact` record.
///
/// Spec §7.1. Record length 206 B.
pub(crate) mod dimension_compact {
    /// Offset of `marker` (`u32`, little-endian). Spec §7.1.
    pub(crate) const MARKER: usize = 140;
    /// Stated value of `marker` (`u32`). Spec §7.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET: usize = 144;
    /// Offset of `target_repeat` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET_REPEAT: usize = 194;
    /// Offset of `value` (`f64`, little-endian). Spec §7.1.
    pub(crate) const VALUE: usize = 198;
}

/// Byte offsets for the `dimension_short` record.
///
/// Spec §7.1. Record length 402 B.
pub(crate) mod dimension_short {
    /// Record length in bytes. Spec §7.1.
    pub(crate) const LEN: usize = 402;
    /// Offset of `marker` (`u32`, little-endian). Spec §7.1.
    pub(crate) const MARKER: usize = 112;
    /// Stated value of `marker` (`u32`). Spec §7.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET: usize = 116;
    /// Offset of `target_repeat` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET_REPEAT: usize = 166;
    /// Offset of `value` (`f64`, little-endian). Spec §7.1.
    pub(crate) const VALUE: usize = 170;
}

/// Byte offsets for the `dimension_short_extended` record.
///
/// Spec §7.1. Record length 186 B.
pub(crate) mod dimension_short_extended {
    /// Offset of `marker` (`u32`, little-endian). Spec §7.1.
    pub(crate) const MARKER: usize = 120;
    /// Stated value of `marker` (`u32`). Spec §7.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET: usize = 124;
    /// Offset of `target_repeat` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET_REPEAT: usize = 174;
    /// Offset of `value` (`f64`, little-endian). Spec §7.1.
    pub(crate) const VALUE: usize = 178;
}

/// Byte offsets for the `dimension_short_padded` record.
///
/// Spec §7.1. Record length 190 B.
pub(crate) mod dimension_short_padded {
    /// Offset of `marker` (`u32`, little-endian). Spec §7.1.
    pub(crate) const MARKER: usize = 124;
    /// Stated value of `marker` (`u32`). Spec §7.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET: usize = 128;
    /// Offset of `target_repeat` (`u32`, little-endian). Spec §7.1.
    pub(crate) const TARGET_REPEAT: usize = 178;
    /// Offset of `value` (`f64`, little-endian). Spec §7.1.
    pub(crate) const VALUE: usize = 182;
}

/// Byte offsets for the `hole_prop_data` record.
///
/// Spec §7.2. Record length 100 B.
pub(crate) mod hole_prop_data {
    /// Offset of `hole_type` (`u32`, little-endian). Spec §7.2.
    pub(crate) const HOLE_TYPE: usize = 8;
    /// Offset of `diameter` (`f64`, little-endian). Spec §7.2.
    pub(crate) const DIAMETER: usize = 12;
    /// Offset of `head_diameter` (`f64`, little-endian). Spec §7.2.
    pub(crate) const HEAD_DIAMETER: usize = 20;
    /// Offset of `head_depth` (`f64`, little-endian). Spec §7.2.
    pub(crate) const HEAD_DEPTH: usize = 28;
    /// Offset of `sink_angle` (`f64`, little-endian). Spec §7.2.
    pub(crate) const SINK_ANGLE: usize = 36;
    /// Offset of `depth` (`f64`, little-endian). Spec §7.2.
    pub(crate) const DEPTH: usize = 72;
    /// Offset of `thread_depth` (`f64`, little-endian). Spec §7.2.
    pub(crate) const THREAD_DEPTH: usize = 92;
}

/// Byte offsets for the `hole_2d` record.
///
/// Spec §7.2. Record length 24 B.
pub(crate) mod hole_2d {
    /// Offset of `x` (`f64`, little-endian). Spec §7.2.
    pub(crate) const X: usize = 8;
    /// Offset of `y` (`f64`, little-endian). Spec §7.2.
    pub(crate) const Y: usize = 16;
}

/// Byte offsets for the `hole_thread` record.
///
/// Spec §7.2. Record length 1073 B.
pub(crate) mod hole_thread {
    /// Offset of `minor_diameter` (`f64`, little-endian). Spec §7.2.
    pub(crate) const MINOR_DIAMETER: usize = 1053;
    /// Offset of `major_diameter` (`f64`, little-endian). Spec §7.2.
    pub(crate) const MAJOR_DIAMETER: usize = 1061;
    /// Offset of `designation_length` (`u32`, little-endian). Spec §7.2.
    pub(crate) const DESIGNATION_LENGTH: usize = 1069;
}

/// Byte offsets for the `ref_axis` record.
///
/// Spec §6.4. Record length 61 B.
pub(crate) mod ref_axis {
    /// Offset of `marker` (`u8`). Spec §6.4.
    pub(crate) const MARKER: usize = 12;
    /// Stated value of `marker` (`u8`). Spec §6.4.
    pub(crate) const MARKER_VALUE: u8 = 3;
    /// Offset of `point` (`f64[3]`, little-endian). Spec §6.4.
    pub(crate) const POINT: usize = 13;
    /// Offset of `direction` (`f64[3]`, little-endian). Spec §6.4.
    pub(crate) const DIRECTION: usize = 37;
}

/// Byte offsets for the `pattern_group` record.
///
/// Spec §8.1. Record length 341 B.
pub(crate) mod pattern_group {
    /// Offset of `fast_pattern_part` (`u32`, little-endian). Spec §8.1.
    pub(crate) const FAST_PATTERN_PART: usize = 106;
    /// Offset of `seed` (`u32`, little-endian). Spec §8.1.
    pub(crate) const SEED: usize = 337;
}

/// Byte offsets for the `mirror_group` record.
///
/// Spec §8.2. Record length 329 B.
pub(crate) mod mirror_group {
    /// Offset of `seed_count` (`u32`, little-endian). Spec §8.2.
    pub(crate) const SEED_COUNT: usize = 92;
    /// Offset of `first_seed` (`u32`, little-endian). Spec §8.2.
    pub(crate) const FIRST_SEED: usize = 96;
}

/// Byte offsets for the `reference_plane` record.
///
/// Spec §8.2. Record length 61 B.
pub(crate) mod reference_plane {
    /// Offset of `point` (`f64[3]`, little-endian). Spec §8.2.
    pub(crate) const POINT: usize = 13;
    /// Offset of `normal` (`f64[3]`, little-endian). Spec §8.2.
    pub(crate) const NORMAL: usize = 37;
}

/// Byte offsets for the `references_collection` record.
///
/// Spec §9.1. Record length 20 B.
pub(crate) mod references_collection {
    /// Offset of `count` (`u32`, little-endian). Spec §9.1.
    pub(crate) const COUNT: usize = 16;
}

/// Byte offsets for the `assembly_reference` record.
///
/// Spec §9.2. Record length 229 B.
pub(crate) mod assembly_reference {
    /// Record length in bytes. Spec §9.2.
    pub(crate) const LEN: usize = 229;
    /// Offset of `state` (`u32`, little-endian). Spec §9.2.
    pub(crate) const STATE: usize = 16;
    /// Offset of `site` (`u32`, little-endian). Spec §9.2.
    pub(crate) const SITE: usize = 113;
    /// Offset of `rotation` (`f64[9]`, little-endian). Spec §9.2.
    pub(crate) const ROTATION: usize = 125;
    /// Offset of `translation` (`f64[3]`, little-endian). Spec §9.2.
    pub(crate) const TRANSLATION: usize = 197;
    /// Offset of `unit` (`f64`, little-endian). Spec §9.2.
    pub(crate) const UNIT: usize = 221;
}

/// Byte offsets for the `file_moniker` record.
///
/// Spec §9.3. Record length 22 B.
pub(crate) mod file_moniker {
    /// Record length in bytes. Spec §9.3.
    pub(crate) const LEN: usize = 22;
    /// Stated value of `clsid` (`bytes[16]`). Spec §9.3.
    pub(crate) const CLSID_VALUE: [u8; 16] = [
        0x03, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x46,
    ];
    /// Offset of `up_level` (`u16`, little-endian). Spec §9.3.
    pub(crate) const UP_LEVEL: usize = 16;
    /// Offset of `path_len` (`u32`, little-endian). Spec §9.3.
    pub(crate) const PATH_LEN: usize = 18;
}

/// Byte offsets for the `variable_table_header` record.
///
/// Spec §10.1. Record length 8 B.
pub(crate) mod variable_table_header {
    /// Record length in bytes. Spec §10.1.
    pub(crate) const LEN: usize = 8;
    /// Offset of `count` (`u32`, little-endian). Spec §10.1.
    pub(crate) const COUNT: usize = 0;
    /// Offset of `version` (`u32`, little-endian). Spec §10.1.
    pub(crate) const VERSION: usize = 4;
    /// Stated value of `version` (`u32`). Spec §10.1.
    pub(crate) const VERSION_VALUE: u32 = 0x0000_0001;
}

/// Byte offsets for the `variable_record` record.
///
/// Spec §10.1. Record length 24 B.
pub(crate) mod variable_record {
    /// Record length in bytes. Spec §10.1.
    pub(crate) const LEN: usize = 24;
    /// Offset of `key` (`u32`, little-endian). Spec §10.1.
    pub(crate) const KEY: usize = 0;
    /// Offset of `index` (`u32`, little-endian). Spec §10.1.
    pub(crate) const INDEX: usize = 4;
    /// Offset of `object` (`u32`, little-endian). Spec §10.1.
    pub(crate) const OBJECT: usize = 8;
    /// Offset of `unit` (`u16`, little-endian). Spec §10.1.
    pub(crate) const UNIT: usize = 12;
    /// Offset of `reserved` (`u16`, little-endian). Spec §10.1.
    pub(crate) const RESERVED: usize = 14;
    /// Stated value of `reserved` (`u16`). Spec §10.1.
    pub(crate) const RESERVED_VALUE: u16 = 0x0000;
    /// Offset of `value` (`f64`, little-endian). Spec §10.1.
    pub(crate) const VALUE: usize = 16;
}

/// Byte offsets for the `standard_relation` record.
///
/// Spec §10.3. Record length 161 B.
pub(crate) mod standard_relation {
    /// Record length in bytes. Spec §10.3.
    pub(crate) const LEN: usize = 161;
    /// Offset of `own_object` (`u32`, little-endian). Spec §10.3.
    pub(crate) const OWN_OBJECT: usize = 99;
    /// Offset of `variable_object` (`u32`, little-endian). Spec §10.3.
    pub(crate) const VARIABLE_OBJECT: usize = 127;
}

/// Byte offsets for the `parts_lite_body_entry` record.
///
/// Spec §13.2. Record length 32 B.
pub(crate) mod parts_lite_body_entry {
    /// Record length in bytes. Spec §13.2.
    pub(crate) const LEN: usize = 32;
    /// Stated value of `magic` (`bytes[4]`). Spec §13.2.
    pub(crate) const MAGIC_VALUE: [u8; 4] = *b"QQQQ";
    /// Stated value of `marker_word` (`u32`). Spec §13.2.
    pub(crate) const MARKER_WORD_VALUE: u32 = 0x0000_0008;
    /// Offset of `flags` (`u32`, little-endian). Spec §13.2.
    pub(crate) const FLAGS: usize = 8;
    /// Offset of `kind` (`u32`, little-endian). Spec §13.2.
    pub(crate) const KIND: usize = 16;
    /// Offset of `body_id` (`u32`, little-endian). Spec §13.2.
    pub(crate) const BODY_ID: usize = 20;
    /// Offset of `name_count` (`u32`, little-endian). Spec §13.2.
    pub(crate) const NAME_COUNT: usize = 28;
}

/// Byte offsets for the `extrude_profiles` record.
///
/// Spec §6.1. Record length 68 B.
pub(crate) mod extrude_profiles {
    /// Offset of `count` (`u32`, little-endian). Spec §6.1.
    pub(crate) const COUNT: usize = 64;
}

/// Byte offsets for the `keypoint_extent` record.
///
/// Spec §6.3. Record length 288 B.
pub(crate) mod keypoint_extent {
    /// Offset of `distance` (`f64`, little-endian). Spec §6.3.
    pub(crate) const DISTANCE: usize = 280;
}

/// Byte offsets for the `proxy_plane` record.
///
/// Spec §7.6. Record length 73 B.
pub(crate) mod proxy_plane {
    /// Record length in bytes. Spec §7.6.
    pub(crate) const LEN: usize = 73;
    /// Offset of `kind` (`u8`). Spec §7.6.
    pub(crate) const KIND: usize = 0;
    /// Stated value of `kind` (`u8`). Spec §7.6.
    pub(crate) const KIND_VALUE: u8 = 14;
    /// Offset of `point` (`f64[3]`, little-endian). Spec §7.6.
    pub(crate) const POINT: usize = 1;
    /// Offset of `normal` (`f64[3]`, little-endian). Spec §7.6.
    pub(crate) const NORMAL: usize = 25;
    /// Offset of `u_axis` (`f64[3]`, little-endian). Spec §7.6.
    pub(crate) const U_AXIS: usize = 49;
}

/// Byte offsets for the `extrude_planes` record.
///
/// Spec §6.1. Record length 300 B.
pub(crate) mod extrude_planes {
    /// Offset of `first` (`u32`, little-endian). Spec §6.1.
    pub(crate) const FIRST: usize = 268;
    /// Offset of `second` (`u32`, little-endian). Spec §6.1.
    pub(crate) const SECOND: usize = 296;
}

/// Byte offsets for the `fast_mirror_slots` record.
///
/// Spec §8.2. Record length 72 B.
///
/// ```text
/// Offsets start after the function name, including its zero byte.
/// ```
pub(crate) mod fast_mirror_slots {
    /// Offset of `plane` (`u32`, little-endian). Spec §8.2.
    pub(crate) const PLANE: usize = 68;
}

/// Byte offsets for the `profile_list_header` record.
///
/// Spec §5.3. Record length 12 B.
pub(crate) mod profile_list_header {
    /// Record length in bytes. Spec §5.3.
    pub(crate) const LEN: usize = 12;
    /// Offset of `marker` (`u32`, little-endian). Spec §5.3.
    pub(crate) const MARKER: usize = 0;
    /// Stated value of `marker` (`u32`). Spec §5.3.
    pub(crate) const MARKER_VALUE: u32 = 0x8000_0010;
    /// Offset of `count` (`u32`, little-endian). Spec §5.3.
    pub(crate) const COUNT: usize = 4;
    /// Offset of `references` (`u32`, little-endian). Spec §5.3.
    pub(crate) const REFERENCES: usize = 8;
    /// Stated value of `references` (`u32`). Spec §5.3.
    pub(crate) const REFERENCES_VALUE: u32 = 0x8000_0000;
}

/// Byte offsets for the `construction_feature_object` record.
///
/// Spec §4.2. Record length 140 B.
pub(crate) mod construction_feature_object {
    /// Offset of `function_block` (`u32`, little-endian). Spec §4.2.
    pub(crate) const FUNCTION_BLOCK: usize = 136;
}

/// Byte offsets for the `derived_curve_slots` record.
///
/// Spec §5.4. Record length 92 B.
pub(crate) mod derived_curve_slots {
    /// Offset of `edges` (`u32`, little-endian). Spec §5.4.
    pub(crate) const EDGES: usize = 88;
}

/// Byte offsets for the `sketch_3d_slots` record.
///
/// Spec §5.4. Record length 426 B.
pub(crate) mod sketch_3d_slots {
    /// Offset of `curve_cache` (`u32`, little-endian). Spec §5.4.
    pub(crate) const CURVE_CACHE: usize = 422;
}

/// Byte offsets for the `line_cache_header` record.
///
/// Spec §5.4. Record length 4 B.
pub(crate) mod line_cache_header {
    /// Record length in bytes. Spec §5.4.
    pub(crate) const LEN: usize = 4;
    /// Offset of `count` (`u32`, little-endian). Spec §5.4.
    pub(crate) const COUNT: usize = 0;
}

/// Byte offsets for the `line_cache_record` record.
///
/// Spec §5.4. Record length 71 B.
pub(crate) mod line_cache_record {
    /// Record length in bytes. Spec §5.4.
    pub(crate) const LEN: usize = 71;
    /// Offset of `geometry` (`bytes[65]`). Spec §5.4.
    pub(crate) const GEOMETRY: usize = 6;
}

/// Byte offsets for the `plane_boolean_slots` record.
///
/// Spec §6.6. Record length 188 B.
pub(crate) mod plane_boolean_slots {
    /// Offset of `plane` (`u32`, little-endian). Spec §6.6.
    pub(crate) const PLANE: usize = 72;
    /// Offset of `method` (`u32`, little-endian). Spec §6.6.
    pub(crate) const METHOD: usize = 100;
    /// Offset of `option` (`u32`, little-endian). Spec §6.6.
    pub(crate) const OPTION: usize = 128;
    /// Offset of `side` (`u32`, little-endian). Spec §6.6.
    pub(crate) const SIDE: usize = 156;
    /// Offset of `target` (`u32`, little-endian). Spec §6.6.
    pub(crate) const TARGET: usize = 184;
}

/// Byte offsets for the `feature_reference` record.
///
/// Spec §8.1. Record length 12 B.
pub(crate) mod feature_reference {
    /// Record length in bytes. Spec §8.1.
    pub(crate) const LEN: usize = 12;
    /// Offset of `marker` (`u32`, little-endian). Spec §8.1.
    pub(crate) const MARKER: usize = 0;
    /// Stated value of `marker` (`u32`). Spec §8.1.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0010;
    /// Offset of `flags` (`u32`, little-endian). Spec §8.1.
    pub(crate) const FLAGS: usize = 4;
    /// Stated value of `flags` (`u32`). Spec §8.1.
    pub(crate) const FLAGS_VALUE: u32 = 0x8000_0000;
    /// Offset of `object` (`u32`, little-endian). Spec §8.1.
    pub(crate) const OBJECT: usize = 8;
}

/// Byte offsets for the `proxy_line` record.
///
/// Spec §7.6. Record length 65 B.
pub(crate) mod proxy_line {
    /// Stated value of `kind` (`u8`). Spec §7.6.
    pub(crate) const KIND_VALUE: u8 = 3;
    /// Offset of `start` (`f64[3]`, little-endian). Spec §7.6.
    pub(crate) const START: usize = 1;
    /// Offset of `direction` (`f64[3]`, little-endian). Spec §7.6.
    pub(crate) const DIRECTION: usize = 25;
    /// Offset of `length` (`f64`, little-endian). Spec §7.6.
    pub(crate) const LENGTH: usize = 57;
}

/// Byte offsets for the `sweep_proxy_slots` record.
///
/// Spec §5.4. Record length 476 B.
pub(crate) mod sweep_proxy_slots {
    /// Offset of `source` (`u32`, little-endian). Spec §5.4.
    pub(crate) const SOURCE: usize = 472;
}

/// Byte offsets for the `split_face_slots` record.
///
/// Spec §6.8. Record length 248 B.
pub(crate) mod split_face_slots {
    /// Offset of `faces` (`u32`, little-endian). Spec §6.8.
    pub(crate) const FACES: usize = 72;
    /// Offset of `tool` (`u32`, little-endian). Spec §6.8.
    pub(crate) const TOOL: usize = 104;
    /// Offset of `target` (`u32`, little-endian). Spec §6.8.
    pub(crate) const TARGET: usize = 244;
}

/// Byte offsets for the `proxy_design_body_name` record.
///
/// Spec §7.6. Record length 25 B.
pub(crate) mod proxy_design_body_name {
    /// Record length in bytes. Spec §7.6.
    #[cfg(test)]
    pub(crate) const LEN: usize = 25;
    /// Offset of `identifier` (`u32`, little-endian). Spec §7.6.
    pub(crate) const IDENTIFIER: usize = 21;
}

/// Byte offsets for the `multibody_slots` record.
///
/// Spec §6.7. Record length 240 B.
pub(crate) mod multibody_slots {
    /// Offset of `first_body` (`u32`, little-endian). Spec §6.7.
    pub(crate) const FIRST_BODY: usize = 72;
    /// Offset of `second_input` (`u32`, little-endian). Spec §6.7.
    pub(crate) const SECOND_INPUT: usize = 104;
    /// Offset of `operation` (`u32`, little-endian). Spec §6.7.
    pub(crate) const OPERATION: usize = 124;
    /// Offset of `option` (`u32`, little-endian). Spec §6.7.
    pub(crate) const OPTION: usize = 152;
    /// Offset of `flag_a` (`u32`, little-endian). Spec §6.7.
    pub(crate) const FLAG_A: usize = 180;
    /// Offset of `flag_b` (`u32`, little-endian). Spec §6.7.
    pub(crate) const FLAG_B: usize = 208;
}

/// Byte offsets for the `sketch_relation` record.
///
/// Spec §5.2. Record length 20 B.
pub(crate) mod sketch_relation {
    /// Offset of `first` (`u32`, little-endian). Spec §5.2.
    pub(crate) const FIRST: usize = 8;
    /// Offset of `second` (`u32`, little-endian). Spec §5.2.
    pub(crate) const SECOND: usize = 12;
    /// Offset of `selector` (`u32`, little-endian). Spec §5.2.
    pub(crate) const SELECTOR: usize = 16;
}

/// Byte offsets for the `sketch_dimension` record.
///
/// Spec §5.2. Record length 210 B.
pub(crate) mod sketch_dimension {
    /// Offset of `kind` (`u16`, little-endian). Spec §5.2.
    pub(crate) const KIND: usize = 8;
    /// Offset of `marker` (`u32`, little-endian). Spec §5.2.
    pub(crate) const MARKER: usize = 144;
    /// Stated value of `marker` (`u32`). Spec §5.2.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §5.2.
    pub(crate) const TARGET: usize = 148;
    /// Offset of `value` (`f64`, little-endian). Spec §5.2.
    pub(crate) const VALUE: usize = 202;
}

/// Byte offsets for the `sketch_dimension_radius` record.
///
/// Spec §5.2. Record length 206 B.
pub(crate) mod sketch_dimension_radius {
    /// Offset of `kind` (`u16`, little-endian). Spec §5.2.
    pub(crate) const KIND: usize = 8;
    /// Offset of `marker` (`u32`, little-endian). Spec §5.2.
    pub(crate) const MARKER: usize = 140;
    /// Stated value of `marker` (`u32`). Spec §5.2.
    pub(crate) const MARKER_VALUE: u32 = 0x0000_0001;
    /// Offset of `target` (`u32`, little-endian). Spec §5.2.
    pub(crate) const TARGET: usize = 144;
    /// Offset of `value` (`f64`, little-endian). Spec §5.2.
    pub(crate) const VALUE: usize = 198;
}

/// Byte offsets for the `sketch_hole_radius` record.
///
/// Spec §5.2. Record length 74 B.
pub(crate) mod sketch_hole_radius {
    /// Offset of `radius` (`f64`, little-endian). Spec §5.2.
    pub(crate) const RADIUS: usize = 66;
}

/// Byte offsets for the `early_navigator_view` record.
///
/// Spec §4.1.1. Record length 186 B.
pub(crate) mod early_navigator_view {
    /// Record length in bytes. Spec §4.1.1.
    pub(crate) const LEN: usize = 186;
    /// Offset of `name_count` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const NAME_COUNT: usize = 107;
    /// Offset of `name` (`bytes[31]`). Spec §4.1.1.
    pub(crate) const NAME: usize = 111;
    /// Stated value of `name` (`bytes[31]`). Spec §4.1.1.
    pub(crate) const NAME_VALUE: [u8; 31] = *b"JMFeatureNavigatorPartModified\0";
    /// Offset of `reference_marker` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const REFERENCE_MARKER: usize = 174;
    /// Offset of `reference_scope` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const REFERENCE_SCOPE: usize = 178;
    /// Offset of `graphic_support` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const GRAPHIC_SUPPORT: usize = 182;
}

/// Byte offsets for the `early_part_function` record.
///
/// Spec §4.1.1. Record length 136 B.
pub(crate) mod early_part_function {
    /// Offset of `block_count` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const BLOCK_COUNT: usize = 132;
}

/// Byte offsets for the `early_construction_function` record.
///
/// Spec §4.1.1. Record length 140 B.
pub(crate) mod early_construction_function {
    /// Offset of `block_count` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const BLOCK_COUNT: usize = 136;
}

/// Byte offsets for the `early_group_function` record.
///
/// Spec §4.1.1. Record length 327 B.
pub(crate) mod early_group_function {
    /// Offset of `first_count` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const FIRST_COUNT: usize = 224;
    /// Offset of `last_count` (`u32`, little-endian). Spec §4.1.1.
    pub(crate) const LAST_COUNT: usize = 323;
}

/// Byte offsets for the `early_dimension` record.
///
/// Spec §6.1. Record length 332 B.
pub(crate) mod early_dimension {
    /// Record length in bytes. Spec §6.1.
    pub(crate) const LEN: usize = 332;
    /// Offset of `value` (`f64`, little-endian). Spec §6.1.
    pub(crate) const VALUE: usize = 142;
}

/// Byte offsets for the `early_dimension_compact` record.
///
/// Spec §6.1. Record length 296 B.
pub(crate) mod early_dimension_compact {
    /// Record length in bytes. Spec §6.1.
    pub(crate) const LEN: usize = 296;
    /// Offset of `value` (`f64`, little-endian). Spec §6.1.
    pub(crate) const VALUE: usize = 130;
}

/// Byte offsets for the `early_dimension_short` record.
///
/// Spec §6.1. Record length 325 B.
pub(crate) mod early_dimension_short {
    /// Record length in bytes. Spec §6.1.
    pub(crate) const LEN: usize = 325;
    /// Offset of `value` (`f64`, little-endian). Spec §6.1.
    pub(crate) const VALUE: usize = 142;
}

/// Byte offsets for the `early_dimension_short_compact` record.
///
/// Spec §6.1. Record length 289 B.
pub(crate) mod early_dimension_short_compact {
    /// Record length in bytes. Spec §6.1.
    pub(crate) const LEN: usize = 289;
    /// Offset of `value` (`f64`, little-endian). Spec §6.1.
    pub(crate) const VALUE: usize = 130;
}

/// Byte offsets for the `early_profile_members` record.
///
/// Spec §6.1. Record length 152 B.
pub(crate) mod early_profile_members {
    /// Offset of `members` (`u32`, little-endian). Spec §6.1.
    pub(crate) const MEMBERS: usize = 148;
}

/// Byte offsets for the `early_base_tab_operands` record.
///
/// Spec §10.2. Record length 128 B.
///
/// ```text
/// Offsets are relative to the end of the counted function name.
/// ```
pub(crate) mod early_base_tab_operands {
    /// Offset of `profile` (`u32`, little-endian). Spec §10.2.
    pub(crate) const PROFILE: usize = 68;
    /// Offset of `thickness` (`u32`, little-endian). Spec §10.2.
    pub(crate) const THICKNESS: usize = 96;
    /// Offset of `side` (`u32`, little-endian). Spec §10.2.
    pub(crate) const SIDE: usize = 124;
}

/// Byte offsets for the `early_mirror_operands` record.
///
/// Spec §8.2. Record length 72 B.
///
/// ```text
/// Offsets are relative to the end of the counted function name.
/// ```
pub(crate) mod early_mirror_operands {
    /// Offset of `seed` (`u32`, little-endian). Spec §8.2.
    pub(crate) const SEED: usize = 40;
    /// Offset of `plane` (`u32`, little-endian). Spec §8.2.
    pub(crate) const PLANE: usize = 68;
}

/// Byte offsets for the `early_base_contour_operands` record.
///
/// Spec §10.8. Record length 212 B.
///
/// ```text
/// Offsets are relative to the end of the counted function name.
/// ```
pub(crate) mod early_base_contour_operands {
    /// Offset of `thickness` (`u32`, little-endian). Spec §10.8.
    pub(crate) const THICKNESS: usize = 96;
    /// Offset of `material_side` (`u32`, little-endian). Spec §10.8.
    pub(crate) const MATERIAL_SIDE: usize = 124;
    /// Offset of `extent_kind` (`u32`, little-endian). Spec §10.8.
    pub(crate) const EXTENT_KIND: usize = 152;
    /// Offset of `extent_side` (`u32`, little-endian). Spec §10.8.
    pub(crate) const EXTENT_SIDE: usize = 180;
    /// Offset of `depth` (`u32`, little-endian). Spec §10.8.
    pub(crate) const DEPTH: usize = 208;
}

/// Byte offsets for the `early_attached_contour_operands` record.
///
/// Spec §10.8. Record length 212 B.
///
/// ```text
/// Offsets are relative to the end of the counted function name.
/// ```
pub(crate) mod early_attached_contour_operands {
    /// Offset of `edge` (`u32`, little-endian). Spec §10.8.
    pub(crate) const EDGE: usize = 96;
    /// Offset of `material_side` (`u32`, little-endian). Spec §10.8.
    pub(crate) const MATERIAL_SIDE: usize = 124;
    /// Offset of `thickness` (`u32`, little-endian). Spec §10.8.
    pub(crate) const THICKNESS: usize = 152;
    /// Offset of `extent_kind` (`u32`, little-endian). Spec §10.8.
    pub(crate) const EXTENT_KIND: usize = 180;
    /// Offset of `extent_side` (`u32`, little-endian). Spec §10.8.
    pub(crate) const EXTENT_SIDE: usize = 208;
}

/// Byte offsets for the `early_pattern_members` record.
///
/// Spec §5.3. Record length 16 B.
pub(crate) mod early_pattern_members {
    /// Offset of `count` (`u32`, little-endian). Spec §5.3.
    pub(crate) const COUNT: usize = 12;
}

/// Byte offsets for the `early_pattern_first_member` record.
///
/// Spec §5.3. Record length 20 B.
pub(crate) mod early_pattern_first_member {
    /// Offset of `members` (`u32`, little-endian). Spec §5.3.
    pub(crate) const MEMBERS: usize = 16;
}

/// Byte offsets for the `early_pattern_parameters` record.
///
/// Spec §8.1. Record length 42 B.
pub(crate) mod early_pattern_parameters {
    /// Offset of `kind` (`u32`, little-endian). Spec §8.1.
    pub(crate) const KIND: usize = 6;
    /// Offset of `first_count` (`u32`, little-endian). Spec §8.1.
    pub(crate) const FIRST_COUNT: usize = 18;
    /// Offset of `second_count` (`u32`, little-endian). Spec §8.1.
    pub(crate) const SECOND_COUNT: usize = 22;
    /// Offset of `first_step` (`f64`, little-endian). Spec §8.1.
    pub(crate) const FIRST_STEP: usize = 26;
    /// Offset of `second_step` (`f64`, little-endian). Spec §8.1.
    pub(crate) const SECOND_STEP: usize = 34;
}

/// Byte offsets for the `straight_edge_proxy` record.
///
/// Spec §7.6. Record length 559 B.
pub(crate) mod straight_edge_proxy {
    /// Record length in bytes. Spec §7.6.
    pub(crate) const LEN: usize = 559;
    /// Offset of `marker` (`u32`, little-endian). Spec §7.6.
    pub(crate) const MARKER: usize = 360;
    /// Offset of `flags` (`u32`, little-endian). Spec §7.6.
    pub(crate) const FLAGS: usize = 364;
    /// Offset of `creating_feature` (`u32`, little-endian). Spec §7.6.
    pub(crate) const CREATING_FEATURE: usize = 368;
}
