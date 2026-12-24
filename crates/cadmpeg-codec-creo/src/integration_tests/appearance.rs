// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::appearance::AppearanceTarget;
use cadmpeg_test_support::EditableDecodeResult;

use super::{assert_valid, closed_plane_payload, decode};
use crate::loss::CreoLossCode;
use crate::test_support::appearance::{color_table, element_colors, BLUE, CONSTANT_BLACK, RED};
use crate::test_support::build_prt;

const CHANNEL_TOLERANCE: f64 = 1.0e-12;

const APPEARANCE_CODES: [CreoLossCode; 10] = [
    CreoLossCode::AppearanceTableUnread,
    CreoLossCode::AppearanceElementUnresolved,
    CreoLossCode::AppearanceColorUnresolved,
    CreoLossCode::AppearanceColorConstantInferred,
    CreoLossCode::AppearanceColorIndexInvalid,
    CreoLossCode::AppearanceColorIndexBaseAssumed,
    CreoLossCode::AppearanceSideAssumed,
    CreoLossCode::AppearanceSideUnresolved,
    CreoLossCode::AppearanceSplitSurfaceAssumed,
    CreoLossCode::AppearanceComponentUnresolved,
];

/// A tetrahedron with the faces 1 to 4 and the neutral section `neutral`.
fn part(neutral: Vec<u8>) -> EditableDecodeResult {
    decode(build_prt(
        "appearance",
        &[("VisibGeom", closed_plane_payload()), ("NeuPrtSld", neutral)],
    ))
}

fn colored_part(colors: &[&[u8]], elements: &[(u16, &[u8; 2])]) -> EditableDecodeResult {
    part([color_table(colors), element_colors(elements)].concat())
}

/// The appearance losses of a decode, in code order.
fn charged(result: &EditableDecodeResult) -> Vec<CreoLossCode> {
    APPEARANCE_CODES
        .into_iter()
        .filter(|code| {
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code == code.kind())
        })
        .collect()
}

/// The faces with a color, and the channels of each color.
fn face_colors(result: &EditableDecodeResult) -> Vec<(&str, [f64; 3])> {
    let model = &result.ir().model;
    model
        .appearance_bindings
        .iter()
        .map(|binding| {
            let AppearanceTarget::Face(face) = &binding.target.entity else {
                panic!("a face target: {binding:?}");
            };
            let color = model
                .appearances
                .iter()
                .find(|appearance| appearance.id == binding.appearance)
                .and_then(|appearance| appearance.base_color)
                .expect("a stated color");
            (face.as_str(), [color.r(), color.g(), color.b()])
        })
        .collect()
}

fn assert_face_colors(result: &EditableDecodeResult, expected: &[(&str, [f64; 3])]) {
    let actual = face_colors(result);
    assert_eq!(actual.len(), expected.len(), "{actual:?}");
    for ((face, channels), (expected_face, expected_channels)) in actual.iter().zip(expected) {
        assert_eq!(face, expected_face);
        for (channel, expected) in channels.iter().zip(expected_channels) {
            assert!((channel - expected).abs() <= CHANNEL_TOLERANCE, "{actual:?}");
        }
    }
}

const RED_CHANNELS: [f64; 3] = [0.85, 0.55, 0.55];
const BLUE_CHANNELS: [f64; 3] = [0.0, 0.25, 1.0];

#[test]
fn stored_face_colors_become_appearances_and_bindings() {
    let result = colored_part(&[RED], &[(1, b"\x00\x00")]);
    assert_face_colors(&result, &[("creo:visibgeom:face#1", RED_CHANNELS)]);
    assert_eq!(
        result.ir().model.appearance_bindings[0]
            .source_entity_id
            .as_deref(),
        Some("1")
    );
    assert_eq!(
        charged(&result),
        [CreoLossCode::AppearanceColorIndexBaseAssumed]
    );
    assert_valid(&result);
}

#[test]
fn two_faces_share_the_appearance_of_one_table_row() {
    let result = colored_part(
        &[RED, BLUE],
        &[(1, b"\x00\x00"), (2, b"\x00\x00"), (3, b"\x01\x01")],
    );
    assert_eq!(result.ir().model.appearances.len(), 2);
    assert_face_colors(
        &result,
        &[
            ("creo:visibgeom:face#1", RED_CHANNELS),
            ("creo:visibgeom:face#2", RED_CHANNELS),
            ("creo:visibgeom:face#3", BLUE_CHANNELS),
        ],
    );
    assert_eq!(
        charged(&result),
        [
            CreoLossCode::AppearanceColorConstantInferred,
            CreoLossCode::AppearanceColorIndexBaseAssumed,
        ]
    );
    assert_valid(&result);
}

#[test]
fn a_color_on_one_side_slot_is_stated_with_a_loss() {
    let result = colored_part(&[RED], &[(4, b"\x00\xf6")]);
    assert_face_colors(&result, &[("creo:visibgeom:face#4", RED_CHANNELS)]);
    assert_eq!(
        charged(&result),
        [
            CreoLossCode::AppearanceColorIndexBaseAssumed,
            CreoLossCode::AppearanceSideAssumed,
        ]
    );
}

#[test]
fn an_index_outside_the_color_table_colors_no_face() {
    let result = colored_part(&[RED], &[(1, b"\x01\x01")]);
    assert_face_colors(&result, &[]);
    assert!(result.ir().model.appearances.is_empty());
    assert_eq!(charged(&result), [CreoLossCode::AppearanceColorIndexInvalid]);
}

#[test]
fn a_black_that_only_constants_state_colors_no_face() {
    let result = colored_part(&[CONSTANT_BLACK], &[(1, b"\x00\x00")]);
    assert_face_colors(&result, &[]);
    assert_eq!(charged(&result), [CreoLossCode::AppearanceColorUnresolved]);
}

#[test]
fn element_colors_without_a_readable_color_table_are_reported() {
    for neutral in [
        element_colors(&[(1, b"\x00\x00")]),
        [
            b"\xe0\x00color_tab\0\xf8\x01\x0a".to_vec(),
            element_colors(&[(1, b"\x00\x00")]),
        ]
        .concat(),
    ] {
        let result = part(neutral);
        assert_face_colors(&result, &[]);
        assert_eq!(charged(&result), [CreoLossCode::AppearanceTableUnread]);
    }
}

#[test]
fn a_part_without_element_colors_has_no_color_and_no_loss() {
    for neutral in [Vec::new(), color_table(&[RED])] {
        let result = part(neutral);
        assert_face_colors(&result, &[]);
        assert!(result.ir().model.appearances.is_empty());
        assert!(charged(&result).is_empty());
    }
}

/// The color scheme colors the window of the program, not the part.
#[test]
fn a_color_scheme_colors_no_face() {
    let scheme = b"\xe0\x00color_scheme_ptr\0\xe3\xe0\x01ent_idx\0\xf8\x02\x01\x02\xe0\x01ent_col_idx\0\xf8\x02\x00\x01\xf1";
    let scheme_new = b"\xe0\x00color_scheme_ptr_new\0\xe3\xe0\x01p_ent_idx\0\xf8\x02\x01\x02\xe0\x01p_ent_col_idx\0\xf8\x02\x00\x01\xf1";
    let result = decode(build_prt(
        "scheme",
        &[
            ("VisibGeom", closed_plane_payload()),
            ("NeuPrtSld", color_table(&[RED])),
            ("ColorSchemeInfo", scheme.to_vec()),
            ("ColorSchemeInfoNew", scheme_new.to_vec()),
        ],
    ));
    assert_face_colors(&result, &[]);
    assert!(result.ir().model.appearances.is_empty());
    assert!(charged(&result).is_empty());
}

/// The 109 element-color records of the part name identifiers that no
/// surface row of the file has.
pub(super) fn nist_ctc_01_element_colors_name_no_face(result: &EditableDecodeResult) {
    assert!(result.ir().model.appearances.is_empty());
    assert!(result.ir().model.appearance_bindings.is_empty());
    assert_eq!(charged(result), [CreoLossCode::AppearanceElementUnresolved]);
    let note = result
        .report()
        .losses
        .iter()
        .find(|loss| loss.code == CreoLossCode::AppearanceElementUnresolved.kind())
        .expect("one note");
    assert!(note.message.starts_with("109 element-color record(s)"));
}
