// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::design::units::UnitSymbol;

use super::{property_sets, unit_system, Property, Value};
use crate::test_support::{property_set, property_set_of_form, RecordValue};

fn sets(bytes: &[u8]) -> Vec<super::PropertySet> {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::default();
    let (ctx, _) = DecodeContext::from_root_bytes(bytes, &arena, &policy).unwrap();
    let sets = property_sets(&ctx, bytes);
    ctx.finish_session().unwrap();
    sets
}

fn units(length: u32, angle: u32) -> Vec<u8> {
    property_set(
        2,
        &[
            ("DefaultDistancePrimary", RecordValue::Word(2, length)),
            ("DefaultDistancePrecision", RecordValue::Word(2, 2)),
            ("DefaultAnglePrimary", RecordValue::Word(2, angle)),
            ("StorePreview", RecordValue::Word(6, 1)),
            ("StepValue", RecordValue::Real(0.01)),
            ("PartStyle", RecordValue::Word(1, 5)),
        ],
    )
}

#[test]
fn property_set_walks_every_value_type() {
    let found = sets(&units(61, 357));
    assert_eq!(found.len(), 1);
    assert_eq!(found[0].index, 2);
    assert_eq!(found[0].properties.len(), 6);
    assert_eq!(
        found[0].properties[4],
        Property {
            name: "StepValue".into(),
            value: Value::Real(0.01),
        }
    );
    assert_eq!(found[0].properties[5].value, Value::Word(5));
}

#[test]
fn length_and_angle_codes_select_the_unit_system() {
    let lengths = [
        (59, UnitSymbol::M),
        (60, UnitSymbol::Nm),
        (61, UnitSymbol::Mm),
        (62, UnitSymbol::Cm),
        (63, UnitSymbol::Km),
        (64, UnitSymbol::In),
        (361, UnitSymbol::In),
        (65, UnitSymbol::Ft),
        (360, UnitSymbol::Ft),
        (66, UnitSymbol::Yd),
        (67, UnitSymbol::Mi),
    ];
    let angles = [
        (77, UnitSymbol::Rad),
        (78, UnitSymbol::Deg),
        (357, UnitSymbol::Deg),
        (79, UnitSymbol::Arcmin),
        (358, UnitSymbol::Arcmin),
        (80, UnitSymbol::Arcsec),
        (359, UnitSymbol::Arcsec),
        (81, UnitSymbol::Grad),
    ];
    for (code, unit) in lengths {
        for (angle, angle_unit) in angles {
            let mut losses = Vec::new();
            let system = unit_system(&sets(&units(code, angle)), &mut losses).unwrap();
            assert_eq!(system.length, unit);
            assert_eq!(system.angle, Some(angle_unit));
            assert!(losses.is_empty());
        }
    }
}

#[test]
fn unit_without_neutral_symbol_is_a_loss() {
    for code in [68, 69, 70, 71, 72, 74, 76] {
        let mut losses = Vec::new();
        assert!(unit_system(&sets(&units(code, 357)), &mut losses).is_none());
        assert_eq!(losses.len(), 1);
        assert_eq!(losses[0].code.local_code(), "units.not-neutral");
    }
}

#[test]
fn unknown_unit_code_is_a_loss() {
    let mut losses = Vec::new();
    assert!(unit_system(&sets(&units(1000, 357)), &mut losses).is_none());
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code.local_code(), "units.code-unknown");
}

#[test]
fn malformed_set_is_skipped_and_a_later_set_is_read() {
    // A set whose second record has an unknown value type does not walk;
    // the following set still yields the unit system.
    let mut bytes = property_set(
        1,
        &[
            ("First", RecordValue::Word(2, 0)),
            ("Second", RecordValue::Word(9, 0)),
        ],
    );
    bytes.extend(units(64, 77));
    let found = sets(&bytes);
    assert_eq!(found.len(), 1);
    let mut losses = Vec::new();
    let system = unit_system(&found, &mut losses).unwrap();
    assert_eq!(
        (system.length, system.angle),
        (UnitSymbol::In, Some(UnitSymbol::Rad))
    );
}

#[test]
fn only_the_set_with_index_2_states_the_document_units() {
    // §2.2: the set with index 2 stores the document units. An earlier set
    // with another index that stores the same record names does not.
    let mut bytes = property_set(
        1,
        &[
            ("DefaultDistancePrimary", RecordValue::Word(2, 64)),
            ("DefaultAnglePrimary", RecordValue::Word(2, 77)),
        ],
    );
    bytes.extend(units(61, 357));
    let found = sets(&bytes);
    assert_eq!(found.len(), 2);
    let mut losses = Vec::new();
    let system = unit_system(&found, &mut losses).unwrap();
    assert_eq!(
        (system.length, system.angle),
        (UnitSymbol::Mm, Some(UnitSymbol::Deg))
    );
    assert!(losses.is_empty());
}

#[test]
fn a_set_with_another_index_states_no_document_units() {
    let bytes = property_set(
        1,
        &[
            ("DefaultDistancePrimary", RecordValue::Word(2, 61)),
            ("DefaultAnglePrimary", RecordValue::Word(2, 357)),
        ],
    );
    let mut losses = Vec::new();
    assert!(unit_system(&sets(&bytes), &mut losses).is_none());
    assert_eq!(losses[0].code.local_code(), "units.unread");
}

#[test]
fn truncated_set_yields_no_set() {
    let bytes = units(61, 357);
    assert!(sets(&bytes[..bytes.len() - 3]).is_empty());
}

#[test]
fn missing_length_record_is_a_loss() {
    let bytes = property_set(2, &[("DefaultAnglePrimary", RecordValue::Word(2, 357))]);
    let mut losses = Vec::new();
    assert!(unit_system(&sets(&bytes), &mut losses).is_none());
    assert_eq!(losses[0].code.local_code(), "units.unread");
}

#[test]
fn set_form_does_not_change_the_record_grammar() {
    for form in [0, 1, 2] {
        let bytes = property_set_of_form(
            form,
            2,
            &[
                ("DefaultDistancePrimary", RecordValue::Word(2, 62)),
                ("DefaultAnglePrimary", RecordValue::Word(2, 357)),
            ],
        );
        let mut losses = Vec::new();
        let system = unit_system(&sets(&bytes), &mut losses).unwrap();
        assert_eq!(system.length, UnitSymbol::Cm);
    }
}

#[test]
fn missing_angle_keeps_the_length_unit() {
    let bytes = property_set(2, &[("DefaultDistancePrimary", RecordValue::Word(2, 61))]);
    let mut losses = Vec::new();
    let system = unit_system(&sets(&bytes), &mut losses).unwrap();
    assert_eq!(system.length, UnitSymbol::Mm);
    assert_eq!(system.angle, None);
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code.local_code(), "units.unread");
}

#[test]
fn unknown_angle_keeps_the_length_unit() {
    let mut losses = Vec::new();
    let system = unit_system(&sets(&units(61, 1000)), &mut losses).unwrap();
    assert_eq!(system.length, UnitSymbol::Mm);
    assert_eq!(system.angle, None);
    assert_eq!(losses.len(), 1);
    assert_eq!(losses[0].code.local_code(), "units.code-unknown");
}

fn padded_units(padding: usize, length: u32, angle: u32) -> Vec<u8> {
    let mut bytes = vec![0, 0, 0, 0, 0x51, 0x51, 0, 0];
    bytes.extend(2u32.to_le_bytes());
    bytes.extend(2u32.to_le_bytes());
    for (name, code) in [
        ("DefaultDistancePrimary", length),
        ("DefaultAnglePrimary", angle),
    ] {
        for word in name.encode_utf16().chain(std::iter::once(0)) {
            bytes.extend(word.to_le_bytes());
        }
        bytes.resize(bytes.len() + padding, 0);
        bytes.extend(1u32.to_le_bytes());
        bytes.extend(2u32.to_le_bytes());
        bytes.extend(code.to_le_bytes());
    }
    bytes
}

#[test]
fn padded_primary_units_use_integer_codes_after_the_pair() {
    for padding in [124, 132, 184] {
        for angle in [78, 357] {
            let mut losses = Vec::new();
            let system =
                unit_system(&sets(&padded_units(padding, 64, angle)), &mut losses).unwrap();
            assert_eq!(
                (system.length, system.angle),
                (UnitSymbol::In, Some(UnitSymbol::Deg))
            );
            assert!(losses.is_empty());
        }
    }
}

#[test]
fn padded_units_keep_unknown_code_losses() {
    let mut losses = Vec::new();
    assert!(unit_system(&sets(&padded_units(124, 1000, 357)), &mut losses).is_none());
    assert_eq!(losses[0].code.local_code(), "units.code-unknown");
}

#[test]
fn padded_units_require_complete_frames_in_set_two() {
    let bytes = padded_units(124, 64, 357);
    assert!(sets(&bytes[..bytes.len() - 1]).is_empty());
    let mut other = bytes.clone();
    other[8..12].copy_from_slice(&1u32.to_le_bytes());
    assert!(sets(&other).is_empty());
    let mut bounded = bytes[..bytes.len() - 1].to_vec();
    bounded.extend(property_set(3, &[]));
    bounded.push(0);
    assert!(sets(&bounded).iter().all(|set| set.index != 2));
}

#[test]
fn typed_units_take_precedence_over_padded_units() {
    let mut bytes = padded_units(124, 64, 78);
    bytes.extend(units(61, 77));
    let mut losses = Vec::new();
    let system = unit_system(&sets(&bytes), &mut losses).unwrap();
    assert_eq!(
        (system.length, system.angle),
        (UnitSymbol::Mm, Some(UnitSymbol::Rad))
    );
    assert!(losses.is_empty());
}
