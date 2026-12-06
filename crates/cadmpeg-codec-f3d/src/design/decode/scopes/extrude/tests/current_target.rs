// SPDX-License-Identifier: Apache-2.0
use crate::layout::current_extrude_face_target_payload as target;
use crate::records::feature::extrude::{DesignExtrudeExtent, DesignExtrudePrologue};

#[test]
fn current_two_face_extent_uses_payload_field_before_terminal_zero() {
    let mut bytes = vec![0; 240];
    bytes[28..32].copy_from_slice(&4u32.to_le_bytes());
    bytes[32..36].copy_from_slice(&2u32.to_le_bytes());
    bytes[46..54].copy_from_slice(&1f64.to_le_bytes());
    let first = 77;
    bytes[first..first + 4].copy_from_slice(&2u32.to_le_bytes());
    bytes[first + target::TARGET_OPTION..first + target::TARGET_OPTION + 4]
        .copy_from_slice(&1u32.to_le_bytes());
    let second = first + target::SECOND_SIDE_EXTENT;
    bytes[second..second + 4].copy_from_slice(&2u32.to_le_bytes());
    let parse =
        |bytes: &[u8]| super::super::exact_current_extrude_prologue(bytes, 0, 220, &[], false);
    let parsed = parse(&bytes).unwrap();
    assert!(matches!(
        parsed,
        DesignExtrudePrologue::ReferenceAware {
            side_extent_discriminators: [2, 2],
            side_extent_discriminator_offsets: [77, 100],
            extent: DesignExtrudeExtent::TwoSidedToFaces,
            ..
        }
    ));
    bytes[second..second + 4].copy_from_slice(&1u32.to_le_bytes());
    assert!(parse(&bytes).is_none());
    bytes[second..second + 4].copy_from_slice(&2u32.to_le_bytes());
    bytes[first + target::TARGET_OPTION..first + target::TARGET_OPTION + 4].fill(0);
    assert!(parse(&bytes).is_none());
}

#[test]
fn offset_24_prologue_decodes_operation_and_distance() {
    let mut bytes = vec![0; 120];
    bytes[24..28].copy_from_slice(&4u32.to_le_bytes());
    bytes[28..32].copy_from_slice(&1u32.to_le_bytes());
    bytes[32..36].copy_from_slice(&2u32.to_le_bytes());
    bytes[37] = 1;
    bytes[42..50].copy_from_slice(&1f64.to_le_bytes());
    bytes[73..77].copy_from_slice(&1u32.to_le_bytes());
    let parse =
        |bytes: &[u8]| super::super::exact_current_extrude_prologue(bytes, 0, 100, &[], false);
    let parsed = parse(&bytes).unwrap();
    assert!(matches!(
        parsed,
        DesignExtrudePrologue::ReferenceAware {
            operation: crate::records::feature::extrude::DesignExtrudeOperation::NewBody,
            operation_offset: 24,
            extent: DesignExtrudeExtent::OneSidedDistance,
            ..
        }
    ));
}

#[test]
fn offset_23_prologue_decodes_operation_and_distance() {
    let mut bytes = vec![0; 120];
    bytes[23..27].copy_from_slice(&2u32.to_le_bytes());
    bytes[27..31].copy_from_slice(&1u32.to_le_bytes());
    bytes[31..35].copy_from_slice(&2u32.to_le_bytes());
    bytes[36] = 1;
    bytes[41..49].copy_from_slice(&1f64.to_le_bytes());
    bytes[72..76].copy_from_slice(&1u32.to_le_bytes());
    let parse =
        |bytes: &[u8]| super::super::exact_current_extrude_prologue(bytes, 0, 100, &[], false);
    let parsed = parse(&bytes).unwrap();
    assert!(matches!(
        parsed,
        DesignExtrudePrologue::ReferenceAware {
            operation: crate::records::feature::extrude::DesignExtrudeOperation::Cut,
            operation_offset: 23,
            extent: DesignExtrudeExtent::OneSidedDistance,
            ..
        }
    ));
    bytes[22] = 1;
    assert!(parse(&bytes).is_none());
}

#[test]
fn repeated_ordinal_recipe_targets_read_the_second_extent_before_the_taper() {
    use crate::layout::repeated_ordinal_extrude_recipe_target_payload as recipe;
    let mut bytes = vec![0; 240];
    bytes[28..32].copy_from_slice(&4u32.to_le_bytes());
    bytes[32..36].copy_from_slice(&2u32.to_le_bytes());
    bytes[46..54].copy_from_slice(&1f64.to_le_bytes());
    let references: Vec<u32> = (100..111).collect();
    bytes[76] = 1;
    bytes[77..81].copy_from_slice(&references[4].to_le_bytes());
    bytes[87..91].copy_from_slice(&4u32.to_le_bytes());
    let first = 92;
    for (offset, value) in [
        (recipe::FIRST_SIDE_EXTENT, 2u32),
        (recipe::FIRST_CONTROL, 1),
        (recipe::SECOND_CONTROL, 4),
        (recipe::SECOND_SIDE_EXTENT, 2),
    ] {
        bytes[first + offset..first + offset + 4].copy_from_slice(&value.to_le_bytes());
    }
    bytes[first + recipe::SECOND_TAPER_REFERENCE] = 1;
    bytes[first + recipe::SECOND_TAPER_REFERENCE + 1..first + recipe::SECOND_TAPER_REFERENCE + 5]
        .copy_from_slice(&references[9].to_le_bytes());
    let parse = |bytes: &[u8]| {
        super::super::exact_current_extrude_prologue(bytes, 0, 220, &references, false)
    };
    let decoded = parse(&bytes).unwrap();
    assert!(super::super::is_recipe_target_pair(decoded));
    assert!(matches!(decoded, DesignExtrudePrologue::ReferenceAware {
        extent: DesignExtrudeExtent::TwoSidedToFaces,
        side_extent_discriminators: [2, 2],
        side_extent_discriminator_offsets: [92, 106],
        first_side_target_ordinal: Some(target), ..
    } if target.scope_reference_ordinal == 4));
    for offset in [
        recipe::FIRST_CONTROL,
        recipe::SECOND_CONTROL,
        recipe::ZERO_RUN_2,
        recipe::SECOND_SIDE_EXTENT,
        recipe::SECOND_TAPER_REFERENCE,
    ] {
        let mut changed = bytes.clone();
        changed[first + offset] ^= 8;
        assert!(!parse(&changed).is_some_and(super::super::is_recipe_target_pair));
    }
}
