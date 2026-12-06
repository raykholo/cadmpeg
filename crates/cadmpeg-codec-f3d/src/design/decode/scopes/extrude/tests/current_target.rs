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
    assert_eq!(
        parse(&bytes).unwrap().extent(),
        Some(DesignExtrudeExtent::TwoSidedTargetToDistance)
    );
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
fn thin_wall_pair_reads_locations_and_nullable_owners() {
    let reference = |bytes: &mut [u8], at: usize, target: u32| {
        bytes[at] = 1;
        bytes[at + 1..at + 5].copy_from_slice(&target.to_le_bytes());
    };
    for locations in [[0u32, 0], [1, 1], [2, 2], [0, 1]] {
        let mut bytes = vec![0; 46];
        bytes[0] = 1;
        bytes[1..5].copy_from_slice(&locations[0].to_le_bytes());
        reference(&mut bytes, 5, 10);
        bytes[16..20].copy_from_slice(&locations[1].to_le_bytes());
        reference(&mut bytes, 20, 11);
        bytes[31..35].copy_from_slice(&1u32.to_le_bytes());
        reference(&mut bytes, 35, 12);
        assert_eq!(
            super::super::thin_wall_locations(&bytes, 0, 46, &[10, 11, 12]),
            Some(locations)
        );
        bytes[0] = 0;
        assert_eq!(
            super::super::thin_wall_locations(&bytes, 0, 46, &[10, 11, 12]),
            None
        );
    }
    let mut bytes = vec![0; 26];
    bytes[0] = 1;
    reference(&mut bytes, 5, 10);
    bytes[21..25].copy_from_slice(&1u32.to_le_bytes());
    bytes.resize(36, 0);
    reference(&mut bytes, 25, 12);
    assert_eq!(
        super::super::thin_wall_locations(&bytes, 0, 36, &[10, 12]),
        Some([0, 0])
    );
}
