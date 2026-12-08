// SPDX-License-Identifier: Apache-2.0

#[test]
fn sketch_constraint_mask_decodes_equal_length_bit() {
    let (kinds, unknown) = super::super::constraint_kinds_from_state(0x0000_0008);
    assert_eq!(kinds, [super::super::SketchConstraintKind::EqualLength]);
    assert_eq!(unknown, 0);
}

#[test]
fn zero_sketch_constraint_state_decodes_as_coincident() {
    let (kinds, unknown) = super::super::constraint_kinds_from_state(0);
    assert_eq!(kinds, [super::super::SketchConstraintKind::Coincident]);
    assert_eq!(unknown, 0);
}

use crate::records::sketch_relations::{
    SketchConstraintKind as Kind, SketchPatternCount, SketchPatternDefinition,
    SketchRelationDefinition,
};
use cadmpeg_ir::scalar::FiniteReal;

const KIND_BITS: [(u64, Kind); 20] = [
    (0x1, Kind::Coincident),
    (0x2, Kind::Colinear),
    (0x4, Kind::Concentric),
    (0x8, Kind::EqualLength),
    (0x10, Kind::Parallel),
    (0x20, Kind::Perpendicular),
    (0x40, Kind::Horizontal),
    (0x80, Kind::Vertical),
    (0x100, Kind::Tangent),
    (0x200, Kind::Curvature),
    (0x400, Kind::Symmetry),
    (0x800, Kind::Equal),
    (0x1000, Kind::Midpoint),
    (0x2000, Kind::Polygon),
    (0x1000_0000, Kind::CircularPattern),
    (0x2000_0000, Kind::RectangularPattern),
    (0x8000_0000, Kind::SplineGroup),
    (0x20_0000_0000, Kind::Offset),
    (0x100_0000_0000, Kind::TextFrame),
    (0x200_0000_0000, Kind::TextPath),
];

#[test]
fn each_documented_constraint_bit_decodes_to_its_kind_alone() {
    for (bit, kind) in KIND_BITS {
        let (kinds, unknown) = super::super::constraint_kinds_from_state(bit);
        assert_eq!(kinds, [kind], "bit {bit:#x}");
        assert_eq!(unknown, 0, "bit {bit:#x}");
    }
}

#[test]
fn undocumented_constraint_bits_are_reported_and_yield_no_kind() {
    for bit in [0x4000_u64, 0x1_0000, 0x4000_0000, 0x4000_0000_0000, 1 << 63] {
        let (kinds, unknown) = super::super::constraint_kinds_from_state(bit);
        assert!(kinds.is_empty(), "bit {bit:#x}");
        assert_eq!(unknown, bit);
    }
}

#[test]
fn undocumented_bit_beside_a_known_bit_keeps_the_known_kind() {
    let (kinds, unknown) = super::super::constraint_kinds_from_state(0x40 | 0x4000);
    assert_eq!(kinds, [Kind::Horizontal]);
    assert_eq!(unknown, 0x4000);
}

#[test]
fn combined_constraint_bits_decode_in_bit_order() {
    let (kinds, unknown) = super::super::constraint_kinds_from_state(0x1000 | 0x4 | 0x20_0000_0000);
    assert_eq!(kinds, [Kind::Concentric, Kind::Midpoint, Kind::Offset]);
    assert_eq!(unknown, 0);
}

#[test]
fn undocumented_only_state_does_not_select_the_coincident_default() {
    let (kinds, _) = super::super::constraint_kinds_from_state(0x4000);
    assert!(!kinds.contains(&Kind::Coincident));
}

fn circular() -> SketchPatternDefinition {
    SketchPatternDefinition::Circular {
        angle_parameter: None,
        count_parameter: None,
        evaluated_angle: FiniteReal::new(1.0).unwrap(),
        evaluated_count: SketchPatternCount::try_from(2).unwrap(),
    }
}

fn rectangular() -> SketchPatternDefinition {
    let direction = cadmpeg_core::json!({
        "evaluated_count": 2,
        "count_parameter": null,
        "direction": [1.0, 0.0, 0.0],
        "evaluated_distance": 1.0,
        "distance_parameter": null
    });
    let direction: crate::records::sketch_relations::SketchPatternDirection =
        cadmpeg_core::serde_erase::json::from_value(direction).unwrap();
    SketchPatternDefinition::Rectangular {
        directions: [direction.clone(), direction],
    }
}

fn text_frame() -> SketchPatternDefinition {
    SketchPatternDefinition::TextFrame { text_reference: 1 }
}

fn text_path() -> SketchPatternDefinition {
    SketchPatternDefinition::TextPath {
        text_reference: 1,
        glyph_transforms: Vec::new(),
    }
}

#[test]
fn definition_accepts_the_payload_that_matches_the_first_kind() {
    for (state, pattern) in [
        (0x1000_0000, Some(circular())),
        (0x2000_0000, Some(rectangular())),
        (0x100_0000_0000, Some(text_frame())),
        (0x200_0000_0000, Some(text_path())),
    ] {
        let definition = SketchRelationDefinition::new(state, pattern.clone()).unwrap();
        assert_eq!(definition.state(), state);
        assert_eq!(definition.pattern(), pattern.as_ref());
    }
    for (bit, _) in KIND_BITS.into_iter().filter(|(bit, _)| {
        ![0x1000_0000, 0x2000_0000, 0x100_0000_0000, 0x200_0000_0000].contains(bit)
    }) {
        let definition = SketchRelationDefinition::new(bit, None).unwrap();
        assert!(definition.pattern().is_none());
    }
    assert!(SketchRelationDefinition::new(0, None).is_ok());
}

#[test]
fn definition_refuses_a_missing_or_mismatched_payload() {
    let payloads = [
        (0x1000_0000_u64, circular as fn() -> SketchPatternDefinition),
        (0x2000_0000, rectangular),
        (0x100_0000_0000, text_frame),
        (0x200_0000_0000, text_path),
    ];
    for (state, _) in payloads {
        assert!(SketchRelationDefinition::new(state, None).is_err());
    }
    for (state, _) in payloads {
        for (_, make) in payloads.into_iter().filter(|(other, _)| *other != state) {
            assert!(SketchRelationDefinition::new(state, Some(make())).is_err());
        }
    }
    for state in [0, 0x1, 0x40, 0x2000, 0x8000_0000, 0x20_0000_0000] {
        for (_, make) in payloads {
            assert!(SketchRelationDefinition::new(state, Some(make())).is_err());
        }
    }
}

#[test]
fn definition_checks_only_the_first_kind_of_a_combined_mask() {
    assert!(SketchRelationDefinition::new(0x1 | 0x1000_0000, None).is_ok());
    assert!(SketchRelationDefinition::new(0x1 | 0x1000_0000, Some(circular())).is_err());
    assert!(SketchRelationDefinition::new(0x1000_0000 | 0x2000_0000, Some(circular())).is_ok());
}
