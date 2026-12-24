// SPDX-License-Identifier: Apache-2.0

use super::repeated_component;
use crate::design::test_support::indexed_record_offsets_for_test;
use crate::records::feature::assembly_features::{
    DesignComponentOccurrence, DesignComponentOccurrenceDraft, DesignComponentOccurrencePlacement,
};
use crate::records::feature::patterns::{
    DesignCircularPatternAxis, DesignCircularPatternComponent, DesignCircularPatternConstruction,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::identity::ReferenceRun;
use crate::test_support::{indexed_header, lp_utf16, push_marked_reference, translation};

const SCOPE: u32 = 900;
const COMPONENT: &str = "11111111-2222-4333-8444-555555555555";
const NULL_KEY: &str = "00000000-0000-0000-0000-000000000000";

fn key(position: usize) -> String {
    format!("aaaaaaaa-bbbb-4ccc-8ddd-{position:012}")
}

/// A pattern of `count` whose generated instances lie 2 cm apart on x. The
/// relation of instance `k` is record `700 + k` and its carrier `800 + k`.
struct Fixture {
    count: usize,
    ordinals: Vec<u64>,
    seed_keys: Vec<String>,
    owners: Vec<u32>,
    null_key: &'static str,
    /// The bytes between the carrier and the middle reference of a relation.
    separator: &'static [u8],
    carriers: Vec<DesignComponentOccurrence>,
}

fn carrier(
    position: usize,
    component: &str,
    placement: DesignComponentOccurrencePlacement,
) -> DesignComponentOccurrence {
    let index = u32::try_from(position).unwrap();
    DesignComponentOccurrence::try_new(DesignComponentOccurrenceDraft {
        id: format!("f3d:Design/BulkStream.dat:design-component-occurrence#{index}"),
        class_tag: "318".to_owned().try_into().unwrap(),
        record_index: 800 + index,
        byte_offset: 10_000 + 1_000 * u64::from(index),
        component_record_index: 600,
        component_guid: component.to_owned().try_into().unwrap(),
        occurrence_guid: key(position).try_into().unwrap(),
        placement,
        owner_entity: 0,
    })
    .unwrap()
}

fn offset(position: usize) -> [[f64; 4]; 4] {
    translation(2.0 * f64::from(u32::try_from(position).unwrap()), 0.0, 0.0)
}

fn placed(position: usize, matrix: [[f64; 4]; 4]) -> DesignComponentOccurrencePlacement {
    DesignComponentOccurrencePlacement::Explicit {
        ordinal: std::num::NonZeroU32::new(u32::try_from(position + 1).unwrap()).unwrap(),
        transform: matrix.try_into().unwrap(),
    }
}

impl Fixture {
    fn new(count: usize) -> Self {
        let mut owners = vec![SCOPE; count];
        owners[0] = 650;
        Self {
            count,
            ordinals: (1..).take(count).collect(),
            seed_keys: vec![key(0); count],
            owners,
            null_key: NULL_KEY,
            separator: &[1, 0, 0],
            carriers: (0..count)
                .map(|position| {
                    carrier(
                        position,
                        COMPONENT,
                        if position == 0 {
                            DesignComponentOccurrencePlacement::Base
                        } else {
                            placed(position, offset(position))
                        },
                    )
                })
                .collect(),
        }
    }

    fn read(&self, pattern_count: u32) -> Option<DesignCircularPatternComponent> {
        let count = u32::try_from(self.count).unwrap();
        let mut bytes = Vec::new();
        indexed_header(&mut bytes, *b"442", SCOPE);
        bytes.extend_from_slice(&[0; 9]);
        bytes.push(1);
        bytes.extend_from_slice(&[0; 5]);
        bytes.extend_from_slice(&count.to_le_bytes());
        for (position, relation) in (0..self.count).zip(700_u32..) {
            push_marked_reference(&mut bytes, relation);
            if position == 0 {
                bytes.push(1);
            } else {
                bytes.push(0);
                for value in offset(position).into_iter().flatten() {
                    bytes.extend_from_slice(&value.to_le_bytes());
                }
            }
        }
        bytes.extend_from_slice(&count.to_le_bytes());
        for (position, (ordinal, seed)) in self.ordinals.iter().zip(&self.seed_keys).enumerate() {
            bytes.extend_from_slice(&ordinal.to_le_bytes());
            bytes.extend_from_slice(&1u32.to_le_bytes());
            lp_utf16(&mut bytes, &key(position));
            lp_utf16(&mut bytes, seed);
        }
        push_marked_reference(&mut bytes, SCOPE + 4);
        lp_utf16(&mut bytes, self.null_key);
        bytes.extend_from_slice(&[0; 3]);
        let mut scope = DesignParameterScope::empty(
            "f3d:Design/BulkStream.dat:design-parameter-scope#0",
            DesignFeatureKind::CPattern,
            SCOPE,
        );
        let table = u64::try_from(bytes.len()).unwrap();
        scope
            .try_edit(|draft| {
                draft.byte_offset = 0;
                draft.reference_count_offset = table;
                draft.reference_members = ReferenceRun::unlocated(vec![20, 23]);
                draft.layout_fixture_frame();
            })
            .unwrap();
        bytes.resize(usize::try_from(scope.paired_byte_offset()).unwrap(), 0);
        indexed_header(&mut bytes, *b"269", SCOPE);
        bytes.extend_from_slice(&[0; 19]);
        for ((relation, carrier), owner) in (700_u32..).zip(800_u32..).zip(&self.owners) {
            indexed_header(&mut bytes, *b"400", relation);
            bytes.extend_from_slice(&[0; 10]);
            push_marked_reference(&mut bytes, carrier);
            bytes.extend_from_slice(self.separator);
            push_marked_reference(&mut bytes, relation + 1000);
            bytes.push(0);
            push_marked_reference(&mut bytes, *owner);
            indexed_header(&mut bytes, *b"269", relation);
            bytes.extend_from_slice(&[0; 19]);
        }
        let construction = DesignCircularPatternConstruction {
            component: None,
            axis_separator_flag_offset: None,
            symmetric: None,
            suppressed: None,
            count: std::num::NonZeroU32::new(pattern_count).unwrap(),
            count_record_index: 11,
            count_offset: 0,
            angle: cadmpeg_ir::scalar::PositiveAngle::new(1.0).unwrap(),
            angle_record_index: 12,
            angle_offset: 0,
            axis: DesignCircularPatternAxis::Inline {
                origin: crate::test_support::reals([0.0; 3]),
                origin_offset: 0,
                direction: cadmpeg_ir::units::UnitVector3::Z_AXIS,
                direction_offset: 0,
            },
            axis_record_index: 20,
            selection_record_index: 23,
        };
        let records = indexed_record_offsets_for_test(&bytes);
        repeated_component(&bytes, &records, &scope, &construction, &self.carriers)
    }
}

#[test]
fn a_component_pattern_names_its_seed_and_each_generated_occurrence() {
    for (count, pattern_count) in [(2, 2), (3, 3)] {
        let component = Fixture::new(count).read(pattern_count).unwrap();
        assert_eq!(component.component_guid.as_str(), COMPONENT);
        assert_eq!(component.instances.len(), count);
        for (position, instance) in component.instances.iter().enumerate() {
            assert_eq!(instance.occurrence_guid.as_str(), key(position));
            assert_eq!(
                instance.relation_record_index,
                700 + u32::try_from(position).unwrap()
            );
            assert_eq!(instance.transform.is_none(), position == 0);
            assert_eq!(instance.placement().rows(), offset(position));
        }
        // The first matrix follows the seed entry and its own reference and flag.
        assert_eq!(component.instances[1].transform.unwrap().offset, 54);
    }
}

#[test]
fn a_relation_stores_the_state_bytes_of_its_owner() {
    let active = Fixture::new(2).read(2);
    assert!(active.is_some());
    // The two state bytes, with and without the scope-member byte.
    let read: [&'static [u8]; 5] = [&[0, 0], &[1, 0], &[0, 1], &[1, 1, 0], &[1, 0, 1]];
    for separator in read {
        let mut stated = Fixture::new(2);
        stated.separator = separator;
        assert_eq!(stated.read(2), active, "{separator:?}");
    }
    let refused: [&'static [u8]; 5] = [&[1], &[0, 0, 0], &[2, 0], &[1, 2, 0], &[1, 0, 0, 0]];
    for separator in refused {
        let mut refused = Fixture::new(2);
        refused.separator = separator;
        assert!(refused.read(2).is_none(), "{separator:?}");
    }
}

#[test]
fn a_component_pattern_with_another_count_stays_native() {
    assert!(Fixture::new(2).read(3).is_none());
    assert!(Fixture::new(3).read(2).is_none());
}

#[test]
fn a_component_pattern_whose_path_list_disagrees_stays_native() {
    let mut ordinals = Fixture::new(3);
    ordinals.ordinals = vec![1, 3, 2];
    assert!(ordinals.read(3).is_none());
    let mut seeds = Fixture::new(3);
    seeds.seed_keys[2] = key(1);
    assert!(seeds.read(3).is_none());
    let mut other_seed = Fixture::new(2);
    other_seed.seed_keys = vec![key(1); 2];
    assert!(other_seed.read(2).is_none());
    let mut closing_key = Fixture::new(2);
    closing_key.null_key = "10000000-0000-0000-0000-000000000000";
    assert!(closing_key.read(2).is_none());
}

#[test]
fn a_component_pattern_whose_carriers_disagree_stays_native() {
    let mut moved = Fixture::new(2);
    moved.carriers[1] = carrier(1, COMPONENT, placed(1, translation(5.0, 0.0, 0.0)));
    assert!(moved.read(2).is_none());
    let mut other_component = Fixture::new(2);
    other_component.carriers[1] = carrier(
        1,
        "99999999-2222-4333-8444-555555555555",
        placed(1, offset(1)),
    );
    assert!(other_component.read(2).is_none());
    let mut unowned = Fixture::new(2);
    unowned.owners[1] = SCOPE + 1;
    assert!(unowned.read(2).is_none());
    let mut missing = Fixture::new(2);
    missing.carriers.truncate(1);
    assert!(missing.read(2).is_none());
    let mut repeated = Fixture::new(2);
    let copy = repeated.carriers[1].clone();
    repeated.carriers.push(copy);
    assert!(repeated.read(2).is_none());
}
