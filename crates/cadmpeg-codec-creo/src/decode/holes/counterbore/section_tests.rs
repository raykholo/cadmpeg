// SPDX-License-Identifier: Apache-2.0
//! Counterbore holes whose sizes and length their own section states.

use super::counterbore_dimensions;
use super::tests::two_circle_counterbore;
use crate::container::ContainerScan;
use crate::decode::operation::{Hole, HoleDepth, HoleForm, HolePlacement, Operation};
use crate::feature::definitions::{
    bind_listed_dimension_owners, DefinitionIdentity, DimensionValue, FeatureDefinition,
};
use crate::feature::dimensions::numbered_dimensions;
use crate::feature::schema::SchemaClass;
use crate::test_support::{build_prt, dim_array, push_generated_scalar, DimSlot};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::scalar::{NonZeroLength, PositiveLength};

/// The feature of the hole in [`two_circle_counterbore`].
const HOLE: u8 = 42;

/// Three order rows, the close of the table, and the list of the model
/// dimensions 2 to 5 with its first attribute.
const ORDER_AND_LIST: &[u8] = b"\xe3\xf8\x03\xf7\x58\xfb\xe2\xf7\x59\x01\x00\x02\xf1\xf7\x58\xe2\
    \x03\x02\x00\xe2\x05\x04\x00\xf3\xf7\x5b\xf8\x04\x02\x03\x04\x05\xeb\x50\x04\x00\x00\x90\x00";

/// Relation 22 with dimension 3 between points 1 and 7, and relation 19 with
/// dimension 0 between points 5 and 7.
const RELATIONS: &[u8] = b"\xf8\x04\xf7\x69\xfb\xe2\xf7\x6a\x00\xf1\xf7\x69\xe2\
    \x16\x01\x01\x07\xf6\xe4\x01\xe4\x00\xe4\x0f\x10\x0f\xe4\x01\x03\x00\xe2\
    \x13\x00\x05\x07\xf6\xe4\x01\xe4\x00\xe4\x0f\x10\x0f\xe4\x01\x00\x00\xe2";

fn scalar(value: f64) -> Vec<u8> {
    let mut token = Vec::new();
    match value {
        3.0 => token.extend_from_slice(&[0x2f, 0x08, 0x00]),
        6.0 => token.extend_from_slice(&[0x2f, 0x18, 0x00]),
        8.0 => token.extend_from_slice(&[0x2f, 0x20, 0x00]),
        12.0 => token.extend_from_slice(&[0x2f, 0x28, 0x00]),
        _ => push_generated_scalar(&mut token, value),
    }
    token
}

/// A labelled section that states the table classes, the hole template, and
/// one positional hole section with a counterbore 3 deep, radii 1 and 2, and
/// the hole length `length`.
fn definitions_with(name: &[u8], length: f64, relations: &[u8], order_and_list: &[u8]) -> Vec<u8> {
    let mut payload = b"feat_defs_917\0\xe0\x00gsec2d_ptr\0\xe3\
        dimtab_ptr\0\xf8\x01\xf7\x5d\xfb\xe2type\0\x01value\0\xe4direct\0\x00\
        aux_value\0\x18ext_id\0\x04\
        \xe0\x00relat_ptr\0\xf8\x01\xf7\x69\xfb\xe2\
        \xe0\x00order_table\0\xf8\x02\xf7\x58\xfb\xe2\xe0\x01ext_id\0\x02\
        \xe0\x01int_id\0\x01\xe0\x01bitmask\0\x00\xf1\xf7\x58\xe2\x03\x02\x00\xe0\x01end\0\
        feat_defs_911\0template\0"
        .to_vec();
    payload.extend_from_slice(name);
    payload.extend_from_slice(b"\xf8\x04\xf7\x5d\xfb\xe2\xf7\x5e");
    for (ordinal, (kind, value)) in [(1, 3.0), (2, 1.0), (2, 2.0), (2, length)]
        .into_iter()
        .enumerate()
    {
        if ordinal > 0 {
            payload.extend_from_slice(b"\xf3\xf7\x5d\xe2");
        }
        payload.push(kind);
        payload.extend(scalar(value));
        payload.extend_from_slice(&[0x00, 0x18]);
        payload.push(u8::try_from(ordinal).expect("fixture ordinal fits u8"));
    }
    payload.push(0xe1);
    payload.extend_from_slice(relations);
    payload.push(0xe1);
    payload.extend_from_slice(order_and_list);
    payload
}

fn section(length: f64) -> Vec<u8> {
    definitions_with(b"\xe3S2D0001\0", length, RELATIONS, ORDER_AND_LIST)
}

/// `dim_array` elements in the slots 2 to 5: each type, owner and value.
fn model_dimensions(elements: [(u8, u8, f64); 4]) -> Vec<u8> {
    let mut fields = Vec::new();
    for (index, (kind, feature, value)) in elements.into_iter().enumerate() {
        let mut element = Vec::new();
        if index == 0 {
            element.extend_from_slice(b"\xe3\xe0\x01type\0\x08\xe0\x01dim_type\0");
            element.push(kind);
            element.extend_from_slice(b"\xe0\x01feat_id\0");
            element.push(feature);
            element.extend_from_slice(
                b"\xe0\x01attr_arr\0\xf8\x00\xe0\x00dim_dat_ptr\0\xe3\xe0\x02value\0",
            );
        } else {
            element.extend_from_slice(&[0xe3, 0x08, kind, feature, 0xe3]);
        }
        element.extend(scalar(value));
        fields.push(element);
    }
    let [first, second, third, fourth] = fields.as_slice() else {
        panic!("four elements");
    };
    dim_array(
        b"",
        &[
            DimSlot::Null,
            DimSlot::Null,
            DimSlot::Prototype(first),
            DimSlot::Later(second),
            DimSlot::Later(third),
            DimSlot::Later(fourth),
        ],
    )
    .0
}

/// The elements of the hole: the counterbore depth, the two diameters, and
/// the hole length.
fn hole_dimensions(length: f64) -> [(u8, u8, f64); 4] {
    [
        (1, HOLE, 3.0),
        (2, HOLE, 2.0),
        (2, HOLE, 4.0),
        (2, HOLE, length),
    ]
}

fn definitions_of(definitions: Vec<u8>, elements: [(u8, u8, f64); 4]) -> Vec<FeatureDefinition> {
    crate::container::scan_bytes_ok(build_prt(
        "c",
        &[
            ("FeatDefs", definitions),
            ("FullMData", model_dimensions(elements)),
        ],
    ))
    .features
    .definitions
}

fn bound_section(definitions: &[FeatureDefinition]) -> Option<&FeatureDefinition> {
    definitions.iter().find(|definition| {
        matches!(definition.identity, DefinitionIdentity::BoundOwner {
            schema_id: Some(schema),
            owner_feature_id: 42,
        } if schema.get() == 911)
    })
}

/// The two-circle counterbore with its shoulder in the generated table, and
/// the given definitions. The hole is 10 long between its end planes.
fn counterbore_with(definitions: Vec<FeatureDefinition>) -> (ContainerScan<'static>, CadIr) {
    let (mut scan, ir) = two_circle_counterbore();
    for row in &mut scan.surfaces.rows {
        if row.id == 3 {
            row.feature_id = u32::from(HOLE);
        }
    }
    let entries = [
        (31, 204, None),
        (32, 203, None),
        (2, 200, Some(100)),
        (4, 200, Some(100)),
        (6, 200, Some(101)),
        (8, 200, Some(101)),
        (3, 200, Some(102)),
        (33, 200, Some(102)),
    ]
    .into_iter()
    .map(
        |(entity_id, class_id, source)| crate::feature::entity::FeatureEntityTableEntry {
            payload: crate::feature::entity::entry_payload(class_id, source, None, None),
            entity_id,
            prefixed: false,
            offset: 0,
            end_offset: 0,
        },
    )
    .collect();
    scan.features.entity_tables = vec![crate::feature::entity::FeatureEntityTable::new(
        u32::from(HOLE),
        29,
        entries,
        &std::collections::BTreeSet::new(),
        0,
    )
    .with_surface_ids([2, 3, 4, 6, 8])];
    scan.features.definitions = definitions;
    (scan, ir)
}

fn hole_step(definitions: Vec<FeatureDefinition>) -> Hole {
    let (scan, ir) = counterbore_with(definitions);
    let operation = crate::decode::with_service_context(|ctx| {
        crate::decode::feature_history::draft::schema_operation(
            ctx,
            &scan,
            &ir,
            &crate::decode::source_carriers::SourceUnitCarriers::default(),
            u32::from(HOLE),
            Some(SchemaClass::Hole),
            "Hole",
        )
    })
    .expect("hole operation");
    match operation {
        Operation::Hole(hole) => hole,
        other => panic!("a hole: {other:?}"),
    }
}

fn positive(value: f64) -> Option<PositiveLength> {
    PositiveLength::new(value)
}

fn depth(value: f64) -> NonZeroLength {
    NonZeroLength::new(value).expect("nonzero fixture length")
}

#[test]
fn hole_section_bytes_state_the_counterbore_step() {
    let hole = hole_step(definitions_of(section(12.0), hole_dimensions(12.0)));

    assert_eq!(hole.diameter, positive(2.0));
    assert_eq!(
        hole.form,
        HoleForm::Counterbore {
            diameter: positive(4.0),
            depth: positive(3.0),
        }
    );
    assert_eq!(hole.depth, HoleDepth::SectionLength(depth(12.0)));
    assert!(hole.entry.is_some());
    let [HolePlacement::Directed {
        position,
        direction,
    }] = hole.placements.as_slice()
    else {
        panic!("one directed placement: {:?}", hole.placements);
    };
    assert!((position.get().z - 10.0).abs() < 1e-12);
    assert!((direction.get().z + 1.0).abs() < 1e-12);
}

#[test]
fn a_section_without_a_name_leaves_the_counterbore_sizes_unread() {
    let unnamed = definitions_with(b"\xe3", 12.0, RELATIONS, ORDER_AND_LIST);
    let definitions = definitions_of(unnamed, hole_dimensions(12.0));
    assert!(bound_section(&definitions).is_none());

    let hole = hole_step(definitions);
    assert_eq!(hole.diameter, None);
    assert_eq!(
        hole.form,
        HoleForm::Counterbore {
            diameter: None,
            depth: None,
        }
    );
    assert_eq!(hole.depth, HoleDepth::Unread);
}

#[test]
fn a_section_length_that_is_not_proved_leaves_the_measured_depth() {
    let measured = HoleDepth::Computed(depth(10.0));
    let below_the_walls = definitions_of(section(8.0), hole_dimensions(8.0));
    assert_eq!(hole_step(below_the_walls).depth, measured);

    let proved = definitions_of(section(12.0), hole_dimensions(12.0));
    assert_eq!(
        hole_step(proved.clone()).depth,
        HoleDepth::SectionLength(depth(12.0))
    );

    let mut without_relations = proved.clone();
    for definition in &mut without_relations {
        definition.relations = None;
    }
    assert_eq!(hole_step(without_relations).depth, measured);

    // A length between two other points, and one between the points of the
    // counterbore depth.
    for points in [
        [Some(1), Some(2), None, None],
        [Some(5), Some(7), None, None],
    ] {
        let mut definitions = proved.clone();
        for relation in definitions
            .iter_mut()
            .filter_map(|definition| definition.relations.as_mut())
            .flat_map(|table| &mut table.rows)
            .filter(|relation| relation.dimension_id == 3)
        {
            let vectors = relation.operand_vectors.as_mut().expect("read operands");
            vectors[0] = points;
        }
        assert_eq!(hole_step(definitions).depth, measured);
    }
}

#[test]
fn a_hole_reads_its_own_section_and_no_section_of_another_hole() {
    let owned = definitions_of(section(12.0), hole_dimensions(12.0));
    let sizes = |definitions: Vec<FeatureDefinition>| {
        let (scan, ir) = counterbore_with(definitions);
        counterbore_dimensions(&scan, &ir, u32::from(HOLE))
    };
    assert_eq!(sizes(owned.clone()), Some((2.0, 4.0, 3.0)));

    // A second hole section with another counterbore depth.
    let mut other = bound_section(&owned).expect("bound section").clone();
    let table = other.dimensions.as_mut().expect("dimension table");
    table.rows[0].value = DimensionValue::Resolved(5.0);
    other.identity = DefinitionIdentity::Parsed {
        schema_id: std::num::NonZeroU32::new(911),
        owner_feature_id: None,
    };
    let mut both = owned.clone();
    both.push(other.clone());
    assert_eq!(sizes(both), Some((2.0, 4.0, 3.0)));

    other.identity = DefinitionIdentity::BoundOwner {
        schema_id: std::num::NonZeroU32::new(911),
        owner_feature_id: 43,
    };
    assert_eq!(sizes(vec![other]), None);
}

#[test]
fn listed_dimensions_of_one_hole_own_the_section() {
    let definitions = definitions_of(section(12.0), hole_dimensions(12.0));
    let owned = bound_section(&definitions).expect("bound section");
    assert_eq!(owned.positional_dimension_ids(), Some(vec![2, 3, 4, 5]));
}

#[test]
fn listed_dimensions_that_do_not_state_the_rows_own_no_section() {
    let mut two_features = hole_dimensions(12.0);
    two_features[3].1 = 43;
    let mut no_feature = hole_dimensions(12.0);
    no_feature[2].1 = 0xf6;
    let mut other_value = hole_dimensions(12.0);
    other_value[1].2 = 3.0;
    // Only the row of a radius can be stated by its diameter.
    let mut doubled_depth = hole_dimensions(12.0);
    doubled_depth[0].2 = 6.0;
    for elements in [two_features, no_feature, other_value, doubled_depth] {
        assert!(bound_section(&definitions_of(section(12.0), elements)).is_none());
    }
}

#[test]
fn two_sections_that_list_one_hole_have_no_owner() {
    let mut payload = section(12.0);
    let start = payload
        .windows(5)
        .position(|window| window == b"\xe3S2D0")
        .expect("section name");
    let copy = payload[start..].to_vec();
    payload.push(0xe1);
    payload.extend(copy);
    assert!(bound_section(&definitions_of(payload, hole_dimensions(12.0))).is_none());
}

#[test]
fn a_dimension_list_reads_only_after_its_complete_order_table() {
    let ids = |order_and_list: &[u8]| {
        let payload = definitions_with(b"\xe3S2D0001\0", 12.0, RELATIONS, order_and_list);
        let replays = crate::feature::definitions::positional_replay_definitions(&payload)
            .expect("replay definitions");
        let [replay] = replays.as_slice() else {
            panic!("one replay");
        };
        replay.positional_dimension_ids()
    };
    let changed = |from: &[u8], to: &[u8]| {
        let at = ORDER_AND_LIST
            .windows(from.len())
            .position(|window| window == from)
            .expect("fixture bytes");
        let mut bytes = ORDER_AND_LIST[..at].to_vec();
        bytes.extend_from_slice(to);
        bytes.extend_from_slice(&ORDER_AND_LIST[at + from.len()..]);
        bytes
    };
    let listed = Some(vec![2, 3, 4, 5]);
    assert_eq!(ids(ORDER_AND_LIST), listed);
    // The other close, and the `order_rg_united` field before the list.
    assert_eq!(
        ids(&changed(b"\xf3\xf7\x5b\xf8", b"\xf2\xf7\x5b\x00\xf8")),
        listed
    );
    // An order table with a missing row, a list shorter than its count, and a
    // list without the attributes after it.
    assert_eq!(ids(&changed(b"\xe3\xf8\x03", b"\xe3\xf8\x04")), None);
    assert_eq!(ids(&changed(b"\xf8\x04\x02", b"\xf8\x05\x02")), None);
    assert_eq!(ids(&changed(b"\x05\xeb\x50", b"\x05\xe4\x50")), None);
}

#[test]
fn a_claimed_feature_or_another_class_takes_no_listed_section() {
    let model = model_dimensions(hole_dimensions(12.0));
    let elements = numbered_dimensions(&model);
    let unowned = |schema: u32| {
        let mut definitions = definitions_of(section(12.0), hole_dimensions(12.0));
        for definition in &mut definitions {
            if matches!(definition.identity, DefinitionIdentity::BoundOwner { .. }) {
                definition.identity = DefinitionIdentity::Parsed {
                    schema_id: std::num::NonZeroU32::new(schema),
                    owner_feature_id: None,
                };
            }
        }
        definitions
    };
    let hole = u32::from(HOLE);
    let owns = |definitions: Vec<FeatureDefinition>, claimed: &[u32]| {
        bind_listed_dimension_owners(definitions, &elements, &claimed.iter().copied().collect())
            .iter()
            .any(|definition| definition.identity.owner_feature_id() == Some(hole))
    };
    assert!(owns(unowned(911), &[]));
    assert!(owns(unowned(911), &[hole + 1]));
    assert!(!owns(unowned(911), &[hole]));
    assert!(!owns(unowned(917), &[]));
}
