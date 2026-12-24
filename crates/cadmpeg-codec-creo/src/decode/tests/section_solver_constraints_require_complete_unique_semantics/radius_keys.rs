// SPDX-License-Identifier: Apache-2.0
//! The selector of a type-five or type-six relation and the `radius` field of
//! an arc or circle are radius keys. A type-fourteen relation joins a key to its
//! dimension row.

use super::fixtures::base_definition;
use crate::decode::section::relation::SectionRelationKind;
use crate::decode::sketch::radii::resolved_section_radii;
use crate::decode::sketch_transfer::constraints::{
    section_dimension_constraints_with_losses, section_segment_radius_constraints_for_emitted,
};
use crate::decode::with_service_context;
use crate::feature::definitions::{
    DimensionValue, FeatureCircleSegment, FeatureDefinition, FeatureRelation, FeatureVariableRow,
    ScalarLane, VariableType,
};
use crate::feature::segment_rows::SegmentRow;
use crate::loss::CreoLossCode;
use cadmpeg_ir::design::ids::{ParameterId, SketchEntityId, SketchId};
use cadmpeg_ir::report::loss::LossNote;
use std::collections::BTreeSet;

/// The radius key of arc 13.
const KEY: u32 = 1;
/// The external identifier of the dimension row with ordinal `KEY`.
const KEY_ORDINAL_DIMENSION: u32 = 43;
/// The dimension row that a type-fourteen relation names.
const NAMED_ORDINAL: u32 = 2;
const NAMED_DIMENSION: u32 = 44;

fn sketch() -> SketchId {
    SketchId::mint("creo:model:sketch#917").expect("valid test fixture")
}

fn arc() -> SketchEntityId {
    SketchEntityId::mint("creo:featdefs:sketch_entity#917:13").expect("valid test fixture")
}

fn parameter(external_id: u32) -> ParameterId {
    ParameterId::mint(format!("creo:featdefs:parameter#917:{external_id}"))
        .expect("identity grammar")
}

/// Arc 13 has radius key 1. Dimension rows 0, 1, and 2 store 3, 2, and 7.
fn keyed_definition(relation_type: u32) -> FeatureDefinition {
    let mut definition = base_definition();
    definition
        .segments
        .as_mut()
        .expect("segments")
        .rows
        .edit_ordinary(|rows| rows[1].radius_ref = Some(KEY));
    let dimensions = definition.dimensions.as_mut().expect("dimensions");
    for (external_id, value) in [(KEY_ORDINAL_DIMENSION, 2.0), (NAMED_DIMENSION, 7.0)] {
        let mut dimension = dimensions.rows[0].clone();
        dimension.dimension_type = 3;
        dimension.external_id = external_id;
        dimension.value = DimensionValue::Resolved(value);
        dimensions.rows.push(dimension);
        dimensions.declared_count += 1;
    }
    let relation = &mut definition.relations.as_mut().expect("relations").rows[0];
    relation.relation_type = relation_type;
    relation.sign = 1;
    relation.dimension_id = KEY;
    relation.operand_vectors = Some(if relation_type == 5 {
        [
            [Some(2), Some(0), Some(3), Some(0)],
            [Some(4), Some(10), Some(0), Some(1)],
            [Some(16), Some(15), Some(0), Some(0)],
        ]
    } else {
        [
            [Some(2), Some(3), Some(0), Some(1)],
            [Some(4), Some(0), Some(0), Some(0)],
            [Some(16), Some(15), Some(0), Some(0)],
        ]
    });
    definition
}

fn name_dimension(definition: &mut FeatureDefinition, relation_id: u32, dimension_id: u32) {
    let relations = definition.relations.as_mut().expect("relations");
    let relation = FeatureRelation {
        relation_id,
        dimension_id,
        relation_type: 14,
        sign: 1,
        operand_vectors: Some([
            [Some(KEY), Some(0), Some(0), Some(0)],
            [Some(0); 4],
            [Some(15), Some(0), Some(0), Some(0)],
        ]),
        offset: 81,
        ..relations.rows[0].clone()
    };
    relations.rows.push(relation);
    relations.declared_count += 1;
}

fn store_radius(definition: &mut FeatureDefinition, radius: f64) {
    let variables = definition.variables.as_mut().expect("variables");
    variables.rows.push(FeatureVariableRow {
        variable_type: VariableType::Radius,
        key: KEY,
        value: ScalarLane::Value(radius),
        value_body: Vec::new(),
        guess: ScalarLane::Undefined,
        guess_body: Vec::new(),
        known: None,
        homogeneity: None,
        uvar_id: None,
        offset: 91,
    });
    variables.declared_count += 1;
}

/// Replaces arc 13 with a circle that has the same identifier and radius key,
/// and leaves no relation in the section.
fn circle_definition() -> FeatureDefinition {
    let mut definition = keyed_definition(6);
    let segments = definition.segments.as_mut().expect("segments");
    let arc = segments.rows.edit_ordinary(|rows| rows.remove(1));
    segments
        .rows
        .insert(SegmentRow::Circle(FeatureCircleSegment {
            center_id: arc.center_id.expect("arc center"),
            radius_ref: KEY,
            construction: false,
            external_id: arc.external_id,
            offset: arc.offset,
        }));
    let relations = definition.relations.as_mut().expect("relations");
    relations.rows[0].relation_type = 99;
    relations.rows[0].operand_vectors = None;
    definition
}

fn relation_kind(definition: &FeatureDefinition) -> (SectionRelationKind, Vec<LossNote>) {
    let mut losses = Vec::new();
    let kind = with_service_context(|ctx| {
        section_dimension_constraints_with_losses(ctx, definition, &sketch(), &mut losses)
    })
    .expect("constraints")
    .remove(0)
    .0
    .kind;
    (kind, losses)
}

fn circle_kind(definition: &FeatureDefinition) -> (SectionRelationKind, Vec<LossNote>) {
    let mut losses = Vec::new();
    let mut constraints = section_segment_radius_constraints_for_emitted(
        definition,
        &sketch(),
        &BTreeSet::from([arc()]),
        &BTreeSet::from([parameter(KEY_ORDINAL_DIMENSION), parameter(NAMED_DIMENSION)]),
        &mut losses,
    )
    .expect("constraints");
    assert_eq!(constraints.len(), 1);
    (constraints.remove(0).0.kind, losses)
}

fn resolved_radius(definition: &FeatureDefinition) -> Option<f64> {
    with_service_context(|ctx| resolved_section_radii(ctx, definition))
        .expect("test section solve")
        .get(&KEY)
        .copied()
}

fn radius(external_id: u32) -> SectionRelationKind {
    SectionRelationKind::Radius {
        entity: arc(),
        parameter: parameter(external_id),
    }
}

#[test]
fn a_radius_relation_takes_the_dimension_that_a_radial_relation_names() {
    for relation_type in [5, 6] {
        let mut definition = keyed_definition(relation_type);
        name_dimension(&mut definition, 9, NAMED_ORDINAL);

        let (kind, losses) = relation_kind(&definition);

        assert_eq!(kind, radius(NAMED_DIMENSION));
        assert!(losses.is_empty());
        assert_eq!(resolved_radius(&definition), Some(7.0));
    }
}

#[test]
fn a_radius_relation_reports_a_named_dimension_that_the_stored_radius_refutes() {
    let mut definition = keyed_definition(6);
    name_dimension(&mut definition, 9, NAMED_ORDINAL);
    store_radius(&mut definition, 5.0);

    let (kind, losses) = relation_kind(&definition);

    assert_eq!(kind, radius(NAMED_DIMENSION));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        CreoLossCode::SectionDimensionBindingContradiction.kind()
    );
    assert_eq!(resolved_radius(&definition), None);
}

#[test]
fn a_radius_relation_reads_its_key_as_an_ordinal_with_an_assumption_note() {
    let definition = keyed_definition(6);

    let (kind, losses) = relation_kind(&definition);

    assert_eq!(kind, radius(KEY_ORDINAL_DIMENSION));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        CreoLossCode::SectionRadiusDimensionAssumed.kind()
    );
    assert_eq!(resolved_radius(&definition), Some(2.0));

    let mut agreeing = definition;
    store_radius(&mut agreeing, 2.0);
    let (kind, losses) = relation_kind(&agreeing);
    assert_eq!(kind, radius(KEY_ORDINAL_DIMENSION));
    assert!(losses.is_empty());
}

#[test]
fn a_refuted_key_ordinal_does_not_displace_the_stored_radius() {
    let mut definition = keyed_definition(6);
    store_radius(&mut definition, 5.0);

    let (_, losses) = relation_kind(&definition);

    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        CreoLossCode::SectionDimensionBindingContradiction.kind()
    );
    assert_eq!(resolved_radius(&definition), Some(5.0));
}

#[test]
fn radial_relations_that_name_two_dimensions_do_not_select_one() {
    let mut definition = keyed_definition(6);
    name_dimension(&mut definition, 9, NAMED_ORDINAL);
    name_dimension(&mut definition, 10, 0);

    let (kind, losses) = relation_kind(&definition);

    assert_eq!(kind, radius(KEY_ORDINAL_DIMENSION));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        CreoLossCode::SectionDimensionBindingContradiction.kind()
    );
}

#[test]
fn a_circle_takes_the_dimension_that_a_radial_relation_names() {
    let mut definition = circle_definition();
    name_dimension(&mut definition, 9, NAMED_ORDINAL);

    let (kind, losses) = circle_kind(&definition);

    assert_eq!(kind, radius(NAMED_DIMENSION));
    assert!(losses.is_empty());
    assert_eq!(resolved_radius(&definition), Some(7.0));
}

#[test]
fn a_circle_reads_its_key_as_an_ordinal_with_an_assumption_note() {
    let definition = circle_definition();

    let (kind, losses) = circle_kind(&definition);

    assert_eq!(kind, radius(KEY_ORDINAL_DIMENSION));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        CreoLossCode::SectionRadiusDimensionAssumed.kind()
    );
    assert_eq!(resolved_radius(&definition), Some(2.0));
}

#[test]
fn a_circle_with_another_stored_radius_binds_no_dimension() {
    let mut definition = circle_definition();
    store_radius(&mut definition, 20.0);

    let (kind, losses) = circle_kind(&definition);

    assert!(matches!(
        &kind,
        SectionRelationKind::Native { native_kind, parameter: None, .. }
            if native_kind == "creo:segtab:radius"
    ));
    assert!(losses.is_empty());
    assert_eq!(resolved_radius(&definition), Some(20.0));
}
