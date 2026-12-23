// SPDX-License-Identifier: Apache-2.0
use std::num::NonZeroU32;

use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::scalar::Length;

use super::*;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::Operation;
use crate::decode::parameter::test_support::dimension;
use crate::decode::parameter::{Parameter, ParameterReading};
use crate::feature::definitions::{
    DefinitionIdentity, DimensionValue, FeatureDefinition, FeatureDimension, FeatureDimensionTable,
    FeatureSection3d, FeatureSectionOrientation, ReferencePlanes,
};
use crate::feature::dimensions::ModelDimension;
use crate::feature::relations::model_relations;
use crate::feature::relations::tests::{large_text, HALF, TWENTY};

/// Section dimension `key` of 917 at table row `key`.
fn row(key: u32, value: f64) -> Parameter {
    let mut parameter = dimension(key, DimensionValue::Resolved(value));
    parameter.reading = Length::new(value).map(ParameterReading::Length);
    if let ParameterSource::Dimension { row, .. } = &mut parameter.source {
        *row = usize::try_from(key).expect("row");
    }
    parameter
}

fn table_row(external_id: u32) -> FeatureDimension {
    FeatureDimension {
        dimension_type: 1,
        value: DimensionValue::Resolved(20.0),
        value_body: Vec::new(),
        direction_byte: 0,
        auxiliary_value: None,
        auxiliary_body: Vec::new(),
        external_id,
        references: None,
        offset: 0,
    }
}

/// Section 917, whose `dim_id_tab` names dimensions 6 and 7 for its rows.
fn section(external_ids: [u32; 2]) -> FeatureDefinition {
    FeatureDefinition {
        identity: DefinitionIdentity::Parsed {
            schema_id: NonZeroU32::new(917),
            owner_feature_id: None,
        },
        body: Vec::new(),
        parameter_frames: Vec::new(),
        outlines: Vec::new(),
        variables: None,
        segments: None,
        trim_entities: None,
        trim_vertices: None,
        order_table: None,
        section_3d: Some(FeatureSection3d {
            sketch_plane_entity_id: None,
            sketch_plane_flip: None,
            reference_planes: ReferencePlanes::Positional(Vec::new()),
            reference_plane_datum_geometry_id: None,
            orientation: FeatureSectionOrientation::default(),
            dimension_ids: vec![6, 7],
            offset: 0,
        }),
        dimensions: Some(FeatureDimensionTable {
            declared_count: 2,
            entity_ref: None,
            rows: external_ids.into_iter().map(table_row).collect(),
            offset: 0,
        }),
        relations: None,
        saved_section: None,
        offset: 0,
    }
}

/// The parameters and losses after the relations of `payload`, where `d5` is
/// a depth of feature 40 if `depth` is set.
fn stated(
    payload: &[u8],
    external_ids: [u32; 2],
    depth: bool,
) -> (Vec<DesignParameter>, Vec<LossNote>) {
    let mut scan = crate::test_support::empty_container_scan();
    scan.features.definitions.push(section(external_ids));
    let mut relations = model_relations(payload).expect("relations");
    if depth {
        relations.model_dimensions.push((
            5,
            ModelDimension {
                offset: 0,
                dim_type: 62,
                attribute: None,
                feature_id: Some(40),
                value: Some(10.0),
            },
        ));
    }
    scan.features.relations = Some(relations);
    let record = FeatureRecord::new(
        FeatureId::mint("creo:model:feature#40").expect("feature id"),
        Operation::Native {
            kind: "Future Feature".to_owned(),
        },
    );
    let mut carriers = SourceUnitCarriers::new(None);
    carriers.admit_feature(record.clone()).expect("feature");
    for parameter in [row(0, 30.0), row(1, 20.0)] {
        carriers.admit_parameter(parameter).expect("parameter");
    }
    let owners = Owners::new(&scan, &[&record], &[]).expect("owners");
    let scope = ProductDefinitionId::mint("creo:model:product_definition#root").expect("scope id");
    let mut ir = CadIr::empty();
    let mut losses = Vec::new();
    crate::decode::with_service_context(|ctx| {
        super::super::parameters::project(
            ctx,
            &mut ir,
            carriers.parameters(),
            &owners,
            UnitSymbol::Mm,
            &scope,
            &mut losses,
        )
    })
    .expect("parameters");
    project(
        &scan,
        &carriers,
        &mut ir,
        &owners,
        UnitSymbol::Mm,
        &scope,
        &mut losses,
    );
    (ir.design.parameters, losses)
}

fn expression<'a>(parameters: &'a [DesignParameter], name: &str) -> &'a Node<ParameterRef> {
    let parameter = parameters
        .iter()
        .find(|parameter| {
            parameter
                .name
                .as_ref()
                .is_some_and(|held| held.as_str() == name)
        })
        .expect("parameter");
    match &parameter.definition {
        ParameterDefinition::Expression(Expression::Neutral(Neutral(node))) => node,
        other => panic!("not a neutral expression: {other:?}"),
    }
}

fn width() -> Node<ParameterRef> {
    reference(ParameterId::try_from("creo:relsym:parameter#1".to_owned()).expect("id"))
}

fn millimetre() -> Node<ParameterRef> {
    signed_literal(1.0, (1.0, unit(UnitSymbol::Mm))).expect("literal")
}

#[test]
fn a_relation_states_a_section_dimension_and_a_depth_over_its_parameter() {
    let (parameters, losses) = stated(&large_text(TWENTY, 2, HALF), [0, 1], true);
    assert!(losses.is_empty());
    // `d1` is row 1 of the table, the dimension 7.
    assert_eq!(
        expression(&parameters, "d1"),
        &product(width(), MulOp::Multiply, millimetre())
    );
    assert_eq!(
        expression(&parameters, "d5"),
        &product(
            product(width(), MulOp::Divide, literal(2.0).expect("two")),
            MulOp::Multiply,
            millimetre(),
        )
    );
    assert_eq!(
        expression(&parameters, "WIDTH"),
        &literal(20.0).expect("twenty")
    );
}

#[test]
fn a_table_whose_rows_and_identifiers_differ_in_order_joins_no_row() {
    let (parameters, losses) = stated(&large_text(TWENTY, 2, HALF), [1, 0], true);
    assert_eq!(
        expression(&parameters, "d1"),
        &signed_literal(20.0, (1.0, unit(UnitSymbol::Mm))).expect("stored")
    );
    assert_eq!(
        losses.iter().map(|loss| &loss.code).collect::<Vec<_>>(),
        [&CreoLossCode::DesignRelationUnresolved.kind()]
    );
}

#[test]
fn a_relation_that_does_not_give_the_stored_value_is_not_stated() {
    // The parameter stores 10, which gives neither dimension.
    let (parameters, losses) = stated(&large_text(b"\x2f\x24\x00", 2, HALF), [0, 1], true);
    assert_eq!(parameters.len(), 2);
    assert_eq!(
        losses.iter().map(|loss| &loss.code).collect::<Vec<_>>(),
        [&CreoLossCode::DesignRelationUnresolved.kind()]
    );
}

#[test]
fn a_dimension_without_an_element_is_not_stated() {
    let (parameters, losses) = stated(&large_text(TWENTY, 2, HALF), [0, 1], false);
    assert_eq!(parameters.len(), 3);
    assert_eq!(
        losses.iter().map(|loss| &loss.code).collect::<Vec<_>>(),
        [&CreoLossCode::DesignRelationUnresolved.kind()]
    );
}
