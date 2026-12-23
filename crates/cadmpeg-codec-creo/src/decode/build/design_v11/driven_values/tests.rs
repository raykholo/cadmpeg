// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::feature::Feature;
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition};
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::products::ProductDefinitionKind;
use cadmpeg_ir::scalar::{FiniteReal, InteriorAngle, PositiveAngle, PositiveLength};
use std::collections::BTreeMap;

use super::super::names::Names;
use super::super::operations::{self, Stated};
use super::super::sketches::Owners;
use super::*;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Chamfer, Edges, Effect, Faces, Operation, Profile, Revolve, Round};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::dimensions::ModelDimension;
use crate::feature::relations::ModelRelations;
use crate::feature::rows::FeatureRevolutionExtent;

const FEATURE: u32 = 40;

fn element(dim_type: u32, value: f64) -> ModelDimension {
    ModelDimension {
        offset: 0,
        dim_type,
        attribute: None,
        feature_id: Some(FEATURE),
        value: Some(value),
    }
}

fn parameter(slot: u32, value: f64) -> DesignParameter {
    DesignParameter {
        id: id(slot),
        scope: ProductDefinitionId::mint("creo:model:product_definition#root").expect("scope id"),
        owner: None,
        position: None,
        name: None,
        kind: None,
        unit: None,
        definition: ParameterDefinition::Unset,
        value: FiniteReal::new(value).map(ParameterValue::Number),
        display: None,
        tolerance: None,
        decimals: None,
        comment: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
        native_ref: None,
    }
}

fn id(slot: u32) -> ParameterId {
    ParameterId::try_from(format!("creo:relsym:dimension#{slot}")).expect("parameter id")
}

fn round() -> Operation {
    Operation::Round(Round {
        edges: Edges::Unread,
        radius: PositiveLength::new(2.0),
    })
}

fn chamfer() -> Operation {
    Operation::Chamfer(Chamfer {
        edges: Edges::Unread,
        distance: PositiveLength::new(2.0),
        distance_from_dimension: true,
        pair: None,
    })
}

fn shell() -> Operation {
    Operation::Shell {
        removed: Faces::Unread,
        removed_from_reference: false,
        thickness: PositiveLength::new(2.0),
        side: None,
    }
}

fn revolve() -> Operation {
    Operation::Revolve(Revolve {
        profile: Profile::Unread,
        axis: None,
        angle: Some(PositiveAngle::FULL_TURN),
        effect: Effect::Unread,
        solid: None,
    })
}

/// The feature of `operation` after `apply`, with a parameter of `value` for
/// each of `elements`, whose slots count from 5.
fn bound(
    operation: Operation,
    elements: &[ModelDimension],
    value: f64,
    angle_selected: bool,
) -> Feature {
    let elements = elements
        .iter()
        .map(|element| (*element, value))
        .collect::<Vec<_>>();
    bound_with(operation, None, &elements, angle_selected)
}

/// The feature of `operation`, with `size` in place of the size of a chamfer,
/// after `apply`, with a parameter for each of `elements` of the value beside
/// it.
fn bound_with(
    operation: Operation,
    size: Option<ChamferSize>,
    elements: &[(ModelDimension, f64)],
    angle_selected: bool,
) -> Feature {
    let mut scan = crate::test_support::empty_container_scan();
    let mut ir = CadIr::empty();
    let mut relations = ModelRelations::default();
    for (slot, (element, value)) in (5..).zip(elements) {
        relations.model_dimensions.push((slot, *element));
        ir.design.parameters.push(parameter(slot, *value));
    }
    scan.features.relations = Some(relations);
    if angle_selected {
        scan.features
            .revolution_extents
            .push(FeatureRevolutionExtent {
                feature_id: FEATURE,
                offset: 0,
            });
    }
    let record = FeatureRecord::new(
        FeatureId::mint("creo:model:feature#40").expect("feature id"),
        operation,
    );
    let owners = Owners::new(&scan, &[&record], &[]).expect("owners");
    let names = Names::new(&scan, [&record.id]);
    let mut projected =
        operations::operation(&record, &Stated::new(&[], &owners, &names)).expect("operation");
    if let (Some(size), FeatureOperation::Chamfer(chamfer)) = (size, &mut projected.operation) {
        chamfer.sets[0].size = Some(size);
    }
    ir.design.features.push(super::super::feature(
        record.id.clone(),
        projected.operation,
        None,
    ));
    apply(&scan, &mut ir);
    ir.design.features.remove(0)
}

/// The parameter that the value of `feature` binds.
fn binding(feature: &Feature) -> Option<&ParameterId> {
    fn parameter<T>(dimension: &Dimension<T>) -> Option<&ParameterId> {
        match dimension {
            Dimension::Parameter(id) => Some(id),
            _ => None,
        }
    }
    match &feature.definition.operation {
        FeatureOperation::Fillet(fillet) => match fillet.sets.as_slice() {
            [FilletSet::Edges { section, .. }] => match &section.size {
                Some(FilletSize::Radius(radius)) => parameter(radius),
                _ => None,
            },
            _ => None,
        },
        FeatureOperation::Chamfer(chamfer) => match chamfer.sets.as_slice() {
            [set] => match &set.size {
                Some(ChamferSize::Distance(distance)) => parameter(distance),
                _ => None,
            },
            _ => None,
        },
        FeatureOperation::Shell(shell) => match &shell.thickness {
            Some(Thickness::OneSide {
                value: Some(value), ..
            }) => parameter(value),
            _ => None,
        },
        FeatureOperation::Revolve(revolve) => match &revolve.span {
            Some(Span::Between { end, .. }) => match end.as_ref() {
                Limit::Amount(angle) => parameter(angle),
                _ => None,
            },
            _ => None,
        },
        other => panic!("unexpected operation: {other:?}"),
    }
}

#[test]
fn a_value_binds_the_parameter_of_the_element_that_states_it() {
    let turn = 360.0_f64.to_radians();
    for (operation, dim_type, stored, value) in [
        (round(), 3, 2.0, 2.0),
        (chamfer(), 9, 2.0, 2.0),
        (shell(), 209, 2.0, 2.0),
        (revolve(), 21, 360.0, turn),
    ] {
        let feature = bound(operation, &[element(dim_type, stored)], value, true);
        assert_eq!(binding(&feature), Some(&id(5)));
    }
}

#[test]
fn a_value_that_differs_from_its_parameter_stays_a_number() {
    for (operation, dim_type) in [
        (round(), 3),
        (chamfer(), 9),
        (shell(), 209),
        (revolve(), 21),
    ] {
        let feature = bound(operation, &[element(dim_type, 3.0)], 3.0, true);
        assert_eq!(binding(&feature), None);
    }
}

#[test]
fn an_element_of_another_type_states_no_value() {
    for operation in [round(), chamfer(), shell(), revolve()] {
        let feature = bound(operation, &[element(1, 2.0)], 2.0, true);
        assert_eq!(binding(&feature), None);
    }
}

#[test]
fn two_elements_of_one_type_bind_neither() {
    for (operation, dim_type) in [
        (round(), 3),
        (chamfer(), 9),
        (shell(), 209),
        (revolve(), 21),
    ] {
        let elements = [element(dim_type, 2.0), element(dim_type, 2.0)];
        let feature = bound(operation, &elements, 2.0, true);
        assert_eq!(binding(&feature), None);
    }
}

#[test]
fn a_chamfer_and_a_shell_bind_only_the_sole_element() {
    for (operation, dim_type) in [(chamfer(), 9), (shell(), 209)] {
        let elements = [element(dim_type, 2.0), element(1, 2.0)];
        let feature = bound(operation, &elements, 2.0, true);
        assert_eq!(binding(&feature), None);
    }
}

#[test]
fn an_angle_binds_only_where_the_rows_select_it() {
    let turn = 360.0_f64.to_radians();
    let feature = bound(revolve(), &[element(21, 360.0)], turn, false);
    assert_eq!(binding(&feature), None);
}

/// The size of the one set of a chamfer.
fn chamfer_size(feature: &Feature) -> &ChamferSize {
    let FeatureOperation::Chamfer(chamfer) = &feature.definition.operation else {
        panic!("chamfer");
    };
    chamfer.sets[0].size.as_ref().expect("size")
}

fn length(value: f64) -> Option<Dimension<PositiveLength>> {
    PositiveLength::new(value).map(Dimension::Literal)
}

#[test]
fn the_two_values_of_a_chamfer_bind_their_elements_in_order() {
    let turn = 30.0_f64.to_radians();
    let distances = ChamferSize::Distances {
        first: length(1.0),
        second: length(2.0),
    };
    let elements = [(element(9, 1.0), 1.0), (element(9, 2.0), 2.0)];
    let feature = bound_with(chamfer(), Some(distances.clone()), &elements, false);
    assert_eq!(
        chamfer_size(&feature),
        &ChamferSize::Distances {
            first: Some(Dimension::Parameter(id(5))),
            second: Some(Dimension::Parameter(id(6))),
        }
    );

    let angled = ChamferSize::DistanceAngle {
        distance: length(2.0),
        angle: InteriorAngle::new(turn).map(Dimension::Literal),
    };
    let elements = [(element(9, 2.0), 2.0), (element(21, 30.0), turn)];
    let feature = bound_with(chamfer(), Some(angled), &elements, false);
    assert_eq!(
        chamfer_size(&feature),
        &ChamferSize::DistanceAngle {
            distance: Some(Dimension::Parameter(id(5))),
            angle: Some(Dimension::Parameter(id(6))),
        }
    );

    // The smaller measured setback is not the first element.
    let elements = [(element(9, 2.0), 2.0), (element(9, 1.0), 1.0)];
    let feature = bound_with(chamfer(), Some(distances.clone()), &elements, false);
    assert_eq!(chamfer_size(&feature), &distances);
}

#[test]
fn a_value_that_binds_a_parameter_is_charged_by_feature() {
    let kind = crate::loss::CreoLossCode::FeatureDimensionBindingInferred.kind();
    for dim_type in [ROUND_DIMENSION_KIND, 1] {
        let mut scan = crate::test_support::empty_container_scan();
        let mut relations = ModelRelations::default();
        relations.model_dimensions.push((5, element(dim_type, 2.0)));
        scan.features.relations = Some(relations);
        let mut ir = CadIr::empty();
        ir.design.parameters.push(parameter(5, 2.0));
        let definition = crate::decode::with_service_context(|ctx| {
            super::super::root_definition(ctx, &mut ir, ProductDefinitionKind::Part)
        })
        .expect("root definition");
        let mut carriers = SourceUnitCarriers::default();
        let feature = FeatureId::mint("creo:model:feature#40").expect("feature id");
        carriers
            .admit_feature(FeatureRecord::new(feature, round()))
            .expect("feature");
        let mut losses = Vec::new();
        crate::decode::with_service_context(|ctx| {
            super::super::project(ctx, &scan, &carriers, &mut ir, &definition, &mut losses)
        })
        .expect("projection");
        let charged = losses.iter().filter(|loss| loss.code == kind).count();
        assert_eq!(charged, usize::from(dim_type == ROUND_DIMENSION_KIND));
    }
}
