// SPDX-License-Identifier: Apache-2.0
//! Type-zero relations state `second - first = sign * dimension` on the axis
//! of their second operand vector.

use super::fixtures::{base_definition, distance_definition};
use crate::decode::section::relation::{SectionLocus, SectionRelationKind};
use crate::decode::sketch::axis::SectionAxis;
use crate::decode::sketch::coordinates::resolved_section_coordinates;
use crate::decode::sketch_transfer::constraints::{
    section_dimension_constraints_with_losses, section_zero_difference_line,
};
use crate::decode::with_service_context;
use crate::feature::definitions::test_support::replace_points;
use crate::feature::definitions::{
    FeatureDefinition, FeatureRelationTriple, FeatureSectionPoint, FeatureSkamp, FeatureSkampItem,
    FeatureSolverTableHeader, SolverSubtable,
};
use crate::feature::segment_rows::SegmentRow;
use cadmpeg_ir::design::ids::{ParameterId, SketchEntityId, SketchId};
use cadmpeg_ir::report::loss::LossNote;

const U_VECTOR: [Option<u32>; 4] = [Some(0); 4];
const V_VECTOR: [Option<u32>; 4] = [Some(1), Some(1), Some(0), Some(1)];

fn sketch() -> SketchId {
    SketchId::mint("creo:model:sketch#917").expect("valid test fixture")
}

/// Line 12 between points 1 and 2, held on `axis` by relation 8 and its joined
/// unary incidence. Dimension zero stores 3.
fn zero_difference_definition(axis: SectionAxis) -> FeatureDefinition {
    let mut definition = distance_definition(&base_definition());
    let (vector, kind, verhor) = match axis {
        SectionAxis::U => (U_VECTOR, 2, 0),
        SectionAxis::V => (V_VECTOR, 1, 1),
    };
    definition
        .segments
        .as_mut()
        .expect("segments")
        .rows
        .edit_ordinary(|rows| rows[0].vertical_horizontal = Some(verhor));
    let relations = definition.relations.as_mut().expect("relations");
    let relation = &mut relations.rows[0];
    relation.sign = 0;
    relation.operand_vectors.as_mut().expect("vectors")[1] = vector;
    relations.skamps = Some(SolverSubtable::Declared {
        rows_end: None,
        header: FeatureSolverTableHeader {
            declared_count: 1,
            entity_ref: 902,
            offset: 900,
        },
        rows: vec![FeatureSkamp {
            id: 900,
            kind,
            flags: 0,
            status: 35,
            items: vec![FeatureSkampItem {
                entity_id: 12,
                sense: 0,
            }],
            offset: 901,
        }],
    });
    relations.triples = Some(SolverSubtable::Declared {
        rows_end: None,
        header: FeatureSolverTableHeader {
            declared_count: 1,
            entity_ref: 903,
            offset: 902,
        },
        rows: vec![FeatureRelationTriple {
            relation_id: Some(8),
            equation_id: None,
            skamp_id: Some(900),
            offset: 902,
        }],
    });
    definition
}

fn constraint(definition: &FeatureDefinition) -> (SectionRelationKind, Vec<LossNote>) {
    let mut losses = Vec::new();
    let mut constraints = with_service_context(|ctx| {
        section_dimension_constraints_with_losses(ctx, definition, &sketch(), &mut losses)
    })
    .expect("constraints");
    assert_eq!(constraints.len(), 1);
    (constraints.remove(0).0.kind, losses)
}

fn place_line(definition: &mut FeatureDefinition, second: [f64; 2]) {
    replace_points(
        definition.variables.as_mut().expect("variables"),
        vec![
            FeatureSectionPoint {
                point_id: 1,
                u: Some(0.0),
                v: Some(0.0),
            },
            FeatureSectionPoint {
                point_id: 2,
                u: Some(second[0]),
                v: Some(second[1]),
            },
        ],
    );
}

#[test]
fn a_sign_zero_relation_on_an_oriented_line_names_no_dimension() {
    let entity = SketchEntityId::mint("creo:featdefs:sketch_entity#917:12").expect("entity");
    for (axis, second, expected) in [
        (
            SectionAxis::U,
            [0.0, 11.0],
            SectionRelationKind::Vertical {
                entity: entity.clone(),
            },
        ),
        (
            SectionAxis::V,
            [11.0, 0.0],
            SectionRelationKind::Horizontal { entity },
        ),
    ] {
        let mut definition = zero_difference_definition(axis);
        place_line(&mut definition, second);
        assert_eq!(
            section_zero_difference_line(
                &definition,
                &definition.relations.as_ref().expect("relations").rows[0]
            ),
            Some((12, axis))
        );
        // Dimension zero stores 3 and the line is 11 long: the relation does
        // not name that dimension, so there is nothing to contradict.
        let (kind, losses) = constraint(&definition);
        assert_eq!(kind, expected);
        assert!(losses.is_empty());
    }
}

#[test]
fn a_sign_zero_relation_on_an_oriented_line_states_no_length() {
    let definition = zero_difference_definition(SectionAxis::U);
    let coordinates = with_service_context(|ctx| resolved_section_coordinates(ctx, &definition))
        .expect("test section solve");
    assert_eq!(coordinates.get(&2), Some(&[Some(0.0), None]));
}

#[test]
fn a_signed_relation_on_the_same_line_still_refuses_a_contradicting_dimension() {
    let mut definition = zero_difference_definition(SectionAxis::U);
    place_line(&mut definition, [0.0, 11.0]);
    let relations = definition.relations.as_mut().expect("relations");
    relations.rows[0].sign = 1;
    relations.rows[0]
        .operand_vectors
        .as_mut()
        .expect("vectors")[1] = V_VECTOR;
    relations.triples = None;

    let (kind, losses) = constraint(&definition);

    assert!(matches!(
        kind,
        SectionRelationKind::Native {
            parameter: None,
            ..
        }
    ));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::CreoLossCode::SectionDimensionBindingContradiction.kind()
    );
}

#[test]
fn the_zero_difference_reading_requires_every_stored_witness() {
    type Edit = fn(&mut FeatureDefinition);
    fn skamp(definition: &mut FeatureDefinition) -> &mut FeatureSkamp {
        &mut definition
            .relations
            .as_mut()
            .expect("relations")
            .skamps
            .as_mut()
            .expect("skamps")
            .rows_mut()[0]
    }
    fn relation(
        definition: &mut FeatureDefinition,
    ) -> &mut crate::feature::definitions::FeatureRelation {
        &mut definition.relations.as_mut().expect("relations").rows[0]
    }
    let edits: [(&str, Edit); 8] = [
        ("another dimension", |definition| {
            relation(definition).dimension_id = 1;
        }),
        ("a sign", |definition| relation(definition).sign = 1),
        ("the other axis", |definition| {
            relation(definition)
                .operand_vectors
                .as_mut()
                .expect("vectors")[1] = V_VECTOR;
        }),
        ("the other orientation", |definition| {
            skamp(definition).kind = 1;
        }),
        ("an inactive incidence", |definition| {
            skamp(definition).status = 34;
        }),
        ("an endpoint sense", |definition| {
            skamp(definition).items[0].sense = 2;
        }),
        ("another line", |definition| {
            skamp(definition).items[0].entity_id = 15;
        }),
        ("no verhor", |definition| {
            definition
                .segments
                .as_mut()
                .expect("segments")
                .rows
                .edit_ordinary(|rows| rows[0].vertical_horizontal = None);
        }),
    ];
    for (witness, edit) in edits {
        let mut definition = zero_difference_definition(SectionAxis::U);
        edit(&mut definition);
        assert_eq!(
            section_zero_difference_line(
                &definition,
                &definition.relations.as_ref().expect("relations").rows[0]
            ),
            None,
            "{witness}"
        );
    }
}

/// Lines 12 between points 1 and 2 and 15 between points 5 and 6, and a signed
/// relation between points 1 and 5 that no segment spans. A second line leaves
/// point 5, so two line ends carry it. Dimension zero stores 3.
fn separate_points_definition(axis: SectionAxis, points: [[f64; 2]; 2]) -> FeatureDefinition {
    let mut definition = distance_definition(&base_definition());
    let segments = definition.segments.as_mut().expect("segments");
    let mut shared = segments.rows.edit_ordinary(|rows| {
        rows.retain(|segment| matches!(segment.external_id, 12 | 15));
        rows[1].clone()
    });
    shared.kind = crate::feature::definitions::FeatureSegmentKind::Line([5, 8]);
    shared.external_id = 17;
    shared.offset = 48;
    segments.rows.insert(SegmentRow::Ordinary(shared));
    segments.declared_count = 3;
    replace_points(
        definition.variables.as_mut().expect("variables"),
        [1, 5]
            .into_iter()
            .zip(points)
            .map(|(point_id, [u, v])| FeatureSectionPoint {
                point_id,
                u: Some(u),
                v: Some(v),
            })
            .collect(),
    );
    let relations = definition.relations.as_mut().expect("relations");
    relations.skamps = None;
    relations.rows[0].operand_vectors = Some([
        [Some(1), Some(5), None, Some(1)],
        match axis {
            SectionAxis::U => U_VECTOR,
            SectionAxis::V => V_VECTOR,
        },
        [Some(15), Some(16), Some(15), Some(1)],
    ]);
    definition
}

#[test]
fn a_signed_relation_between_separate_points_measures_its_operand_axis() {
    let start = |entity: u32| {
        SectionLocus::Start(
            SketchEntityId::mint(format!("creo:featdefs:sketch_entity#917:{entity}"))
                .expect("entity"),
        )
    };
    let parameter = ParameterId::mint("creo:featdefs:parameter#917:42").expect("parameter");
    for (axis, second, expected) in [
        (
            SectionAxis::U,
            [3.0, 11.0],
            SectionRelationKind::HorizontalDistance {
                first: start(12),
                second: start(15),
                parameter: parameter.clone(),
            },
        ),
        (
            SectionAxis::V,
            [11.0, 3.0],
            SectionRelationKind::VerticalDistance {
                first: start(12),
                second: start(15),
                parameter,
            },
        ),
    ] {
        let (kind, losses) = constraint(&separate_points_definition(axis, [[0.0, 0.0], second]));
        assert_eq!(kind, expected);
        assert!(losses.is_empty());
    }
}

#[test]
fn a_signed_relation_between_separate_points_refuses_a_contradicting_dimension() {
    let definition = separate_points_definition(SectionAxis::V, [[0.0, 0.0], [3.0, 11.0]]);

    let (kind, losses) = constraint(&definition);

    assert!(matches!(
        kind,
        SectionRelationKind::Native {
            parameter: None,
            ..
        }
    ));
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        crate::loss::CreoLossCode::SectionDimensionBindingContradiction.kind()
    );
}

#[test]
fn a_signed_relation_refuses_an_operand_axis_that_the_geometry_excludes() {
    // Equal `v` ordinates select the horizontal distance; `b` states `v`.
    let definition = separate_points_definition(SectionAxis::V, [[0.0, 0.0], [3.0, 0.0]]);

    let (kind, losses) = constraint(&definition);

    assert!(matches!(
        kind,
        SectionRelationKind::Native {
            parameter: Some(_),
            ..
        }
    ));
    assert!(losses.is_empty());
}

#[test]
fn a_signed_relation_between_separate_points_solves_only_its_operand_axis() {
    for (sign, expected) in [(1, 3.0), (0xf6, -3.0)] {
        let mut definition = separate_points_definition(SectionAxis::U, [[0.0, 0.0]; 2]);
        definition.relations.as_mut().expect("relations").rows[0].sign = sign;
        replace_points(
            definition.variables.as_mut().expect("variables"),
            vec![FeatureSectionPoint {
                point_id: 1,
                u: Some(0.0),
                v: Some(0.0),
            }],
        );

        let coordinates =
            with_service_context(|ctx| resolved_section_coordinates(ctx, &definition))
                .expect("test section solve");

        assert_eq!(coordinates.get(&5), Some(&[Some(expected), None]));
    }
}
