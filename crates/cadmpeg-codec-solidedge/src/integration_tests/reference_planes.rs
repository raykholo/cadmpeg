// SPDX-License-Identifier: Apache-2.0
use std::f64::consts::PI;

use cadmpeg_ir::design::construction::{
    kinds, AnyConstruction, Construction, ConstructionInput, InputReference, Relation,
    ScalarDimension, Subject,
};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::datum::DatumElement;
use cadmpeg_ir::design::selection::{PickTarget, Picks, PrincipalEntity};
use cadmpeg_ir::math::Vector3;

use super::*;
use crate::layout::reference_plane_construction as slots;
use crate::test_support::PlanePart;

const EPS_VALUE: f64 = 1e-9;

/// One plane of a decoded document: its construction, its native option count
/// and the local codes of the losses.
struct Decoded {
    plane: Construction<kinds::Plane>,
    options: usize,
    losses: Vec<String>,
}

/// Decode `parts` and read the plane of object `id`. The construction agrees
/// with the stored plane under the neutral validator.
fn decode_plane(parts: &[(u32, PlanePart)], id: u32) -> Decoded {
    let result = SolidEdgeCodec
        .decode(
            &mut Cursor::new(test_support::driven_planes_document(parts)),
            &DecodeOptions::default(),
        )
        .unwrap();
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    let bad: Vec<_> = report
        .findings
        .iter()
        .filter(|finding| {
            finding.severity >= cadmpeg_ir::report::Severity::Error
                || format!("{finding:?}").contains("construction-misses-input")
        })
        .collect();
    assert!(bad.is_empty(), "{bad:?}");
    let feature = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id == crate::features::feature_id(id))
        .unwrap();
    let FeatureOperation::Datum(datum) = &feature.definition.operation else {
        panic!("expected datum")
    };
    let DatumElement::Plane(plane) = &datum.element else {
        panic!("expected plane")
    };
    Decoded {
        plane: plane.clone(),
        options: datum.native_options.len(),
        losses: result
            .report()
            .losses
            .iter()
            .map(|loss| loss.code.local_code().to_owned())
            .collect(),
    }
}

impl Decoded {
    fn charges(&self, code: &str) -> bool {
        self.losses.iter().any(|loss| loss == code)
    }

    fn assert_follows(&self) {
        assert_eq!(self.options, 0);
        assert!(self.charges("feature.plane-origin-assumed"));
        assert!(!self.charges("feature.plane-construction-assumed"));
        assert!(!self.charges("feature.plane-unread"));
    }

    fn assert_stays(&self) {
        assert!(self.plane.inputs.is_empty());
        assert!(self.options >= 4);
        assert!(self.charges("feature.plane-construction-assumed"));
        assert!(!self.charges("feature.plane-origin-assumed"));
    }
}

fn role(input: &ConstructionInput) -> (Subject, &Relation) {
    let role = input.role.as_ref().unwrap();
    (role.subject, &role.relation)
}

fn target(input: &ConstructionInput) -> &PickTarget {
    let Some(InputReference::Picks(selection)) = &input.reference else {
        panic!("expected picks")
    };
    let Picks::Named(picks) = &selection.picks else {
        panic!("expected named picks")
    };
    &picks.as_slice()[0].target
}

fn principal(entity: PrincipalEntity) -> PickTarget {
    PickTarget::Principal {
        entity,
        container: None,
    }
}

fn distance(input: &ConstructionInput) -> f64 {
    let Some(ScalarDimension::Length(Dimension::Literal(length))) = &input.value else {
        panic!("expected a length")
    };
    length.get()
}

/// The type, dimension and side objects of a plane at `value` on `side`.
fn measured(kind: f64, value: f64, side: f64) -> Vec<(u32, PlanePart)> {
    vec![
        (10, PlanePart::Double(kind)),
        (11, PlanePart::Dimension(value)),
        (12, PlanePart::Double(side)),
    ]
}

fn plane(
    point: [f64; 3],
    normal: [f64; 3],
    x_axis: [f64; 3],
    parent: u32,
    more: &[(usize, u32)],
) -> PlanePart {
    let mut all = vec![(slots::KIND, 10), (slots::FIRST_PARENT, parent)];
    all.extend_from_slice(more);
    PlanePart::Plane {
        point,
        normal,
        x_axis,
        slots: all,
    }
}

const MEASURED: [(usize, u32); 2] = [(slots::MEASURE, 11), (slots::SIDE, 12)];
const X: [f64; 3] = [1.0, 0.0, 0.0];
const Z: [f64; 3] = [0.0, 0.0, 1.0];
const BACK: [f64; 3] = [0.0, -1.0, 0.0];

#[test]
fn a_plane_at_a_distance_follows_its_base_plane_on_each_side() {
    // The normal of the base XZ plane is -y; the principal XZ plane has +y.
    for (side, y, stated) in [(2.0, -0.01, -10.0), (1.0, 0.01, 10.0)] {
        let mut parts = measured(11.0, 0.01, side);
        parts.push((20, plane([0.0, y, 0.0], BACK, X, 3, &MEASURED)));
        let decoded = decode_plane(&parts, 20);
        decoded.assert_follows();
        let [input] = decoded.plane.inputs.as_slice() else {
            panic!("expected one input")
        };
        assert_eq!(role(input), (Subject::Whole, &Relation::Offset));
        assert_eq!(target(input), &principal(PrincipalEntity::XzPlane));
        assert!((distance(input) - stated).abs() < EPS_VALUE);
        let resolved = decoded.plane.resolved.unwrap();
        assert!((Vector3::from(resolved.x_axis) - Vector3::new(1.0, 0.0, 0.0)).norm() < EPS_VALUE);
    }
}

#[test]
fn a_plane_on_a_face_takes_its_x_axis_from_the_edge() {
    for (sense, direction, reversed) in [(3.0, X, false), (4.0, [-1.0, 0.0, 0.0], true)] {
        let mut parts = measured(11.0, 0.002, 1.0);
        parts.extend([
            (13, PlanePart::Double(sense)),
            (14, PlanePart::Face([0.0, 0.0, 0.01], Z)),
            (15, PlanePart::Edge([0.0, 0.0, 0.01], direction)),
        ]);
        let mut more = MEASURED.to_vec();
        more.extend([(slots::EDGE, 15), (slots::EDGE_SENSE, 13)]);
        parts.push((20, plane([0.003, 0.0, 0.008], Z, X, 14, &more)));
        let decoded = decode_plane(&parts, 20);
        decoded.assert_follows();
        let [offset, edge] = decoded.plane.inputs.as_slice() else {
            panic!("expected two inputs")
        };
        assert_eq!(role(offset), (Subject::Whole, &Relation::Offset));
        assert!((distance(offset) + 2.0).abs() < EPS_VALUE);
        assert_eq!(target(offset), &PickTarget::Native { within: None });
        assert_eq!(role(edge), (Subject::XAxis, &Relation::Parallel));
        assert_eq!(edge.reversed, Some(reversed));
    }
}

#[test]
fn a_second_parent_directs_the_x_axis_of_a_parallel_plane() {
    // +z times the +x normal of the base YZ plane is +y.
    for (sense, x_axis, reversed) in [(3.0, [0.0, 1.0, 0.0], false), (4.0, [0.0, -1.0, 0.0], true)]
    {
        let parts = [
            (10, PlanePart::Double(11.0)),
            (13, PlanePart::Double(sense)),
            (14, PlanePart::Face([0.0, 0.0, 0.01], Z)),
            (
                20,
                plane(
                    [0.0, 0.0, 0.01],
                    Z,
                    x_axis,
                    14,
                    &[(slots::SECOND_PARENT, 2), (slots::EDGE_SENSE, 13)],
                ),
            ),
        ];
        let decoded = decode_plane(&parts, 20);
        decoded.assert_follows();
        let [whole, axis] = decoded.plane.inputs.as_slice() else {
            panic!("expected two inputs")
        };
        assert_eq!(role(whole), (Subject::Whole, &Relation::Coincident));
        assert_eq!(role(axis), (Subject::XAxis, &Relation::Parallel));
        assert_eq!(axis.reversed, Some(reversed));
        let Some(InputReference::Built(built)) = &axis.reference else {
            panic!("expected a nested construction")
        };
        let AnyConstruction::Direction(direction) = built.as_ref() else {
            panic!("expected a direction")
        };
        assert_eq!(
            target(&direction.inputs[1]),
            &principal(PrincipalEntity::YzPlane)
        );
    }
}

#[test]
fn a_plane_without_a_distance_coincides_with_an_earlier_datum() {
    let mut parts = measured(11.0, 0.01, 2.0);
    parts.push((20, plane([0.0, 0.0, 0.01], Z, X, 1, &MEASURED)));
    parts.push((21, plane([0.0, 0.0, 0.01], Z, X, 20, &[])));
    let decoded = decode_plane(&parts, 21);
    decoded.assert_follows();
    let [input] = decoded.plane.inputs.as_slice() else {
        panic!("expected one input")
    };
    assert_eq!(role(input), (Subject::Whole, &Relation::Coincident));
    assert_eq!(
        target(input),
        &PickTarget::Datum {
            feature: crate::features::feature_id(20),
            part: None
        }
    );
}

#[test]
fn a_plane_whose_parent_comes_later_stays_at_its_stored_position() {
    let parts = [
        (10, PlanePart::Double(11.0)),
        (20, plane([0.0; 3], Z, X, 21, &[])),
        (21, plane([0.0; 3], Z, X, 1, &[])),
    ];
    let decoded = decode_plane(&parts, 20);
    assert!(decoded.plane.inputs.is_empty());
    assert!(decoded.charges("feature.plane-construction-assumed"));
}

#[test]
fn a_plane_through_a_key_point_is_parallel_to_its_parent() {
    let parts = [
        (10, PlanePart::Double(11.0)),
        (16, PlanePart::Vertex([0.004, 0.006, 0.001])),
        (
            20,
            plane([0.0, 0.006, 0.0], BACK, X, 3, &[(slots::KEY_POINT, 16)]),
        ),
    ];
    let decoded = decode_plane(&parts, 20);
    decoded.assert_follows();
    let [parallel, point] = decoded.plane.inputs.as_slice() else {
        panic!("expected two inputs")
    };
    assert_eq!(role(parallel), (Subject::Whole, &Relation::Parallel));
    assert_eq!(parallel.reversed, Some(true));
    assert_eq!(target(parallel), &principal(PrincipalEntity::XzPlane));
    assert_eq!(role(point), (Subject::Whole, &Relation::Coincident));
    assert_eq!(target(point), &PickTarget::Native { within: None });
}

#[test]
fn an_angled_plane_turns_about_the_line_of_its_parents() {
    let angle = PI / 6.0;
    let mut parts = measured(12.0, angle, 2.0);
    parts.push((13, PlanePart::Double(3.0)));
    let mut more = MEASURED.to_vec();
    more.extend([(slots::SECOND_PARENT, 2), (slots::EDGE_SENSE, 13)]);
    parts.push((
        20,
        plane([0.0; 3], [angle.sin(), -angle.cos(), 0.0], Z, 3, &more),
    ));
    let decoded = decode_plane(&parts, 20);
    decoded.assert_follows();
    let [line, turn] = decoded.plane.inputs.as_slice() else {
        panic!("expected two inputs")
    };
    assert_eq!(role(line), (Subject::Whole, &Relation::Coincident));
    let Some(InputReference::Built(built)) = &line.reference else {
        panic!("expected a nested construction")
    };
    let AnyConstruction::Axis(axis) = built.as_ref() else {
        panic!("expected an axis")
    };
    assert_eq!(
        target(&axis.inputs[0]),
        &principal(PrincipalEntity::XzPlane)
    );
    assert_eq!(
        target(&axis.inputs[1]),
        &principal(PrincipalEntity::YzPlane)
    );
    let direction = Vector3::from(axis.resolved.as_ref().unwrap().direction);
    assert!((direction - Vector3::new(0.0, 0.0, 1.0)).norm() < EPS_VALUE);
    assert_eq!(role(turn), (Subject::Whole, &Relation::Angle));
    assert_eq!(target(turn), &principal(PrincipalEntity::XzPlane));
    let Some(ScalarDimension::Angle(Dimension::Literal(stated))) = &turn.value else {
        panic!("expected an angle")
    };
    assert!((stated.get() - (angle - PI)).abs() < EPS_VALUE);
}

#[test]
fn a_construction_that_does_not_give_the_stored_plane_stays_native() {
    for (kind, z, side, second) in [
        // The stored plane is on the other side.
        (11.0, 0.01, 1.0, 0),
        // The distance differs.
        (11.0, 0.02, 2.0, 0),
        // Values without a stated meaning.
        (11.0, 0.01, 3.0, 0),
        (13.0, 0.01, 2.0, 0),
        // A second parent without an edge sense.
        (11.0, 0.01, 2.0, 2),
    ] {
        let mut parts = measured(kind, 0.01, side);
        let mut all = MEASURED.to_vec();
        all.push((slots::SECOND_PARENT, second));
        parts.push((20, plane([0.0, 0.0, z], Z, X, 1, &all)));
        decode_plane(&parts, 20).assert_stays();
    }
}

#[test]
fn user_reference_plane_is_a_valid_datum() {
    let bytes = test_support::reference_plane_document([0.0, 0.0, 1.0], 526);
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|f| f.id == crate::features::feature_id(20))
        .unwrap();
    let FeatureOperation::Datum(datum) = &feature.definition.operation else {
        panic!("expected datum")
    };
    let DatumElement::Plane(plane) = &datum.element else {
        panic!("expected plane")
    };
    assert_eq!(plane.resolved.as_ref().unwrap().origin.get().x, 25.0);
    assert_eq!(datum.native_options.len(), 4);
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "feature.plane-construction-assumed"));
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(
        !report
            .findings
            .iter()
            .any(|f| f.severity >= cadmpeg_ir::report::Severity::Error),
        "{:?}",
        report.findings
    );
}

#[test]
fn invalid_reference_planes_stay_native() {
    for (normal, length) in [
        ([0.0, 0.0, 2.0], 526),
        ([0.0, 0.0, 1.0], 40),
        ([f64::NAN, 0.0, 1.0], 526),
    ] {
        let bytes = test_support::reference_plane_document(normal, length);
        let result = SolidEdgeCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .unwrap();
        let feature = result
            .ir()
            .design
            .features
            .iter()
            .find(|f| f.id == crate::features::feature_id(20))
            .unwrap();
        assert!(matches!(
            feature.definition.operation,
            FeatureOperation::Native { .. }
        ));
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "feature.plane-unread"));
    }
}

#[test]
fn plane_without_construction_slots_charges_unread_slots() {
    let bytes = test_support::reference_plane_document([0.0, 0.0, 1.0], 61);
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|f| f.id == crate::features::feature_id(20))
        .unwrap();
    let FeatureOperation::Datum(datum) = &feature.definition.operation else {
        panic!("expected datum")
    };
    assert!(matches!(datum.element, DatumElement::Plane(_)));
    assert!(datum.native_options.is_empty());
    assert_eq!(
        feature.unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "feature.plane-unread"));
}
