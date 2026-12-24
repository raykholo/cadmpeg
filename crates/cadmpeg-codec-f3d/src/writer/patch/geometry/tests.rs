// SPDX-License-Identifier: Apache-2.0

use super::{
    opposite_major_pcurve, patch_framed_geometry, retained_plane_pcurve, ring_with_negative_major,
    GeometryEdits,
};
use crate::writer::patch::tests::NO_EDITS;
use cadmpeg_asm::sab::{Record, Token};
use cadmpeg_ir::transform::Transform;
use std::collections::BTreeMap;

#[test]
fn body_transform_reference_refuses_32_bit_wrap() {
    let records = [
        Record {
            index: 0,
            name: "transform".to_owned(),
            tokens: Vec::new().into(),
            offset: 0,
            len: 0,
        },
        Record {
            index: 1,
            name: "body".to_owned(),
            tokens: vec![
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(4_294_967_296),
            ]
            .into(),
            offset: 0,
            len: 0,
        },
    ];
    let transforms = BTreeMap::from([("f3d:brep:entity#1".to_owned(), Transform::identity())]);
    let mut bytes = Vec::new();
    patch_framed_geometry(
        &mut bytes,
        &records,
        &GeometryEdits {
            body_transforms: &transforms,
            ..NO_EDITS
        },
    )
    .expect("an unaddressable reference names no transform record");
    assert!(bytes.is_empty());
}

#[test]
fn an_edited_pcurve_moves_into_the_chart_of_its_retained_plane() {
    use cadmpeg_asm::nurbs::support_chart::NativeChart;
    use cadmpeg_ir::geometry::pcurve::PcurveNurbs;
    use cadmpeg_ir::math::Point2;
    // Poles in the writer's unit chart: plane coordinates in internal
    // centimetres.
    let unit = PcurveNurbs::from_lanes(
        1,
        vec![0.0, 0.0, 1.0, 1.0],
        vec![Point2::new(1.0, 2.0), Point2::new(-3.0, 0.5)],
        None,
        false,
    )
    .expect("unit-chart pcurve");
    let chart = NativeChart::Plane {
        reverse_v: true,
        scale: 0.5,
    };
    let retained = retained_plane_pcurve(&unit, chart).expect("retained chart");
    let points = retained
        .control_points()
        .into_iter()
        .map(cadmpeg_ir::units::FinitePoint2::get)
        .collect::<Vec<_>>();
    // Coordinates in units of the half-length reference vector, v negated.
    assert_eq!(points, [Point2::new(2.0, -4.0), Point2::new(-6.0, -1.0)]);
    // Both charts map the retained poles to the same plane points.
    for (unit_point, retained_point) in unit.control_points().into_iter().zip(&points) {
        let unit_chart = NativeChart::Plane {
            reverse_v: false,
            scale: 1.0,
        };
        assert_eq!(
            unit_chart.frame_point(unit_point.get()),
            chart.frame_point(*retained_point)
        );
    }
}

/// A stored major radius of `-6` places the tube center of longitude `θ` at
/// `θ + π`, so the point at latitude `α` and longitude `θ` of the positive
/// chart is at `(π − α, θ − π)` of the stored chart.
#[test]
fn an_edited_pcurve_moves_into_the_chart_of_a_negative_ring_torus() {
    use cadmpeg_ir::geometry::pcurve::PcurveNurbs;
    use cadmpeg_ir::math::Point2;

    let torus = |major: f64, minor: f64| Record {
        index: 0,
        name: "torus-surface".to_owned(),
        tokens: vec![
            Token::Ref(-1),
            Token::Position([0.0; 3]),
            Token::Vector3([0.0, 0.0, 1.0]),
            Token::Double(major),
            Token::Double(minor),
            Token::Vector3([1.0, 0.0, 0.0]),
        ]
        .into(),
        offset: 0,
        len: 0,
    };
    assert!(ring_with_negative_major(&torus(-6.0, 2.0)));
    assert!(ring_with_negative_major(&torus(-6.0, -2.0)));
    assert!(!ring_with_negative_major(&torus(6.0, 2.0)));
    // The sign selects a sheet here, and the writer already follows it.
    assert!(!ring_with_negative_major(&torus(-1.0, 3.0)));

    let positive = PcurveNurbs::from_lanes(
        1,
        vec![0.0, 0.0, 1.0, 1.0],
        vec![Point2::new(0.25, 0.5), Point2::new(1.0, 4.0)],
        None,
        false,
    )
    .expect("positive-chart pcurve");
    let stored = opposite_major_pcurve(&positive).expect("stored chart");
    let place = |major: f64, point: Point2| {
        let radial = major + 2.0 * point.u.cos();
        [
            radial * point.v.cos(),
            radial * point.v.sin(),
            2.0 * point.u.sin(),
        ]
    };
    for (positive, stored) in positive
        .control_points()
        .into_iter()
        .zip(stored.control_points())
    {
        for (left, right) in place(6.0, positive.get())
            .into_iter()
            .zip(place(-6.0, stored.get()))
        {
            assert!((left - right).abs() < 1e-12);
        }
    }
}
