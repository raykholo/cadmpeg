// SPDX-License-Identifier: Apache-2.0
//! A planar sketch of every curve family the writer writes, written and
//! decoded back: each source curve and relation has a decoded counterpart and
//! the writer reports no sketch content as omitted (f3d.md §3.1, "Records of a
//! Sketch item").

use cadmpeg_ir::design::container::Container;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::sketch::{
    Contact, DefiningRole, EntityDefinition, Planar, PlanarCurve, RadialMeasure, SketchPlane,
    SketchRelation,
};
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::selection::PrincipalEntity;
use cadmpeg_ir::design::units::UnitSymbol;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::pcurve::PcurveNurbs;
use cadmpeg_ir::scalar::{Angle, PositiveLength};

use super::sketch::{
    constraint_id, entity_id, frame, near, picked, point2, principal, world, Source,
};
use super::{loss, neutral, number, parameter, parameter_id, scoped_cube, write};
use crate::loss::F3dLossCode;

const SKETCH: &str = "round";
const RADIUS_MM: f64 = 4.0;

/// The control points of the spline `sp`, a cubic Bezier segment.
const SPLINE: [(f64, f64); 4] = [(15.0, 5.0), (20.0, 15.0), (25.0, -5.0), (30.0, 5.0)];

/// The unit cube with one sketch on `XY`: a line `ln` from `a` (0, 0) to `b`
/// (10, 0); an arc `ar` about (10, 5) from `c` (10, 0) to `d` (15, 5); a
/// circle `ci` of radius 4 about `m` (40, 5); and the Bezier spline `sp`
/// from `d` to (30, 5), when `with_spline`. `joint` is the tangency of `ln` and `ar` at `b` and
/// `c`, `meet` makes `b` and `c` coincident, `size` binds the radius of `ci`
/// and `reach` is the length of `ln`.
fn round_trip_sketch(with_spline: bool) -> CadIr {
    let mut ir = scoped_cube();
    let mut source = Source::new(
        SKETCH,
        picked(principal(PrincipalEntity::XyPlane)),
        frame([0.0; 3], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
    );
    let spline = PcurveNurbs::from_lanes(
        3,
        vec![0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 1.0],
        SPLINE.iter().map(|(u, v)| point2(*u, *v)).collect(),
        None,
        false,
    )
    .expect("a cubic Bezier segment");
    source
        .entity(
            "a",
            PlanarCurve::Point(point2(0.0, 0.0)),
            &[("ln", DefiningRole::Start)],
        )
        .entity(
            "b",
            PlanarCurve::Point(point2(10.0, 0.0)),
            &[("ln", DefiningRole::End)],
        )
        .entity(
            "c",
            PlanarCurve::Point(point2(10.0, 0.0)),
            &[("ar", DefiningRole::Start)],
        )
        .entity(
            "d",
            PlanarCurve::Point(point2(15.0, 5.0)),
            &[("ar", DefiningRole::End)],
        )
        .entity(
            "m",
            PlanarCurve::Point(point2(40.0, 5.0)),
            &[("ci", DefiningRole::Center)],
        )
        .entity(
            "ln",
            PlanarCurve::Line {
                start: point2(0.0, 0.0),
                end: point2(10.0, 0.0),
            },
            &[],
        )
        .entity(
            "ar",
            PlanarCurve::Arc {
                center: point2(10.0, 5.0),
                radius: PositiveLength::new(5.0).expect("a radius"),
                start: Angle::THREE_QUARTER_TURN,
                end: Angle::ZERO,
            },
            &[],
        )
        .entity(
            "ci",
            PlanarCurve::Circle {
                center: point2(40.0, 5.0),
                radius: PositiveLength::new(RADIUS_MM).expect("a radius"),
            },
            &[],
        );
    if with_spline {
        source
            .entity(
                "e",
                PlanarCurve::Point(point2(30.0, 5.0)),
                &[("sp", DefiningRole::End)],
            )
            .entity("sp", PlanarCurve::Nurbs(spline), &[]);
    }
    let contact = Some(Contact::Ends([
        entity_id(SKETCH, "b"),
        entity_id(SKETCH, "c"),
    ]));
    let (ln, ar) = (source.operand("ln"), source.operand("ar"));
    let (a, b, c) = (
        source.operand("a"),
        source.operand("b"),
        source.operand("c"),
    );
    source
        .constraint(
            "joint",
            SketchRelation::Tangent {
                a: ln,
                b: ar,
                contact,
            },
        )
        .constraint("meet", SketchRelation::Coincident { a: b.clone(), b: c })
        .constraint(
            "size",
            SketchRelation::Radial {
                of: entity_id(SKETCH, "ci"),
                measure: RadialMeasure::Radius,
                value: Dimension::Parameter(parameter_id("size")),
            },
        )
        .constraint(
            "reach",
            SketchRelation::Distance {
                a,
                b,
                along: Some(cadmpeg_ir::design::ops::sketch::DistanceAxis::Horizontal),
                doubled: None,
                value: Dimension::Parameter(parameter_id("reach")),
            },
        );
    let id = source.add_to(&mut ir);
    let Some(Container::Ordered { members, .. }) = ir.design.containers.first_mut() else {
        panic!("the cube's timeline");
    };
    members.insert(0, Member::Feature(id));
    ir.design.parameters.extend([
        parameter(
            "size",
            "Size",
            neutral(number(RADIUS_MM, Some(UnitSymbol::Mm))),
            Some(RADIUS_MM),
        ),
        parameter(
            "reach",
            "Reach",
            neutral(number(10.0, Some(UnitSymbol::Mm))),
            Some(10.0),
        ),
    ]);
    ir
}

/// A curve as the sorted world positions that fix it, by family.
fn fixed_by(
    frame: &cadmpeg_ir::design::construction::FrameValue,
    curve: &PlanarCurve,
) -> Option<(&'static str, Vec<[f64; 3]>)> {
    let at = |u: f64, v: f64| world(frame, u, v);
    let ends = |name, points: Vec<[f64; 3]>| {
        let mut points = points;
        points.sort_by(|a, b| a.partial_cmp(b).expect("finite"));
        Some((name, points))
    };
    match curve {
        PlanarCurve::Point(p) => ends("point", vec![at(p.get().u, p.get().v)]),
        PlanarCurve::Line { start, end } => ends(
            "line",
            vec![
                at(start.get().u, start.get().v),
                at(end.get().u, end.get().v),
            ],
        ),
        PlanarCurve::Circle { center, radius } => {
            let (c, r) = (center.get(), radius.get());
            ends(
                "circle",
                vec![at(c.u, c.v), at(c.u + r, c.v), at(c.u, c.v + r)],
            )
        }
        PlanarCurve::Arc {
            center,
            radius,
            start,
            end,
        } => {
            let (c, r) = (center.get(), radius.get());
            let on = |angle: Angle| at(c.u + r * angle.get().cos(), c.v + r * angle.get().sin());
            ends("arc", vec![at(c.u, c.v), on(*start), on(*end)])
        }
        PlanarCurve::Nurbs(nurbs) => ends(
            "spline",
            nurbs
                .control_points()
                .iter()
                .map(|p| at(p.get().u, p.get().v))
                .collect(),
        ),
        _ => None,
    }
}

fn curves_in_world(ir: &CadIr) -> Vec<(&'static str, Vec<[f64; 3]>)> {
    let mut out = Vec::new();
    for entity in &ir.design.sketch_entities {
        let curve = match &entity.definition {
            EntityDefinition::Free(curve)
            | EntityDefinition::Defined {
                solved: Some(curve),
                ..
            } => curve,
            EntityDefinition::Defined { .. } => continue,
        };
        let Some(sketch) = ir.design.sketches.iter().find(|s| s.id == entity.sketch) else {
            continue;
        };
        let SketchPlane::Placed(plane) = &sketch.plane else {
            continue;
        };
        let Some(frame) = plane.resolved.as_ref() else {
            continue;
        };
        out.extend(fixed_by(frame, curve));
    }
    out
}

/// Write `ir`, check that every written curve and relation of the supported
/// families decodes back, and return the omission notes.
fn written_and_read(ir: &CadIr) -> String {
    let (report, decoded) = write(ir);
    let omitted = loss(
        &report,
        &F3dLossCode::WriterSketchContentOmitted.kind().to_string(),
    )
    .join("\n");
    assert_eq!(decoded.design.sketches.len(), 1, "{:#?}", report.losses);

    let written = curves_in_world(ir);
    let read = curves_in_world(&decoded);
    for (family, points) in &written {
        assert!(
            read.iter().any(|(other, found)| other == family
                && found.len() == points.len()
                && found.iter().zip(points).all(|(a, b)| near(*a, *b))),
            "no decoded {family} at {points:?}: {read:#?}\n{omitted}"
        );
    }

    let kinds = decoded
        .design
        .sketch_constraints
        .iter()
        .map(|constraint| &constraint.relation)
        .collect::<Vec<_>>();
    let count = |is: fn(&SketchRelation<Planar>) -> bool| kinds.iter().filter(|k| is(k)).count();
    assert_eq!(
        count(|r| matches!(r, SketchRelation::Tangent { .. })),
        1,
        "{kinds:#?}"
    );
    assert!(
        count(|r| matches!(r, SketchRelation::Coincident { .. })) >= 1,
        "{kinds:#?}"
    );
    assert_eq!(
        count(|r| matches!(
            r,
            SketchRelation::Radial {
                measure: RadialMeasure::Radius,
                ..
            }
        )),
        1,
        "{kinds:#?}"
    );
    assert_eq!(
        count(|r| matches!(r, SketchRelation::Distance { .. })),
        1,
        "{kinds:#?}"
    );

    for constraint in ["joint", "meet", "size", "reach"] {
        assert!(
            !omitted.contains(constraint_id(SKETCH, constraint).as_str()),
            "{constraint}: {omitted}"
        );
    }
    omitted
}

#[test]
fn a_sketch_of_lines_arcs_and_circles_decodes_back_with_its_relations() {
    let omitted = written_and_read(&round_trip_sketch(false));
    assert!(omitted.is_empty(), "{omitted}");
}

#[test]
fn a_spline_is_reported_and_leaves_the_other_curves_written() {
    let omitted = written_and_read(&round_trip_sketch(true));
    assert!(
        omitted.contains(entity_id(SKETCH, "sp").as_str()),
        "{omitted}"
    );
}
