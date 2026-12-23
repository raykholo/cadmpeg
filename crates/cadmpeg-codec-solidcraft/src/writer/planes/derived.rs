// SPDX-License-Identifier: Apache-2.0
//! Datum planes that several inputs fix (`docs/formats/solidcraft.md` §3.4).
//!
//! The inputs select a form: parallel to a parent with a directed x axis, at
//! an angle about a line, parallel to a parent through a point, square to a
//! curve at a ratio of its length, or through three points. Each form
//! calculates the frame that `SolidCraft` gives the record and compares it with
//! the resolved plane, and refuses where the two differ.

use cadmpeg_core::{json, CodecError};
use cadmpeg_ir::design::construction::{
    kinds, AnyConstruction, AxisValue, Construction, ConstructionInput, InputReference, PlaneValue,
    Relation, ScalarDimension, Subject,
};
use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve, SketchPlane};
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picked, Picks, PrincipalEntity};
use cadmpeg_ir::geometry::InlineCurve;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{Angle, FiniteReal};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};
use serde_json::Value;

use super::{
    apart, base_plane, cross, dot, evaluated, frame_of, live_plane, neg, offset_distance,
    placement, plain, refuse, source_only, sub, BasePlane, DatumSite, LoweredPlane, Placement,
    PlaneFrame, Refusal, FRAME_AGREEMENT,
};
use crate::writer::sketch::{ccw_sweep, point_id, EntityIndices};

type V3 = [f64; 3];

/// The inputs of a plane by the part that each constrains.
struct Stated<'a> {
    whole: Vec<(&'a Relation, &'a ConstructionInput)>,
    origin: Option<(&'a Relation, &'a ConstructionInput)>,
    x_axis: Option<&'a ConstructionInput>,
}

/// The record of a plane and the frame that `SolidCraft` gives it.
struct Built {
    plane: Value,
    frame: PlaneFrame,
    axis: Option<Value>,
}

/// What directs the x axis of a plane.
enum XAxis {
    /// No input states it.
    Unstated,
    /// An input directs it. The reason says why the written axis does not
    /// follow that input.
    Stated(Option<String>),
}

impl XAxis {
    fn of(input: Option<&ConstructionInput>) -> Self {
        input.map_or(Self::Unstated, |input| {
            Self::Stated(moving(input.reference.as_ref()))
        })
    }
}

/// A line that a plane turns about.
struct Line {
    origin: V3,
    /// The direction that the source states.
    stated: V3,
    /// The direction that `SolidCraft` turns about.
    turned: V3,
    /// The reference that the line follows. A line with no reference is fixed.
    reference: Option<Value>,
    /// The definition of the construction axis that `reference` names.
    axis: Option<Value>,
}

pub(super) fn plane_ref(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
) -> Result<LoweredPlane, Refusal> {
    plain(plane)?;
    if plane.solution.is_some() {
        return Err(refuse("has an unsupported solution choice").into());
    }
    let stated = stated(&plane.inputs)?;
    let resolved = plane
        .resolved
        .as_ref()
        .ok_or_else(|| refuse("with several inputs has no resolved frame"))?;
    if stated.origin.is_none() {
        if let [(_, input)] = stated.whole.as_slice() {
            return parallel(site, plane, input, stated.x_axis, resolved);
        }
    }
    let find = |relation: &Relation| {
        stated
            .whole
            .iter()
            .find(|(found, _)| *found == relation)
            .map(|(_, input)| *input)
    };
    let pair = stated.whole.len() == 2 && stated.origin.is_none();
    let coincident = find(&Relation::Coincident);
    let built = if let (true, Some(line), Some(angle)) = (pair, coincident, find(&Relation::Angle))
    {
        angled(site, plane, line, angle, resolved)?
    } else if let (true, Some(point), Some(parent)) = (pair, coincident, find(&Relation::Parallel))
    {
        through_point(site, plane, parent, point, resolved)?
    } else if let Some(at) = find(&Relation::AtParameter) {
        along_path(site, &stated, at)?
    } else if stated.whole.len() == 3
        && stated
            .whole
            .iter()
            .all(|(relation, _)| **relation == Relation::Coincident)
    {
        return three_points(site, &stated, resolved);
    } else {
        return Err(refuse("has unsupported inputs").into());
    };
    settle(
        built,
        resolved,
        XAxis::of(stated.x_axis),
        stated.origin.is_some(),
    )
}

fn stated(inputs: &[ConstructionInput]) -> Result<Stated<'_>, CodecError> {
    let mut stated = Stated {
        whole: Vec::new(),
        origin: None,
        x_axis: None,
    };
    for input in inputs {
        let Some(role) = &input.role else {
            return Err(refuse("input has no role"));
        };
        match (&role.subject, &role.relation) {
            (Subject::Whole, relation) => stated.whole.push((relation, input)),
            (Subject::Origin, relation) if stated.origin.is_none() => {
                stated.origin = Some((relation, input));
            }
            (Subject::XAxis, Relation::Parallel)
                if stated.x_axis.is_none() && input.value.is_none() =>
            {
                stated.x_axis = Some(input);
            }
            _ => return Err(refuse("has unsupported inputs")),
        }
    }
    Ok(stated)
}

/// The plane with its frame compared with `resolved`. An input states the
/// origin where `origin` is set.
fn settle(
    built: Built,
    resolved: &PlaneValue,
    x_axis: XAxis,
    origin: bool,
) -> Result<LoweredPlane, Refusal> {
    let Built {
        mut plane,
        mut frame,
        axis,
    } = built;
    let target = frame_of(resolved);
    let offset = sub(target.origin, frame.origin);
    if !within(dot(offset, frame.normal)) || (origin && !within(norm(offset))) {
        return Err(apart("resolved origin is not on the emitted plane"));
    }
    if same(target.normal, neg(frame.normal)) {
        plane = json!({"type": "flipped", "base": plane});
        frame.normal = neg(frame.normal);
    } else if !same(target.normal, frame.normal) {
        return Err(apart("resolved normal does not match the emitted plane"));
    }
    if same(target.x_axis, neg(frame.x_axis)) {
        plane = half_turn(&plane);
        frame.x_axis = neg(frame.x_axis);
    }
    let turned = !same(target.x_axis, frame.x_axis);
    let x_axis = match x_axis {
        XAxis::Stated(_) if turned => {
            return Err(apart(
                "resolved x axis is not one that the emitted plane can take",
            ));
        }
        XAxis::Stated(reason) => reason,
        XAxis::Unstated => turned.then(|| {
            "no input states it, and SolidCraft gives it another direction than the resolved one"
                .to_owned()
        }),
    };
    Ok(LoweredPlane {
        plane,
        frame,
        x_axis,
        axis,
    })
}

/// `plane` turned by a half turn about its normal.
fn half_turn(plane: &Value) -> Value {
    let base = if plane["type"] == "flipped" && plane.get("about_y").is_none() {
        plane["base"].clone()
    } else {
        json!({"type": "flipped", "base": plane})
    };
    json!({"type": "flipped", "base": base, "about_y": true})
}

/// The plane parallel to one parent whose x axis an input directs.
fn parallel(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    input: &ConstructionInput,
    x_axis: Option<&ConstructionInput>,
    resolved: &PlaneValue,
) -> Result<LoweredPlane, Refusal> {
    let LoweredPlane {
        plane: record,
        frame,
        ..
    } = live_plane(
        site.ir,
        plane,
        input,
        site.lineage,
        Some(site.ownership),
        Some(placement(resolved)),
    )?;
    let target = frame_of(resolved);
    let stands = same(target.normal, frame.normal)
        && within(dot(sub(target.origin, frame.origin), frame.normal));
    let built = Built {
        plane: record,
        frame,
        axis: None,
    };
    let settled = settle(built, resolved, XAxis::of(x_axis), false);
    let (Err(_), true, Some(axis)) = (&settled, stands, principal(input.reference.as_ref())) else {
        return settled;
    };
    // A principal plane does not move, so a frame placed at the distance along
    // it follows everything that the offset follows.
    let distance = match &input.value {
        Some(ScalarDimension::Length(length)) => {
            offset_distance(length, input.reversed == Some(true), site.lineage)?
        }
        _ => "0 mm".to_owned(),
    };
    let mut origin = target.origin.map(|part| format!("{} mm", part + 0.0));
    origin[axis] = distance;
    Ok(LoweredPlane {
        plane: json!({
            "type": "placed",
            "origin": origin,
            "x_dir": target.x_axis,
            "y_dir": cross(target.normal, target.x_axis)
        }),
        frame: target,
        x_axis: x_axis.and_then(|input| moving(input.reference.as_ref())),
        axis: None,
    })
}

/// The world axis along the normal of the principal plane that `reference`
/// picks.
fn principal(reference: Option<&InputReference>) -> Option<usize> {
    let PickTarget::Principal {
        entity,
        container: None,
    } = &sole_pick(reference?).ok()?.target
    else {
        return None;
    };
    match entity {
        PrincipalEntity::XyPlane => Some(2),
        PrincipalEntity::XzPlane => Some(1),
        PrincipalEntity::YzPlane => Some(0),
        _ => None,
    }
}

/// The plane that turns a parent about a line.
fn angled(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    line: &ConstructionInput,
    angle: &ConstructionInput,
    resolved: &PlaneValue,
) -> Result<Built, Refusal> {
    let Some(ScalarDimension::Angle(value)) = &angle.value else {
        return Err(refuse("angle input has no angle").into());
    };
    if angle.reversed == Some(true) || line.value.is_some() {
        return Err(refuse("has unsupported inputs").into());
    }
    let against = line.reversed == Some(true);
    let line = turn_line(site, plane, reference(line)?)?;
    let stated = if against {
        neg(line.stated)
    } else {
        line.stated
    };
    let turn = evaluated(site.ir, value, Angle::get)
        .filter(|turn| turn.is_finite())
        .ok_or_else(|| refuse("angle is unresolved"))?;
    let expression =
        crate::writer::expr::dimension(Some(value), &site.lineage.parameters, Angle::get, " rad")?;
    let expression = if dot(line.turned, stated) < 0.0 {
        format!("-({expression})")
    } else {
        expression
    };
    let back = |point: V3| add(line.origin, rotate(sub(point, line.origin), stated, -turn));
    let target = frame_of(resolved);
    let base = parent(
        site,
        plane,
        angle,
        Placement {
            origin: back(target.origin),
            x_axis: rotate(target.x_axis, stated, -turn),
        },
    )?;
    if !within(dot(sub(line.origin, base.frame.origin), base.frame.normal))
        || !within(dot(stated, base.frame.normal))
    {
        return Err(apart("turns about a line that does not lie in its parent"));
    }
    let mut record = json!({
        "type": "at_angle",
        "base": base.plane,
        "axis_origin": line.origin,
        "axis_dir": line.turned,
        "angle": expression
    });
    if let Some(reference) = line.reference {
        record["line"] = reference;
    }
    Ok(Built {
        plane: record,
        frame: PlaneFrame {
            origin: add(
                line.origin,
                rotate(sub(base.frame.origin, line.origin), stated, turn),
            ),
            x_axis: rotate(base.frame.x_axis, stated, turn),
            normal: rotate(base.frame.normal, stated, turn),
        },
        axis: line.axis,
    })
}

/// The plane parallel to a parent through a point.
fn through_point(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    parallel: &ConstructionInput,
    point: &ConstructionInput,
    resolved: &PlaneValue,
) -> Result<Built, Refusal> {
    if parallel.value.is_some() || point.value.is_some() {
        return Err(refuse("has unsupported inputs").into());
    }
    let (record, at) = point_ref(site, reference(point)?)?;
    let base = parent(site, plane, parallel, placement(resolved))?;
    let along = dot(sub(at, base.frame.origin), base.frame.normal);
    Ok(Built {
        plane: json!({"type": "through_point", "base": base.plane, "point": record}),
        frame: PlaneFrame {
            origin: add(base.frame.origin, scale(base.frame.normal, along)),
            ..base.frame
        },
        axis: None,
    })
}

/// The plane square to a sketch curve at a ratio of its length.
fn along_path(
    site: DatumSite<'_>,
    stated: &Stated<'_>,
    at: &ConstructionInput,
) -> Result<Built, Refusal> {
    let consistent = |relation: &Relation, input: &ConstructionInput| match relation {
        Relation::AtParameter => {
            input.reference == at.reference
                && input.value == at.value
                && input.reversed == at.reversed
        }
        Relation::Perpendicular => input.reference == at.reference && input.value.is_none(),
        _ => false,
    };
    let square = stated
        .whole
        .iter()
        .any(|(relation, _)| **relation == Relation::Perpendicular);
    if !square
        || !stated
            .whole
            .iter()
            .chain(&stated.origin)
            .all(|(relation, input)| consistent(relation, input))
    {
        return Err(refuse("has unsupported inputs").into());
    }
    let Some(ScalarDimension::Ratio(ratio)) = &at.value else {
        return Err(refuse("curve position is not a ratio of its length").into());
    };
    let pick = sole_pick(reference(at)?)?;
    let PickTarget::SketchEntity(entity) = &pick.target else {
        return Err(match &pick.target {
            PickTarget::Native { .. } => source_only(pick),
            _ => refuse("is square to a curve that is not a sketch curve"),
        }
        .into());
    };
    let curve = SketchEntityAt::of(site, entity)?;
    let id = curve
        .indices
        .curve_id
        .as_ref()
        .ok_or_else(|| refuse("is square to a sketch entity that is not a curve"))?;
    let value = evaluated(site.ir, ratio, FiniteReal::get)
        .ok_or_else(|| refuse("curve position is unresolved"))?;
    let mut expression =
        crate::writer::expr::dimension(Some(ratio), &site.lineage.parameters, FiniteReal::get, "")?;
    let mut fraction = value;
    if at.reversed == Some(true) {
        expression = format!("1 - ({expression})");
        fraction = 1.0 - value;
    }
    if !(0.0..=1.0).contains(&fraction) {
        return Err(refuse("curve position is outside the curve").into());
    }
    let (point, tangent) = curve.at(fraction)?;
    Ok(Built {
        plane: json!({
            "type": "along_path",
            "path": {"type": "sketch_curve", "sketch": curve.feature, "curve": id},
            "t": expression
        }),
        frame: PlaneFrame {
            origin: point,
            x_axis: path_x_axis(tangent)?,
            normal: tangent,
        },
        axis: None,
    })
}

/// The x axis of a plane square to a path: horizontal, or +X where the path
/// runs along Z.
fn path_x_axis(tangent: V3) -> Result<V3, CodecError> {
    let level = [-tangent[1], tangent[0], 0.0];
    if norm(level) <= FRAME_AGREEMENT {
        return Ok([1.0, 0.0, 0.0]);
    }
    unit(level).ok_or_else(|| refuse("is square to a curve with no direction"))
}

/// The plane through three points. The first is its origin and the second
/// directs its x axis.
fn three_points(
    site: DatumSite<'_>,
    stated: &Stated<'_>,
    resolved: &PlaneValue,
) -> Result<LoweredPlane, Refusal> {
    let mut points = Vec::new();
    for (_, input) in &stated.whole {
        if input.value.is_some() {
            return Err(refuse("has unsupported inputs").into());
        }
        let named = reference(input)?;
        let (record, at) = point_ref(site, named)?;
        points.push((named, record, at));
    }
    let place = |wanted: &InputReference| {
        points
            .iter()
            .position(|(named, _, _)| *named == wanted)
            .ok_or_else(|| refuse("has unsupported inputs"))
    };
    let mut first = match stated.origin {
        Some((Relation::Coincident, input)) if input.value.is_none() => {
            Some(place(reference(input)?)?)
        }
        Some(_) => return Err(refuse("has unsupported inputs").into()),
        None => None,
    };
    let mut second = None;
    if let Some(input) = stated.x_axis {
        let Some(InputReference::Built(built)) = &input.reference else {
            return Err(refuse("has unsupported inputs").into());
        };
        let AnyConstruction::Axis(axis) = built.as_ref() else {
            return Err(refuse("has unsupported inputs").into());
        };
        let [from, to] = axis.inputs.as_slice() else {
            return Err(refuse("has unsupported inputs").into());
        };
        let from = place(reference(from)?)?;
        if input.reversed == Some(true) || first.is_some_and(|first| first != from) {
            return Err(refuse("has unsupported inputs").into());
        }
        first = Some(from);
        second = Some(place(reference(to)?)?);
    }
    let target = frame_of(resolved);
    let mut chosen = None;
    for order in [
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ] {
        if first.is_some_and(|first| first != order[0])
            || second.is_some_and(|second| second != order[1])
        {
            continue;
        }
        let [a, b, c] = order.map(|index| &points[index]);
        let to_second = sub(b.2, a.2);
        let (Some(x_axis), Some(normal)) = (unit(to_second), unit(cross(to_second, sub(c.2, a.2))))
        else {
            return Err(refuse("passes through three points on one line").into());
        };
        let frame = PlaneFrame {
            origin: a.2,
            x_axis,
            normal,
        };
        let agrees =
            within(norm(sub(target.origin, frame.origin))) && same(target.x_axis, frame.x_axis);
        if agrees || chosen.is_none() {
            chosen = Some(Built {
                plane: json!({"type": "three_points", "a": a.1, "b": b.1, "c": c.1}),
                frame,
                axis: None,
            });
        }
        if agrees {
            break;
        }
    }
    let built = chosen.ok_or_else(|| refuse("has unsupported inputs"))?;
    settle(
        built,
        resolved,
        match stated.x_axis {
            Some(_) => XAxis::Stated(None),
            None => XAxis::Unstated,
        },
        stated.origin.is_some(),
    )
}

/// The parent plane of an input that gives an angle or a parallel.
fn parent(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    input: &ConstructionInput,
    on_face: Placement,
) -> Result<BasePlane, Refusal> {
    base_plane(
        site.ir,
        plane,
        input,
        site.lineage,
        Some(site.ownership),
        None,
        Some(on_face),
    )
}

fn reference(input: &ConstructionInput) -> Result<&InputReference, CodecError> {
    input
        .reference
        .as_ref()
        .ok_or_else(|| refuse("input has no reference"))
}

fn sole_pick(reference: &InputReference) -> Result<&Picked, CodecError> {
    let InputReference::Picks(selection) = reference else {
        return Err(refuse("does not reference a pick"));
    };
    if selection.at != Anchor::Input {
        return Err(refuse("reference is not an input pick"));
    }
    let Picks::Named(picks) = &selection.picks else {
        return Err(refuse("reference is not a named pick"));
    };
    let [pick] = picks.as_slice() else {
        return Err(refuse("reference is not one pick"));
    };
    if pick.context.is_some() || pick.domain.is_some() {
        return Err(refuse("reference pick has unsupported fields"));
    }
    Ok(pick)
}

fn turn_line(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    reference: &InputReference,
) -> Result<Line, Refusal> {
    let InputReference::Built(built) = reference else {
        return picked_line(site, sole_pick(reference)?, None);
    };
    let AnyConstruction::Axis(axis) = built.as_ref() else {
        return Err(refuse("turns about a reference that is not a line").into());
    };
    let simple = axis.after.is_empty()
        && axis.solution.is_none()
        && axis.inputs.iter().all(|input| {
            input.value.is_none()
                && input.reversed != Some(true)
                && input.role.as_ref().is_some_and(|role| {
                    role.subject == Subject::Whole && role.relation == Relation::Coincident
                })
        });
    match axis.inputs.as_slice() {
        [input] if simple => picked_line(
            site,
            sole_pick(self::reference(input)?)?,
            axis.resolved.as_ref(),
        ),
        [first, second] if simple => {
            plane_line(site, plane, [first, second], axis.resolved.as_ref())
        }
        _ => Err(refuse("turns about a line with unsupported inputs").into()),
    }
}

/// The line where two planes meet. `SolidCraft` directs it along the vector
/// product of the two normals.
fn plane_line(
    site: DatumSite<'_>,
    plane: &Construction<kinds::Plane>,
    parents: [&ConstructionInput; 2],
    resolved: Option<&AxisValue>,
) -> Result<Line, Refusal> {
    let read = |input: &ConstructionInput| {
        base_plane(
            site.ir,
            plane,
            input,
            site.lineage,
            Some(site.ownership),
            None,
            None,
        )
    };
    let fixed = parents
        .iter()
        .all(|input| principal(input.reference.as_ref()).is_some());
    let mut planes = [read(parents[0])?, read(parents[1])?];
    let mut direction = cross(planes[0].frame.normal, planes[1].frame.normal);
    if let Some(resolved) = resolved {
        if dot(direction, vector(resolved.direction)) < 0.0 {
            planes.swap(0, 1);
            direction = neg(direction);
        }
    }
    let square = dot(direction, direction);
    let [first, second] = planes;
    let Some(along) = unit(direction) else {
        return Err(refuse("turns about the line of two parallel planes").into());
    };
    let height = |plane: &PlaneFrame| dot(plane.origin, plane.normal);
    let origin = scale(
        add(
            scale(cross(second.frame.normal, direction), height(&first.frame)),
            scale(cross(direction, first.frame.normal), height(&second.frame)),
        ),
        1.0 / square,
    );
    if let Some(resolved) = resolved {
        holds(origin, along, resolved)?;
    }
    let parent = |plane: Value| json!({"type": "plane", "plane": plane});
    Ok(Line {
        origin,
        stated: along,
        turned: along,
        reference: (!fixed).then(|| json!({"type": "axis", "feature": site.axis_id})),
        axis: (!fixed).then(
            || json!({"type": "two_planes", "a": parent(first.plane), "b": parent(second.plane)}),
        ),
    })
}

/// The line of one picked axis, sketch line or straight edge. `SolidCraft`
/// takes the direction of a line that it follows from [`followed_direction`].
fn picked_line(
    site: DatumSite<'_>,
    pick: &Picked,
    resolved: Option<&AxisValue>,
) -> Result<Line, Refusal> {
    let directed = |direction: V3| match resolved {
        Some(resolved) if dot(direction, vector(resolved.direction)) < 0.0 => neg(direction),
        _ => direction,
    };
    let (origin, stated, reference) = match &pick.target {
        PickTarget::Principal {
            entity,
            container: None,
        } => {
            let direction = match entity {
                PrincipalEntity::XAxis => [1.0, 0.0, 0.0],
                PrincipalEntity::YAxis => [0.0, 1.0, 0.0],
                PrincipalEntity::ZAxis => [0.0, 0.0, 1.0],
                _ => return Err(refuse("turns about a reference that is not a line").into()),
            };
            ([0.0; 3], directed(direction), None)
        }
        PickTarget::SketchEntity(entity) => {
            let line = SketchEntityAt::of(site, entity)?;
            let PlanarCurve::Line { .. } = line.curve else {
                return Err(refuse("turns about a sketch entity that is not a line").into());
            };
            let id = line
                .indices
                .curve_id
                .as_ref()
                .ok_or_else(|| refuse("turns about a sketch entity that is not a line"))?;
            let (origin, direction) = line.at(0.0)?;
            (
                origin,
                directed(direction),
                Some(json!({"type": "sketch_curve", "sketch": line.feature, "curve": id})),
            )
        }
        PickTarget::Entity(_) => {
            let (body, name) =
                crate::writer::references::resolve_edge_name(site.ir, site.lineage, pick)?
                    .ok_or_else(|| refuse("turns about a pick that names no edge"))?;
            in_root(site, &body)?;
            let (origin, direction) = match resolved {
                Some(resolved) => (point(resolved.origin), vector(resolved.direction)),
                None => witness_line(pick)
                    .ok_or_else(|| refuse("turns about an edge pick that states no line"))?,
            };
            let at = pick
                .witness
                .as_ref()
                .and_then(|witness| witness.point)
                .map(point)
                .or_else(|| {
                    let ends = pick.witness.as_ref()?.endpoints?;
                    Some(scale(add(point(ends[0]), point(ends[1])), 0.5))
                })
                .ok_or_else(|| refuse("turns about an edge pick that states no position"))?;
            if !within(norm(cross(sub(at, origin), direction))) {
                return Err(apart("turns about an edge pick that is not on its line"));
            }
            (
                origin,
                direction,
                Some(json!({"type": "edge", "at": at, "name": name})),
            )
        }
        PickTarget::Native { .. } => return Err(source_only(pick).into()),
        _ => return Err(refuse("turns about a reference that is not a line").into()),
    };
    if let Some(resolved) = resolved {
        holds(origin, stated, resolved)?;
    }
    Ok(Line {
        origin,
        stated,
        turned: match reference {
            Some(_) => followed_direction(stated)?,
            None => stated,
        },
        reference,
        axis: None,
    })
}

/// Whether the resolved line is the line through `origin` along `direction`.
fn holds(origin: V3, direction: V3, resolved: &AxisValue) -> Result<(), Refusal> {
    if within(norm(cross(vector(resolved.direction), direction)))
        && within(norm(cross(sub(point(resolved.origin), origin), direction)))
    {
        Ok(())
    } else {
        Err(apart("turns about a line that is not its resolved line"))
    }
}

/// The direction that `SolidCraft` gives a line that it follows: the sense in
/// which the largest component is positive.
fn followed_direction(direction: V3) -> Result<V3, CodecError> {
    let largest = direction
        .iter()
        .fold(0.0_f64, |top, part| top.max(part.abs()));
    let mut leading = direction
        .iter()
        .filter(|part| largest - part.abs() <= FRAME_AGREEMENT);
    let positive = leading.next().is_some_and(|part| *part > 0.0);
    if leading.any(|part| (*part > 0.0) != positive) {
        return Err(refuse(
            "turns about a line whose direction in SolidCraft is not known",
        ));
    }
    Ok(if positive { direction } else { neg(direction) })
}

/// The line that the witness of an edge pick states.
fn witness_line(pick: &Picked) -> Option<(V3, V3)> {
    let witness = pick.witness.as_ref()?;
    if let Some([start, end]) = witness.endpoints {
        return Some((point(start), unit(sub(point(end), point(start)))?));
    }
    match witness.curves.as_slice() {
        [InlineCurve::Line(line)] => Some((point(line.origin()), vector(line.direction()))),
        _ => None,
    }
}

/// The record and the position of a point that a plane passes through.
fn point_ref(site: DatumSite<'_>, reference: &InputReference) -> Result<(Value, V3), CodecError> {
    let pick = sole_pick(reference)?;
    match &pick.target {
        PickTarget::Principal {
            entity: PrincipalEntity::Origin,
            container: None,
        } => Ok((json!({"type": "point", "p": [0.0, 0.0, 0.0]}), [0.0; 3])),
        PickTarget::SketchEntity(entity) => {
            let found = SketchEntityAt::of(site, entity)?;
            let (PlanarCurve::Point(at), Some(index)) = (found.curve, found.indices.point) else {
                return Err(refuse("passes through a sketch entity that is not a point"));
            };
            let at = at.get();
            Ok((
                json!({
                    "type": "sketch_point",
                    "sketch": found.feature,
                    "point": point_id(index)
                }),
                found.world([at.u, at.v]),
            ))
        }
        PickTarget::Entity(_) => {
            let (body, edges) =
                crate::writer::references::resolve_vertex_edges(site.lineage, pick)?
                    .ok_or_else(|| refuse("passes through a pick that names no vertex"))?;
            in_root(site, &body)?;
            let at = pick
                .witness
                .as_ref()
                .and_then(|witness| witness.point)
                .map(point)
                .ok_or_else(|| refuse("passes through a vertex pick that states no position"))?;
            Ok((json!({"type": "vertex", "at": at, "edges": edges}), at))
        }
        PickTarget::Native { .. } => Err(source_only(pick)),
        _ => Err(refuse("passes through a reference that is not a point")),
    }
}

/// Refuse a model reference that a component places.
fn in_root(site: DatumSite<'_>, body: &str) -> Result<(), CodecError> {
    if site.ownership.non_root_component || site.ownership.body_components.contains_key(body) {
        return Err(refuse(
            "references an edge or a vertex in a non-root component",
        ));
    }
    Ok(())
}

/// A written sketch entity in the frame of its sketch.
struct SketchEntityAt<'a> {
    /// The identifier of the written sketch feature.
    feature: u64,
    indices: &'a EntityIndices,
    curve: &'a PlanarCurve,
    origin: V3,
    x_axis: V3,
    y_axis: V3,
}

impl<'a> SketchEntityAt<'a> {
    fn of(site: DatumSite<'a>, id: &SketchEntityId) -> Result<Self, CodecError> {
        let missing = || refuse("references a sketch entity that has not been written");
        let design = &site.ir.design;
        let entity = design
            .sketch_entities
            .iter()
            .find(|entity| entity.id == *id)
            .ok_or_else(missing)?;
        let sketch = design
            .sketches
            .iter()
            .find(|sketch| sketch.id == entity.sketch)
            .ok_or_else(missing)?;
        let placed = design
            .features
            .iter()
            .find(|feature| feature.id == sketch.owner)
            .and_then(|feature| feature.component.as_ref())
            .and_then(|component| site.components.get(component))
            .is_some_and(|component| *component != 0);
        if site.ownership.non_root_component || placed {
            return Err(refuse("references a sketch in a non-root component"));
        }
        let SketchPlane::Placed(plane) = &sketch.plane else {
            return Err(refuse("references a sketch with no plane"));
        };
        let frame = plane
            .resolved
            .as_ref()
            .ok_or_else(|| refuse("references a sketch with an unresolved plane"))?;
        let EntityDefinition::Free(curve) = &entity.definition else {
            return Err(refuse("references a sketch entity with no curve"));
        };
        Ok(Self {
            feature: *site
                .lineage
                .features
                .get(&sketch.owner)
                .ok_or_else(missing)?,
            indices: site
                .lineage
                .sketches
                .get(&sketch.id)
                .and_then(|entities| entities.0.get(id))
                .ok_or_else(missing)?,
            curve,
            origin: point(frame.origin),
            x_axis: vector(frame.x_axis),
            y_axis: vector(frame.y_axis),
        })
    }

    fn direction(&self, [u, v]: [f64; 2]) -> V3 {
        add(scale(self.x_axis, u), scale(self.y_axis, v))
    }

    fn world(&self, position: [f64; 2]) -> V3 {
        add(self.origin, self.direction(position))
    }

    /// The point at `fraction` of the length of a line or an arc, and the
    /// direction in which the curve runs there.
    fn at(&self, fraction: f64) -> Result<(V3, V3), CodecError> {
        let (position, tangent) = match self.curve {
            PlanarCurve::Line { start, end } => {
                let (start, end) = (start.get(), end.get());
                let run = [end.u - start.u, end.v - start.v];
                (
                    [start.u + run[0] * fraction, start.v + run[1] * fraction],
                    run,
                )
            }
            PlanarCurve::Arc {
                center,
                radius,
                start,
                end,
            } => {
                let sweep = ccw_sweep(start.get(), end.get());
                if sweep <= 0.0 {
                    return Err(refuse("references an arc with no length"));
                }
                let (sin, cos) = (start.get() + sweep * fraction).sin_cos();
                let center = center.get();
                (
                    [center.u + radius.get() * cos, center.v + radius.get() * sin],
                    [-sin, cos],
                )
            }
            _ => {
                return Err(refuse(
                    "references a sketch curve that is not a line or an arc",
                ))
            }
        };
        let tangent = unit(self.direction(tangent))
            .ok_or_else(|| refuse("references a sketch curve with no direction"))?;
        Ok((self.world(position), tangent))
    }
}

/// Why the x axis of a written plane does not follow `reference`. `None` where
/// the reference cannot move.
fn moving(reference: Option<&InputReference>) -> Option<String> {
    let reference = reference?;
    if let InputReference::Built(built) = reference {
        let inputs = match built.as_ref() {
            AnyConstruction::Direction(built) => &built.inputs,
            AnyConstruction::Axis(built) => &built.inputs,
            _ => return Some("it is directed by a construction".to_owned()),
        };
        return inputs
            .iter()
            .find_map(|input| moving(input.reference.as_ref()));
    }
    let what = match sole_pick(reference) {
        Ok(pick) => match &pick.target {
            PickTarget::Principal {
                container: None, ..
            } => return None,
            PickTarget::Datum { feature, .. } => format!("datum {feature}"),
            PickTarget::SketchEntity(entity) => format!("sketch entity {entity}"),
            PickTarget::Native { .. } => "a pick that only the source names".to_owned(),
            _ => "a model entity".to_owned(),
        },
        Err(_) => "an unread pick".to_owned(),
    };
    Some(format!(
        "it keeps its resolved direction in the plane and does not follow {what}"
    ))
}

fn point(point: FinitePoint3) -> V3 {
    let point = point.get();
    [point.x, point.y, point.z]
}

fn vector(direction: UnitVector3) -> V3 {
    let direction = Vector3::from(direction);
    [direction.x, direction.y, direction.z]
}

fn add(left: V3, right: V3) -> V3 {
    std::array::from_fn(|axis| left[axis] + right[axis])
}

fn scale(value: V3, factor: f64) -> V3 {
    value.map(|coordinate| coordinate * factor)
}

fn norm(value: V3) -> f64 {
    dot(value, value).sqrt()
}

fn unit(value: V3) -> Option<V3> {
    let length = norm(value);
    (length.is_finite() && length > FRAME_AGREEMENT).then(|| scale(value, 1.0 / length))
}

/// `value` turned right-handed by `angle` about the unit direction `axis`.
fn rotate(value: V3, axis: V3, angle: f64) -> V3 {
    let (sin, cos) = angle.sin_cos();
    add(
        add(scale(value, cos), scale(cross(axis, value), sin)),
        scale(axis, dot(axis, value) * (1.0 - cos)),
    )
}

fn within(distance: f64) -> bool {
    distance.is_finite() && distance.abs() <= FRAME_AGREEMENT
}

fn same(left: V3, right: V3) -> bool {
    within(norm(sub(left, right)))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_followed_line_points_along_its_positive_largest_component() {
        for (direction, followed) in [
            ([1.0, 0.0, 0.0], [1.0, 0.0, 0.0]),
            ([0.0, -1.0, 0.0], [0.0, 1.0, 0.0]),
            ([-0.6, 0.8, 0.0], [-0.6, 0.8, 0.0]),
            ([0.6, 0.0, -0.8], [-0.6, 0.0, 0.8]),
        ] {
            assert_eq!(followed_direction(direction).unwrap(), followed);
        }
    }

    #[test]
    fn a_line_with_two_opposite_largest_components_is_refused() {
        let part = std::f64::consts::FRAC_1_SQRT_2;
        assert!(followed_direction([part, -part, 0.0]).is_err());
        assert_eq!(
            followed_direction([-part, -part, 0.0]).unwrap(),
            [part, part, 0.0]
        );
    }
}
