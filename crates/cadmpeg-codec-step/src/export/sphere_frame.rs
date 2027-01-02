// SPDX-License-Identifier: Apache-2.0
//! The placement of a sphere record under a bounded face.
//!
//! A sphere's frame states its parameters, not its points. A loop on a circle
//! whose axis is not the frame's axis closes in parameter space without going
//! round it, and a consumer that takes such a loop as the rim of the face's
//! domain reads the small cap where the face is the rest of the sphere. A
//! frame whose axis passes through an opening of the face puts that opening's
//! loop round the sphere, where its direction states the side.
//!
//! A circle revolved about its own diameter is a sphere too. The whole circle
//! covers that sphere twice, with one normal outward and one inward, so the
//! record of the revolution states no side; the half that the construction
//! uses does. An ellipse revolved about one of its own axes covers its
//! ellipsoid twice in the same way, so its revolution is written about the
//! part of the profile that the construction names.

use cadmpeg_ir::geometry::analytic::{CircleCurve, SphereSurface};
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_payloads::AxisRevolutionSurfaceConstruction;
use cadmpeg_ir::geometry::{ProceduralSurface, SolvedCurveGeometry, SolvedSurfaceGeometry};
use cadmpeg_ir::ids::{LoopId, SurfaceId};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::NonZeroLength;
use cadmpeg_ir::topology::{Face, Sense};
use cadmpeg_ir::units::OrthonormalFrame3;

use super::face_emit::ModelTables;
use super::{FastMap, FastSet};

/// A sphere record written in place of a surface's stored parameters.
#[derive(Clone, Copy)]
pub(super) struct PlacedSphere {
    /// The sphere to write, with a positive radius.
    pub(super) sphere: SphereSurface,
    /// Whether the stored surface normal points to the centre, against the
    /// normal of the written sphere.
    pub(super) reversed_normal: bool,
    /// Whether a loop of every bounded face goes round the written axis, so
    /// its direction states which side of it the face covers.
    pub(super) states_side: bool,
}

/// The surfaces that another construction is built on, by its stored
/// parameters.
pub(super) fn support_surfaces<'a>(tables: &ModelTables<'a>) -> FastSet<&'a str> {
    tables
        .procedural_surfaces
        .values()
        .filter_map(|procedural| match procedural.definition() {
            ProceduralSurfaceDefinition::ParallelOffset(payload) => Some(payload.support()),
            ProceduralSurfaceDefinition::Offset(payload) => Some(payload.support()),
            ProceduralSurfaceDefinition::Subset(payload) => Some(payload.support()),
            ProceduralSurfaceDefinition::Replica { source, .. } => Some(source),
            ProceduralSurfaceDefinition::CurveBounded { support, .. } => Some(support),
            _ => None,
        })
        .map(SurfaceId::as_str)
        .collect()
}

/// The spheres to write in a frame of their own, by surface.
///
/// A sphere is placed only where no construction depends on its stored
/// parameters. The record keeps no parameter-space curve, because a stored
/// one states the parameters of the replaced frame.
pub(super) fn placed_spheres<'a>(tables: &ModelTables<'a>) -> FastMap<&'a str, PlacedSphere> {
    let mut faces: FastMap<&'a str, Vec<&'a Face>> = FastMap::default();
    for face in &tables.ir.geometry.faces {
        faces.entry(face.surface.as_str()).or_default().push(face);
    }
    let supports = support_surfaces(tables);
    faces
        .into_iter()
        .filter_map(|(surface, faces)| {
            if supports.contains(surface) {
                return None;
            }
            let placed = match tables.procedural_surfaces.get(surface) {
                Some(procedural) => {
                    let mut spun = spun_sphere(tables, procedural)?;
                    let frame = opening_frame(tables, &faces, &spun.sphere);
                    if let Some(frame) = frame {
                        spun.sphere =
                            SphereSurface::new(spun.sphere.center(), frame, spun.sphere.radius());
                    }
                    spun.states_side = frame.is_some();
                    spun
                }
                None => {
                    let [face] = faces[..] else {
                        return None;
                    };
                    PlacedSphere {
                        sphere: turned(tables, face)?,
                        reversed_normal: false,
                        states_side: true,
                    }
                }
            };
            Some((surface, placed))
        })
        .collect()
}

/// The sphere that `procedural` states as a circle revolved about its own
/// diameter, between the two poles that its profile bounds name.
fn spun_sphere(tables: &ModelTables<'_>, procedural: &ProceduralSurface) -> Option<PlacedSphere> {
    let ProceduralSurfaceDefinition::AxisRevolution(revolution) = procedural.definition() else {
        return None;
    };
    let [_, Some(start), _, Some(end)] = procedural.record_bounds()?.get() else {
        return None;
    };
    let circle = profile_circle(tables, revolution)?;
    let linear = tables.ir.tolerances.linear.get();
    let radius = circle.radius().get();
    let axis = *revolution.axis_direction().as_raw();
    let offset = circle
        .center()
        .get()
        .vector_from(revolution.axis_origin().get());
    let reference = *circle.frame().reference().as_raw();
    let binormal = circle.frame().axis().as_raw().cross(reference);
    let direction = |parameter: f64| {
        let (sine, cosine) = parameter.sin_cos();
        reference.scale(cosine) + binormal.scale(sine)
    };
    if offset.cross(axis).norm() > linear
        || axis.dot(*circle.frame().axis().as_raw()).abs() > PARALLEL_SINE
        || ((end - start) - std::f64::consts::PI).abs() * radius > linear
        || direction(start).cross(axis).norm() * radius > linear
    {
        return None;
    }
    let middle = start.midpoint(end);
    let outward = direction(middle);
    let along = direction(middle + std::f64::consts::FRAC_PI_2);
    // The surface normal is the turn direction times the profile direction.
    let reversed_normal = axis.cross(outward).cross(along).dot(outward) < 0.0;
    let frame = OrthonormalFrame3::from_units(
        revolution.axis_direction(),
        revolution.axis_direction().derived_reference(),
    )?;
    Some(PlacedSphere {
        sphere: SphereSurface::new(circle.center(), frame, NonZeroLength::new(radius)?),
        reversed_normal,
        states_side: false,
    })
}

/// The part of its closed profile that each revolution is written about, as
/// increasing profile parameters, by surface.
///
/// Only bounds that state the profile interval and nothing else name it. A
/// full quartet is a native record whose positions have a meaning of their own.
/// A part whose start shifts the written parameter is left whole where another
/// construction depends on the stored one.
pub(super) fn profile_parts<'a>(tables: &ModelTables<'a>) -> FastMap<&'a str, [f64; 2]> {
    let supports = support_surfaces(tables);
    tables
        .procedural_surfaces
        .iter()
        .filter_map(|(&surface, procedural)| {
            let [None, Some(start), None, Some(end)] = procedural.record_bounds()?.get() else {
                return None;
            };
            let part = [start.min(end), start.max(end)];
            (bounds_closed_profile(tables, procedural)
                && !tables.placed_spheres.contains_key(surface)
                && !(shifts(part[0]) && supports.contains(surface)))
            .then_some((surface, part))
        })
        .collect()
}

/// Whether a trim that starts at the parameter `start` of its basis runs on
/// another parameter than the basis.
pub(super) fn shifts(start: f64) -> bool {
    start.abs() > PARALLEL_SINE
}

/// Whether `procedural` revolves a part of a closed profile, by its bounds.
/// `SURFACE_OF_REVOLUTION` states that part only through a bounded profile.
pub(super) fn bounds_closed_profile(
    tables: &ModelTables<'_>,
    procedural: &ProceduralSurface,
) -> bool {
    let ProceduralSurfaceDefinition::AxisRevolution(revolution) = procedural.definition() else {
        return false;
    };
    let Some([_, Some(start), _, Some(end)]) = procedural
        .record_bounds()
        .map(cadmpeg_ir::geometry::RecordBounds::get)
    else {
        return false;
    };
    let closed = tables
        .curves
        .get(revolution.directrix().as_str())
        .and_then(|curve| curve.geometry.solved())
        .is_some_and(|curve| {
            matches!(
                curve,
                SolvedCurveGeometry::Circle(_) | SolvedCurveGeometry::Ellipse(_)
            )
        });
    closed && (end - start).abs() < std::f64::consts::TAU - PARALLEL_SINE
}

/// The circle that `revolution` turns.
fn profile_circle<'a>(
    tables: &ModelTables<'a>,
    revolution: &AxisRevolutionSurfaceConstruction,
) -> Option<&'a CircleCurve> {
    match tables
        .curves
        .get(revolution.directrix().as_str())?
        .geometry
        .solved()?
    {
        SolvedCurveGeometry::Circle(circle) => Some(circle),
        _ => None,
    }
}

/// A frame of `sphere` whose axis states the side of each of `faces`: the
/// stored one where it does, and otherwise one whose axis passes through an
/// opening, the widest first. `None` when no such axis was found.
fn opening_frame(
    tables: &ModelTables<'_>,
    faces: &[&Face],
    sphere: &SphereSurface,
) -> Option<OrthonormalFrame3> {
    let mut bounded = Vec::new();
    for face in faces {
        let mut rims = Vec::new();
        for bound in face.loops.boundary()?.iter() {
            // A loop at one vertex bounds no opening.
            if !tables.loops.get(bound.as_str())?.coedges().is_empty() {
                rims.push(rim_directions(tables, bound, sphere)?);
            }
        }
        if !rims.is_empty() {
            bounded.push(rims);
        }
    }
    let states = |axis: Vector3| {
        bounded.iter().all(|rims| {
            rims.iter().any(|rim| goes_round(rim, axis))
                && !rims.iter().any(|rim| meets_pole(rim, axis))
        })
    };
    if states(*sphere.frame().axis().as_raw()) {
        return Some(*sphere.frame());
    }
    let mut openings: Vec<(f64, Vector3, Vector3)> = bounded
        .iter()
        .flatten()
        .filter_map(|rim| {
            let area = ring(rim)
                .map(|(from, to)| from.cross(to))
                .fold(Vector3::new(0.0, 0.0, 0.0), |sum, part| sum + part);
            let width = area.norm();
            (width > PARALLEL_SINE)
                .then(|| Some((width, area.scale(width.recip()), *rim.first()?)))
                .flatten()
        })
        .collect();
    openings.sort_by(|first, second| second.0.total_cmp(&first.0));
    openings.into_iter().find_map(|(_, through, first)| {
        let across = first - through.scale(first.dot(through));
        let length = across.norm();
        (length > PARALLEL_SINE && states(through))
            .then(|| OrthonormalFrame3::new(through, across.scale(length.recip())))
            .flatten()
    })
}

/// Whether the closed `rim` can meet a pole of the unit `axis`: a chord of it
/// passes a pole at less than a quarter of its own length, which is more than
/// a quarter turn of a circle departs from its chord.
fn meets_pole(rim: &[Vector3], axis: Vector3) -> bool {
    ring(rim).any(|(from, to)| {
        let chord = to - from;
        let square = chord.dot(chord);
        [axis, axis.scale(-1.0)].into_iter().any(|pole| {
            let along = if square > 0.0 {
                ((pole - from).dot(chord) / square).clamp(0.0, 1.0)
            } else {
                0.0
            };
            let gap = (from + chord.scale(along) - pole).norm();
            gap <= PARALLEL_SINE.max(0.25 * square.sqrt())
        })
    })
}

/// The unit directions from the centre of `sphere` to points along the loop
/// `bound`, in loop order: every edge start, and three points inside each
/// edge on a circle.
fn rim_directions(
    tables: &ModelTables<'_>,
    bound: &LoopId,
    sphere: &SphereSurface,
) -> Option<Vec<Vector3>> {
    let center = sphere.center().get();
    let mut rim = Vec::new();
    for coedge in tables.loops.get(bound.as_str())?.coedges() {
        let coedge = tables.coedges.get(coedge.as_str())?;
        let edge = tables.edges.get(coedge.edge.as_str())?;
        let forward = matches!(coedge.sense, Sense::Forward);
        let mut ends = edge.vertices();
        let start = if forward { ends.next() } else { ends.nth(1) }?;
        let point = tables
            .points
            .get(tables.vertices.get(start.as_str())?.point.as_str())?
            .position()
            .get();
        rim.push(point.vector_from(center));
        let Some(SolvedCurveGeometry::Circle(circle)) = edge
            .curve()
            .and_then(|curve| tables.curves.get(curve.as_str()))
            .and_then(|curve| curve.geometry.solved())
        else {
            continue;
        };
        let Some(range) = edge.param_range() else {
            continue;
        };
        let [from, to] = *range.as_raw();
        let reference = *circle.frame().reference().as_raw();
        let binormal = circle.frame().axis().as_raw().cross(reference);
        let radius = circle.radius().get();
        for quarter in [0.25, 0.5, 0.75] {
            let part = if forward { quarter } else { 1.0 - quarter };
            let (sine, cosine) = (from + (to - from) * part).sin_cos();
            rim.push(
                circle.center().get().vector_from(center)
                    + reference.scale(radius * cosine)
                    + binormal.scale(radius * sine),
            );
        }
    }
    rim.into_iter()
        .map(|direction| {
            let length = direction.norm();
            (length > 0.0).then(|| direction.scale(length.recip()))
        })
        .collect()
}

/// The consecutive pairs of a closed ring.
fn ring(rim: &[Vector3]) -> impl Iterator<Item = (Vector3, Vector3)> + '_ {
    rim.iter()
        .zip(rim.iter().cycle().skip(1))
        .map(|(from, to)| (*from, *to))
}

/// Whether the closed `rim` goes round the line along the unit `axis`.
fn goes_round(rim: &[Vector3], axis: Vector3) -> bool {
    let turn: f64 = ring(rim)
        .map(|(from, to)| {
            let from = from - axis.scale(from.dot(axis));
            let to = to - axis.scale(to.dot(axis));
            axis.dot(from.cross(to)).atan2(from.dot(to))
        })
        .sum();
    turn.abs() > std::f64::consts::PI
}

/// The sphere of `face` in the frame of its one bounding circle, when that
/// circle's axis differs from the sphere's.
fn turned(tables: &ModelTables<'_>, face: &Face) -> Option<SphereSurface> {
    let SolvedSurfaceGeometry::Sphere(sphere) = tables
        .surfaces
        .get(face.surface.as_str())?
        .geometry
        .solved()?
    else {
        return None;
    };
    // A negative radius is normalized through the written chart of the sphere.
    if sphere.radius().get() < 0.0 {
        return None;
    }
    let mut loops = face.loops.boundary()?.iter();
    let (Some(bound), None) = (loops.next(), loops.next()) else {
        return None;
    };
    let linear = tables.ir.tolerances.linear.get();
    let mut rim: Option<&CircleCurve> = None;
    for coedge in tables.loops.get(bound.as_str())?.coedges() {
        let coedge = tables.coedges.get(coedge.as_str())?;
        if !coedge.pcurves.is_empty() {
            return None;
        }
        let curve = tables.edges.get(coedge.edge.as_str())?.curve()?;
        let SolvedCurveGeometry::Circle(circle) =
            tables.curves.get(curve.as_str())?.geometry.solved()?
        else {
            return None;
        };
        let first = *rim.get_or_insert(circle);
        let axis = *first.frame().axis().as_raw();
        if first.center().get().distance(circle.center().get()) > linear
            || (first.radius().get() - circle.radius().get()).abs() > linear
            || axis.cross(*circle.frame().axis().as_raw()).norm() > PARALLEL_SINE
        {
            return None;
        }
    }
    let rim = rim?;
    let axis = *rim.frame().axis().as_raw();
    let offset = rim.center().get().vector_from(sphere.center().get());
    let turns = axis.cross(*sphere.frame().axis().as_raw()).norm() > PARALLEL_SINE;
    // Only a circle about an axis through the centre of the sphere lies on it
    // as a circle of latitude.
    (turns && offset.cross(axis).norm() <= linear)
        .then(|| SphereSurface::new(sphere.center(), *rim.frame(), sphere.radius()))
}

/// The largest sine of the angle between two axes taken as one.
const PARALLEL_SINE: f64 = 1.0e-9;

#[cfg(test)]
mod tests;
