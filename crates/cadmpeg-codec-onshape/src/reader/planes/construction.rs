// SPDX-License-Identifier: Apache-2.0
//! The plane that the references of a construction plane determine.

use super::references::{Geometry, Reference};
use crate::reader::sketch::SketchFrame;
use crate::reader::{helix, topology, Mapping};

/// The largest sine of the angle between two parallel directions.
const PARALLEL_TOLERANCE: f64 = 1e-9;
/// The largest distance between coincident positions.
const COINCIDENT_TOLERANCE_MM: f64 = 1e-6;

/// Why references determine no plane.
#[derive(Debug, PartialEq)]
pub(super) enum Unsolved {
    /// The stored data does not state the geometry of a reference.
    Unread(String),
    /// The stated geometry determines no plane.
    Degenerate(&'static str),
    /// The kinds of the references do not fit the construction.
    Unmatched,
}

type Vector = [f64; 3];

fn dot(a: Vector, b: Vector) -> f64 {
    a.into_iter().zip(b).map(|(a, b)| a * b).sum()
}

fn length(a: Vector) -> f64 {
    dot(a, a).sqrt()
}

/// A frame on the plane through `origin` normal to `normal`. Its x axis is `x_axis` projected
/// into the plane, or a fixed direction perpendicular to the normal.
fn frame(origin: Vector, normal: Vector, x_axis: Option<Vector>) -> Mapping<SketchFrame> {
    let normal = topology::unit(normal)?;
    let projected = x_axis.and_then(|x| {
        let along = dot(x, normal);
        let inside: Vector = std::array::from_fn(|i| x[i] - along * normal[i]);
        (length(inside) > PARALLEL_TOLERANCE)
            .then(|| topology::unit(inside).ok())
            .flatten()
    });
    Ok(SketchFrame {
        origin,
        normal,
        u_axis: match projected {
            Some(axis) => axis,
            None => helix::reference(normal).map_err(String::from)?,
        },
    })
}

/// Whether the plane of `frame` is the plane of `other`, with either normal sense.
pub(super) fn coplanar(frame: &SketchFrame, other: &SketchFrame) -> bool {
    length(topology::cross(frame.normal, other.normal)) <= PARALLEL_TOLERANCE
        && dot(topology::sub(other.origin, frame.origin), frame.normal).abs()
            <= COINCIDENT_TOLERANCE_MM
}

/// Whether the two frames lie in one plane and their normals point the same way.
pub(in crate::reader) fn one_side(frame: &SketchFrame, other: &SketchFrame) -> bool {
    coplanar(frame, other) && dot(frame.normal, other.normal) > 0.0
}

/// The planes that satisfy the construction `kind`: one plane, the two bisectors of two
/// inclined planes, or the two planes through a line at `angle` (radians) to a plane. The sense
/// of each normal and the in-plane origin and axis are not stored.
pub(super) fn planes(
    kind: &str,
    references: &[Reference],
    angle: f64,
) -> Result<Vec<SketchFrame>, Unsolved> {
    let kinds: Vec<_> = references.iter().map(|reference| reference.kind).collect();
    let fits = match kind {
        "MID_PLANE" => kinds == ["plane", "plane"],
        "THREE_POINT" => kinds == ["point", "point", "point"],
        "PLANE_POINT" => pairs(&kinds, &["plane"]),
        "LINE_POINT" => pairs(&kinds, &["line"]),
        "CURVE_POINT" => pairs(&kinds, &["line", "curve"]),
        "LINE_ANGLE" => matches!(kinds.as_slice(), ["line", "plane"] | ["plane", "line"]),
        _ => false,
    };
    if !fits {
        return Err(Unsolved::Unmatched);
    }
    let geometry = references
        .iter()
        .map(|reference| reference.geometry.clone().map_err(Unsolved::Unread))
        .collect::<Result<Vec<_>, _>>()?;
    match geometry.as_slice() {
        [Geometry::Point(a), Geometry::Point(b), Geometry::Point(c)] => {
            through(*a, *b, *c).map(|plane| vec![plane])
        }
        [Geometry::Plane {
            origin: first_origin,
            normal: first_normal,
            x_axis,
        }, Geometry::Plane { origin, normal, .. }] => {
            midway((*first_origin, *first_normal, *x_axis), (*origin, *normal))
        }
        [Geometry::Line { origin, direction }, Geometry::Plane { normal, .. }]
        | [Geometry::Plane { normal, .. }, Geometry::Line { origin, direction }] => {
            about(*origin, *direction, *normal, angle)
        }
        [Geometry::Point(point), support] | [support, Geometry::Point(point)] => {
            let (normal, x_axis) = match support {
                Geometry::Plane { normal, x_axis, .. } => (*normal, *x_axis),
                Geometry::Line { direction, .. } => (*direction, None),
                Geometry::Curve { ends } => (
                    ends.iter()
                        .find(|(end, _)| {
                            length(topology::sub(*end, *point)) <= COINCIDENT_TOLERANCE_MM
                        })
                        .map(|(_, tangent)| *tangent)
                        .ok_or_else(|| {
                            Unsolved::Unread(
                                "the curve states no tangent at the selected point".to_owned(),
                            )
                        })?,
                    None,
                ),
                Geometry::Point(_) => return Err(Unsolved::Unmatched),
            };
            frame(*point, normal, x_axis)
                .map(|plane| vec![plane])
                .map_err(Unsolved::Unread)
        }
        _ => Err(Unsolved::Unmatched),
    }
}

/// Whether the references are one point and one support of a kind in `supports`.
fn pairs(kinds: &[&str], supports: &[&str]) -> bool {
    matches!(kinds, ["point", support] | [support, "point"] if supports.contains(support))
}

/// The planes through the line at `angle` to the plane normal to `support`. The angle counts
/// about the line from the plane whose normal is `support` projected across the line. The stored
/// data does not state its sense.
fn about(
    origin: Vector,
    direction: Vector,
    support: Vector,
    angle: f64,
) -> Result<Vec<SketchFrame>, Unsolved> {
    let along = dot(support, direction);
    let across: Vector = std::array::from_fn(|i| support[i] - along * direction[i]);
    if length(across) <= PARALLEL_TOLERANCE {
        return Err(Unsolved::Degenerate(
            "the selected line is perpendicular to the selected plane",
        ));
    }
    let zero = topology::unit(across).map_err(Unsolved::Unread)?;
    let quarter = topology::cross(direction, zero);
    let (sine, cosine) = angle.sin_cos();
    let senses: &[f64] = if sine.abs() <= PARALLEL_TOLERANCE {
        &[1.0]
    } else {
        &[1.0, -1.0]
    };
    senses
        .iter()
        .map(|sense| {
            let normal = std::array::from_fn(|i| cosine * zero[i] + sense * sine * quarter[i]);
            frame(origin, normal, Some(direction)).map_err(Unsolved::Unread)
        })
        .collect()
}

fn through(a: Vector, b: Vector, c: Vector) -> Result<SketchFrame, Unsolved> {
    let (ab, ac) = (topology::sub(b, a), topology::sub(c, a));
    let normal = topology::cross(ab, ac);
    let longest = [ab, ac, topology::sub(c, b)]
        .into_iter()
        .map(length)
        .fold(0.0_f64, f64::max);
    // The quotient is the distance of the nearest point from the line of the other two.
    if longest <= COINCIDENT_TOLERANCE_MM || length(normal) / longest <= COINCIDENT_TOLERANCE_MM {
        return Err(Unsolved::Degenerate(
            "the three selected points lie on one line",
        ));
    }
    frame(a, normal, Some(ab)).map_err(Unsolved::Unread)
}

fn midway(
    (first_origin, first, x_axis): (Vector, Vector, Option<Vector>),
    (second_origin, second): (Vector, Vector),
) -> Result<Vec<SketchFrame>, Unsolved> {
    let line = topology::cross(first, second);
    let squared = dot(line, line);
    let between = topology::sub(second_origin, first_origin);
    if squared.sqrt() <= PARALLEL_TOLERANCE {
        let half = dot(between, first) / 2.0;
        let origin = std::array::from_fn(|i| first_origin[i] + half * first[i]);
        return frame(origin, first, x_axis)
            .map(|plane| vec![plane])
            .map_err(Unsolved::Unread);
    }
    // The point of the intersection line nearest to the first plane's origin.
    let along = topology::cross(line, first);
    let step = dot(between, second) / squared;
    let origin = std::array::from_fn(|i| first_origin[i] + step * along[i]);
    [-1.0, 1.0]
        .into_iter()
        .map(|sign| {
            let normal = std::array::from_fn(|i| first[i] + sign * second[i]);
            frame(origin, normal, Some(line)).map_err(Unsolved::Unread)
        })
        .collect()
}
