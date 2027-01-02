// SPDX-License-Identifier: Apache-2.0
//! Faces that cover a whole surface of revolution.
//!
//! A `SURFACE_OF_REVOLUTION` is closed by its construction only, so a face on
//! it that has no edge states no boundary, and a consumer that needs an edge
//! loop leaves the face out. The exact rational net of the same surface states
//! both parameter seams and its poles by its control points.

use std::f64::consts::{FRAC_1_SQRT_2, FRAC_PI_2, TAU};

use cadmpeg_ir::geometry::nurbs::{NurbsPoleGrid, NurbsSurface, NurbsSurfaceAxis};
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::{ProceduralSurface, SolvedCurveGeometry};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::LoopBoundary;

use super::face_emit::ModelTables;
use super::sphere_frame::support_surfaces;
use super::{FastMap, FastSet};

/// How far from the axis, relative to the profile's size, a profile end may be
/// and still be its pole.
const POLE: f64 = 1.0e-9;

/// The control polygon of a full turn: cosine and sine, over the weight.
const TURN: [[f64; 2]; 9] = [
    [1.0, 0.0],
    [1.0, 1.0],
    [0.0, 1.0],
    [-1.0, 1.0],
    [-1.0, 0.0],
    [-1.0, -1.0],
    [0.0, -1.0],
    [1.0, -1.0],
    [1.0, 0.0],
];

/// A circle or an ellipse in its own frame.
struct Conic {
    center: Point3,
    major: Vector3,
    minor: Vector3,
}

impl Conic {
    fn of(curve: &SolvedCurveGeometry) -> Option<Self> {
        let (center, frame, major, minor) = match curve {
            SolvedCurveGeometry::Circle(circle) => {
                let radius = circle.radius().get();
                (circle.center(), circle.frame(), radius, radius)
            }
            SolvedCurveGeometry::Ellipse(ellipse) => (
                ellipse.center(),
                ellipse.frame(),
                ellipse.major_radius().get(),
                ellipse.minor_radius().get(),
            ),
            _ => return None,
        };
        let reference = *frame.reference().as_raw();
        Some(Self {
            center: center.get(),
            major: reference.scale(major),
            minor: frame.axis().as_raw().cross(reference).scale(minor),
        })
    }

    /// The point at `parameter` with its offset from the centre scaled.
    fn at(&self, parameter: f64, scale: f64) -> Point3 {
        self.center
            .translated(self.major, scale * parameter.cos())
            .translated(self.minor, scale * parameter.sin())
    }

    fn size(&self) -> f64 {
        self.major.norm().max(self.minor.norm())
    }
}

/// A point of the profile against the axis: its foot and its offset.
struct Offset {
    foot: Point3,
    radial: Vector3,
}

impl Offset {
    fn of(point: Point3, origin: Point3, axis: Vector3) -> Self {
        let foot = origin.translated(axis, point.vector_from(origin).dot(axis));
        Self {
            foot,
            radial: point.vector_from(foot),
        }
    }

    fn turned(&self, axis: Vector3, [cosine, sine]: [f64; 2]) -> Point3 {
        self.foot
            .translated(self.radial, cosine)
            .translated(axis.cross(self.radial), sine)
    }
}

/// The exact nets to write in place of surfaces of revolution whose faces have
/// no edge, by surface.
///
/// A net keeps the directions of both parameters, and so the surface normal,
/// but not the parameters themselves. A surface that another construction is
/// built on therefore keeps its record.
pub(super) fn whole_revolutions<'a>(tables: &ModelTables<'a>) -> FastMap<&'a str, NurbsSurface> {
    let mut whole: FastSet<&'a str> = FastSet::default();
    let mut bounded: FastSet<&'a str> = FastSet::default();
    for face in &tables.ir.geometry.faces {
        let edgeless = face.loops.boundary().is_some_and(|loops| {
            loops.iter().all(|id| {
                tables
                    .loops
                    .get(id.as_str())
                    .is_some_and(|lp| matches!(lp.boundary, LoopBoundary::Vertex { .. }))
            })
        });
        let surfaces = if edgeless { &mut whole } else { &mut bounded };
        surfaces.insert(face.surface.as_str());
    }
    if whole.is_empty() {
        return FastMap::default();
    }
    let supports = support_surfaces(tables);
    whole
        .into_iter()
        .filter(|surface| !bounded.contains(surface) && !supports.contains(surface))
        .filter_map(|surface| {
            let procedural = tables.procedural_surfaces.get(surface)?;
            Some((surface, net(tables, procedural)?))
        })
        .collect()
}

/// The net of `procedural`, where its profile closes the surface: a whole
/// curve clear of the axis, or a part between two poles.
fn net(tables: &ModelTables<'_>, procedural: &ProceduralSurface) -> Option<NurbsSurface> {
    let ProceduralSurfaceDefinition::AxisRevolution(revolution) = procedural.definition() else {
        return None;
    };
    let profile = tables
        .curves
        .get(revolution.directrix().as_str())?
        .geometry
        .solved()?;
    let conic = Conic::of(profile)?;
    let [start, end] = match procedural
        .record_bounds()
        .map(cadmpeg_ir::geometry::RecordBounds::get)
    {
        None => [0.0, TAU],
        Some([None, Some(start), None, Some(end)]) => [start.min(end), start.max(end)],
        Some(_) => return None,
    };
    let ring = end - start >= TAU - POLE;
    let origin = revolution.axis_origin().get();
    let axis = *revolution.axis_direction().as_raw();
    let offset = |point| Offset::of(point, origin, axis);
    if ring && offset(conic.center).radial.norm() <= conic.size() * (1.0 + POLE) {
        return None;
    }

    let spans = [1_u8, 2, 3, 4]
        .into_iter()
        .find(|&spans| (end - start) / f64::from(spans) <= FRAC_PI_2 + POLE)
        .unwrap_or(4);
    let step = (end - start) / f64::from(spans);
    let middle = (0.5 * step).cos();
    let mut points = vec![offset(conic.at(start, 1.0))];
    let mut weights = vec![1.0];
    let mut knots = vec![start; 3];
    for span in 0..spans {
        let from = f64::from(span).mul_add(step, start);
        points.push(offset(conic.at(0.5f64.mul_add(step, from), 1.0 / middle)));
        weights.push(middle);
        let last = span + 1 == spans;
        let to = if last { end } else { from + step };
        // A ring ends exactly where it starts.
        let at = if ring && last { start } else { to };
        points.push(offset(conic.at(at, 1.0)));
        weights.push(1.0);
        knots.extend(std::iter::repeat_n(to, if last { 3 } else { 2 }));
    }
    if !ring {
        let (Some(first), Some(last)) = (points.first(), points.last()) else {
            return None;
        };
        let reach = POLE * conic.size();
        if first.radial.norm() > reach || last.radial.norm() > reach {
            return None;
        }
        let none = Vector3::new(0.0, 0.0, 0.0);
        if let Some(pole) = points.first_mut() {
            pole.radial = none;
        }
        if let Some(pole) = points.last_mut() {
            pole.radial = none;
        }
    }

    let turn_weight = |column: usize| {
        if column.is_multiple_of(2) {
            1.0
        } else {
            FRAC_1_SQRT_2
        }
    };
    let rows: Vec<Vec<Point3>> = TURN
        .iter()
        .map(|&turn| {
            points
                .iter()
                .map(|point| point.turned(axis, turn))
                .collect()
        })
        .collect();
    let row_weights: Vec<Vec<f64>> = (0..TURN.len())
        .map(|column| {
            weights
                .iter()
                .map(|weight| turn_weight(column) * weight)
                .collect()
        })
        .collect();
    let turn_knots: Vec<f64> = [0.0, 0.0, 0.0, 1.0, 1.0, 2.0, 2.0, 3.0, 3.0, 4.0, 4.0, 4.0]
        .into_iter()
        .map(|quarter| quarter * FRAC_PI_2)
        .collect();
    NurbsSurface::new(
        NurbsSurfaceAxis::new(2, turn_knots, true),
        NurbsSurfaceAxis::new(2, knots, ring),
        NurbsPoleGrid::from_lanes(rows, Some(row_weights)).ok()?,
        false,
    )
    .ok()
}
