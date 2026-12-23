// SPDX-License-Identifier: Apache-2.0
//! Verify saved dimension references against the stored source topology.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::geometry::{Curve, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface};
use cadmpeg_ir::ids::VertexId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::topology::{Edge, Face, Point, Vertex};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::NonzeroVector;

use crate::brep::TextCurve;

/// Sweeps and angles within this of each other are one.
const SWEEP_TOLERANCE: f64 = 1.0e-9;

pub(super) struct Sources<'a> {
    edges: BTreeMap<&'a str, Vec<(usize, &'a Edge, &'a Curve)>>,
    vertices: BTreeMap<&'a VertexId, Point3>,
    complete: bool,
    surfaces: BTreeMap<&'a str, Vec<&'a Surface>>,
}

impl<'a> Sources<'a> {
    pub(super) fn new(
        curves: &'a [Curve],
        edges: &'a [Edge],
        vertices: &'a [Vertex],
        points: &[Point],
        surfaces: &'a [Surface],
        faces: &[Face],
        unplaced: bool,
    ) -> Self {
        let points = points
            .iter()
            .map(|point| (&point.id, point.position().get()))
            .collect::<BTreeMap<_, _>>();
        let vertices = vertices
            .iter()
            .filter_map(|vertex| Some((&vertex.id, *points.get(&vertex.point)?)))
            .collect();
        let used = faces
            .iter()
            .map(|face| &face.surface)
            .collect::<BTreeSet<_>>();
        let surfaces = surfaces
            .iter()
            .filter(|surface| used.contains(&surface.id))
            .collect::<Vec<_>>();
        let complete = unplaced
            && surfaces.len() == used.len()
            && surfaces
                .iter()
                .all(|surface| surface.source_object.is_some());
        let mut by_source = BTreeMap::<_, Vec<_>>::new();
        for surface in surfaces {
            if let Some(source) = &surface.source_object {
                by_source
                    .entry(source.object_id.as_str())
                    .or_default()
                    .push(surface);
            }
        }
        let curves = curves
            .iter()
            .map(|curve| (&curve.id, curve))
            .collect::<BTreeMap<_, _>>();
        let mut complete = complete;
        let mut by_owner = BTreeMap::<_, Vec<_>>::new();
        for (i, edge) in edges.iter().enumerate() {
            let Some(&curve) = edge.curve().and_then(|id| curves.get(id)) else {
                complete = false;
                break;
            };
            if let Some(source) = &curve.source_object {
                by_owner
                    .entry(source.object_id.as_str())
                    .or_default()
                    .push((i, edge, curve));
            }
        }
        Self {
            edges: by_owner,
            vertices,
            complete,
            surfaces: by_source,
        }
    }

    /// Project the edges of the objects `owners` names into `view`.
    pub(super) fn project(
        &self,
        direction: &NonzeroVector<3>,
        x_direction: &NonzeroVector<3>,
        owners: &[&str],
    ) -> Option<Projection> {
        if !self.complete || owners.is_empty() {
            return None;
        }
        let normal = Vector3::from(*direction.as_raw()).unit()?;
        let horizontal = Vector3::from(*x_direction.as_raw());
        let horizontal = (horizontal - normal.scale(normal.dot(horizontal))).unit()?;
        let vertical = normal.cross(horizontal);
        let mut selected = Vec::new();
        for owner in owners.iter().copied().collect::<BTreeSet<_>>() {
            selected.extend_from_slice(self.edges.get(owner)?);
            for surface in self.surfaces.get(owner).into_iter().flatten() {
                if !bounded_by_edges(surface.geometry.solved()?, normal) {
                    return None;
                }
            }
        }
        selected.sort_unstable_by_key(|(i, _, _)| *i);
        let point = |value: Vector3| [horizontal.dot(value), -vertical.dot(value)];
        let mut primitives = Vec::new();
        for (_, edge, curve) in selected {
            let range = edge.param_range()?.get();
            let mut geometry = curve.geometry.solved()?;
            let mut offset = Vector3::new(0.0, 0.0, 0.0);
            while let SolvedCurveGeometry::Transformed(placed) = geometry {
                offset = offset + translation(placed.transform())?;
                if !offset.is_finite() {
                    return None;
                }
                geometry = placed.basis();
            }
            let primitive = match geometry {
                SolvedCurveGeometry::Line(_) => {
                    let first = self.vertices.get(edge.start()?)?;
                    let second = self.vertices.get(edge.end()?)?;
                    Primitive::Line([
                        point(Vector3::new(first.x, first.y, first.z)),
                        point(Vector3::new(second.x, second.y, second.z)),
                    ])
                }
                SolvedCurveGeometry::Circle(circle) => {
                    let frame = circle.frame();
                    if frame.axis().as_raw().dot(normal).abs() != 1.0 {
                        return None;
                    }
                    let center = circle.center().get();
                    let center = point(Vector3::new(center.x, center.y, center.z) + offset);
                    let radius = circle.radius().get();
                    if range == [0.0, std::f64::consts::TAU] {
                        Primitive::Circle { center, radius }
                    } else {
                        let [start, end] = range;
                        let sweep = end - start;
                        if sweep <= 0.0 || sweep >= std::f64::consts::TAU - SWEEP_TOLERANCE {
                            return None;
                        }
                        let reference = point(*frame.reference().as_raw());
                        let binormal = point(*frame.binormal().as_raw());
                        Primitive::Arc(Arc::new(
                            center,
                            radius,
                            [reference, binormal],
                            [start, end],
                        ))
                    }
                }
                _ => return None,
            };
            primitives.push(primitive);
        }
        if primitives.is_empty() {
            return None;
        }
        let mut low = [f64::INFINITY; 2];
        let mut high = [f64::NEG_INFINITY; 2];
        for primitive in &primitives {
            let (minimum, maximum) = match primitive {
                Primitive::Line([first, second]) => {
                    if first.iter().chain(second).any(|value| !value.is_finite()) {
                        return None;
                    }
                    (
                        [first[0].min(second[0]), first[1].min(second[1])],
                        [first[0].max(second[0]), first[1].max(second[1])],
                    )
                }
                Primitive::Circle { center, radius } => (
                    [center[0] - radius, center[1] - radius],
                    [center[0] + radius, center[1] + radius],
                ),
                Primitive::Arc(arc) => arc.bounds(),
            };
            for axis in 0..2 {
                if !minimum[axis].is_finite() || !maximum[axis].is_finite() {
                    return None;
                }
                low[axis] = low[axis].min(minimum[axis]);
                high[axis] = high[axis].max(maximum[axis]);
            }
        }
        let center = [
            f64::midpoint(low[0], high[0]),
            f64::midpoint(low[1], high[1]),
        ];
        for primitive in &mut primitives {
            match primitive {
                Primitive::Line(points) => {
                    for point in points {
                        point[0] -= center[0];
                        point[1] -= center[1];
                    }
                }
                Primitive::Circle { center: point, .. } => {
                    point[0] -= center[0];
                    point[1] -= center[1];
                }
                Primitive::Arc(arc) => {
                    for point in std::iter::once(&mut arc.center).chain(&mut arc.ends) {
                        point[0] -= center[0];
                        point[1] -= center[1];
                    }
                }
            }
        }
        Some(Projection { primitives })
    }
}

/// The distance within which `FreeCAD` takes two points for one
/// (`Precision::Confusion`).
pub(super) const POINT_TOLERANCE: f64 = 1.0e-7;

pub(super) fn near(first: [f64; 2], second: [f64; 2]) -> bool {
    (first[0] - second[0]).hypot(first[1] - second[1]) <= POINT_TOLERANCE
}

enum Primitive {
    Line([[f64; 2]; 2]),
    Circle { center: [f64; 2], radius: f64 },
    Arc(Arc),
}

/// Part of a circle that lies in the view plane.
pub(super) struct Arc {
    pub(super) center: [f64; 2],
    pub(super) radius: f64,
    /// The two ends.
    pub(super) ends: [[f64; 2]; 2],
    /// The unit direction from the center to the middle of the arc.
    pub(super) middle: [f64; 2],
    /// Half the angle that the arc covers.
    half_sweep: f64,
}

impl Arc {
    /// The arc over `range` of the circle whose parameter zero is toward
    /// `axes[0]` and whose quarter turn is toward `axes[1]`.
    pub(super) fn new(center: [f64; 2], radius: f64, axes: [[f64; 2]; 2], range: [f64; 2]) -> Self {
        let [x, y] = axes;
        let toward = |parameter: f64| {
            let (sine, cosine) = parameter.sin_cos();
            [x[0] * cosine + y[0] * sine, x[1] * cosine + y[1] * sine]
        };
        Self {
            center,
            radius,
            ends: range.map(|parameter| {
                let [u, v] = toward(parameter);
                [center[0] + radius * u, center[1] + radius * v]
            }),
            middle: toward(f64::midpoint(range[0], range[1])),
            half_sweep: (range[1] - range[0]) / 2.0,
        }
    }

    /// The angle from the middle of the arc to a unit direction.
    fn from_middle(&self, [x, y]: [f64; 2]) -> f64 {
        let [u, v] = self.middle;
        (u * y - v * x).abs().atan2(u * x + v * y)
    }

    /// The least and greatest coordinates on the arc.
    fn bounds(&self) -> ([f64; 2], [f64; 2]) {
        let [first, second] = self.ends;
        let mut low = [first[0].min(second[0]), first[1].min(second[1])];
        let mut high = [first[0].max(second[0]), first[1].max(second[1])];
        for axis in 0..2 {
            for sense in [-1.0, 1.0] {
                let mut direction = [0.0; 2];
                direction[axis] = sense;
                if self.from_middle(direction) <= self.half_sweep {
                    let extreme = self.center[axis] + sense * self.radius;
                    low[axis] = low[axis].min(extreme);
                    high[axis] = high[axis].max(extreme);
                }
            }
        }
        (low, high)
    }

    /// Whether `part`, an arc of the same circle, lies on this one.
    fn covers(&self, part: &Self) -> bool {
        self.from_middle(part.middle) + part.half_sweep <= self.half_sweep + SWEEP_TOLERANCE
    }
}

/// The arc that a saved circle in the view plane states, unless it is the
/// whole circle.
pub(super) fn saved_arc(
    center: [f64; 2],
    radius: f64,
    axis_z: f64,
    reference: [f64; 2],
    range: [f64; 2],
) -> Option<Arc> {
    let sweep = range[1] - range[0];
    (sweep > 0.0 && sweep < std::f64::consts::TAU - SWEEP_TOLERANCE).then(|| {
        Arc::new(
            center,
            radius,
            [reference, [-axis_z * reference[1], axis_z * reference[0]]],
            range,
        )
    })
}

pub(super) struct Projection {
    primitives: Vec<Primitive>,
}

impl Projection {
    /// Whether an edge ends at `point`.
    pub(super) fn has_end(&self, point: [f64; 2]) -> bool {
        self.primitives.iter().any(|primitive| match primitive {
            Primitive::Line(ends) | Primitive::Arc(Arc { ends, .. }) => {
                ends.iter().any(|end| near(*end, point))
            }
            Primitive::Circle { .. } => false,
        })
    }

    pub(super) fn contains(
        &self,
        curve: &TextCurve,
        range: [cadmpeg_ir::scalar::FiniteReal; 2],
    ) -> bool {
        match curve {
            TextCurve::Line { origin, direction } => {
                let origin = origin.get();
                let direction = direction.get();
                if origin.z != 0.0 || direction.z != 0.0 {
                    return false;
                }
                let points = range.map(|parameter| {
                    [
                        origin.x + direction.x * parameter.get(),
                        origin.y + direction.y * parameter.get(),
                    ]
                });
                self.primitives.iter().any(|primitive| matches!(primitive, Primitive::Line([first, second]) if near(*first, points[0]) && near(*second, points[1]) || near(*first, points[1]) && near(*second, points[0])))
            }
            TextCurve::Circle {
                center,
                axis,
                ref_direction,
                radius,
            } => {
                let center = center.get();
                let axis = axis.get();
                let reference = ref_direction.get();
                if center.z != 0.0 || axis.x != 0.0 || axis.y != 0.0 || reference.z != 0.0 {
                    return false;
                }
                let at = [center.x, center.y];
                let radius = radius.get();
                let part = saved_arc(
                    at,
                    radius,
                    axis.z,
                    [reference.x, reference.y],
                    range.map(cadmpeg_ir::scalar::FiniteReal::get),
                );
                let same = |other: [f64; 2], size: f64| {
                    near(other, at) && (size - radius).abs() <= POINT_TOLERANCE
                };
                self.primitives.iter().any(|primitive| match primitive {
                    Primitive::Circle {
                        center,
                        radius: size,
                    } => same(*center, *size),
                    Primitive::Arc(arc) => {
                        same(arc.center, arc.radius)
                            && part.as_ref().is_some_and(|part| arc.covers(part))
                    }
                    Primitive::Line(_) => false,
                })
            }
            _ => false,
        }
    }
}

fn translation(transform: &Transform) -> Option<Vector3> {
    let rows = transform.affine_rows();
    (rows.map(|row| [row[0], row[1], row[2]])
        == [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]])
    .then_some(Vector3::new(rows[0][3], rows[1][3], rows[2][3]))
}

fn bounded_by_edges(mut geometry: &SolvedSurfaceGeometry, normal: Vector3) -> bool {
    let mut translations_only = true;
    while let SolvedSurfaceGeometry::Transformed(placed) = geometry {
        translations_only &= translation(placed.transform()).is_some();
        geometry = placed.basis();
    }
    match geometry {
        SolvedSurfaceGeometry::Plane(_) => true,
        SolvedSurfaceGeometry::Cylinder(cylinder) => {
            translations_only && cylinder.frame().axis().as_raw().dot(normal).abs() == 1.0
        }
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface, SphereSurface};

    fn arc(range: [f64; 2]) -> Arc {
        Arc::new(
            [1.0, 2.0],
            10.0,
            [[1.0, 0.0], [0.0, 1.0]],
            range.map(f64::to_radians),
        )
    }

    fn assert_bounds(arc: &Arc, expected: ([f64; 2], [f64; 2])) {
        let (low, high) = arc.bounds();
        let expected = expected.0.into_iter().chain(expected.1);
        for (actual, expected) in low.into_iter().chain(high).zip(expected) {
            assert!((actual - expected).abs() < 1.0e-9, "{actual} {expected}");
        }
    }

    #[test]
    fn an_arc_across_the_seam_is_bounded_by_the_axis_it_crosses() {
        let cosine = 30.0_f64.to_radians().cos();
        // From 330 degrees to 390, across the parameter zero.
        let expected = ([1.0 + 10.0 * cosine, -3.0], [11.0, 7.0]);
        assert_bounds(&arc([330.0, 390.0]), expected);
        assert_bounds(&arc([-30.0, 30.0]), expected);
        // The same ends taken the long way around reach the other extremes.
        assert_bounds(
            &arc([30.0, 330.0]),
            ([-9.0, -8.0], [1.0 + 10.0 * cosine, 12.0]),
        );
    }

    #[test]
    fn an_arc_covers_a_part_of_itself_across_the_seam_only() {
        let whole = arc([300.0, 420.0]);
        assert!(whole.covers(&arc([330.0, 390.0])));
        assert!(whole.covers(&arc([-60.0, 60.0])));
        assert!(whole.covers(&arc([10.0, 50.0])));
        assert!(!whole.covers(&arc([30.0, 90.0])));
        assert!(!whole.covers(&arc([60.0, 300.0])));
    }

    #[test]
    fn envelopes_refuse_surfaces_that_need_silhouettes() {
        let origin = Point3::new(0.0, 0.0, 0.0);
        let normal = Vector3::new(0.0, 0.0, 1.0);
        let horizontal = Vector3::new(1.0, 0.0, 0.0);
        let plane = SolvedSurfaceGeometry::Plane(
            PlaneSurface::try_new(origin, normal, horizontal).unwrap(),
        );
        let cylinder = SolvedSurfaceGeometry::Cylinder(
            CylinderSurface::try_new(origin, normal, horizontal, 7.0).unwrap(),
        );
        let sphere = SolvedSurfaceGeometry::Sphere(
            SphereSurface::try_new(origin, normal, horizontal, 7.0).unwrap(),
        );
        assert!(bounded_by_edges(&plane, horizontal));
        assert!(bounded_by_edges(&cylinder, normal));
        assert!(!bounded_by_edges(&cylinder, horizontal));
        assert!(!bounded_by_edges(&sphere, normal));
        assert!(!bounded_by_edges(
            &SolvedSurfaceGeometry::Unknown { record: None },
            normal
        ));
    }
}
