// SPDX-License-Identifier: Apache-2.0
//! Elliptical sketch arcs in profile loops and arrangements.

use super::{
    angle_in_sweep, point_distance, segment_distance, sketch_geometry_parameter_range,
    subdivision_count, CertifiedCurveTube, ProfileGeometryWork,
};
use crate::design::sketches::{SketchEntity, SketchGeometry};
use cadmpeg_core::convert::f64_from_index;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::math::Point2;

/// The most piece pairs that one separation test examines.
const MAX_SEPARATION_STEPS: usize = 4096;

/// The most edges of a branched component with an elliptical arc.
const MAX_COMPONENT_EDGES: usize = 64;

/// An arc of an ellipse, parameterized by its eccentric anomaly. A circular
/// arc is the arc whose radii are equal.
#[derive(Debug, Clone, Copy)]
pub(super) struct EllipticalArc {
    center: Point2,
    major: [f64; 2],
    radii: [f64; 2],
    /// The parameters of the start and the end.
    pub(super) range: [f64; 2],
}

impl EllipticalArc {
    /// The bounded elliptical arc of `geometry`. `None` for any other curve,
    /// which includes the full ellipse.
    pub(super) fn of(geometry: &SketchGeometry) -> Option<Self> {
        let SketchGeometry::Curve(PlanarCurve::Ellipse {
            center,
            major,
            radii,
            range: Some(range),
        }) = geometry
        else {
            return None;
        };
        let range = range.map(|angle| angle.get());
        let sweep = (range[1] - range[0]).abs();
        // A closed arc has no two ends, so it is no arrangement edge.
        (sweep > 0.0 && sweep < std::f64::consts::TAU - 1.0e-9).then(|| Self {
            center: center.get(),
            major: major.get(),
            radii: radii.map(|radius| radius.get()),
            range,
        })
    }

    /// The circle or circular arc of `geometry` over `range`.
    fn circular(geometry: &SketchGeometry, range: [f64; 2]) -> Option<Self> {
        let SketchGeometry::Curve(
            PlanarCurve::Circle { center, radius } | PlanarCurve::Arc { center, radius, .. },
        ) = geometry
        else {
            return None;
        };
        Some(Self {
            center: center.get(),
            major: [1.0, 0.0],
            radii: [radius.get(); 2],
            range,
        })
    }

    /// The same ellipse over the parameters `range`.
    pub(super) fn over(self, range: [f64; 2]) -> Self {
        Self { range, ..self }
    }

    pub(super) fn point(&self, parameter: f64) -> Point2 {
        let (sine, cosine) = parameter.sin_cos();
        let (along, across) = (self.radii[0] * cosine, self.radii[1] * sine);
        let [major_u, major_v] = self.major;
        Point2::new(
            self.center.u + along * major_u - across * major_v,
            self.center.v + along * major_v + across * major_u,
        )
    }

    /// Twice the area that a walk of the whole arc from `from` to `to` adds
    /// to the area of its loop about the origin.
    pub(super) fn twice_area(&self, reversed: bool, from: Point2, to: Point2) -> f64 {
        let [start, end] = self.range;
        let sweep = if reversed { start - end } else { end - start };
        self.radii[0] * self.radii[1] * sweep + self.center.u * (to.v - from.v)
            - self.center.v * (to.u - from.u)
    }

    pub(super) fn largest_radius(&self) -> f64 {
        self.radii[0].max(self.radii[1])
    }

    pub(super) fn bounds(&self) -> [Point2; 2] {
        let radius = self.largest_radius();
        [
            Point2::new(self.center.u - radius, self.center.v - radius),
            Point2::new(self.center.u + radius, self.center.v + radius),
        ]
    }

    /// `point` in the frame in which the ellipse is the unit circle.
    fn local(&self, point: Point2) -> Point2 {
        let [major_u, major_v] = self.major;
        let (u, v) = (point.u - self.center.u, point.v - self.center.v);
        Point2::new(
            (u * major_u + v * major_v) / self.radii[0],
            (v * major_u - u * major_v) / self.radii[1],
        )
    }

    /// The parameter of the ellipse point at `point`, when `point` lies
    /// within `tolerance` of it.
    pub(super) fn parameter_of(&self, point: Point2, tolerance: f64) -> Option<f64> {
        let local = self.local(point);
        let parameter = local.v.atan2(local.u);
        (point_distance(self.point(parameter), point) <= tolerance).then_some(parameter)
    }

    pub(super) fn contains(&self, point: Point2, tolerance: f64) -> bool {
        self.parameter_of(point, tolerance)
            .is_some_and(|parameter| {
                angle_in_sweep(
                    parameter,
                    self.range[0],
                    self.range[1],
                    tolerance / self.largest_radius(),
                )
            })
    }

    /// The tangent angle and the signed curvature of a walk that leaves the
    /// point at `parameter`, toward larger parameters when `increasing`.
    pub(super) fn departure(&self, parameter: f64, increasing: bool) -> (f64, f64) {
        let sign = if increasing { 1.0 } else { -1.0 };
        let (sine, cosine) = parameter.sin_cos();
        let [a, b] = self.radii;
        let (along, across) = (-a * sine * sign, b * cosine * sign);
        let [major_u, major_v] = self.major;
        let angle = (along * major_v + across * major_u).atan2(along * major_u - across * major_v);
        let speed = (a * sine).hypot(b * cosine);
        (angle, sign * a * b / (speed * speed * speed))
    }

    /// How far the arc between two parameters `step` apart can lie from its
    /// chord.
    fn sag(&self, step: f64) -> f64 {
        self.largest_radius() * step * step / 8.0
    }

    /// Chords along the parameters `range`, each within `target_error` of
    /// the arc.
    pub(super) fn tubes(
        &self,
        [from, to]: [f64; 2],
        target_error: f64,
        work: &ProfileGeometryWork,
    ) -> Option<Vec<CertifiedCurveTube>> {
        let sweep = to - from;
        let needed = sweep.abs() * (self.largest_radius() / (8.0 * target_error)).sqrt();
        let subdivisions = subdivision_count(needed * target_error, target_error, work)?;
        let count = f64_from_index(subdivisions)?;
        let error = self.sag(sweep / count);
        let point = |ordinal: usize| {
            if ordinal == subdivisions {
                return Some(self.point(to));
            }
            Some(self.point(from + sweep * (f64_from_index(ordinal)? / count)))
        };
        (0..subdivisions)
            .map(|index| {
                Some(CertifiedCurveTube {
                    start: point(index)?,
                    end: point(index + 1)?,
                    error,
                })
            })
            .collect()
    }

    /// The points of the arc that a line segment meets or passes within
    /// `tolerance`.
    pub(super) fn line_contacts(&self, start: Point2, end: Point2, tolerance: f64) -> Vec<Point2> {
        let (from, to) = (self.local(start), self.local(end));
        let (du, dv) = (to.u - from.u, to.v - from.v);
        let length_squared = du * du + dv * dv;
        if length_squared == 0.0 {
            return Vec::new();
        }
        let slack = tolerance / self.radii[0].min(self.radii[1]);
        let nearest = -(from.u * du + from.v * dv) / length_squared;
        let distance = (from.u + nearest * du).hypot(from.v + nearest * dv);
        if distance > 1.0 + slack {
            return Vec::new();
        }
        let half = ((1.0 - distance * distance).max(0.0) / length_squared).sqrt();
        let parameter_slack = slack / length_squared.sqrt();
        let mut contacts = Vec::new();
        for parameter in [nearest - half, nearest + half] {
            if parameter < -parameter_slack || parameter > 1.0 + parameter_slack {
                continue;
            }
            let anomaly = (from.v + parameter * dv).atan2(from.u + parameter * du);
            if angle_in_sweep(anomaly, self.range[0], self.range[1], slack) {
                contacts.push(self.point(anomaly));
            }
        }
        contacts
    }

    /// Whether the two arcs provably have no common point farther than twice
    /// `tolerance` from every node of `shared`.
    fn meets_only_at(&self, other: &Self, shared: &[Point2], tolerance: f64) -> bool {
        let within = |arc: &Self, [from, to]: [f64; 2], node: Point2| {
            point_distance(arc.point(from), node).max(point_distance(arc.point(to), node))
                + arc.sag(to - from)
                <= 2.0 * tolerance
        };
        let size = |arc: &Self, [from, to]: [f64; 2]| arc.largest_radius() * (to - from).abs();
        let halves = |[from, to]: [f64; 2]| {
            let middle = from + (to - from) / 2.0;
            [[from, middle], [middle, to]]
        };
        // Arcs with no shared node must be apart by more than the tolerance.
        let margin = if shared.is_empty() { tolerance } else { 0.0 };
        let mut pending = vec![(self.range, other.range)];
        for _ in 0..MAX_SEPARATION_STEPS {
            let Some((left, right)) = pending.pop() else {
                return true;
            };
            let distance = segment_distance(
                (self.point(left[0]), self.point(left[1])),
                (other.point(right[0]), other.point(right[1])),
            );
            if distance > self.sag(left[1] - left[0]) + other.sag(right[1] - right[0]) + margin
                || shared
                    .iter()
                    .any(|node| within(self, left, *node) && within(other, right, *node))
            {
                continue;
            }
            if size(self, left) >= size(other, right) {
                pending.extend(halves(left).map(|half| (half, right)));
            } else {
                pending.extend(halves(right).map(|half| (left, half)));
            }
        }
        false
    }
}

/// One arrangement edge: its curve and its parameter interval.
pub(super) type EdgeCurve<'a> = (&'a SketchGeometry, [f64; 2]);

/// Whether two arrangement edges, of which at least one is an elliptical arc,
/// meet only at the nodes of `shared`. `None` when neither is one. A pair
/// with a spline is not certified.
pub(super) fn edges_meet_only_at(
    left: EdgeCurve<'_>,
    right: EdgeCurve<'_>,
    shared: &[Point2],
    tolerance: f64,
) -> Option<bool> {
    let ellipse =
        |(geometry, range): EdgeCurve<'_>| EllipticalArc::of(geometry).map(|arc| arc.over(range));
    let (arc, (other, other_range)) = match (ellipse(left), ellipse(right)) {
        (Some(arc), _) => (arc, right),
        (None, Some(arc)) => (arc, left),
        (None, None) => return None,
    };
    if let SketchGeometry::Curve(PlanarCurve::Line { start, end }) = other {
        let (start, end) = (start.get(), end.get());
        let at = |parameter: f64| {
            Point2::new(
                start.u + parameter * (end.u - start.u),
                start.v + parameter * (end.v - start.v),
            )
        };
        let contacts = arc.line_contacts(at(other_range[0]), at(other_range[1]), tolerance);
        return Some(contacts.into_iter().all(|contact| {
            shared
                .iter()
                .any(|node| point_distance(contact, *node) <= 2.0 * tolerance)
        }));
    }
    let other =
        ellipse((other, other_range)).or_else(|| EllipticalArc::circular(other, other_range));
    Some(other.is_some_and(|other| arc.meets_only_at(&other, shared, tolerance)))
}

/// Whether each elliptical arc of a sketch component meets its other curves
/// only at shared end points. The loop walk does not split a curve, so it can
/// use an elliptical arc only then.
pub(super) fn component_meets_only_at_ends(
    component: &[usize],
    edges: &[(&SketchEntity, [Point2; 2])],
    edge_nodes: &[[usize; 2]],
    nodes: &[Point2],
    tolerance: f64,
) -> bool {
    let elliptical = |edge: usize| EllipticalArc::of(&edges[edge].0.geometry).is_some();
    if !component.iter().any(|edge| elliptical(*edge)) {
        return true;
    }
    if component.len() > MAX_COMPONENT_EDGES {
        return false;
    }
    let curve = |edge: usize| {
        let geometry = &edges[edge].0.geometry;
        sketch_geometry_parameter_range(geometry).map(|range| (geometry, range))
    };
    component.iter().enumerate().all(|(index, &left)| {
        component[index + 1..].iter().all(|&right| {
            if !elliptical(left) && !elliptical(right) {
                return true;
            }
            let shared = edge_nodes[left]
                .iter()
                .filter(|node| edge_nodes[right].contains(node))
                .map(|node| nodes[*node])
                .collect::<Vec<_>>();
            curve(left).zip(curve(right)).is_some_and(|(left, right)| {
                edges_meet_only_at(left, right, &shared, tolerance) == Some(true)
            })
        })
    })
}

#[cfg(test)]
mod tests;
