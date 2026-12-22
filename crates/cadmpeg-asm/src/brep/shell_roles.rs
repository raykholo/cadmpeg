// SPDX-License-Identifier: Apache-2.0
//! The exterior shell of a solid region.
//!
//! A lump chains its shells and states no role for them. CADIR lists the
//! exterior shell of a solid region first (§5.6), so the role comes from the
//! geometry. A void lies inside the exterior, so a shell with a point outside
//! a box that encloses another shell rules that other shell out. The exterior
//! is the one shell that no other shell rules out.
//!
//! The box that encloses a shell may be larger than the shell. The box of its
//! points may be smaller. Both errors leave a shell in, never out.
//!
//! The enclosing box of a plane, cylinder, or cone face is the box of its
//! boundary. A cone face whose boundary turns once about the axis also holds
//! the apex, because no loop closes that end. A sphere or torus face lies in
//! the box of its surface, and states points of that box only where the source
//! states that the face has no loop. A NURBS carrier lies in the box of its
//! control points where every weight is positive. Where the source does not
//! state the whole boundary of a plane, cylinder, or cone face, and for every
//! other carrier, the shell has no enclosing box.

use cadmpeg_core::decode::{DecodeContext, ResourceLimit};
use cadmpeg_ir::eval::decode::nurbs_curve_point_at;
use cadmpeg_ir::eval::{
    nurbs_curve_parameter_domain, nurbs_curve_speed_bound_about, EvaluationFailure,
};
use cadmpeg_ir::geometry::analytic::ConeSurface;
use cadmpeg_ir::geometry::nurbs::NurbsCurve;
use cadmpeg_ir::geometry::{
    Curve, CurveGeometry, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::ShellId;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::topology::{BodyKind, Edge, Face, Sense};
use cadmpeg_ir::units::FiniteVector;

use super::{AsmBrep, FastMap, FastSet};

// The distance by which a point must leave a box to be outside it.
const OUTSIDE_BOX_MM: f64 = 1.0e-3;

// The steps at which a conic edge is read for its turn about a cone axis.
const CONIC_STEPS: u32 = 16;

// The most steps at which a spline edge is read for that turn.
const NURBS_STEPS: usize = 4096;

// The share of a spline domain by which an edge range may leave it.
const PARAMETER_SLACK: f64 = 1.0e-6;

/// An interval on each coordinate axis.
#[derive(Clone, Copy)]
struct Span {
    min: [f64; 3],
    max: [f64; 3],
}

impl Span {
    const EMPTY: Self = Self {
        min: [f64::INFINITY; 3],
        max: [f64::NEG_INFINITY; 3],
    };

    fn include(&mut self, axis: usize, value: f64) {
        self.min[axis] = self.min[axis].min(value);
        self.max[axis] = self.max[axis].max(value);
    }

    fn include_point(&mut self, point: Point3) {
        for (axis, value) in [point.x, point.y, point.z].into_iter().enumerate() {
            self.include(axis, value);
        }
    }

    fn include_ball(&mut self, center: Point3, reach: [f64; 3]) {
        for (axis, (value, reach)) in [center.x, center.y, center.z]
            .into_iter()
            .zip(reach)
            .enumerate()
        {
            self.include(axis, value - reach);
            self.include(axis, value + reach);
        }
    }

    fn encloses(&self, inner: &Self) -> bool {
        (0..3).all(|axis| {
            inner.min[axis] >= self.min[axis] - OUTSIDE_BOX_MM
                && inner.max[axis] <= self.max[axis] + OUTSIDE_BOX_MM
        })
    }
}

/// The two boxes of one shell.
struct ShellSpans {
    /// The extent of points that lie on the shell.
    points: Span,
    /// A box that encloses the shell. Absent where a carrier states no bound.
    enclosure: Option<Span>,
}

impl ShellSpans {
    fn include_vertex(&mut self, point: Point3) {
        self.points.include_point(point);
        if let Some(enclosure) = &mut self.enclosure {
            enclosure.include_point(point);
        }
    }
}

/// Include in `span` the arc `center + x cos t + y sin t` for `t` in
/// `[low, high]`.
fn include_arc(span: &mut Span, center: Point3, x: [f64; 3], y: [f64; 3], [low, high]: [f64; 2]) {
    let terms = [center.x, center.y, center.z]
        .into_iter()
        .zip(x.into_iter().zip(y));
    for (axis, (center, (x, y))) in terms.enumerate() {
        let at = |t: f64| center + x * t.cos() + y * t.sin();
        span.include(axis, at(low));
        span.include(axis, at(high));
        let turn = y.atan2(x);
        for extreme in [turn, turn + std::f64::consts::PI] {
            let t = low + (extreme - low).rem_euclid(std::f64::consts::TAU);
            if t <= high {
                span.include(axis, at(t));
            }
        }
    }
}

/// The arenas that the boxes of a shell read.
struct Carriers<'a> {
    loops: FastMap<&'a str, &'a cadmpeg_ir::topology::Loop>,
    coedges: FastMap<&'a str, &'a cadmpeg_ir::topology::Coedge>,
    edges: FastMap<&'a str, &'a Edge>,
    vertices: FastMap<&'a str, Point3>,
    surfaces: FastMap<&'a str, &'a Surface>,
    curves: FastMap<&'a str, &'a Curve>,
}

impl<'a> Carriers<'a> {
    fn new(brep: &'a AsmBrep) -> Self {
        let points: FastMap<&str, Point3> = brep
            .points
            .iter()
            .map(|point| (point.id.as_str(), point.position().get()))
            .collect();
        Self {
            loops: brep
                .loops
                .iter()
                .map(|loop_| (loop_.id.as_str(), loop_))
                .collect(),
            coedges: brep
                .coedges
                .iter()
                .map(|coedge| (coedge.id.as_str(), coedge))
                .collect(),
            edges: brep
                .edges
                .iter()
                .map(|edge| (edge.id.as_str(), edge))
                .collect(),
            vertices: brep
                .vertices
                .iter()
                .filter_map(|vertex| {
                    let point = points.get(vertex.point.as_str())?;
                    Some((vertex.id.as_str(), *point))
                })
                .collect(),
            surfaces: brep
                .surfaces
                .iter()
                .map(|surface| (surface.id.as_str(), surface))
                .collect(),
            curves: brep
                .curves
                .iter()
                .map(|curve| (curve.id.as_str(), curve))
                .collect(),
        }
    }

    fn spans(&self, ctx: &DecodeContext<'_>, faces: &[&Face]) -> Result<ShellSpans, ResourceLimit> {
        let mut spans = ShellSpans {
            points: Span::EMPTY,
            enclosure: Some(Span::EMPTY),
        };
        for face in faces {
            self.include_face(ctx, face, &mut spans)?;
        }
        Ok(spans)
    }

    fn include_face(
        &self,
        ctx: &DecodeContext<'_>,
        face: &Face,
        spans: &mut ShellSpans,
    ) -> Result<(), ResourceLimit> {
        let partial = face.loops.is_partial();
        let loopless = !partial && face.loops.stated().next().is_none();
        let solved = self
            .surfaces
            .get(face.surface.as_str())
            .and_then(|surface| match &surface.geometry {
                SurfaceGeometry::Solved(solved) => Some(solved),
                SurfaceGeometry::Procedural { cache, .. } => cache.as_ref(),
            });
        match solved {
            // These surfaces are ruled or flat, so a bounded face lies in the
            // box of its boundary, and of its apex for a cone.
            Some(
                SolvedSurfaceGeometry::Plane(_)
                | SolvedSurfaceGeometry::Cylinder(_)
                | SolvedSurfaceGeometry::Cone(_),
            ) if !partial && !loopless => {}
            Some(SolvedSurfaceGeometry::Sphere(sphere)) => {
                let reach = [sphere.radius().get().abs(); 3];
                let center = sphere.center().get();
                if let Some(enclosure) = &mut spans.enclosure {
                    enclosure.include_ball(center, reach);
                }
                if loopless {
                    spans.points.include_ball(center, reach);
                }
            }
            Some(SolvedSurfaceGeometry::Torus(torus)) => {
                let major = torus.major_radius().get();
                let minor = torus.minor_radius().get().abs();
                let axis = torus.frame().axis().as_raw();
                let reach = [axis.x, axis.y, axis.z]
                    .map(|along| major * (1.0 - along * along).max(0.0).sqrt() + minor);
                let center = torus.center().get();
                if let Some(enclosure) = &mut spans.enclosure {
                    enclosure.include_ball(center, reach);
                }
                // A ring torus reaches that box on each axis.
                if loopless && major >= minor {
                    spans.points.include_ball(center, reach);
                }
            }
            Some(SolvedSurfaceGeometry::Nurbs(nurbs))
                if nurbs
                    .weights()
                    .is_none_or(|rows| rows.iter().flatten().all(|weight| weight.get() > 0.0)) =>
            {
                if let Some(enclosure) = &mut spans.enclosure {
                    for pole in nurbs.poles() {
                        enclosure.include_point(pole.get());
                    }
                }
            }
            _ => spans.enclosure = None,
        }
        for loop_id in face.loops.stated() {
            let Some(loop_) = self.loops.get(loop_id.as_str()) else {
                spans.enclosure = None;
                continue;
            };
            for vertex in loop_.vertices() {
                if let Some(point) = self.vertices.get(vertex.as_str()) {
                    spans.include_vertex(*point);
                }
            }
            for coedge in loop_.coedges() {
                match self
                    .coedges
                    .get(coedge.as_str())
                    .and_then(|coedge| self.edges.get(coedge.edge.as_str()))
                {
                    Some(edge) => self.include_edge(edge, spans),
                    None => spans.enclosure = None,
                }
            }
        }
        if let Some(SolvedSurfaceGeometry::Cone(cone)) = solved {
            self.include_apex(ctx, face, cone, spans)?;
        }
        Ok(())
    }

    /// Include the apex of `cone` unless the boundary of `face` is known not
    /// to turn about the axis. Two rings turn opposite ways and close both
    /// ends. A boundary whose turn is unknown also takes the apex, which only
    /// enlarges the enclosing box.
    fn include_apex(
        &self,
        ctx: &DecodeContext<'_>,
        face: &Face,
        cone: &ConeSurface,
        spans: &mut ShellSpans,
    ) -> Result<(), ResourceLimit> {
        if spans.enclosure.is_none() {
            return Ok(());
        }
        let slope = cone.half_angle().get().tan();
        if slope == 0.0 || !slope.is_finite() {
            spans.enclosure = None;
            return Ok(());
        }
        let apex = cone
            .origin()
            .get()
            .translated(*cone.frame().axis().as_raw(), -cone.radius().get() / slope);
        if self
            .turn(ctx, face, cone)?
            .is_some_and(|turn| turn.abs() <= std::f64::consts::PI)
        {
            return Ok(());
        }
        if let Some(enclosure) = &mut spans.enclosure {
            enclosure.include_point(apex);
        }
        Ok(())
    }

    /// The angle that the loops of `face` turn about the axis of `cone`. Absent
    /// where an edge gives no path in steps of less than a half turn.
    fn turn(
        &self,
        ctx: &DecodeContext<'_>,
        face: &Face,
        cone: &ConeSurface,
    ) -> Result<Option<f64>, ResourceLimit> {
        let origin = cone.origin().get();
        let u = *cone.frame().reference().as_raw();
        let v = *cone.frame().binormal().as_raw();
        let across = |point: Point3| {
            let from = point.vector_from(origin);
            (from.dot(u), from.dot(v))
        };
        let radial = |point: Point3| {
            let (x, y) = across(point);
            x.hypot(y)
        };
        let mut turn = 0.0;
        for loop_id in face.loops.stated() {
            let mut angles = Vec::new();
            let Some(loop_) = self.loops.get(loop_id.as_str()) else {
                return Ok(None);
            };
            for coedge in loop_.coedges() {
                let Some(coedge) = self.coedges.get(coedge.as_str()) else {
                    return Ok(None);
                };
                let Some(edge) = self.edges.get(coedge.edge.as_str()) else {
                    return Ok(None);
                };
                let Some(mut along) = self.path(ctx, edge, &radial)? else {
                    return Ok(None);
                };
                if coedge.sense == Sense::Reversed {
                    along.reverse();
                }
                for point in along {
                    let (x, y) = across(point);
                    // A point on the axis states no angle.
                    if x.hypot(y) > OUTSIDE_BOX_MM {
                        angles.push(y.atan2(x));
                    }
                }
            }
            turn += angles
                .iter()
                .zip(angles.iter().cycle().skip(1))
                .map(|(from, to)| {
                    (to - from + std::f64::consts::PI).rem_euclid(std::f64::consts::TAU)
                        - std::f64::consts::PI
                })
                .sum::<f64>();
        }
        Ok(Some(turn))
    }

    /// Points along `edge` from its start to its end, close enough that no step
    /// turns about an axis by a half turn. `radial` is the distance of a point
    /// from that axis.
    fn path(
        &self,
        ctx: &DecodeContext<'_>,
        edge: &Edge,
        radial: &impl Fn(Point3) -> f64,
    ) -> Result<Option<Vec<Point3>>, ResourceLimit> {
        let solved = edge
            .curve()
            .and_then(|curve| self.curves.get(curve.as_str()))
            .and_then(|curve| match &curve.geometry {
                CurveGeometry::Solved(solved) => Some(solved),
                CurveGeometry::Procedural { cache, .. } => cache.as_ref(),
            });
        let conic = match solved {
            Some(SolvedCurveGeometry::Nurbs(nurbs)) => {
                return nurbs_path(
                    ctx,
                    nurbs,
                    edge.param_range().map(FiniteVector::get),
                    radial,
                );
            }
            Some(SolvedCurveGeometry::Circle(circle)) => {
                let radius = circle.radius().get();
                Some((
                    circle.center().get(),
                    *circle.frame().reference().as_raw(),
                    *circle.frame().binormal().as_raw(),
                    [radius, radius],
                ))
            }
            Some(SolvedCurveGeometry::Ellipse(ellipse)) => Some((
                ellipse.center().get(),
                *ellipse.frame().reference().as_raw(),
                *ellipse.frame().binormal().as_raw(),
                [ellipse.major_radius().get(), ellipse.minor_radius().get()],
            )),
            _ => None,
        };
        if let Some((center, x, y, [major, minor])) = conic {
            let [low, high] = edge
                .param_range()
                .map_or([0.0, std::f64::consts::TAU], FiniteVector::get);
            let points = (0..=CONIC_STEPS).map(|step| {
                let t = low + (high - low) * f64::from(step) / f64::from(CONIC_STEPS);
                center
                    .translated(x, major * t.cos())
                    .translated(y, minor * t.sin())
            });
            return Ok(Some(points.collect()));
        }
        Ok([edge.start(), edge.end()]
            .into_iter()
            .map(|id| self.vertices.get(id?.as_str()).copied())
            .collect())
    }

    fn include_edge(&self, edge: &Edge, spans: &mut ShellSpans) {
        for vertex in edge.vertices() {
            if let Some(point) = self.vertices.get(vertex.as_str()) {
                spans.include_vertex(*point);
            }
        }
        let Some(enclosure) = &mut spans.enclosure else {
            return;
        };
        let solved = edge
            .curve()
            .and_then(|curve| self.curves.get(curve.as_str()))
            .and_then(|curve| match &curve.geometry {
                CurveGeometry::Solved(solved) => Some(solved),
                CurveGeometry::Procedural { cache, .. } => cache.as_ref(),
            });
        let range = edge
            .param_range()
            .map_or([0.0, std::f64::consts::TAU], FiniteVector::get);
        let bounded = match solved {
            // The vertices bound a line and a point.
            Some(SolvedCurveGeometry::Line(_) | SolvedCurveGeometry::Degenerate(_)) => true,
            Some(SolvedCurveGeometry::Circle(circle)) => {
                let radius = circle.radius().get();
                let x = circle.frame().reference().as_raw();
                let binormal = circle.frame().binormal();
                let y = binormal.as_raw();
                include_arc(
                    enclosure,
                    circle.center().get(),
                    [x.x * radius, x.y * radius, x.z * radius],
                    [y.x * radius, y.y * radius, y.z * radius],
                    range,
                );
                true
            }
            Some(SolvedCurveGeometry::Ellipse(ellipse)) => {
                let major = ellipse.major_radius().get();
                let minor = ellipse.minor_radius().get();
                let x = ellipse.frame().reference().as_raw();
                let binormal = ellipse.frame().binormal();
                let y = binormal.as_raw();
                include_arc(
                    enclosure,
                    ellipse.center().get(),
                    [x.x * major, x.y * major, x.z * major],
                    [y.x * minor, y.y * minor, y.z * minor],
                    range,
                );
                true
            }
            Some(SolvedCurveGeometry::Nurbs(nurbs))
                if (0..nurbs.pole_count()).all(|index| {
                    nurbs
                        .pole_rows()
                        .weight_at(index)
                        .is_none_or(|weight| weight > 0.0)
                }) =>
            {
                for index in 0..nurbs.pole_count() {
                    if let Some(pole) = nurbs.pole_rows().point_at(index) {
                        enclosure.include_point(pole.get());
                    }
                }
                true
            }
            Some(_) => false,
            // An edge without a curve that closes on one vertex is a point.
            None => edge.curve().is_none() && edge.start() == edge.end(),
        };
        if !bounded {
            spans.enclosure = None;
        }
    }
}

/// Points of `nurbs` over `range`, or over its domain where the edge states no
/// range. Each step is at most half the distance from the axis, at the speed
/// bound of the curve, so it turns by at most 30 degrees. Absent for a range
/// outside the domain, a curve with no speed bound, a curve that reaches the
/// axis, and a path of more than [`NURBS_STEPS`] steps.
fn nurbs_path(
    ctx: &DecodeContext<'_>,
    nurbs: &NurbsCurve,
    range: Option<[f64; 2]>,
    radial: &impl Fn(Point3) -> f64,
) -> Result<Option<Vec<Point3>>, ResourceLimit> {
    let Some(domain) = nurbs_curve_parameter_domain(nurbs) else {
        return Ok(None);
    };
    let [first, last] = domain.endpoints();
    let [low, high] = range.unwrap_or([first, last]);
    let slack = (last - first) * PARAMETER_SLACK;
    if low < first - slack || high > last + slack {
        return Ok(None);
    }
    let [mut t, high] = [low.max(first), high.min(last)];
    let Some(origin) = nurbs.pole_rows().point_at(0) else {
        return Ok(None);
    };
    let Some(speed) = nurbs_curve_speed_bound_about(nurbs, origin.get()) else {
        return Ok(None);
    };
    let speed = speed.get();
    let mut points = Vec::new();
    for _ in 0..NURBS_STEPS {
        let point = match nurbs_curve_point_at(ctx, nurbs, t) {
            Ok(point) => point.get(),
            Err(EvaluationFailure::ResourceLimit(limit)) => return Err(limit),
            Err(
                EvaluationFailure::NoValue
                | EvaluationFailure::NonFinite(_)
                | EvaluationFailure::WorkExhausted,
            ) => return Ok(None),
        };
        points.push(point);
        if t >= high {
            return Ok(Some(points));
        }
        let distance = radial(point);
        if distance <= OUTSIDE_BOX_MM {
            return Ok(None);
        }
        t = if speed > 0.0 {
            high.min(t + 0.5 * distance / speed)
        } else {
            high
        };
    }
    Ok(None)
}

/// The position of the one shell that no other shell rules out.
fn exterior(shells: &[ShellSpans]) -> Option<usize> {
    let mut left = shells.iter().enumerate().filter(|(index, shell)| {
        !shell.enclosure.is_some_and(|enclosure| {
            shells
                .iter()
                .enumerate()
                .any(|(other, spans)| other != *index && !enclosure.encloses(&spans.points))
        })
    });
    let (first, _) = left.next()?;
    left.next().is_none().then_some(first)
}

/// The position of the exterior shell in each listed shell chain.
fn exteriors(
    ctx: &DecodeContext<'_>,
    brep: &AsmBrep,
    chains: &[(usize, Vec<ShellId>)],
) -> Result<Vec<Option<usize>>, ResourceLimit> {
    let mut faces: FastMap<&str, Vec<&Face>> = chains
        .iter()
        .flat_map(|(_, shells)| shells)
        .map(|shell| (shell.as_str(), Vec::new()))
        .collect();
    for face in &brep.faces {
        if let Some(members) = faces.get_mut(face.shell.as_str()) {
            members.push(face);
        }
    }
    let carriers = Carriers::new(brep);
    chains
        .iter()
        .map(|(_, shells)| {
            let spans = shells
                .iter()
                .map(|shell| {
                    let members = faces.get(shell.as_str()).map_or(&[][..], Vec::as_slice);
                    carriers.spans(ctx, members)
                })
                .collect::<Result<Vec<_>, _>>()?;
            Ok(exterior(&spans))
        })
        .collect()
}

/// List the exterior shell of each solid region first. The other shells keep
/// their order. A region whose boxes leave more than one shell, or none, keeps
/// its stored order and is counted in the statistics.
pub(super) fn order_exterior_shells(
    ctx: &DecodeContext<'_>,
    out: &mut AsmBrep,
) -> Result<(), ResourceLimit> {
    let solids: FastSet<&str> = out
        .bodies
        .iter()
        .filter(|body| body.kind == BodyKind::Solid)
        .map(|body| body.id.as_str())
        .collect();
    let candidates: Vec<(usize, Vec<ShellId>)> = out
        .regions
        .iter()
        .enumerate()
        .filter(|(_, region)| {
            region.unstated.is_none()
                && solids.contains(region.body.as_str())
                && region.stated_shells().nth(1).is_some()
        })
        .map(|(index, region)| (index, region.stated_shells().cloned().collect()))
        .collect();
    if candidates.is_empty() {
        return Ok(());
    }
    let found = exteriors(ctx, out, &candidates)?;
    for ((region, mut shells), found) in candidates.into_iter().zip(found) {
        match found {
            Some(0) => {}
            Some(position) => {
                let shell = shells.remove(position);
                shells.insert(0, shell);
                out.regions[region].set_shells(shells);
            }
            None => out.stats.exterior_shells_assumed += 1,
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests;
