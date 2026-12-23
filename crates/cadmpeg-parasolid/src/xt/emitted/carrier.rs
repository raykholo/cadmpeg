// SPDX-License-Identifier: Apache-2.0
//! Neutral emitted carrier wrapper records shared by the emitted readers.
//!
//! These records carry parsed geometry and record extents only. The host keeps
//! carrier collection, identity, and refinement policy.

use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry, SurfaceGeometry};
use cadmpeg_ir::math::Point3;

/// The native linear resolution in millimetres.
pub const LINEAR_RESOLUTION_MM: f64 = 1.0e-5;

#[derive(Debug, Clone)]
/// One exact curve carrier and its record extent.
pub struct CurveCarrier {
    /// Field value.
    pub(crate) geometry: CurveGeometry,
    /// Field value.
    pub(crate) parameter_range: Option<cadmpeg_ir::units::FiniteVector<2>>,
}

/// The polyline point at `parameter` between the stored nodes.
fn chart_point(nodes: &[(f64, Point3)], parameter: f64) -> Option<Point3> {
    let segment = nodes
        .windows(2)
        .find(|pair| pair[0].0 <= parameter && parameter <= pair[1].0)?;
    let [(a, from), (b, to)] = [segment[0], segment[1]];
    let fraction = if b > a {
        (parameter - a) / (b - a)
    } else {
        0.0
    };
    Some(Point3::new(
        from.x + (to.x - from.x) * fraction,
        from.y + (to.y - from.y) * fraction,
        from.z + (to.z - from.z) * fraction,
    ))
}

/// Ordered supports and optional UV lanes for the model-space chart curve.
#[derive(Clone)]
/// Ordered supports and optional UV lanes for the model-space chart curve.
pub struct IntersectionSupportData {
    /// Field value.
    pub(crate) supports: [u32; 2],
    /// `None` when the chart's chordal error is null.
    pub(crate) fit_tolerance_mm: Option<f64>,
}

impl IntersectionCarrier {
    /// The chart between the stored parameters of a `00 85` wrapper (spec
    /// §7.3): a degree-one curve with the stored points as its end poles, or
    /// `None` when a stored point lies off the chart or the wrapper bounds no
    /// curve. `points` and `parameters` are in stored order.
    pub(crate) fn bounded(&self, points: [Point3; 2], parameters: [f64; 2]) -> Option<Self> {
        let CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(chart)) = &self.carrier.geometry
        else {
            return None;
        };
        let cadmpeg_ir::geometry::nurbs::NurbsPoles3::Polynomial { points: poles } =
            chart.pole_rows()
        else {
            return None;
        };
        let knots = chart.knots().as_slice();
        if chart.degree() != 1 || chart.periodic() || knots.len() != poles.len() + 2 {
            return None;
        }
        let nodes = poles
            .iter()
            .zip(&knots[1..=poles.len()])
            .map(|(pole, knot)| (*knot, pole.get()))
            .collect::<Vec<_>>();
        let (&(low, seam), &(high, last_pole)) = (nodes.first()?, nodes.last()?);
        let tolerance = self.support_data.fit_tolerance_mm?;
        // A stored point within model resolution of the chart lies on it.
        let admission = tolerance.max(LINEAR_RESOLUTION_MM);
        let ascending = parameters[0] < parameters[1];
        let ([from, to], [from_point, mut to_point]) = if ascending {
            (parameters, points)
        } else if parameters[0] > parameters[1] {
            ([parameters[1], parameters[0]], [points[1], points[0]])
        } else {
            return None;
        };
        if to <= low || from >= high {
            return None;
        }
        for (point, parameter) in points.iter().zip(parameters) {
            if chart_point(&nodes, parameter.clamp(low, high))?.distance(*point) > admission {
                return None;
            }
        }
        let mut to = to;
        // A ring wrapper ends at the seam.
        if seam == last_pole && points[0].distance(points[1]) <= LINEAR_RESOLUTION_MM {
            if chart_point(&nodes, from.clamp(low, high))?.distance(seam) > admission {
                return None;
            }
            to = high;
            to_point = seam;
        }
        let mut sub_knots = vec![from, from];
        let mut sub_poles = vec![from_point];
        for &(knot, pole) in &nodes {
            if knot > from
                && knot < to
                && knot > low
                && knot < high
                && pole.distance(from_point) > LINEAR_RESOLUTION_MM
                && pole.distance(to_point) > LINEAR_RESOLUTION_MM
            {
                sub_knots.push(knot);
                sub_poles.push(pole);
            }
        }
        sub_knots.extend([to, to]);
        sub_poles.push(to_point);
        let curve = cadmpeg_ir::geometry::nurbs::NurbsCurve::from_lanes(
            1, sub_knots, sub_poles, None, false,
        )
        .ok()?;
        let range = if ascending { [from, to] } else { [to, from] };
        Some(Self {
            carrier: CurveCarrier {
                geometry: CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(curve)),
                parameter_range: Some(cadmpeg_ir::units::FiniteVector::new(range)?),
            },
            support_data: IntersectionSupportData {
                supports: self.support_data.supports,
                fit_tolerance_mm: Some(tolerance),
            },
        })
    }
}

impl IntersectionCarrier {
    /// The chart between the stored parameters of a `00 85` wrapper that
    /// crosses the seam of a closed chart: the chart's parameter repeats with
    /// the period of its domain. `None` when the chart is open or not a
    /// degree-one polyline, when both parameters are inside the chart's
    /// domain, when the wrapper spans more than one period, or when a stored
    /// point lies off the chart at its parameter less whole periods.
    pub(crate) fn bounded_across_seam(
        &self,
        points: [Point3; 2],
        parameters: [f64; 2],
    ) -> Option<Self> {
        let CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(chart)) = &self.carrier.geometry
        else {
            return None;
        };
        let cadmpeg_ir::geometry::nurbs::NurbsPoles3::Polynomial { points: poles } =
            chart.pole_rows()
        else {
            return None;
        };
        let knots = chart.knots().as_slice();
        if chart.degree() != 1 || chart.periodic() || knots.len() != poles.len() + 2 {
            return None;
        }
        let nodes = poles
            .iter()
            .zip(&knots[1..=poles.len()])
            .map(|(pole, knot)| (*knot, pole.get()))
            .collect::<Vec<_>>();
        let (&(low, seam), &(high, last)) = (nodes.first()?, nodes.last()?);
        if !(seam.distance(last) <= LINEAR_RESOLUTION_MM && high > low) {
            return None;
        }
        let period = high - low;
        let [first, second] = parameters;
        let (from, to) = (first.min(second), first.max(second));
        if (low..=high).contains(&first) && (low..=high).contains(&second) {
            return None;
        }
        if to - from > period {
            return None;
        }
        let tolerance = self.support_data.fit_tolerance_mm?;
        let admission = tolerance.max(LINEAR_RESOLUTION_MM);
        let ring = &nodes;
        let turn = |parameter: f64| ((parameter - low) / period).floor();
        let on_ring = |parameter: f64| {
            let turns = turn(parameter);
            chart_point(ring, parameter - turns * period)
        };
        for (point, parameter) in points.iter().zip(parameters) {
            if on_ring(parameter)?.distance(*point) > admission {
                return None;
            }
        }
        let [from_point, to_point] = if first <= second {
            points
        } else {
            [points[1], points[0]]
        };
        let mut sub_knots = vec![from, from];
        let mut sub_poles = vec![from_point];
        let (first_turn, last_turn) = (turn(from), turn(to));
        let mut turns = first_turn;
        while turns <= last_turn {
            for &(knot, pole) in nodes.iter().skip(usize::from(turns > first_turn)) {
                let knot = knot + turns * period;
                if knot > from
                    && knot < to
                    && pole.distance(from_point) > LINEAR_RESOLUTION_MM
                    && pole.distance(to_point) > LINEAR_RESOLUTION_MM
                {
                    sub_knots.push(knot);
                    sub_poles.push(pole);
                }
            }
            turns += 1.0;
        }
        sub_knots.extend([to, to]);
        sub_poles.push(to_point);
        let curve = cadmpeg_ir::geometry::nurbs::NurbsCurve::from_lanes(
            1, sub_knots, sub_poles, None, false,
        )
        .ok()?;
        let range = if first <= second {
            [from, to]
        } else {
            [to, from]
        };
        Some(Self {
            carrier: CurveCarrier {
                geometry: CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(curve)),
                parameter_range: Some(cadmpeg_ir::units::FiniteVector::new(range)?),
            },
            support_data: IntersectionSupportData {
                supports: self.support_data.supports,
                fit_tolerance_mm: Some(tolerance),
            },
        })
    }
}

/// The range of an edge from `start` to `end` along a closed curve over
/// `domain`: both domain ends name the closure point, and an edge whose start
/// lies above its end passes through that point. `None` when the two
/// parameters name one point.
pub(crate) fn closed_curve_range(
    [low, high]: [f64; 2],
    [start, end]: [f64; 2],
) -> Option<[f64; 2]> {
    if start == end || (start == low && end == high) || (start == high && end == low) {
        return None;
    }
    let start = if start == high { low } else { start };
    if end == low {
        return Some([start, high]);
    }
    Some(if start < end {
        [start, end]
    } else {
        [start, end + (high - low)]
    })
}

/// The part of a closed degree-one polynomial chart that runs over
/// `[from, to]` through the closure point, as an open curve over that range.
/// An end pole is the edge's end point where that point lies within
/// `fit_tolerance` of the chart, and the chart point otherwise. `None` when
/// the chart is not such a curve or the range does not cross the chart's
/// upper end within one period.
pub(crate) fn chart_through_closure(
    chart: &cadmpeg_ir::geometry::nurbs::NurbsCurve,
    [from, to]: [f64; 2],
    ends: [Point3; 2],
    fit_tolerance: f64,
) -> Option<cadmpeg_ir::geometry::nurbs::NurbsCurve> {
    let cadmpeg_ir::geometry::nurbs::NurbsPoles3::Polynomial { points } = chart.pole_rows() else {
        return None;
    };
    let knots = chart.knots().as_slice();
    if chart.degree() != 1 || chart.periodic() || knots.len() != points.len() + 2 {
        return None;
    }
    let nodes = points
        .iter()
        .zip(&knots[1..=points.len()])
        .map(|(pole, knot)| (*knot, pole.get()))
        .collect::<Vec<_>>();
    let (&(low, first), &(high, last)) = (nodes.first()?, nodes.last()?);
    let period = high - low;
    if first != last || !(low < from && from < high && high < to && to - from < period) {
        return None;
    }
    let end_pole = |parameter: f64, end: Point3| {
        let on_chart = chart_point(&nodes, parameter)?;
        let admission = fit_tolerance.max(LINEAR_RESOLUTION_MM);
        Some(if on_chart.distance(end) <= admission {
            end
        } else {
            on_chart
        })
    };
    let from_pole = end_pole(from, ends[0])?;
    let to_pole = end_pole(to - period, ends[1])?;
    let mut sub_knots = vec![from, from];
    let mut sub_poles = vec![from_pole];
    let unrolled = nodes.iter().copied().chain(
        nodes
            .iter()
            .skip(1)
            .map(|&(knot, pole)| (knot + period, pole)),
    );
    for (knot, pole) in unrolled {
        if knot > from
            && knot < to
            && pole.distance(from_pole) > LINEAR_RESOLUTION_MM
            && pole.distance(to_pole) > LINEAR_RESOLUTION_MM
        {
            sub_knots.push(knot);
            sub_poles.push(pole);
        }
    }
    sub_knots.extend([to, to]);
    sub_poles.push(to_pole);
    cadmpeg_ir::geometry::nurbs::NurbsCurve::from_lanes(1, sub_knots, sub_poles, None, false).ok()
}

/// One validated intersection curve and its solved chart.
#[derive(Clone)]
/// One validated intersection curve and its solved chart.
pub struct IntersectionCarrier {
    /// Field value.
    pub(crate) carrier: CurveCarrier,
    /// Field value.
    pub(crate) support_data: IntersectionSupportData,
}

/// What an `SP_CURVE`'s pcurve is evaluated on.
#[derive(Clone, Copy)]
pub(crate) enum Support<'a> {
    /// A surface carrier; the pcurve is in the IR's parameters of it.
    Surface(&'a SurfaceGeometry),
}

#[cfg(test)]
mod tests;
