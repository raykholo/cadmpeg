// SPDX-License-Identifier: Apache-2.0
//! Transfer of `0x2a` ruled surfaces between two interpolation splines and of
//! the edges that their stored chart samples state.

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::nurbs::{NurbsCurve, NurbsSurface, NurbsSurfaceAxis, NurbsSurfaceLanes};
use cadmpeg_ir::geometry::{
    CurveGeometry, SolvedCurveGeometry, SolvedSurfaceGeometry, Surface, SurfaceGeometry,
};
use cadmpeg_ir::ids::SurfaceId;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::{AnnotationBuilder, Exactness, SourceObjectAssociation};

use crate::container::ContainerScan;
use crate::decode::analytic::pcurves::{
    canonicalized_pcurve_endpoints, unresolved_plane_chart_ids, ModelSurfaceIndex,
};
use crate::decode::coverage::source_section_ref;
use crate::decode::native::annotate;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::sweep::nurbs::interpolation_nurbs_curve;
use crate::decode::uniqueness::exactly_one;
use crate::surface::fillet::InterpolationSpline;
use crate::surface::ruled_spline::RuledSplineCarrier;
use crate::surface::{unique_surface_parameter, SurfaceBodyBoundary};
use crate::vecmath::{add, scale, sub};

/// Relative distance within which the two charts of one stored edge sample
/// give the same model point.
const EPS_CHART_POINT: f64 = 1.0e-6;
/// Smallest distance between two different rail stations.
const EPS_STATION: f64 = 1.0e-9;
/// Largest spread of `u` along an edge that runs on one ruling.
const EPS_RULING: f64 = 1.0e-5;
/// Largest distance of `v` from the end of the rulings along an edge that
/// runs on one rail.
const EPS_RAIL: f64 = 1.0e-3;

/// The clamped cubic interpolant of one stored rail, by its derivative at each
/// station.
struct Rail<'a> {
    spline: &'a InterpolationSpline,
    derivatives: Vec<[f64; 3]>,
}

impl<'a> Rail<'a> {
    /// Solve the station derivatives that make the second derivative
    /// continuous. The system is tridiagonal and diagonally dominant.
    fn new(spline: &'a InterpolationSpline) -> Option<Self> {
        let count = spline.params.len();
        if count < 2 || spline.points.len() != count {
            return None;
        }
        let [start, end] = spline.end_tangents;
        let mut upper = vec![0.0];
        let mut values = vec![start];
        for (params, points) in spline.params.windows(3).zip(spline.points.windows(3)) {
            let &[before, at, after] = params else {
                return None;
            };
            let &[left, middle, right] = points else {
                return None;
            };
            let (first, second) = (1.0 / (at - before), 1.0 / (after - at));
            let right_side = scale(
                add(
                    scale(sub(middle, left), first * first),
                    scale(sub(right, middle), second * second),
                ),
                3.0,
            );
            let pivot = 2.0 * (first + second) - first * upper.last()?;
            upper.push(second / pivot);
            values.push(scale(
                sub(right_side, scale(*values.last()?, first)),
                1.0 / pivot,
            ));
        }
        let mut derivatives = vec![end];
        for (value, upper) in values.iter().zip(&upper).skip(1).rev() {
            let next = *derivatives.last()?;
            derivatives.push(sub(*value, scale(next, *upper)));
        }
        derivatives.push(start);
        derivatives.reverse();
        (derivatives.len() == count
            && derivatives
                .iter()
                .flatten()
                .all(|component| component.is_finite()))
        .then_some(Self {
            spline,
            derivatives,
        })
    }

    /// The point and the derivative at `parameter`; the end spans continue
    /// past the stations.
    fn at(&self, parameter: f64) -> Option<[[f64; 3]; 2]> {
        let params = &self.spline.params;
        let span = params
            .partition_point(|station| *station <= parameter)
            .clamp(1, params.len().checked_sub(1)?);
        let before = span.checked_sub(1)?;
        let (from, to) = (*params.get(before)?, *params.get(span)?);
        let (left, right) = (
            *self.spline.points.get(before)?,
            *self.spline.points.get(span)?,
        );
        let width = to - from;
        let leaving = scale(*self.derivatives.get(before)?, width);
        let arriving = scale(*self.derivatives.get(span)?, width);
        let chord = sub(right, left);
        let t = (parameter - from) / width;
        // Power form of the Hermite cubic over the span.
        let square = sub(scale(chord, 3.0), add(scale(leaving, 2.0), arriving));
        let cube = sub(add(leaving, arriving), scale(chord, 2.0));
        let point = add(
            left,
            scale(add(leaving, scale(add(square, scale(cube, t)), t)), t),
        );
        let slope = add(
            leaving,
            scale(add(scale(square, 2.0), scale(cube, 3.0 * t)), t),
        );
        Some([point, scale(slope, 1.0 / width)])
    }
}

/// The ruled surface over both rails.
struct Ruled<'a> {
    first: Rail<'a>,
    second: Rail<'a>,
}

impl<'a> Ruled<'a> {
    fn new(carrier: &'a RuledSplineCarrier) -> Option<Self> {
        Some(Self {
            first: Rail::new(&carrier.first)?,
            second: Rail::new(&carrier.second)?,
        })
    }

    /// The point at `(u, v)` and the derivative with respect to `u`.
    fn at(&self, [u, v]: [f64; 2]) -> Option<[[f64; 3]; 2]> {
        let [first, second] = [self.first.at(u)?, self.second.at(u)?];
        let blend = |index: usize| {
            Some(add(
                scale(*first.get(index)?, 1.0 - v),
                scale(*second.get(index)?, v),
            ))
        };
        Some([blend(0)?, blend(1)?])
    }

    /// The exact bicubic-by-linear surface: each rail is interpolated again at
    /// the stations of both, which a cubic spline reproduces.
    fn nurbs(&self, ctx: &DecodeContext<'_>) -> Result<Option<NurbsSurface>, CodecError> {
        let mut stations = self.first.spline.params.clone();
        stations.extend_from_slice(&self.second.spline.params);
        stations.sort_by(f64::total_cmp);
        stations.dedup();
        if stations
            .windows(2)
            .any(|pair| pair[1] - pair[0] < EPS_STATION)
        {
            return Ok(None);
        }
        let mut lanes = Vec::new();
        for rail in [&self.first, &self.second] {
            let Some(points) = stations
                .iter()
                .map(|station| rail.at(*station).map(|[point, _]| point))
                .collect::<Option<Vec<_>>>()
            else {
                return Ok(None);
            };
            let Some(curve) =
                interpolation_nurbs_curve(ctx, &points, &stations, rail.spline.end_tangents)?
            else {
                return Ok(None);
            };
            lanes.push(curve);
        }
        let [first, second] = lanes.as_slice() else {
            return Ok(None);
        };
        let rows = first
            .control_points()
            .into_iter()
            .zip(second.control_points())
            .map(|(first, second)| vec![first.get(), second.get()])
            .collect::<Vec<Vec<Point3>>>();
        Ok(NurbsSurface::from_lanes(
            NurbsSurfaceAxis::new(3, first.knots().as_slice().to_vec(), false),
            NurbsSurfaceAxis::new(1, vec![0.0, 0.0, 1.0, 1.0], false),
            NurbsSurfaceLanes::new(rows, None),
            false,
        )
        .ok())
    }

    /// The edge through the stored samples of this surface's chart.
    ///
    /// On one ruling the edge is the line between the end samples. On one rail
    /// it is the clamped cubic through all samples with the end derivatives of
    /// the surface along `u`. Another path states no curve.
    fn edge(
        &self,
        ctx: &DecodeContext<'_>,
        samples: &[[f64; 2]],
    ) -> Result<Option<NurbsCurve>, CodecError> {
        let spread = |lane: fn(&[f64; 2]) -> f64| {
            let (low, high) = samples
                .iter()
                .map(lane)
                .fold((f64::INFINITY, f64::NEG_INFINITY), |(low, high), value| {
                    (low.min(value), high.max(value))
                });
            high - low
        };
        let (u, v) = (spread(|sample| sample[0]), spread(|sample| sample[1]));
        let (Some(start), Some(end)) = (samples.first(), samples.last()) else {
            return Ok(None);
        };
        if u <= EPS_RULING && v > EPS_RULING {
            let (Some([start, _]), Some([end, _])) = (self.at(*start), self.at(*end)) else {
                return Ok(None);
            };
            return Ok(NurbsCurve::from_lanes(
                1,
                vec![0.0, 0.0, 1.0, 1.0],
                vec![Point3::from(start), Point3::from(end)],
                None,
                false,
            )
            .ok());
        }
        let on_rail = |rail: f64| {
            samples
                .iter()
                .all(|sample| (sample[1] - rail).abs() <= EPS_RAIL)
        };
        if !on_rail(0.0) && !on_rail(1.0) {
            return Ok(None);
        }
        let mut ordered = samples.to_vec();
        if start[0] > end[0] {
            ordered.reverse();
        }
        let Some(reached) = ordered
            .iter()
            .map(|sample| self.at(*sample))
            .collect::<Option<Vec<_>>>()
        else {
            return Ok(None);
        };
        let (Some([_, leaving]), Some([_, arriving])) = (reached.first(), reached.last()) else {
            return Ok(None);
        };
        let tangents = [*leaving, *arriving];
        let points = reached.iter().map(|[point, _]| *point).collect::<Vec<_>>();
        let params = ordered.iter().map(|sample| sample[0]).collect::<Vec<_>>();
        interpolation_nurbs_curve(ctx, &points, &params, tangents)
    }
}

fn carrier_of<'a>(scan: &'a ContainerScan<'_>, surface_id: u32) -> Option<&'a RuledSplineCarrier> {
    unique_surface_parameter(&scan.surfaces.parameters, surface_id)?.ruled_spline_carrier()
}

/// Whether the row of `surface_id` holds two spline rails.
pub(super) fn is_ruled_spline(scan: &ContainerScan, surface_id: u32) -> bool {
    carrier_of(scan, surface_id).is_some()
}

/// The stored chart samples of one edge, each with the coordinates in the
/// charts of `faces` in that order.
fn edge_samples(
    scan: &ContainerScan,
    curve_id: u32,
    faces: [u32; 2],
) -> Option<Vec<[[f64; 2]; 2]>> {
    if scan.surfaces.withholds_curve_charts(curve_id)
        || scan
            .curves
            .ambiguous_two_chart_curve_ids
            .contains(&curve_id)
    {
        return None;
    }
    let mut sampled = scan
        .curves
        .two_chart_pcurves
        .iter()
        .filter(|record| record.curve_id == curve_id)
        .peekable();
    let (stored, mut samples) = if sampled.peek().is_some() {
        let record = exactly_one(sampled)?;
        (record.faces, record.samples.clone())
    } else {
        let record = exactly_one(
            scan.curves
                .pcurves
                .iter()
                .filter(|record| record.curve_id == curve_id),
        )?;
        let [[first_start, first_end], [second_start, second_end]] = canonicalized_pcurve_endpoints(
            scan,
            record.faces,
            record.face_0_endpoints,
            record.face_1_endpoints,
        );
        (
            record.stored_face_ids(),
            vec![[first_start, second_start], [first_end, second_end]],
        )
    };
    if stored == faces {
        return Some(samples);
    }
    (stored == [faces[1], faces[0]]).then_some(())?;
    for sample in &mut samples {
        sample.reverse();
    }
    Some(samples)
}

fn chart_point(
    ctx: &DecodeContext<'_>,
    geometry: &SurfaceGeometry,
    [u, v]: [f64; 2],
) -> Result<Option<[f64; 3]>, CodecError> {
    let value = cadmpeg_ir::eval::decode::outer_refusal(cadmpeg_ir::eval::decode::surface_point(
        ctx, geometry, u, v,
    ))?;
    Ok(cadmpeg_ir::eval::finite_or_refusal(value)?.map(|point| [point.x, point.y, point.z]))
}

/// Whether both charts put every sample at one model point, or `None` when a
/// chart has no point for a sample.
fn charts_agree(
    ctx: &DecodeContext<'_>,
    samples: &[[[f64; 2]; 2]],
    geometries: [&SurfaceGeometry; 2],
) -> Result<Option<bool>, CodecError> {
    for sample in samples {
        let mut points = [None, None];
        for ((point, geometry), uv) in points.iter_mut().zip(geometries).zip(sample) {
            *point = chart_point(ctx, geometry, *uv)?;
        }
        let [Some(first), Some(second)] = points else {
            return Ok(None);
        };
        let reach = first
            .into_iter()
            .chain(second)
            .map(f64::abs)
            .fold(1.0, f64::max);
        if sub(first, second)
            .into_iter()
            .any(|difference| difference.abs() > EPS_CHART_POINT * reach)
        {
            return Ok(Some(false));
        }
    }
    Ok(Some(true))
}

/// Whether the stored edges of the face lie on `geometry`: at least one has
/// samples in the chart of a placed neighbour, and no such sample disagrees.
fn edges_confirm(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    surfaces: &ModelSurfaceIndex<'_>,
    source_carriers: &SourceUnitCarriers,
    surface_id: u32,
    geometry: &SurfaceGeometry,
) -> Result<bool, CodecError> {
    let unresolved = unresolved_plane_chart_ids(scan);
    let mut confirmed = false;
    for row in crate::identity::uniquely_identified_rows(&scan.curves.topology_rows, |row| row.id) {
        let [Some(first), Some(second)] = row.faces.map(|face| face.map(std::num::NonZeroU32::get))
        else {
            continue;
        };
        let neighbour = if first == surface_id {
            second
        } else if second == surface_id {
            first
        } else {
            continue;
        };
        if unresolved.contains(&neighbour) {
            continue;
        }
        let Some(placed) = surfaces.unique(neighbour) else {
            continue;
        };
        let Some(samples) = edge_samples(scan, row.id, [surface_id, neighbour]) else {
            continue;
        };
        match charts_agree(
            ctx,
            &samples,
            [geometry, source_carriers.surface_geometry(placed)],
        )? {
            Some(true) => confirmed = true,
            Some(false) => return Ok(false),
            None => {}
        }
    }
    Ok(confirmed)
}

/// Transfer the ruled surfaces whose rails are read and whose stored edges lie
/// on them.
pub(in super::super) fn transfer_ruled_spline_surfaces(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    losses: &mut Vec<cadmpeg_ir::report::loss::LossNote>,
    source_carriers: &mut SourceUnitCarriers,
) -> Result<usize, CodecError> {
    let mut admitted = Vec::new();
    let surfaces = ModelSurfaceIndex::new(&ir.geometry.surfaces);
    for row in crate::identity::uniquely_identified_rows(&scan.surfaces.rows, |row| row.id) {
        let Some(carrier) = carrier_of(scan, row.id) else {
            continue;
        };
        let id = crate::identity::compose_checked::<SurfaceId>(
            &crate::identity::VISIBGEOM_SURFACE,
            row.id,
        )?;
        if ir.geometry.surfaces.iter().any(|surface| surface.id == id) {
            continue;
        }
        let nurbs = match Ruled::new(carrier) {
            Some(ruled) => ruled.nurbs(ctx)?,
            None => None,
        };
        let Some(nurbs) = nurbs else {
            losses.push(
                crate::loss::CreoLossCode::RuledSplineUnconfirmed.note(format!(
                    "Ruled surface {} at byte {} states two spline rails that give no surface",
                    row.id, row.offset
                )),
            );
            continue;
        };
        let geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Nurbs(nurbs));
        if !edges_confirm(ctx, scan, &surfaces, source_carriers, row.id, &geometry)? {
            losses.push(
                crate::loss::CreoLossCode::RuledSplineUnconfirmed.note(format!(
                    "Ruled surface {} at byte {} states two spline rails, but its stored edges do not all lie on that surface, or none has a placed neighbour to confirm it",
                    row.id, row.offset
                )),
            );
            continue;
        }
        admitted.push((row, id, geometry));
    }
    let count = admitted.len();
    for (row, id, geometry) in admitted {
        let named = unique_surface_parameter(&scan.surfaces.parameters, row.id)
            .is_some_and(|record| record.boundary == SurfaceBodyBoundary::NamedRecord);
        annotate(
            annotations,
            &id,
            source_section_ref(scan, row.offset),
            cadmpeg_core::decode::u64_from_index(row.offset),
            if named {
                "prototype_ruled_spline_surface"
            } else {
                "positional_ruled_spline_surface"
            },
            Exactness::Derived,
        )?;
        ctx.charge_entities(1, "admit Creo model surfaces")?;
        source_carriers.admit_surface(
            ctx,
            ir,
            Surface {
                id,
                geometry,
                source_object: Some(SourceObjectAssociation {
                    geometry_role: None,
                    format: cadmpeg_ir::codec_id!("creo"),
                    object_id: crate::identity::source_object_id_checked(format_args!(
                        "VisibGeom:{}",
                        row.id
                    ))?,
                    instance_path: Vec::new(),
                }),
            },
        )?;
    }
    Ok(count)
}

/// The curve of an edge between two placed faces of which at least one is a
/// ruled surface between spline rails.
///
/// The stored samples must lie on both faces. The first ruled face whose chart
/// holds the edge on one rail or one ruling states the curve.
pub(super) fn ruled_spline_edge_curve(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    curve_id: u32,
    faces: [u32; 2],
    geometries: [&SurfaceGeometry; 2],
) -> Result<Option<CurveGeometry>, CodecError> {
    let unresolved = unresolved_plane_chart_ids(scan);
    if faces.iter().any(|face| unresolved.contains(face)) {
        return Ok(None);
    }
    let Some(samples) = edge_samples(scan, curve_id, faces) else {
        return Ok(None);
    };
    if charts_agree(ctx, &samples, geometries)? != Some(true) {
        return Ok(None);
    }
    for (side, face) in faces.into_iter().enumerate() {
        let Some(ruled) = carrier_of(scan, face).and_then(Ruled::new) else {
            continue;
        };
        let path = samples
            .iter()
            .filter_map(|sample| sample.get(side).copied())
            .collect::<Vec<_>>();
        if let Some(curve) = ruled.edge(ctx, &path)? {
            return Ok(Some(CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(
                curve,
            ))));
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests;
