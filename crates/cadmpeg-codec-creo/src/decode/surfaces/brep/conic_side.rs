// SPDX-License-Identifier: Apache-2.0
//! Which of its two arcs a circular or elliptic edge follows.
//!
//! The carrier and both ends admit two arcs. Only a stored chart, a stored
//! sample or a bounded cylinder domain states the one the edge follows.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::geometry::{Curve, CurveGeometry, SolvedCurveGeometry, Surface};
use cadmpeg_ir::report::loss::LossNote;

use crate::container::ContainerScan;
use crate::decode::analytic::pcurves::{
    bounded_cylinder_circle_parameter_range, pcurve_backed_periodic_conic_parameter_range,
    sampled_pcurve_periodic_conic_parameter_range, ModelSurfacePositions, NativePcurveCandidates,
};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::decode::sweep::surfaces::{
    sampled_hole_circle_range, sampled_sweep_circle_range, SampledCircleRange,
};
use crate::decode::uniqueness::NumberedIdentityPositions;

/// The stored evidence that states the arc of one edge.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum SideEvidence {
    SweepSample,
    HoleSample,
    Chart,
    BoundedCylinder,
}

/// The placed surfaces and charts that can state the arc of an edge.
#[derive(Clone, Copy)]
pub(super) struct SideSources<'a> {
    pub(super) scan: &'a ContainerScan<'a>,
    pub(super) surfaces: &'a [Surface],
    pub(super) positions: &'a ModelSurfacePositions,
    pub(super) pcurves: &'a NativePcurveCandidates,
    pub(super) carriers: &'a SourceUnitCarriers,
}

impl SideSources<'_> {
    /// The increasing parameter interval of the arc from `points[0]` to
    /// `points[1]`, with the carrier oriented to match.
    pub(super) fn stated_range(
        &self,
        ctx: &DecodeContext<'_>,
        geometry: &mut CurveGeometry,
        (curve_id, faces): (u32, [u32; 2]),
        points: [[f64; 3]; 2],
        bounded_domain_refused: bool,
        losses: &mut Vec<LossNote>,
    ) -> Result<Option<([f64; 2], SideEvidence)>, CodecError> {
        let mut range = None;
        let sampled_range = sampled_sweep_circle_range(
            ctx,
            self.scan,
            geometry,
            (curve_id, faces),
            self.surfaces,
            points,
            self.carriers,
        )?;
        match sampled_range {
            SampledCircleRange::Admitted(sampled) => {
                range = Some((sampled, SideEvidence::SweepSample));
            }
            SampledCircleRange::Refused(loss) => losses.push(loss),
            SampledCircleRange::Unrelated => {
                let mut chart = pcurve_backed_periodic_conic_parameter_range(
                    ctx,
                    geometry,
                    (curve_id, faces),
                    self.pcurves,
                    (self.surfaces, self.positions),
                    points,
                    self.carriers,
                )?;
                if chart.is_none() {
                    chart = sampled_pcurve_periodic_conic_parameter_range(
                        ctx,
                        self.scan,
                        geometry,
                        curve_id,
                        self.surfaces,
                        points,
                        self.carriers,
                    )?;
                }
                range = chart.map(|chart| (chart, SideEvidence::Chart));
                match sampled_hole_circle_range(
                    ctx,
                    self.scan,
                    geometry,
                    (curve_id, faces),
                    self.surfaces,
                    points,
                    self.carriers,
                )? {
                    SampledCircleRange::Admitted(hole) => {
                        range = Some((hole, SideEvidence::HoleSample));
                    }
                    SampledCircleRange::Refused(loss) => losses.push(loss),
                    SampledCircleRange::Unrelated => {}
                }
            }
        }
        if range.is_none() && !bounded_domain_refused {
            range = bounded_cylinder_circle_parameter_range(
                ctx,
                self.scan,
                geometry,
                faces,
                self.surfaces,
                points,
                self.carriers,
            )?
            .map(|bounded| (bounded, SideEvidence::BoundedCylinder));
        }
        Ok(range)
    }
}

/// Withhold each face with a circular or elliptic boundary edge whose arc no
/// stored evidence states. A guessed arc can cross the other boundaries of the
/// face.
pub(super) fn withhold_faces_without_stated_side(
    ctx: &DecodeContext<'_>,
    sources: SideSources<'_>,
    (curves, curve_positions): (&[Curve], &NumberedIdentityPositions),
    edge_points: impl Fn(u32) -> Option<[[f64; 3]; 2]>,
    proved_curves: impl Fn(u32) -> bool,
    eligible_faces: &mut BTreeMap<u32, Vec<&crate::topology::Loop>>,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let boundary: BTreeSet<u32> = eligible_faces
        .values()
        .flatten()
        .flat_map(|lp| lp.half_edges())
        .map(|half_edge| half_edge.curve_id)
        .collect();
    let mut unstated = BTreeSet::new();
    for row in
        crate::identity::uniquely_identified_rows(&sources.scan.curves.topology_rows, |row| row.id)
    {
        if !boundary.contains(&row.id) || proved_curves(row.id) {
            continue;
        }
        let (Some(position), Some(points)) = (curve_positions.unique(row.id), edge_points(row.id))
        else {
            continue;
        };
        let mut geometry = sources.carriers.curve_geometry(&curves[position]).clone();
        if !matches!(
            geometry.solved(),
            Some(SolvedCurveGeometry::Circle(_) | SolvedCurveGeometry::Ellipse(_))
        ) {
            continue;
        }
        // The edge transfer reports a refused sample; this look does not.
        let mut unreported = Vec::new();
        if sources
            .stated_range(
                ctx,
                &mut geometry,
                (row.id, row.stored_face_ids()),
                points,
                false,
                &mut unreported,
            )?
            .is_none()
        {
            unstated.insert(row.id);
        }
    }
    withhold_faces_with_unstated_curves(eligible_faces, &unstated, losses);
    Ok(())
}

pub(super) fn withhold_faces_with_unstated_curves(
    eligible_faces: &mut BTreeMap<u32, Vec<&crate::topology::Loop>>,
    unstated: &BTreeSet<u32>,
    losses: &mut Vec<LossNote>,
) {
    eligible_faces.retain(|face, loops| {
        let curve = loops
            .iter()
            .flat_map(|lp| lp.half_edges())
            .map(|half_edge| half_edge.curve_id)
            .find(|curve| unstated.contains(curve));
        if let Some(curve) = curve {
            losses.push(
                crate::loss::CreoLossCode::RevolutionBoundaryIntervalUnresolved.note(format!(
                    "Source face {face} remains native because no stored evidence states which arc its boundary curve {curve} follows"
                )),
            );
        }
        curve.is_none()
    });
}

#[cfg(test)]
mod tests;
