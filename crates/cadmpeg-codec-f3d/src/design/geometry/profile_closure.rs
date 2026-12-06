// SPDX-License-Identifier: Apache-2.0

use super::{
    collinear_line_segments, curve_arrangement_faces, endpoint_sketch_profiles,
    point_boundary_segment_distance, point_distance, profile_use_segment, sketch_entity_endpoints,
    ClosedSketchProfiles, ProfileBoundarySegment, ProfileGeometryWork,
};
use crate::design::profiles::SketchProfileRegion;
use crate::design::sketches::SketchGeometry;
use crate::design::sketches::{Sketch, SketchEntity, SketchFrame};
use crate::loss::F3dLossCode;
use cadmpeg_core::convert::truncate_f64_to_i64;
use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::math::Vector3;
use std::collections::HashSet;

pub(super) fn close(
    ctx: &DecodeContext<'_>,
    id: &SketchId,
    entities: &[SketchEntity],
    tolerance: f64,
) -> Result<ClosedSketchProfiles, CodecError> {
    let mut result = endpoint_sketch_profiles(ctx, id, entities, tolerance)?;
    if !tolerance.is_finite() || tolerance <= 0.0 {
        return Ok(result);
    }
    let work = ProfileGeometryWork::new();
    let curves = entities
        .iter()
        .filter(|entity| &entity.sketch == id)
        .filter(|entity| {
            matches!(
                entity.geometry,
                SketchGeometry::Curve(
                    PlanarCurve::Line { .. } | PlanarCurve::Arc { .. } | PlanarCurve::Circle { .. }
                )
            )
        })
        .cloned()
        .collect::<Vec<_>>();
    if !curves
        .len()
        .checked_mul(curves.len())
        .and_then(|count| count.checked_mul(16))
        .is_some_and(|n| work.arrangement.charge_by(n))
    {
        capped(&mut result, false);
        return Ok(result);
    }
    let mut snapped = false;
    let mut mixed_construction = false;
    let mut endpoints = Vec::new();
    for entity in &curves {
        if let Some(ends) = sketch_entity_endpoints(entity, ctx)? {
            for point in ends {
                if truncate_f64_to_i64((point.u / tolerance).floor()).is_none()
                    || truncate_f64_to_i64((point.v / tolerance).floor()).is_none()
                {
                    capped(&mut result, false);
                    return Ok(result);
                }
                if !entity.construction {
                    endpoints.push((entity.id(), point));
                }
            }
        }
    }
    for (index, (id, point)) in endpoints.iter().enumerate() {
        for (other, candidate) in endpoints.iter().skip(index + 1) {
            let distance = point_distance(*point, *candidate);
            snapped |= id != other && distance > 0.0 && distance <= tolerance;
        }
    }
    for (owner, point) in &endpoints {
        for other in curves
            .iter()
            .filter(|other| !other.construction && other.id() != *owner)
        {
            if let Some(segment) = analytic_segment(other) {
                let distance = point_boundary_segment_distance(*point, &segment);
                snapped |= distance > 0.0 && distance <= tolerance;
            }
        }
    }
    for (index, left) in curves.iter().enumerate() {
        for right in curves.iter().skip(index + 1) {
            if left.construction == right.construction {
                continue;
            }
            if let (Some(left), Some(right)) = (analytic_segment(left), analytic_segment(right)) {
                mixed_construction |= collinear_line_segments(&left, &right, tolerance)
                    .is_some_and(|overlap| overlap > tolerance);
                if let (
                    ProfileBoundarySegment::Arc {
                        center: a,
                        radius: r,
                        ..
                    },
                    ProfileBoundarySegment::Arc {
                        center: b,
                        radius: s,
                        ..
                    },
                ) = (left, right)
                {
                    mixed_construction |=
                        point_distance(a, b) <= tolerance && (r.get() - s.get()).abs() <= tolerance;
                }
            }
        }
    }
    let Some(frame) = SketchFrame::new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
    ) else {
        return Ok(result);
    };
    let sketch = Sketch {
        profile_tolerance: None,
        id: id.clone(),
        name: None,
        visible: None,
        frame,
        profiles: Vec::new(),
        regions: Vec::new(),
        native_ref: None,
    };
    let faces = curve_arrangement_faces(&sketch, &curves, tolerance, &work, ctx, true)?;
    let Some(faces) = faces else {
        if work.arrangement_skipped.get() || work.densification_skipped.get() {
            capped(&mut result, work.densification_skipped.get());
        }
        return Ok(result);
    };
    let mut used = result
        .profiles
        .iter()
        .flatten()
        .map(|usage| usage.entity.clone())
        .collect::<HashSet<_>>();
    for face in faces {
        for ring in std::iter::once(&face.ring).chain(face.holes.iter().flatten()) {
            for fragment in &ring.fragments {
                used.insert(fragment.curve.entity.clone());
                used.extend(fragment.coincident.iter().map(|usage| usage.entity.clone()));
            }
        }
        if let Some(holes) = face.holes {
            if let Ok(region) = SketchProfileRegion::trimmed(
                face.ring.boundary,
                holes.into_iter().map(|ring| ring.boundary).collect(),
            ) {
                result.regions.push(region);
            }
        }
    }
    result.unprofiled.retain(|(id, _)| !used.contains(id));
    for entity in curves
        .iter()
        .filter(|entity| !entity.construction && !used.contains(entity.id()))
    {
        if !result.unprofiled.iter().any(|(id, _)| id == entity.id()) {
            let id = entity.id().clone();
            let note = F3dLossCode::SketchCurveUnprofiled.note(format!(
                "sketch entity {id}: curve is not part of any closed profile loop"
            ));
            result.unprofiled.push((id, note));
        }
    }
    if snapped {
        result
            .losses
            .push(F3dLossCode::SketchProfileToleranceAssumed.note(
                "Distinct curve endpoints within the linear tolerance are one arrangement vertex.",
            ));
    }
    if mixed_construction {
        result.losses.push(F3dLossCode::SketchProfileConstructionAssumed.note(
            "Coincident carriers with different construction flags use the non-construction spans as profile boundaries.",
        ));
    }
    Ok(result)
}

fn analytic_segment(entity: &SketchEntity) -> Option<ProfileBoundarySegment> {
    if let SketchGeometry::Curve(PlanarCurve::Circle { center, radius }) = entity.geometry {
        Some(ProfileBoundarySegment::Arc {
            center: center.get(),
            radius,
            start_angle: 0.0,
            end_angle: std::f64::consts::TAU,
        })
    } else {
        profile_use_segment(entity, false)
    }
}

fn capped(result: &mut ClosedSketchProfiles, densification: bool) {
    let code = if densification {
        F3dLossCode::FeatureProfileDensificationCapped
    } else {
        F3dLossCode::FeatureProfileArrangementCapped
    };
    result.losses.push(code.note("Sketch profile arrangement reached a resource limit; whole-curve profile loops are retained."));
}

#[cfg(test)]
mod tests;
