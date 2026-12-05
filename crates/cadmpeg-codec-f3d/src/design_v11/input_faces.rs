// SPDX-License-Identifier: Apache-2.0
//! Face witnesses in the input state after stored base geometry.

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::refs::{EntityRef, Evaluated, Member, Position};
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks};
use cadmpeg_ir::document::Topology;
use cadmpeg_ir::geometry::{InlineSurface, SolvedSurfaceGeometry};
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::units::Tolerances;
use cadmpeg_ir::CadIr;

use crate::loss::F3dLossCode;

pub(super) fn resolve(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    scope: &super::states::Scope,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    for pair in scope.members.windows(2) {
        let [Member::Feature(base), Member::Feature(feature)] = pair else {
            continue;
        };
        let Some(bodies) = ir.design.features.iter().find_map(|found| {
            if &found.id != base {
                return None;
            }
            match &found.definition.operation {
                FeatureOperation::Stored {
                    bodies: Some(bodies),
                    origin: StoredOrigin::Base {},
                    ..
                } => Some(bodies.clone()),
                _ => None,
            }
        }) else {
            continue;
        };
        let Some(index) = ir.design.features.iter().position(|found| {
            &found.id == feature
                && matches!(&found.definition.operation, FeatureOperation::Thread(thread)
                if thread.face.at == Anchor::Input)
        }) else {
            continue;
        };
        let mut evaluations = ir.design.evaluations.iter().filter(|evaluation| {
            evaluation.scope == scope.definition
                && evaluation.of == Evaluated::State(Position::After(Member::Feature(base.clone())))
        });
        let state = match (evaluations.next(), evaluations.next()) {
            (Some(evaluation), None) => ir
                .resolved_evaluation_state(&evaluation.id, &ctx.policy().limits)
                .ok(),
            _ => None,
        };
        let FeatureOperation::Thread(thread) = &mut ir.design.features[index].definition.operation
        else {
            continue;
        };
        let Picks::Named(picks) = &mut thread.face.picks else {
            continue;
        };
        let mut updated = std::mem::take(picks).into_vec();
        for pick in &mut updated {
            if pick.resolved.is_some()
                || !matches!(pick.target, PickTarget::Native { .. })
                || pick
                    .witness
                    .as_ref()
                    .and_then(|witness| witness.surface.as_ref())
                    .is_none()
            {
                continue;
            }
            ctx.charge_entities(1, "resolve F3D input face witness")?;
            resolve_pick(
                pick,
                state.as_ref().map(|state| state.records()),
                &bodies,
                &ir.tolerances,
                feature,
                losses,
            );
        }
        *picks = Members::new(updated).map_err(CodecError::malformed)?;
    }
    Ok(())
}

fn resolve_pick(
    pick: &mut Picked,
    state: Option<&Topology>,
    bodies: &[BodyId],
    tolerances: &Tolerances,
    feature: &FeatureId,
    losses: &mut Vec<LossNote>,
) {
    let matched = state.and_then(|state| {
        let witness = pick.witness.as_ref()?.surface.as_ref()?;
        let mut faces = state.faces.iter().filter(|face| {
            let owner = state
                .shells
                .iter()
                .find(|shell| shell.id == face.shell)
                .and_then(|shell| {
                    state
                        .regions
                        .iter()
                        .find(|region| region.id == shell.region)
                });
            if !owner.is_some_and(|region| {
                bodies.contains(&region.body)
                    && state
                        .bodies
                        .iter()
                        .any(|body| body.id == region.body && body.transform.is_none())
            }) {
                return false;
            }
            state
                .surfaces
                .iter()
                .find(|surface| surface.id == face.surface)
                .and_then(|surface| surface.geometry.solved())
                .is_some_and(|surface| same_surface(witness, surface, tolerances))
        });
        match (faces.next(), faces.next()) {
            (Some(face), None) => Some(face.id.clone()),
            _ => None,
        }
    });
    if let Some(face) = matched {
        pick.resolved = Some(vec![EntityRef::Face(face)]);
    } else {
        losses.push(F3dLossCode::FeatureDesignOperandNative.note(format!(
            "feature {feature}: the input face witness does not identify exactly one face of the preceding base geometry."
        )));
    }
}

fn same_surface(
    witness: &InlineSurface,
    surface: &SolvedSurfaceGeometry,
    tolerances: &Tolerances,
) -> bool {
    let linear = tolerances.linear.get();
    let angular = tolerances.angular.get().sin();
    match (witness, surface) {
        (InlineSurface::Cylinder(left), SolvedSurfaceGeometry::Cylinder(right)) => {
            let axis = Vector3::from(*left.frame().axis());
            axis.cross(Vector3::from(*right.frame().axis())).norm() <= angular
                && Point3::from(right.origin())
                    .vector_from(Point3::from(left.origin()))
                    .cross(axis)
                    .norm()
                    <= linear
                && (left.radius().get() - right.radius().get()).abs() <= linear
        }
        (InlineSurface::Plane(left), SolvedSurfaceGeometry::Plane(right)) => {
            let normal = Vector3::from(*left.frame().axis());
            normal.cross(Vector3::from(*right.frame().axis())).norm() <= angular
                && Point3::from(right.origin())
                    .vector_from(Point3::from(left.origin()))
                    .dot(normal)
                    .abs()
                    <= linear
        }
        _ => false,
    }
}

#[cfg(test)]
mod tests;
