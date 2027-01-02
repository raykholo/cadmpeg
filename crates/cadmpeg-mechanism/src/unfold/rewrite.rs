// SPDX-License-Identifier: Apache-2.0
//! Path rewriting, feature remapping, and stated model-record cloning for
//! repeated-subassembly unfolding.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::appearance::AppearanceTarget;
use cadmpeg_ir::attributes::AttributeTarget;
use cadmpeg_ir::design::configuration::Overrides;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ops::shared::{
    AxisLimits, Bounds, CamFollower, Coupling, JointKind, JointOffset, PathPosition, WidthMode,
};
use cadmpeg_ir::design::parameter::ParameterValue;
use cadmpeg_ir::design::selection::{
    Anchor, MemberOrder, Members, OccurrencePath, PickContext, PickDomain, PickTarget, Picked,
    Picks, Selection, StepRef,
};
use cadmpeg_ir::design::walk::{VisitMut, WalkMut};
use cadmpeg_ir::ids::{ArticulationId, ColliderId, OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::physics::solver::{SolverTarget, SolverValue};
use cadmpeg_ir::physics::PhysicsTarget;
use cadmpeg_ir::presentation::PresentationItem;
use cadmpeg_ir::products::{MemberAction, RepresentationContent};
use cadmpeg_ir::references::InstanceTarget;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Fraction, Length, NonNegativeLength, PositiveLength};
use cadmpeg_ir::CadIr;

use crate::MechanismError;

use super::analysis::ActivePlacement;
use super::IdMinter;

/// Context passed when cloning stated model records for one unfolded copy.
pub(super) struct CloneModelArgs<'a> {
    pub(super) sub_id: &'a ProductDefinitionId,
    pub(super) new_def_id: &'a ProductDefinitionId,
    pub(super) child_occ_set: &'a BTreeSet<OccurrenceId>,
    pub(super) child_map: &'a BTreeMap<OccurrenceId, OccurrenceId>,
    pub(super) feature_map: &'a BTreeMap<FeatureId, FeatureId>,
    pub(super) copy_seq: u64,
}

/// Rewrites step 0 of `path` using `child_map`.
pub(super) fn rewrite_path_first(
    path: &mut OccurrencePath,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) -> bool {
    let Some(first) = path.0.first_mut() else {
        return false;
    };
    if let StepRef::Occurrence(ref mut id) = first.occurrence {
        if let Some(mapped) = child_map.get(id) {
            *id = mapped.clone();
            return true;
        }
    }
    false
}

/// Rewrites the step immediately following `placement_occ` in `path` using
/// `child_map`.
pub(super) fn rewrite_path_after(
    path: &mut OccurrencePath,
    placement_occ: &OccurrenceId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) -> bool {
    let mut changed = false;
    for idx in 0..path.0.len() {
        if path.0[idx].occurrence.occurrence_id() == Some(placement_occ) {
            let Some(next_idx) = idx.checked_add(1) else {
                continue;
            };
            if let Some(next_step) = path.0.get_mut(next_idx) {
                if let StepRef::Occurrence(ref mut child_id) = next_step.occurrence {
                    if let Some(mapped) = child_map.get(child_id) {
                        *child_id = mapped.clone();
                        changed = true;
                    }
                }
            }
        }
    }
    changed
}

/// Context passed when rewriting a cloned feature for one unfolded copy.
pub(super) struct RewriteFeatureArgs<'a> {
    pub(super) sub_id: &'a ProductDefinitionId,
    pub(super) new_def_id: &'a ProductDefinitionId,
    pub(super) child_map: &'a BTreeMap<OccurrenceId, OccurrenceId>,
    pub(super) feature_map: &'a BTreeMap<FeatureId, FeatureId>,
    pub(super) cross_scope: bool,
}

/// Rewrites every selection inside a cloned `Joint` or `RigidGroup` feature:
/// remaps child occurrence steps, remaps coupled feature ids, switches
/// timeline-bound anchors to `Anchor::Current`, and resolves cross-scope
/// parameter bindings when cloning into a separate scope.
pub(super) fn rewrite_cloned_feature(
    ctx: &DecodeContext<'_>,
    ir: &CadIr,
    feature: &mut Feature,
    args: &RewriteFeatureArgs<'_>,
) -> Result<(), CodecError> {
    struct ClonedSelectionRewriter<'a> {
        sub_id: &'a ProductDefinitionId,
        new_def_id: &'a ProductDefinitionId,
        child_map: &'a BTreeMap<OccurrenceId, OccurrenceId>,
        feature_map: &'a BTreeMap<FeatureId, FeatureId>,
    }

    impl ClonedSelectionRewriter<'_> {
        fn rewrite_pick(&self, pick: &mut Picked) {
            match &mut pick.context {
                Some(PickContext::Occurrence(path)) => {
                    rewrite_path_first(path, self.child_map);
                }
                Some(PickContext::InContext {
                    assembly,
                    own,
                    target,
                }) => {
                    if assembly.definition == *self.sub_id {
                        assembly.definition = self.new_def_id.clone();
                        if let Some(path) = own {
                            rewrite_path_first(path, self.child_map);
                        }
                        if let Some(path) = target {
                            rewrite_path_first(path, self.child_map);
                        }
                    }
                }
                Some(PickContext::Definition(def_ref)) if def_ref.definition == *self.sub_id => {
                    def_ref.definition = self.new_def_id.clone();
                }
                Some(PickContext::Definition(_)) | None => {}
            }
            if let PickTarget::Feature(ref mut fid) = pick.target {
                if let Some(mapped) = self.feature_map.get(fid) {
                    *fid = mapped.clone();
                }
            }
            if let Some(PickDomain::Limits { start, end }) = &mut pick.domain {
                if let Some(start) = start {
                    self.rewrite_pick(start);
                }
                if let Some(end) = end {
                    self.rewrite_pick(end);
                }
            }
        }
    }

    impl VisitMut for ClonedSelectionRewriter<'_> {
        fn selection<O: MemberOrder>(
            &mut self,
            selection: &mut Selection<O>,
        ) -> Result<(), CodecError> {
            if matches!(selection.at, Anchor::Input | Anchor::Pinned(_)) {
                selection.at = Anchor::Current;
            }
            rewrite_selection_picks(selection, &|pick| self.rewrite_pick(pick));
            Ok(())
        }
    }

    let mut visitor = ClonedSelectionRewriter {
        sub_id: args.sub_id,
        new_def_id: args.new_def_id,
        child_map: args.child_map,
        feature_map: args.feature_map,
    };
    feature.definition.walk_mut(ctx, &mut visitor)?;

    if let FeatureOperation::RigidGroup(group) = &mut feature.definition.operation {
        group.members = std::mem::take(&mut group.members)
            .into_iter()
            .map(|mut path| {
                rewrite_path_first(&mut path, args.child_map);
                path
            })
            .collect();
    }

    if args.cross_scope {
        resolve_cross_scope_dimensions(ir, feature);
    }
    Ok(())
}

/// Resolves parameter-bound dimensions on a cloned joint feature to literal
/// values when cloning into a separate `DesignScope` (Case II), avoiding
/// cross-scope parameter binding errors.
fn resolve_cross_scope_dimensions(ir: &CadIr, feature: &mut Feature) {
    if let Some(dim) = &mut feature.suppressed {
        resolve_bool_dim(ir, dim);
    }
    let FeatureOperation::Joint(joint) = &mut feature.definition.operation else {
        return;
    };
    match &mut joint.kind {
        JointKind::Motion { offset, limits, .. } => {
            resolve_offset_dims(ir, offset);
            for limit in limits {
                match limit {
                    AxisLimits::Rotation { limits, rest, .. } => {
                        if let Some(bounds) = limits {
                            resolve_angle_bounds(ir, bounds);
                        }
                        if let Some(r) = rest {
                            resolve_angle_dim(ir, r);
                        }
                    }
                    AxisLimits::Translation { limits, rest, .. } => {
                        if let Some(bounds) = limits {
                            resolve_length_bounds(ir, bounds);
                        }
                        if let Some(r) = rest {
                            resolve_length_dim(ir, r);
                        }
                    }
                }
            }
        }
        JointKind::Distance {
            distance, limits, ..
        } => {
            if let Some(d) = distance {
                resolve_length_dim(ir, d);
            }
            if let Some(bounds) = limits {
                resolve_length_bounds(ir, bounds);
            }
        }
        JointKind::Angle { angle, limits, .. } => {
            if let Some(a) = angle {
                resolve_angle_dim(ir, a);
            }
            if let Some(bounds) = limits {
                resolve_angle_bounds(ir, bounds);
            }
        }
        JointKind::Width {
            mode: Some(WidthMode::Gap {
                distance: Some(d), ..
            }),
            ..
        } => resolve_nonneg_length_dim(ir, d),
        JointKind::Slot {
            lock_rotation: Some(b),
            ..
        } => resolve_bool_dim(ir, b),
        JointKind::Path { position, .. } => match position {
            Some(PathPosition::Distance {
                distance, from_end, ..
            }) => {
                if let Some(d) = distance {
                    resolve_nonneg_length_dim(ir, d);
                }
                if let Some(b) = from_end {
                    resolve_bool_dim(ir, b);
                }
            }
            Some(PathPosition::Percent {
                fraction, from_end, ..
            }) => {
                if let Some(f) = fraction {
                    resolve_fraction_dim(ir, f);
                }
                if let Some(b) = from_end {
                    resolve_bool_dim(ir, b);
                }
            }
            _ => {}
        },
        JointKind::Coupling { coupling, .. } => match coupling {
            Coupling::Gear { ratio, radii } | Coupling::Belt { ratio, radii } => {
                if let Some(r) = ratio {
                    resolve_real_dim(ir, r);
                }
                for radius in radii.iter_mut().flatten() {
                    resolve_length_dim(ir, radius);
                }
            }
            Coupling::RackPinion {
                ratio,
                pitch_radius,
            } => {
                if let Some(r) = ratio {
                    resolve_real_dim(ir, r);
                }
                if let Some(pr) = pitch_radius {
                    resolve_length_dim(ir, pr);
                }
            }
            Coupling::Screw { pitch } => {
                if let Some(p) = pitch {
                    resolve_length_dim(ir, p);
                }
            }
            Coupling::Cam(cam) => {
                if let CamFollower::Roller { radius: Some(r) } = &mut cam.follower {
                    resolve_pos_length_dim(ir, r);
                }
            }
            Coupling::Linear { .. } | Coupling::Native(_) => {}
        },
        _ => {}
    }
}

fn resolve_offset_dims(ir: &CadIr, offset: &mut JointOffset) {
    for dim in [&mut offset.x, &mut offset.y, &mut offset.z]
        .into_iter()
        .flatten()
    {
        resolve_length_dim(ir, dim);
    }
    if let Some(angle) = &mut offset.angle {
        resolve_angle_dim(ir, angle);
    }
}

fn resolve_length_bounds(ir: &CadIr, bounds: &mut Bounds<Length>) {
    if let Some(min) = &mut bounds.min {
        resolve_length_dim(ir, min);
    }
    if let Some(max) = &mut bounds.max {
        resolve_length_dim(ir, max);
    }
}

fn resolve_angle_bounds(ir: &CadIr, bounds: &mut Bounds<Angle>) {
    if let Some(min) = &mut bounds.min {
        resolve_angle_dim(ir, min);
    }
    if let Some(max) = &mut bounds.max {
        resolve_angle_dim(ir, max);
    }
}

fn resolve_length_dim(ir: &CadIr, dim: &mut Dimension<Length>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_nonneg_length_dim(ir: &CadIr, dim: &mut Dimension<NonNegativeLength>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_pos_length_dim(ir: &CadIr, dim: &mut Dimension<PositiveLength>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_angle_dim(ir: &CadIr, dim: &mut Dimension<Angle>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_real_dim(ir: &CadIr, dim: &mut Dimension<FiniteReal>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_fraction_dim(ir: &CadIr, dim: &mut Dimension<Fraction>) {
    if let Ok(Some(val)) = ir.dimension_value(dim) {
        *dim = Dimension::Literal(val);
    }
}

fn resolve_bool_dim(ir: &CadIr, dim: &mut Dimension<bool>) {
    let (param_id, negated) = match dim {
        Dimension::Literal(_) => return,
        Dimension::Parameter(id) => (id, false),
        Dimension::Negated(id) => (id, true),
    };
    if let Some(ParameterValue::Boolean(val)) = ir
        .design
        .parameters
        .iter()
        .find(|p| p.id == *param_id)
        .and_then(|p| p.value.as_ref())
    {
        *dim = Dimension::Literal(if negated { !*val } else { *val });
    }
}

/// Applies `rewrite` to every `Picked` inside `selection`, preserving
/// canonical member ordering for unordered selections.
fn rewrite_selection_picks<O: MemberOrder>(
    selection: &mut Selection<O>,
    rewrite: &dyn Fn(&mut Picked),
) {
    let remap_members = |members: &mut Members<Picked, O>| {
        let mut items = std::mem::take(members).into_vec();
        for pick in &mut items {
            rewrite(pick);
        }
        if let Ok(rebuilt) = Members::new(items) {
            *members = rebuilt;
        }
    };
    match &mut selection.picks {
        Picks::Named(members) => remap_members(members),
        Picks::Rule {
            terms,
            excluded,
            resolved,
        } => {
            for term in terms.iter_mut().chain(excluded.iter_mut()) {
                remap_members(&mut term.seeds);
            }
            if let Some(resolved) = resolved {
                remap_members(resolved);
            }
        }
        Picks::Unread => {}
    }
}

/// Rewrites every outer path in `ir` that passes through
/// `[..., placement_occ, child_occ, ...]` so `child_occ` points to its cloned
/// copy for `placement_occ`.
pub(super) fn rewrite_outer_paths(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    placement_occ: &OccurrenceId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) -> Result<(), CodecError> {
    struct OuterSelectionRewriter<'a> {
        placement_occ: &'a OccurrenceId,
        child_map: &'a BTreeMap<OccurrenceId, OccurrenceId>,
    }

    impl OuterSelectionRewriter<'_> {
        fn rewrite_pick(&self, pick: &mut Picked) {
            match &mut pick.context {
                Some(PickContext::Occurrence(path)) => {
                    rewrite_path_after(path, self.placement_occ, self.child_map);
                }
                Some(PickContext::InContext { own, target, .. }) => {
                    if let Some(path) = own {
                        rewrite_path_after(path, self.placement_occ, self.child_map);
                    }
                    if let Some(path) = target {
                        rewrite_path_after(path, self.placement_occ, self.child_map);
                    }
                }
                Some(PickContext::Definition(_)) | None => {}
            }
            if let Some(PickDomain::Limits { start, end }) = &mut pick.domain {
                if let Some(start) = start {
                    self.rewrite_pick(start);
                }
                if let Some(end) = end {
                    self.rewrite_pick(end);
                }
            }
        }
    }

    impl VisitMut for OuterSelectionRewriter<'_> {
        fn selection<O: MemberOrder>(
            &mut self,
            selection: &mut Selection<O>,
        ) -> Result<(), CodecError> {
            rewrite_selection_picks(selection, &|pick| self.rewrite_pick(pick));
            Ok(())
        }
    }

    let mut visitor = OuterSelectionRewriter {
        placement_occ,
        child_map,
    };

    for feature in &mut ir.design.features {
        feature.definition.walk_mut(ctx, &mut visitor)?;
        if let FeatureOperation::RigidGroup(group) = &mut feature.definition.operation {
            group.members = std::mem::take(&mut group.members)
                .into_iter()
                .map(|mut path| {
                    rewrite_path_after(&mut path, placement_occ, child_map);
                    path
                })
                .collect();
        }
    }

    for scope in &mut ir.design.scopes {
        for current in &mut scope.current {
            current.poses = std::mem::take(&mut current.poses)
                .into_iter()
                .map(|(mut path, pose)| {
                    rewrite_path_after(&mut path, placement_occ, child_map);
                    (path, pose)
                })
                .collect();
        }
    }

    for config in &mut ir.design.configurations {
        rewrite_overrides_outer(
            ctx,
            &mut config.overrides,
            placement_occ,
            child_map,
            &mut visitor,
        )?;
        for mat in &mut config.materials {
            if let Some(target) = &mut mat.target {
                target.walk_mut(ctx, &mut visitor)?;
            }
        }
    }
    for arr in &mut ir.design.arrangements {
        rewrite_overrides_outer(
            ctx,
            &mut arr.overrides,
            placement_occ,
            child_map,
            &mut visitor,
        )?;
        for appearance in &mut arr.appearances {
            rewrite_path_after(&mut appearance.path, placement_occ, child_map);
        }
        for mv in &mut arr.moves {
            for path in &mut mv.occurrences {
                rewrite_path_after(path, placement_occ, child_map);
            }
        }
        for nested in &mut arr.nested {
            rewrite_path_after(&mut nested.path, placement_occ, child_map);
        }
    }

    for eval in &mut ir.design.evaluations {
        if let Some(content) = &mut eval.content {
            content.delta.poses = std::mem::take(&mut content.delta.poses)
                .into_iter()
                .map(|(mut path, pose)| {
                    rewrite_path_after(&mut path, placement_occ, child_map);
                    (path, pose)
                })
                .collect();
            content.delta.instance_bodies = std::mem::take(&mut content.delta.instance_bodies)
                .into_iter()
                .map(|(mut path, bodies)| {
                    rewrite_path_after(&mut path, placement_occ, child_map);
                    (path, bodies)
                })
                .collect();
        }
    }

    for pub_rec in &mut ir.design.publications {
        if let Some(target) = &mut pub_rec.target {
            visitor.rewrite_pick(target);
        }
    }
    for trace in &mut ir.design.motion_traces {
        rewrite_path_after(&mut trace.path, placement_occ, child_map);
    }
    for route in &mut ir.design.cable_routes {
        for anchor in &mut route.anchors {
            rewrite_path_after(&mut anchor.path, placement_occ, child_map);
        }
    }

    for def in &mut ir.model.product_definitions {
        for entry in &mut def.instance_bodies {
            rewrite_path_after(&mut entry.occurrence, placement_occ, child_map);
        }
        if let Some(reps) = &mut def.representations {
            for rep in reps {
                if let Some(RepresentationContent::Members(rule)) = &mut rep.content {
                    for member in &mut rule.members {
                        rewrite_path_after(&mut member.path, placement_occ, child_map);
                        if let MemberAction::ReplaceBy(replacing) = &mut member.action {
                            for path in replacing {
                                rewrite_path_after(path, placement_occ, child_map);
                            }
                        }
                    }
                }
            }
        }
    }
    for occ in &mut ir.model.occurrences {
        if occ.id == *placement_occ {
            continue;
        }
        for nested in &mut occ.overrides {
            rewrite_path_after(&mut nested.path, placement_occ, child_map);
        }
    }

    for rec in &mut ir.model.mass_properties {
        rewrite_physics_target_outer(&mut rec.target, placement_occ, child_map);
    }
    for rec in &mut ir.model.rigid_bodies {
        rewrite_physics_target_outer(&mut rec.target, placement_occ, child_map);
    }
    for rec in &mut ir.model.colliders {
        rewrite_physics_target_outer(&mut rec.target, placement_occ, child_map);
    }
    for rec in &mut ir.model.articulations {
        rewrite_physics_target_outer(&mut rec.root, placement_occ, child_map);
    }
    for rec in &mut ir.model.solver_settings {
        rewrite_solver_target_outer(&mut rec.target, placement_occ, child_map);
        for val in rec.values.values_mut() {
            if let SolverValue::Targets { targets } = val {
                for target in targets {
                    rewrite_solver_target_outer(target, placement_occ, child_map);
                }
            }
        }
    }
    for rec in &mut ir.model.appearance_bindings {
        if let Some(path) = &mut rec.target.path {
            rewrite_path_after(path, placement_occ, child_map);
            if path.last_occurrence_id() == Some(placement_occ) {
                if let AppearanceTarget::Occurrence(ref mut occ) = rec.target.entity {
                    if let Some(mapped) = child_map.get(occ) {
                        *occ = mapped.clone();
                    }
                }
            }
        }
    }
    for rec in &mut ir.model.attributes {
        if let Some(path) = &mut rec.target.path {
            rewrite_path_after(path, placement_occ, child_map);
            if path.last_occurrence_id() == Some(placement_occ) {
                if let AttributeTarget::Occurrence(ref mut occ) = rec.target.entity {
                    if let Some(mapped) = child_map.get(occ) {
                        *occ = mapped.clone();
                    }
                }
            }
        }
    }
    for layer in &mut ir.model.presentation_layers {
        layer.items = std::mem::take(&mut layer.items)
            .into_iter()
            .map(|mut item| {
                if let Some(path) = &mut item.path {
                    rewrite_path_after(path, placement_occ, child_map);
                    if path.last_occurrence_id() == Some(placement_occ) {
                        if let PresentationItem::Occurrence { ref mut occurrence } = item.entity {
                            if let Some(mapped) = child_map.get(occurrence) {
                                *occurrence = mapped.clone();
                            }
                        }
                    }
                }
                item
            })
            .collect();
    }

    Ok(())
}

fn rewrite_overrides_outer(
    ctx: &DecodeContext<'_>,
    overrides: &mut Overrides,
    placement_occ: &OccurrenceId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
    visitor: &mut impl VisitMut,
) -> Result<(), CodecError> {
    for state in overrides.features.values_mut() {
        if let Some(def) = &mut state.definition {
            def.walk_mut(ctx, visitor)?;
            if let FeatureOperation::RigidGroup(group) = &mut def.operation {
                group.members = std::mem::take(&mut group.members)
                    .into_iter()
                    .map(|mut path| {
                        rewrite_path_after(&mut path, placement_occ, child_map);
                        path
                    })
                    .collect();
            }
        }
    }
    for (occ_id, entry) in &mut overrides.occurrences {
        if occ_id == placement_occ {
            continue;
        }
        for nested in &mut entry.nested {
            rewrite_path_after(&mut nested.path, placement_occ, child_map);
        }
    }
    Ok(())
}

fn rewrite_physics_target_outer(
    target: &mut InstanceTarget<PhysicsTarget>,
    placement_occ: &OccurrenceId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) {
    if let Some(path) = &mut target.path {
        rewrite_path_after(path, placement_occ, child_map);
        if path.last_occurrence_id() == Some(placement_occ) {
            if let PhysicsTarget::Occurrence { ref mut occurrence } = target.entity {
                if let Some(mapped) = child_map.get(occurrence) {
                    *occurrence = mapped.clone();
                }
            }
        }
    }
}

fn rewrite_solver_target_outer(
    target: &mut InstanceTarget<SolverTarget>,
    placement_occ: &OccurrenceId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) {
    if let Some(path) = &mut target.path {
        rewrite_path_after(path, placement_occ, child_map);
        if path.last_occurrence_id() == Some(placement_occ) {
            if let SolverTarget::Occurrence { ref mut occurrence } = target.entity {
                if let Some(mapped) = child_map.get(occurrence) {
                    *occurrence = mapped.clone();
                }
            }
        }
    }
}

/// Copies configuration and arrangement `OccurrenceOverride` entries for cloned
/// child occurrences within the same scope.
pub(super) fn mirror_occurrence_overrides(
    ir: &mut CadIr,
    scope_id: &ProductDefinitionId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) {
    for config in &mut ir.design.configurations {
        if config.scope != *scope_id {
            continue;
        }
        let cloned: Vec<_> = child_map
            .iter()
            .filter_map(|(orig, new_id)| {
                Some((
                    new_id.clone(),
                    config.overrides.occurrences.get(orig)?.clone(),
                ))
            })
            .collect();
        config.overrides.occurrences.extend(cloned);
    }
    for arr in &mut ir.design.arrangements {
        if arr.scope != *scope_id {
            continue;
        }
        let cloned: Vec<_> = child_map
            .iter()
            .filter_map(|(orig, new_id)| {
                Some((new_id.clone(), arr.overrides.occurrences.get(orig)?.clone()))
            })
            .collect();
        arr.overrides.occurrences.extend(cloned);
    }
}

/// Mirrors current pose entries under the first placement's chain onto the
/// cloned placement's chain inside `scope_id`.
pub(super) fn mirror_current_poses(
    ir: &mut CadIr,
    scope_id: &ProductDefinitionId,
    first_placement: &ActivePlacement,
    clone_placement: &ActivePlacement,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
) {
    let Some(first_occ) = first_placement.chain.last() else {
        return;
    };
    let Some(clone_occ) = clone_placement.chain.last() else {
        return;
    };
    let Some(scope) = ir
        .design
        .scopes
        .iter_mut()
        .find(|s| s.definition == *scope_id)
    else {
        return;
    };
    for current in &mut scope.current {
        let mut additions = Vec::new();
        for (path, pose) in &current.poses {
            let Some(pos) = path
                .0
                .iter()
                .position(|step| step.occurrence.occurrence_id() == Some(first_occ))
            else {
                continue;
            };
            let Some(next_idx) = pos.checked_add(1) else {
                continue;
            };
            let Some(child_id) = path
                .0
                .get(next_idx)
                .and_then(|step| step.occurrence.occurrence_id())
            else {
                continue;
            };
            let Some(new_child) = child_map.get(child_id) else {
                continue;
            };
            let mut new_path = path.clone();
            new_path.0[pos].occurrence = StepRef::Occurrence(clone_occ.clone());
            new_path.0[next_idx].occurrence = StepRef::Occurrence(new_child.clone());
            if !current.poses.contains_key(&new_path) {
                additions.push((new_path, *pose));
            }
        }
        current.poses.extend(additions);
    }
}

/// Clones stated `MassProperties`, `RigidBody`, `Collider`, `Articulation`,
/// `SolverSettings`, `AppearanceBinding`, and `PresentationLayer` items
/// targeting `sub_id` or its direct child occurrences onto `new_def_id` and
/// `child_map`.
pub(super) fn clone_model_records(
    ir: &mut CadIr,
    args: &CloneModelArgs<'_>,
    mint: &mut IdMinter,
) -> Result<(), MechanismError> {
    let remap_path_if_child = |path: &Option<OccurrencePath>| -> Option<Option<OccurrencePath>> {
        let Some(p) = path else {
            return Some(None);
        };
        let first = p.0.first()?.occurrence.occurrence_id()?;
        if !args.child_occ_set.contains(first) {
            return None;
        }
        let mut cloned = p.clone();
        rewrite_path_first(&mut cloned, args.child_map);
        Some(Some(cloned))
    };

    let remap_physics =
        |target: &InstanceTarget<PhysicsTarget>| -> Option<InstanceTarget<PhysicsTarget>> {
            if let Some(path) = &target.path {
                let first = path.0.first()?.occurrence.occurrence_id()?;
                if !args.child_occ_set.contains(first) {
                    return None;
                }
                let mut cloned_path = path.clone();
                rewrite_path_first(&mut cloned_path, args.child_map);
                return Some(InstanceTarget {
                    entity: target.entity.clone(),
                    path: Some(cloned_path),
                    state: target.state.clone(),
                });
            }
            let entity = match &target.entity {
                PhysicsTarget::Definition { definition } if definition == args.sub_id => {
                    PhysicsTarget::Definition {
                        definition: args.new_def_id.clone(),
                    }
                }
                PhysicsTarget::Occurrence { occurrence }
                    if args.child_occ_set.contains(occurrence) =>
                {
                    PhysicsTarget::Occurrence {
                        occurrence: args.child_map.get(occurrence)?.clone(),
                    }
                }
                _ => return None,
            };
            Some(InstanceTarget {
                entity,
                path: None,
                state: target.state.clone(),
            })
        };

    // MassProperties
    let mut new_masses = Vec::new();
    for (idx, rec) in ir.model.mass_properties.iter().enumerate() {
        if let Some(target) = remap_physics(&rec.target) {
            let mut cloned = rec.clone();
            cloned.id = mint.mass_properties(args.copy_seq, idx)?;
            cloned.target = target;
            new_masses.push(cloned);
        }
    }
    ir.model.mass_properties.extend(new_masses);

    // RigidBody
    let mut new_bodies = Vec::new();
    for (idx, rec) in ir.model.rigid_bodies.iter().enumerate() {
        if let Some(target) = remap_physics(&rec.target) {
            let mut cloned = rec.clone();
            cloned.id = mint.rigid_body(args.copy_seq, idx)?;
            cloned.target = target;
            new_bodies.push(cloned);
        }
    }
    ir.model.rigid_bodies.extend(new_bodies);

    // Collider
    let mut collider_map: BTreeMap<ColliderId, ColliderId> = BTreeMap::new();
    let mut new_colliders = Vec::new();
    for (idx, rec) in ir.model.colliders.iter().enumerate() {
        if let Some(target) = remap_physics(&rec.target) {
            let new_id = mint.collider(args.copy_seq, idx)?;
            collider_map.insert(rec.id.clone(), new_id.clone());
            let mut cloned = rec.clone();
            cloned.id = new_id;
            cloned.target = target;
            new_colliders.push(cloned);
        }
    }
    ir.model.colliders.extend(new_colliders);

    // Articulation
    let mut articulation_map: BTreeMap<ArticulationId, ArticulationId> = BTreeMap::new();
    let mut new_articulations = Vec::new();
    for (idx, rec) in ir.model.articulations.iter().enumerate() {
        if let Some(root) = remap_physics(&rec.root) {
            let new_id = mint.articulation(args.copy_seq, idx)?;
            articulation_map.insert(rec.id.clone(), new_id.clone());
            let mut cloned = rec.clone();
            cloned.id = new_id;
            cloned.root = root;
            if let Some(joint) = &mut cloned.joint {
                if let Some(mapped) = args.feature_map.get(joint) {
                    *joint = mapped.clone();
                }
            }
            new_articulations.push(cloned);
        }
    }
    ir.model.articulations.extend(new_articulations);

    // SolverSettings
    let remap_solver_target =
        |target: &InstanceTarget<SolverTarget>| -> Option<InstanceTarget<SolverTarget>> {
            if let Some(path) = &target.path {
                let first = path.0.first()?.occurrence.occurrence_id()?;
                if !args.child_occ_set.contains(first) {
                    return None;
                }
                let mut cloned_path = path.clone();
                rewrite_path_first(&mut cloned_path, args.child_map);
                return Some(InstanceTarget {
                    entity: target.entity.clone(),
                    path: Some(cloned_path),
                    state: target.state.clone(),
                });
            }
            let entity = match &target.entity {
                SolverTarget::Definition { definition } if definition == args.sub_id => {
                    SolverTarget::Definition {
                        definition: args.new_def_id.clone(),
                    }
                }
                SolverTarget::Occurrence { occurrence }
                    if args.child_occ_set.contains(occurrence) =>
                {
                    SolverTarget::Occurrence {
                        occurrence: args.child_map.get(occurrence)?.clone(),
                    }
                }
                SolverTarget::Joint { joint } => SolverTarget::Joint {
                    joint: args.feature_map.get(joint)?.clone(),
                },
                SolverTarget::Collider { collider } => SolverTarget::Collider {
                    collider: collider_map.get(collider)?.clone(),
                },
                SolverTarget::Articulation { articulation } => SolverTarget::Articulation {
                    articulation: articulation_map.get(articulation)?.clone(),
                },
                _ => return None,
            };
            Some(InstanceTarget {
                entity,
                path: None,
                state: target.state.clone(),
            })
        };
    let mut new_settings = Vec::new();
    for (idx, rec) in ir.model.solver_settings.iter().enumerate() {
        if let Some(target) = remap_solver_target(&rec.target) {
            let mut cloned = rec.clone();
            cloned.id = mint.solver_settings(args.copy_seq, idx)?;
            cloned.target = target;
            for value in cloned.values.values_mut() {
                if let SolverValue::Targets { targets } = value {
                    for inner in targets {
                        if let Some(remapped) = remap_solver_target(inner) {
                            *inner = remapped;
                        }
                    }
                }
            }
            new_settings.push(cloned);
        }
    }
    ir.model.solver_settings.extend(new_settings);

    // AppearanceBinding
    let mut new_bindings = Vec::new();
    for (idx, rec) in ir.model.appearance_bindings.iter().enumerate() {
        let Some(remapped_path) = remap_path_if_child(&rec.target.path) else {
            continue;
        };
        let entity = if remapped_path.is_some() {
            rec.target.entity.clone()
        } else {
            match &rec.target.entity {
                AppearanceTarget::Definition(def) if def == args.sub_id => {
                    AppearanceTarget::Definition(args.new_def_id.clone())
                }
                AppearanceTarget::Occurrence(occ) if args.child_occ_set.contains(occ) => {
                    let Some(mapped) = args.child_map.get(occ) else {
                        continue;
                    };
                    AppearanceTarget::Occurrence(mapped.clone())
                }
                _ => continue,
            }
        };
        let mut cloned = rec.clone();
        cloned.id = mint.appearance_binding(args.copy_seq, idx)?;
        cloned.target.entity = entity;
        cloned.target.path = remapped_path;
        cloned.native_ref = None;
        new_bindings.push(cloned);
    }
    ir.model.appearance_bindings.extend(new_bindings);

    // PresentationLayer
    for layer in &mut ir.model.presentation_layers {
        let mut additions = Vec::new();
        for item in &layer.items {
            let Some(remapped_path) = remap_path_if_child(&item.path) else {
                continue;
            };
            let entity = if remapped_path.is_some() {
                item.entity.clone()
            } else {
                match &item.entity {
                    PresentationItem::Product { product } if product == args.sub_id => {
                        PresentationItem::Product {
                            product: args.new_def_id.clone(),
                        }
                    }
                    PresentationItem::Occurrence { occurrence }
                        if args.child_occ_set.contains(occurrence) =>
                    {
                        let Some(mapped) = args.child_map.get(occurrence) else {
                            continue;
                        };
                        PresentationItem::Occurrence {
                            occurrence: mapped.clone(),
                        }
                    }
                    _ => continue,
                }
            };
            additions.push(InstanceTarget {
                entity,
                path: remapped_path,
                state: item.state.clone(),
            });
        }
        layer.items.extend(additions);
    }

    Ok(())
}
