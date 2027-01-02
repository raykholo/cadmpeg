// SPDX-License-Identifier: Apache-2.0
//! Unfolds repeated subassemblies that participate in joints, mates,
//! couplings, rigid groups, groundings, or stated physics records.
//!
//! CADIR's [`PhysicsTarget::Occurrence`] identifies one occurrence rather than
//! an occurrence path, and [`JointSides`] resolves each moving side to a
//! single uniquely placed occurrence. Before physical records are derived,
//! each active placement beyond the first of an affected repeated subassembly
//! receives its own cloned [`ProductDefinition`], child [`Occurrence`]s,
//! design relations, and stated physics and appearance records. Geometry
//! records stay shared.
//!
//! [`PhysicsTarget::Occurrence`]: cadmpeg_ir::physics::PhysicsTarget::Occurrence
//! [`JointSides`]: cadmpeg_ir::queries::joint_sides::JointSides
//! [`ProductDefinition`]: cadmpeg_ir::products::ProductDefinition
//! [`Occurrence`]: cadmpeg_ir::products::Occurrence

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

mod analysis;
mod rewrite;
mod scope;

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use cadmpeg_core::decode::{u64_from_index, DecodeContext, ResourceDimension, ResourceLimit};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, UnorderedKind};
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{ContainerId, FeatureId};
use cadmpeg_ir::design::refs::{ConfigurationRef, Member};
use cadmpeg_ir::design::scope::OccurrenceDesign;
use cadmpeg_ir::ids::{
    component, AppearanceBindingId, ArticulationId, ColliderId, Identity, IdentityKey,
    IdentityNamespace, MassPropertiesId, OccurrenceId, ProductDefinitionId, RigidBodyId,
    SolverSettingsId,
};
use cadmpeg_ir::products::{
    Occurrence, ProductDefinition, ProductDefinitionKind, RepresentationContent, Storage,
};
use cadmpeg_ir::queries::design::DesignRecords;
use cadmpeg_ir::queries::{Placement, Shows};
use cadmpeg_ir::tessellation::Meshed;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use crate::MechanismError;

use analysis::{analyze, check_budget, next_target, UnfoldTarget};
use rewrite::{
    clone_model_records, mirror_current_poses, mirror_occurrence_overrides, rewrite_cloned_feature,
    rewrite_outer_paths, rewrite_path_first, CloneModelArgs, RewriteFeatureArgs,
};
use scope::ensure_compatible_scope;

/// The deepest nesting of repeated subassemblies that unfolding traverses.
// resource-cap: MAX_UNFOLD_DEPTH = 4
pub(super) const MAX_UNFOLD_DEPTH: usize = 64;

/// The most cloned definitions and occurrences that unfolding adds to one
/// document.
// resource-cap: MAX_UNFOLDED_NODES = 4
pub(super) const MAX_UNFOLDED_NODES: usize = 65_536;

/// Unfolds every repeated subassembly of `ir` that participates in mechanism
/// relations so that each moving component has a single active placement.
///
/// # Errors
///
/// Returns [`MechanismError::Codec`] with [`CodecError::ResourceLimit`] when
/// unfolding would exceed [`MAX_UNFOLD_DEPTH`], [`MAX_UNFOLDED_NODES`], or the
/// entity and recursion ceilings of `ctx`.
pub(crate) fn unfold(ctx: &DecodeContext<'_>, ir: &mut CadIr) -> Result<(), MechanismError> {
    let plan = analyze(ir);
    if plan.targets.is_empty() {
        return Ok(());
    }
    check_budget(ctx, &plan).map_err(MechanismError::Codec)?;

    let mut mint = IdMinter::from_ir(ir);
    let mut changed = false;
    let mut unfolded_nodes: usize = 0;

    for _pass in 0..=MAX_UNFOLDED_NODES {
        let Some(target) = next_target(ir) else {
            break;
        };
        let extra_copies = target
            .placements
            .split_first()
            .map_or(0, |(_, rest)| rest.len());
        let child_count = ir
            .model
            .product_definitions
            .iter()
            .find(|def| def.id == target.definition)
            .map_or(0, |def| def.occurrences.len());
        let per_copy = child_count
            .checked_add(1)
            .ok_or_else(|| nodes_limit_error(unfolded_nodes, 1))?;
        let added = extra_copies
            .checked_mul(per_copy)
            .ok_or_else(|| nodes_limit_error(unfolded_nodes, per_copy))?;
        let next_total = unfolded_nodes
            .checked_add(added)
            .ok_or_else(|| nodes_limit_error(unfolded_nodes, added))?;
        if next_total > MAX_UNFOLDED_NODES {
            return Err(nodes_limit_error(unfolded_nodes, added));
        }
        unfolded_nodes = next_total;

        unfold_one(ctx, ir, &target, &mut mint)?;
        changed = true;
    }

    if changed {
        ir.finalize();
    }
    Ok(())
}

pub(super) fn nodes_limit_error(used: usize, additional: usize) -> MechanismError {
    MechanismError::Codec(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
        ResourceDimension::Entities,
        u64_from_index(MAX_UNFOLDED_NODES),
        u64_from_index(used),
        u64_from_index(additional),
        "unfold repeated subassembly",
    )))
}

/// Deterministic collision-free identity generator for unfolded records.
pub(super) struct IdMinter {
    used: HashSet<String>,
    seq: u64,
}

impl IdMinter {
    fn from_ir(ir: &CadIr) -> Self {
        let mut used = HashSet::new();
        for d in &ir.model.product_definitions {
            used.insert(d.id.as_str().to_owned());
        }
        for o in &ir.model.occurrences {
            used.insert(o.id.as_str().to_owned());
        }
        for m in &ir.model.mass_properties {
            used.insert(m.id.as_str().to_owned());
        }
        for r in &ir.model.rigid_bodies {
            used.insert(r.id.as_str().to_owned());
        }
        for c in &ir.model.colliders {
            used.insert(c.id.as_str().to_owned());
        }
        for a in &ir.model.articulations {
            used.insert(a.id.as_str().to_owned());
        }
        for s in &ir.model.solver_settings {
            used.insert(s.id.as_str().to_owned());
        }
        for b in &ir.model.appearance_bindings {
            used.insert(b.id.as_str().to_owned());
        }
        for c in &ir.design.containers {
            used.insert(c.id().as_str().to_owned());
        }
        for f in &ir.design.features {
            used.insert(f.id.as_str().to_owned());
        }
        for p in &ir.design.parameters {
            used.insert(p.id.as_str().to_owned());
        }
        Self { used, seq: 0 }
    }

    fn next_seq(&mut self) -> Result<u64, MechanismError> {
        let next = self
            .seq
            .checked_add(1)
            .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        self.seq = next;
        Ok(next)
    }

    fn mint_namespace(base: &IdentityNamespace, component_key: Option<&str>) -> IdentityNamespace {
        component_key
            .and_then(|key| component::qualify_namespace(base, key).ok())
            .unwrap_or_else(|| base.clone())
    }

    fn definition(
        &mut self,
        tag: &str,
        component_key: Option<&str>,
    ) -> Result<ProductDefinitionId, MechanismError> {
        let ns = Self::mint_namespace(
            &cadmpeg_ir::identity_namespace!("mechanism", "unfold", "definition"),
            component_key,
        );
        loop {
            let seq = self.next_seq()?;
            let key = IdentityKey::encode_segment(&format!("{tag}:{seq}"));
            let id = ProductDefinitionId::compose(&ns, key);
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
        }
    }

    fn occurrence(
        &mut self,
        copy_seq: u64,
        child_idx: usize,
        component_key: Option<&str>,
    ) -> Result<OccurrenceId, MechanismError> {
        let ns = Self::mint_namespace(
            &cadmpeg_ir::identity_namespace!("mechanism", "unfold", "occurrence"),
            component_key,
        );
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{child_idx}")
            } else {
                format!("{copy_seq}:{child_idx}:{salt}")
            };
            let id = OccurrenceId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    fn feature(&mut self, copy_seq: u64, feat_idx: usize) -> Result<FeatureId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "feature");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{feat_idx}")
            } else {
                format!("{copy_seq}:{feat_idx}:{salt}")
            };
            let id = FeatureId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    fn container(&mut self, copy_seq: u64) -> Result<ContainerId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "container");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}")
            } else {
                format!("{copy_seq}:{salt}")
            };
            let id = ContainerId::from(Identity::compose(&ns, IdentityKey::encode_segment(&text)));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn mass_properties(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<MassPropertiesId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "mass-properties");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = MassPropertiesId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn rigid_body(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<RigidBodyId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "rigid-body");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = RigidBodyId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn collider(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<ColliderId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "collider");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = ColliderId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn articulation(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<ArticulationId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "articulation");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = ArticulationId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn solver_settings(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<SolverSettingsId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "solver-settings");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = SolverSettingsId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }

    pub(super) fn appearance_binding(
        &mut self,
        copy_seq: u64,
        idx: usize,
    ) -> Result<AppearanceBindingId, MechanismError> {
        let ns = cadmpeg_ir::identity_namespace!("mechanism", "unfold", "appearance-binding");
        let mut salt = 0u64;
        loop {
            let text = if salt == 0 {
                format!("{copy_seq}:{idx}")
            } else {
                format!("{copy_seq}:{idx}:{salt}")
            };
            let id = AppearanceBindingId::compose(&ns, IdentityKey::encode_segment(&text));
            if self.used.insert(id.as_str().to_owned()) {
                return Ok(id);
            }
            salt = salt
                .checked_add(1)
                .ok_or_else(|| nodes_limit_error(MAX_UNFOLDED_NODES, 1))?;
        }
    }
}

/// Unfolds a single repeated subassembly `target`, keeping placement 0 on the
/// original definition and cloning placements `1..`.
fn unfold_one(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    target: &UnfoldTarget,
    mint: &mut IdMinter,
) -> Result<(), MechanismError> {
    let sub_id = &target.definition;

    // Step 1: If `sub_id` directly owns bodies or definition/display
    // tessellations, extract them into a single shared leaf part placed inside
    // `sub_id` at identity so cloned subassembly definitions never violate the
    // single-body-owner rule.
    extract_direct_geometry(ir, sub_id, mint)?;

    // Step 2: Resolve scope spanning so no embedded child definition is spanned
    // by two distinct scopes after cloning `sub_id`.
    let shared_scope_owner = ensure_compatible_scope(ir, target);

    // Snapshot resolved current states per placement before mutating.
    let placement_snapshots = snapshot_placements(ir, target);

    // Collect original template data for `sub_id`.
    let sub_def = ir
        .model
        .product_definitions
        .iter()
        .find(|def| def.id == *sub_id)
        .cloned()
        .ok_or_else(|| {
            MechanismError::Codec(CodecError::malformed(
                "unfold target definition missing from model",
            ))
        })?;

    let orig_occ_map: HashMap<OccurrenceId, Occurrence> = ir
        .model
        .occurrences
        .iter()
        .filter(|occ| sub_def.occurrences.contains(&occ.id))
        .map(|occ| (occ.id.clone(), occ.clone()))
        .collect();

    // Determine which scope currently owns `sub_id`'s relations.
    let orig_scope_id = {
        let records = DesignRecords::new(ir);
        records
            .state_scope(sub_id.as_str())
            .and_then(|s| records.definitions.get(s))
            .map(|d| d.id.clone())
    };

    // Collect mechanism features owned by `sub_id` (in deterministic order).
    let orig_features: Vec<Feature> = {
        let records = DesignRecords::new(ir);
        ir.design
            .features
            .iter()
            .filter(|feature| {
                matches!(
                    feature.definition.operation,
                    FeatureOperation::Joint(_) | FeatureOperation::RigidGroup(_)
                ) && records.owner_definition(feature.id.as_str()) == Some(sub_id)
            })
            .cloned()
            .collect()
    };

    // Collect original `OccurrenceDesign` entries for `sub_id`'s children.
    let orig_occ_designs: BTreeMap<OccurrenceId, OccurrenceDesign> = orig_scope_id
        .as_ref()
        .and_then(|scope_id| ir.design.scopes.iter().find(|s| s.definition == *scope_id))
        .map(|scope| {
            sub_def
                .occurrences
                .iter()
                .filter_map(|child| Some((child.clone(), scope.occurrences.get(child)?.clone())))
                .collect()
        })
        .unwrap_or_default();

    let child_occ_set: BTreeSet<OccurrenceId> = sub_def.occurrences.iter().cloned().collect();

    // Clone placements `1..`.
    for (idx, placement) in target.placements.iter().enumerate().skip(1) {
        let Some(placement_occ) = placement.chain.last() else {
            continue;
        };
        let copy_seq = mint.next_seq()?;
        let new_def_id = mint.definition("sub", None)?;

        let snapshot = &placement_snapshots[idx];
        let base_snapshot = &placement_snapshots[0];
        let differs_from_first = snapshot != base_snapshot;

        // Clone child occurrences.
        let mut child_map: BTreeMap<OccurrenceId, OccurrenceId> = BTreeMap::new();
        let mut new_child_ids = Vec::new();
        let mut new_occurrences = Vec::new();

        for (child_idx, orig_child_id) in sub_def.occurrences.iter().enumerate() {
            let Some(orig_child) = orig_occ_map.get(orig_child_id) else {
                continue;
            };
            let new_child_id = mint.occurrence(copy_seq, child_idx, None)?;
            let mut cloned_child = orig_child.clone();
            cloned_child.id = new_child_id.clone();
            cloned_child.native_ref = None;
            if differs_from_first {
                if let Some(resolved) = snapshot.get(orig_child_id) {
                    cloned_child.prototype = resolved.prototype.clone();
                    cloned_child.transform = resolved.transform;
                    cloned_child.visible = resolved.visible;
                    cloned_child.suppressed = resolved.suppressed;
                    cloned_child.representation = None;
                }
            }
            child_map.insert(orig_child_id.clone(), new_child_id.clone());
            new_child_ids.push(new_child_id);
            new_occurrences.push(cloned_child);
        }

        // Clone the `ProductDefinition` (geometry stays shared via child
        // prototypes).
        let mut new_def = ProductDefinition::new(new_def_id.clone(), Storage::Embedded);
        new_def.kind = sub_def.kind;
        new_def.source_name.clone_from(&sub_def.source_name);
        new_def.label.clone_from(&sub_def.label);
        new_def.description.clone_from(&sub_def.description);
        new_def.part_number.clone_from(&sub_def.part_number);
        new_def.title.clone_from(&sub_def.title);
        new_def.bom_properties.clone_from(&sub_def.bom_properties);
        new_def.generated_from.clone_from(&sub_def.generated_from);
        new_def.occurrences = new_child_ids;
        new_def.instance_bodies = sub_def
            .instance_bodies
            .iter()
            .cloned()
            .map(|mut entry| {
                rewrite_path_first(&mut entry.occurrence, &child_map);
                entry
            })
            .collect();
        new_def.units.clone_from(&sub_def.units);
        new_def
            .general_tolerance
            .clone_from(&sub_def.general_tolerance);
        new_def.unstated = sub_def.unstated;
        new_def.active = sub_def.active;

        ir.model.product_definitions.push(new_def);
        ir.model.occurrences.extend(new_occurrences);

        // Repoint `placement_occ` to `new_def_id`.
        repoint_placement(
            ir,
            placement_occ,
            sub_id,
            &new_def_id,
            &child_map,
            differs_from_first,
        );

        // Rewrite all outer paths traversing `[..., placement_occ, child_occ, ...]`.
        rewrite_outer_paths(ctx, ir, placement_occ, &child_map).map_err(MechanismError::Codec)?;

        // Clone `sub_id`'s mechanism features and occurrence designs for `new_def_id`.
        let mut feature_map: BTreeMap<FeatureId, FeatureId> = BTreeMap::new();
        for (feat_idx, orig_feat) in orig_features.iter().enumerate() {
            let new_fid = mint.feature(copy_seq, feat_idx)?;
            feature_map.insert(orig_feat.id.clone(), new_fid);
        }

        let dest_scope_id = shared_scope_owner
            .clone()
            .unwrap_or_else(|| new_def_id.clone());
        let cross_scope = orig_scope_id.as_ref() != Some(&dest_scope_id);

        let mut cloned_features = Vec::new();
        for orig_feat in &orig_features {
            let new_fid = feature_map[&orig_feat.id].clone();
            let mut feat = orig_feat.clone();
            feat.id = new_fid;
            feat.native_ref = None;
            feat.driven_by = None;
            feat.component = if dest_scope_id == new_def_id {
                None
            } else {
                Some(new_def_id.clone())
            };
            rewrite_cloned_feature(
                ctx,
                ir,
                &mut feat,
                &RewriteFeatureArgs {
                    sub_id,
                    new_def_id: &new_def_id,
                    child_map: &child_map,
                    feature_map: &feature_map,
                    cross_scope,
                },
            )
            .map_err(MechanismError::Codec)?;
            cloned_features.push(feat);
        }

        let mut cloned_occ_designs: Vec<(OccurrenceId, OccurrenceDesign)> = Vec::new();
        for (orig_child, new_child) in &child_map {
            let mut design = orig_occ_designs
                .get(orig_child)
                .cloned()
                .unwrap_or_default();
            if differs_from_first {
                if let Some(resolved) = snapshot.get(orig_child) {
                    design.grounded = resolved.grounded;
                    design.flexible = resolved.flexible;
                }
            }
            if design != OccurrenceDesign::default() {
                cloned_occ_designs.push((new_child.clone(), design));
            }
        }

        if !cloned_features.is_empty() || !cloned_occ_designs.is_empty() {
            if !cloned_features.is_empty() {
                let container_id = mint.container(copy_seq)?;
                let members: BTreeSet<Member> = cloned_features
                    .iter()
                    .map(|f| Member::Feature(f.id.clone()))
                    .collect();
                ir.design.containers.push(Container::Unordered {
                    id: container_id.clone(),
                    name: None,
                    kind: UnorderedKind::Group,
                    members,
                });
                ir.design.features.extend(cloned_features);
                ir.scope_entry(&dest_scope_id).roots.push(container_id);
            }
            if !cloned_occ_designs.is_empty() {
                let scope = ir.scope_entry(&dest_scope_id);
                for (occ_id, design) in cloned_occ_designs {
                    scope.occurrences.insert(occ_id, design);
                }
            }
        }

        if !cross_scope {
            mirror_occurrence_overrides(ir, &dest_scope_id, &child_map);
            mirror_current_poses(
                ir,
                &dest_scope_id,
                &target.placements[0],
                placement,
                &child_map,
            );
        }

        clone_model_records(
            ir,
            &CloneModelArgs {
                sub_id,
                new_def_id: &new_def_id,
                child_occ_set: &child_occ_set,
                child_map: &child_map,
                feature_map: &feature_map,
                copy_seq,
            },
            mint,
        )?;
    }

    Ok(())
}

/// Repoints `placement_occ` (base record and configuration/arrangement
/// overrides) from `sub_id` to `new_def_id`.
fn repoint_placement(
    ir: &mut CadIr,
    placement_occ: &OccurrenceId,
    sub_id: &ProductDefinitionId,
    new_def_id: &ProductDefinitionId,
    child_map: &BTreeMap<OccurrenceId, OccurrenceId>,
    differs_from_first: bool,
) {
    if let Some(placed) = ir
        .model
        .occurrences
        .iter_mut()
        .find(|occ| occ.id == *placement_occ)
    {
        if placed.prototype == *sub_id {
            placed.prototype = new_def_id.clone();
        }
        if differs_from_first {
            placed.representation = None;
        }
        for nested in &mut placed.overrides {
            rewrite_path_first(&mut nested.path, child_map);
        }
    }
    for config in &mut ir.design.configurations {
        if let Some(entry) = config.overrides.occurrences.get_mut(placement_occ) {
            if entry.prototype.as_ref() == Some(sub_id) {
                entry.prototype = Some(new_def_id.clone());
            }
            if differs_from_first {
                entry.representation = None;
                if matches!(entry.configuration, Some(ConfigurationRef::Local(_))) {
                    entry.configuration = None;
                }
            }
            for nested in &mut entry.nested {
                rewrite_path_first(&mut nested.path, child_map);
            }
        }
    }
    for arr in &mut ir.design.arrangements {
        if let Some(entry) = arr.overrides.occurrences.get_mut(placement_occ) {
            if differs_from_first {
                entry.representation = None;
                if matches!(entry.configuration, Some(ConfigurationRef::Local(_))) {
                    entry.configuration = None;
                }
            }
            for nested in &mut entry.nested {
                rewrite_path_first(&mut nested.path, child_map);
            }
        }
    }
    for scope in &mut ir.design.scopes {
        if let Some(occ_design) = scope.occurrences.get_mut(placement_occ) {
            if matches!(occ_design.configuration, Some(ConfigurationRef::Local(_))) {
                occ_design.configuration = None;
            }
            occ_design.arrangements.retain(|a| {
                !matches!(
                    a,
                    cadmpeg_ir::design::configuration::ArrangementRef::Local(_)
                )
            });
            occ_design.parameters.clear();
        }
    }
}

/// Extracted resolved occurrence state for comparing placements when
/// configurations or nested overrides differ between placements.
#[derive(Debug, Clone, PartialEq)]
struct ResolvedChildState {
    prototype: ProductDefinitionId,
    transform: Option<Transform>,
    visible: Option<bool>,
    suppressed: Option<bool>,
    grounded: Option<bool>,
    flexible: Option<bool>,
}

fn snapshot_placements(
    ir: &CadIr,
    target: &UnfoldTarget,
) -> Vec<BTreeMap<OccurrenceId, ResolvedChildState>> {
    let products = ir.current_products();
    target
        .placements
        .iter()
        .map(|placement| {
            let mut map = BTreeMap::new();
            if let Some(entry) = products.definitions.get(placement.entry) {
                for occ in &entry.occurrences {
                    let state = occ.state.or_as_held();
                    let transform = match state.placement {
                        Placement::At(t) => Some(t),
                        Placement::Unstated => None,
                    };
                    let suppressed = matches!(state.shows, Shows::Nothing(_))
                        .then_some(true)
                        .or(occ.stored.suppressed);
                    map.insert(
                        occ.stored.id.clone(),
                        ResolvedChildState {
                            prototype: state.prototype.clone(),
                            transform,
                            visible: state.visible,
                            suppressed,
                            grounded: state.grounded,
                            flexible: state.flexible,
                        },
                    );
                }
            }
            map
        })
        .collect()
}

/// If `sub_id` owns bodies directly (or has `Meshed::Definition` /
/// `Meshed::Display` tessellations targeting it), extracts them into a single
/// shared embedded leaf part placed inside `sub_id` at identity.
fn extract_direct_geometry(
    ir: &mut CadIr,
    sub_id: &ProductDefinitionId,
    mint: &mut IdMinter,
) -> Result<(), MechanismError> {
    let (has_direct_bodies, comp_key) = ir
        .model
        .product_definitions
        .iter()
        .find(|def| def.id == *sub_id)
        .map_or((false, None), |def| {
            (
                !def.bodies.is_empty(),
                def.component_key().map(str::to_owned),
            )
        });
    let has_direct_mesh = ir.model.tessellations.iter().any(|mesh| {
        matches!(
            &mesh.of,
            Meshed::Definition { definition, .. } | Meshed::Display { definition }
                if definition == sub_id
        )
    });
    if !has_direct_bodies && !has_direct_mesh {
        return Ok(());
    }

    let geom_def_id = mint.definition("geom", comp_key.as_deref())?;
    let copy_seq = mint.next_seq()?;
    let geom_occ_id = mint.occurrence(copy_seq, 0, comp_key.as_deref())?;

    let mut moved_bodies = Vec::new();
    if let Some(sub_def) = ir
        .model
        .product_definitions
        .iter_mut()
        .find(|def| def.id == *sub_id)
    {
        moved_bodies = std::mem::take(&mut sub_def.bodies);
        sub_def.occurrences.push(geom_occ_id.clone());
        if let Some(reps) = &mut sub_def.representations {
            for rep in reps {
                if let Some(RepresentationContent::Listed(listed)) = &mut rep.content {
                    if !listed.bodies.is_empty() {
                        listed.bodies.clear();
                        if !listed.occurrences.contains(&geom_occ_id) {
                            listed.occurrences.push(geom_occ_id.clone());
                        }
                    }
                }
            }
        }
    }

    let mut geom_def = ProductDefinition::new(geom_def_id.clone(), Storage::Embedded);
    geom_def.kind = Some(ProductDefinitionKind::Part);
    geom_def.bodies = moved_bodies;
    ir.model.product_definitions.push(geom_def);
    ir.model.occurrences.push(Occurrence::new(
        geom_occ_id,
        geom_def_id.clone(),
        Some(Transform::identity()),
    ));

    for mesh in &mut ir.model.tessellations {
        match &mut mesh.of {
            Meshed::Definition { definition, .. } | Meshed::Display { definition }
                if definition == sub_id =>
            {
                *definition = geom_def_id.clone();
            }
            _ => {}
        }
    }

    Ok(())
}
