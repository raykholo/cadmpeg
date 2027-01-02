// SPDX-License-Identifier: Apache-2.0
//! Scope-spanning resolution and scope promotion for repeated subassembly
//! unfolding.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::configuration::{ArrangementKind, ArrangementRef};
use cadmpeg_ir::design::dimension::{Dimension, ParameterRef, RefTarget};
use cadmpeg_ir::design::expr::{Expression, ExpressionToken, Neutral, Node};
use cadmpeg_ir::design::feature::Driver;
use cadmpeg_ir::design::ids::{ConfigurationId, FeatureId, ParameterId};
use cadmpeg_ir::design::parameter::ParameterDefinition;
use cadmpeg_ir::design::refs::{ConfigurationRef, StateRef};
use cadmpeg_ir::design::selection::{
    OccurrencePath, PathStep, PickContext, PickDomain, Picked, StepRef,
};
use cadmpeg_ir::document::Model;
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::queries::design::{DesignRecords, MemberKey};
use cadmpeg_ir::CadIr;

use super::analysis::{ActivePlacement, UnfoldTarget};

/// Ensures unfolding `target` will never leave two distinct scopes spanning
/// the same embedded child definition (`design.scope-spans-scope-spans`).
///
/// Returns `Some(scope_def_id)` when cloned definitions of `target` should
/// stay unscoped and place their cloned relations in `scope_def_id`, or `None`
/// when each cloned definition gets its own `DesignScope`.
pub(super) fn ensure_compatible_scope(
    ir: &mut CadIr,
    target: &UnfoldTarget,
) -> Option<ProductDefinitionId> {
    let sub_id = &target.definition;
    let records = DesignRecords::new(ir);
    let has_own_scope = records.scopes.contains_key(sub_id.as_str());
    let is_component_file = records
        .definitions
        .get(sub_id.as_str())
        .is_some_and(|def| def.is_component_file());

    // Case II: `sub_id` has its own scope spanning ONLY itself (e.g., all
    // children are component files, external, or have their own scopes).
    // Giving each clone its own scope produces disjoint spans.
    if has_own_scope {
        let spanned = records.spanned_definitions(sub_id.as_str());
        let spans_embedded_child = spanned.len() > 1;
        if !spans_embedded_child || is_component_file {
            return None;
        }
    }

    // Find the lowest common ancestor definition of all active placements of
    // `sub_id` (in the root tree).
    let lca_def = lowest_common_ancestor(&records, &target.placements);

    // Find the enclosing scope definition for `lca_def`: if `lca_def` itself
    // is spanned by an ancestor scope (not a component file), use that scope's
    // definition; otherwise use `lca_def`.
    let dest_scope_def = records
        .state_scope(lca_def.as_str())
        .and_then(|s| records.definitions.get(s).copied())
        .filter(|def| !def.is_component_file())
        .map_or_else(|| lca_def.clone(), |def| def.id.clone());

    // Collect every scoped definition strictly between `dest_scope_def` and
    // `sub_id` (along any active placement chain) plus `sub_id` itself if it
    // has a scope. Promote them top-down into `dest_scope_def`.
    let mut to_promote: Vec<(ProductDefinitionId, Vec<OccurrenceId>)> = Vec::new();
    let mut seen_promote: BTreeSet<ProductDefinitionId> = BTreeSet::new();

    for placement in &target.placements {
        let Some(start_idx) = chain_index_of_def(&records, placement, &dest_scope_def) else {
            continue;
        };
        for depth in start_idx..placement.chain.len() {
            let occ_id = &placement.chain[depth];
            let Some(proto_str) = records.prototype(occ_id.as_str()) else {
                continue;
            };
            let Some(&def) = records.definitions.get(proto_str) else {
                continue;
            };
            if def.id == dest_scope_def || def.is_component_file() {
                continue;
            }
            if records.scopes.contains_key(def.id.as_str()) && seen_promote.insert(def.id.clone()) {
                let prefix = placement.chain[start_idx..=depth].to_vec();
                to_promote.push((def.id.clone(), prefix));
            }
        }
    }
    drop(records);

    to_promote.sort_by_key(|(_, prefix)| prefix.len());
    for (from_def, path_from_dest) in to_promote {
        promote_scope(ir, &from_def, &dest_scope_def, &path_from_dest);
    }

    Some(dest_scope_def)
}

/// Finds the lowest common ancestor definition of `placements`.
fn lowest_common_ancestor(
    records: &DesignRecords<'_>,
    placements: &[ActivePlacement],
) -> ProductDefinitionId {
    let first = &placements[0];
    let Some((_, first_parents)) = first.chain.split_last() else {
        return first.root.clone();
    };
    let mut common: &[OccurrenceId] = first_parents;
    for other in &placements[1..] {
        let Some((_, other_parents)) = other.chain.split_last() else {
            common = &[];
            break;
        };
        let matched = common
            .iter()
            .zip(other_parents)
            .take_while(|(a, b)| a == b)
            .count();
        common = &common[..matched];
    }
    let Some(last_common_occ) = common.last() else {
        return first.root.clone();
    };
    records
        .prototype(last_common_occ.as_str())
        .and_then(|proto| records.definitions.get(proto))
        .map_or_else(|| first.root.clone(), |def| def.id.clone())
}

/// Index in `placement.chain` of the first step owned by `ancestor_def`.
fn chain_index_of_def(
    records: &DesignRecords<'_>,
    placement: &ActivePlacement,
    ancestor_def: &ProductDefinitionId,
) -> Option<usize> {
    if placement.root == *ancestor_def {
        return Some(0);
    }
    for (idx, occ_id) in placement.chain.iter().enumerate() {
        if records.prototype(occ_id.as_str()) == Some(ancestor_def.as_str()) {
            return idx.checked_add(1);
        }
    }
    None
}

/// Moves the `DesignScope` of `from_def` into `to_def` (creating `to_def`'s
/// scope if absent, or merging into it if present), preserving every feature's
/// `owner_definition` via `Feature.component`.
fn promote_scope(
    ir: &mut CadIr,
    from_def: &ProductDefinitionId,
    to_def: &ProductDefinitionId,
    path_from_to: &[OccurrenceId],
) {
    if from_def == to_def {
        return;
    }

    let Some(from_scope_idx) = ir
        .design
        .scopes
        .iter()
        .position(|scope| scope.definition == *from_def)
    else {
        return;
    };

    let from_features: BTreeSet<FeatureId> = {
        let records = DesignRecords::new(ir);
        ir.design
            .features
            .iter()
            .filter(|f| {
                records.scope_of(MemberKey::Feature(f.id.as_str())) == Some(from_def.as_str())
            })
            .map(|f| f.id.clone())
            .collect()
    };

    for feature in &mut ir.design.features {
        if from_features.contains(&feature.id) && feature.component.is_none() {
            feature.component = Some(from_def.clone());
        }
    }

    // Break any `driven_by` between `from_def` and `to_def` that would become
    // intra-scope after promotion (`design.feature-driven-feature-own-scope`).
    let to_features: BTreeSet<FeatureId> = {
        let records = DesignRecords::new(ir);
        ir.design
            .features
            .iter()
            .filter(|f| {
                records.scope_of(MemberKey::Feature(f.id.as_str())) == Some(to_def.as_str())
            })
            .map(|f| f.id.clone())
            .collect()
    };
    for feature in &mut ir.design.features {
        if let Some(Driver::Feature(driver)) = &feature.driven_by {
            let clash = (from_features.contains(&feature.id) && to_features.contains(driver))
                || (to_features.contains(&feature.id) && from_features.contains(driver));
            if clash {
                feature.driven_by = None;
            }
        }
    }

    let to_has_scope = ir.design.scopes.iter().any(|s| s.definition == *to_def);
    let from_has_configs = ir
        .design
        .configurations
        .iter()
        .any(|c| c.scope == *from_def);
    let to_has_configs = ir.design.configurations.iter().any(|c| c.scope == *to_def);
    let to_has_evals = ir.design.evaluations.iter().any(|e| e.scope == *to_def);

    let drop_from_configs = from_has_configs
        && (to_has_configs || to_has_evals || has_local_config_refs_to(ir, from_def));
    if drop_from_configs {
        flatten_scope_configurations(ir, from_def);
    }

    let moved_params: BTreeSet<ParameterId> = ir
        .design
        .parameters
        .iter()
        .filter(|p| p.scope == *from_def)
        .map(|p| p.id.clone())
        .collect();

    rewrite_promoted_param_refs(ir, from_def, to_def, &moved_params, path_from_to);

    let mut existing_unowned_names: BTreeSet<String> = ir
        .design
        .parameters
        .iter()
        .filter(|p| p.scope == *to_def && p.owner.is_none())
        .filter_map(|p| p.name.as_ref().map(|n| n.as_str().to_owned()))
        .collect();
    let mut next_unowned_pos: u32 = ir
        .design
        .parameters
        .iter()
        .filter(|p| p.scope == *to_def && p.owner.is_none())
        .filter_map(|p| p.position)
        .max()
        .and_then(|m| m.checked_add(1))
        .unwrap_or(0);

    for param in &mut ir.design.parameters {
        if param.scope != *from_def {
            continue;
        }
        param.scope = to_def.clone();
        if param.owner.is_none() {
            if let Some(name) = &param.name {
                if !existing_unowned_names.insert(name.as_str().to_owned()) {
                    let mut suffix = 1u32;
                    loop {
                        let candidate = format!("{}_unfold_{suffix}", name.as_str());
                        if existing_unowned_names.insert(candidate.clone()) {
                            param.name = NonBlankString::new(candidate);
                            break;
                        }
                        let Some(next) = suffix.checked_add(1) else {
                            break;
                        };
                        suffix = next;
                    }
                }
            }
            if param.position.is_some() {
                param.position = Some(next_unowned_pos);
                if let Some(next) = next_unowned_pos.checked_add(1) {
                    next_unowned_pos = next;
                }
            }
        }
    }

    let to_active_config: Option<ConfigurationId> = ir
        .design
        .scopes
        .iter()
        .find(|s| s.definition == *to_def)
        .and_then(|s| s.active_configuration.clone());

    for eval in &mut ir.design.evaluations {
        if eval.scope != *from_def {
            continue;
        }
        eval.scope = to_def.clone();
        if to_has_configs && eval.configuration.is_none() {
            eval.configuration.clone_from(&to_active_config);
        }
        if let Some(content) = &mut eval.content {
            content.delta.poses =
                prefix_map_keys(std::mem::take(&mut content.delta.poses), path_from_to);
            content.delta.instance_bodies = prefix_map_keys(
                std::mem::take(&mut content.delta.instance_bodies),
                path_from_to,
            );
        }
    }

    for config in &mut ir.design.configurations {
        if config.scope == *from_def {
            config.scope = to_def.clone();
        }
    }

    for arr in &mut ir.design.arrangements {
        if arr.scope != *from_def {
            continue;
        }
        arr.scope = to_def.clone();
        for appearance in &mut arr.appearances {
            prefix_path(&mut appearance.path, path_from_to);
        }
        for mv in &mut arr.moves {
            for path in &mut mv.occurrences {
                prefix_path(path, path_from_to);
            }
        }
        for nested in &mut arr.nested {
            prefix_path(&mut nested.path, path_from_to);
        }
    }

    for pub_rec in &mut ir.design.publications {
        if pub_rec.scope == *from_def {
            pub_rec.scope = to_def.clone();
            if let Some(target) = &mut pub_rec.target {
                prefix_pick_context(target, path_from_to);
            }
        }
    }
    for program in &mut ir.design.programs {
        if program.scope == *from_def {
            program.scope = to_def.clone();
        }
    }
    for rule in &mut ir.design.sheet_metal_rules {
        if rule.scope == *from_def {
            rule.scope = to_def.clone();
        }
    }
    for weld in &mut ir.design.welds {
        if weld.scope == *from_def {
            weld.scope = to_def.clone();
        }
    }
    for route in &mut ir.design.cable_routes {
        if route.scope == *from_def {
            route.scope = to_def.clone();
            for anchor in &mut route.anchors {
                prefix_path(&mut anchor.path, path_from_to);
            }
        }
    }
    for study in &mut ir.design.motion_studies {
        if study.scope == *from_def {
            study.scope = to_def.clone();
        }
    }
    for trace in &mut ir.design.motion_traces {
        if trace.scope == *from_def {
            trace.scope = to_def.clone();
            prefix_path(&mut trace.path, path_from_to);
        }
    }
    for contact in &mut ir.design.contact_sets {
        if contact.scope == *from_def {
            contact.scope = to_def.clone();
        }
    }
    for rules in &mut ir.design.configuration_rules {
        if rules.scope == *from_def {
            rules.scope = to_def.clone();
        }
    }
    for setup in &mut ir.process.setups {
        if setup.scope == *from_def {
            setup.scope = to_def.clone();
        }
    }

    let moved_arrangements: BTreeSet<_> = ir
        .design
        .arrangements
        .iter()
        .filter(|a| a.scope == *to_def)
        .map(|a| a.id.clone())
        .collect();
    if let Some(placing_occ) = path_from_to.last() {
        for scope in &mut ir.design.scopes {
            if let Some(occ_design) = scope.occurrences.get_mut(placing_occ) {
                occ_design.arrangements.retain(|a| match a {
                    ArrangementRef::Local(id) => !moved_arrangements.contains(id),
                    ArrangementRef::Named(_) => true,
                });
                occ_design.parameters.clear();
            }
        }
    }

    let mut from_scope = ir.design.scopes.remove(from_scope_idx);
    for current in &mut from_scope.current {
        current.poses = prefix_map_keys(std::mem::take(&mut current.poses), path_from_to);
    }

    if to_has_scope {
        let existing_kinds: Vec<Option<ArrangementKind>> = ir
            .design
            .scopes
            .iter()
            .find(|s| s.definition == *to_def)
            .into_iter()
            .flat_map(|s| s.active_arrangements.iter())
            .filter_map(|id| ir.design.arrangements.iter().find(|a| a.id == *id))
            .map(|a| a.kind.clone())
            .collect();
        let arr_kinds: BTreeMap<_, _> = ir
            .design
            .arrangements
            .iter()
            .map(|a| (a.id.clone(), a.kind.clone()))
            .collect();

        let Some(to_scope) = ir
            .design
            .scopes
            .iter_mut()
            .find(|s| s.definition == *to_def)
        else {
            return;
        };
        to_scope.roots.extend(from_scope.roots);
        if to_scope.active_configuration.is_none() && !drop_from_configs {
            to_scope.active_configuration = from_scope.active_configuration;
        }
        for arr_id in from_scope.active_arrangements {
            let kind = arr_kinds.get(&arr_id).cloned().flatten();
            if kind.is_none() || !existing_kinds.contains(&kind) {
                to_scope.active_arrangements.insert(arr_id);
            }
        }
        to_scope.occurrences.extend(from_scope.occurrences);
        to_scope.current.extend(from_scope.current);
        to_scope.unproduced.extend(from_scope.unproduced);
        if to_scope.unstated.is_none() {
            to_scope.unstated = from_scope.unstated;
        }
    } else {
        from_scope.definition = to_def.clone();
        ir.design.scopes.push(from_scope);
    }

    let to_scope_clone = ir
        .design
        .scopes
        .iter()
        .find(|s| s.definition == *to_def)
        .cloned();
    if let Some(scope_snapshot) = to_scope_clone {
        let unproduced = ir.unproduced_bodies(&scope_snapshot);
        if let Some(to_scope) = ir
            .design
            .scopes
            .iter_mut()
            .find(|s| s.definition == *to_def)
        {
            to_scope.unproduced = unproduced;
        }
    }
}

fn has_local_config_refs_to(ir: &CadIr, scope_def: &ProductDefinitionId) -> bool {
    let config_ids: BTreeSet<&ConfigurationId> = ir
        .design
        .configurations
        .iter()
        .filter(|c| c.scope == *scope_def)
        .map(|c| &c.id)
        .collect();
    if config_ids.is_empty() {
        return false;
    }
    let has_local = |c: &ConfigurationRef| match c {
        ConfigurationRef::Local(id) => config_ids.contains(id),
        ConfigurationRef::Named(_) => false,
    };
    ir.design.scopes.iter().any(|s| {
        s.occurrences
            .values()
            .any(|o| o.configuration.as_ref().is_some_and(has_local))
    }) || ir.design.configurations.iter().any(|c| {
        c.overrides
            .occurrences
            .values()
            .any(|o| o.configuration.as_ref().is_some_and(has_local))
    })
}

/// Bakes `from_def`'s active configuration into its base occurrences/features
/// and removes its configuration records so it can merge cleanly into an
/// enclosing scope that already holds configurations or unconfigured
/// evaluations.
fn flatten_scope_configurations(ir: &mut CadIr, from_def: &ProductDefinitionId) {
    let active_cfg = ir
        .design
        .scopes
        .iter()
        .find(|s| s.definition == *from_def)
        .and_then(|s| s.active_configuration.clone());

    if let Some(active_id) = active_cfg.as_ref() {
        if let Ok(occ_states) = ir.configured_occurrence_states(from_def, Some(active_id)) {
            for (occ_id, state) in occ_states {
                if let Some(occ) = ir.model.occurrences.iter_mut().find(|o| o.id == occ_id) {
                    occ.prototype = state.prototype;
                    occ.transform = state.transform;
                    occ.visible = state.visible;
                    occ.suppressed = state.suppressed;
                    occ.representation = state.representation;
                    occ.overrides = state.nested;
                }
                if let Some(scope) = ir
                    .design
                    .scopes
                    .iter_mut()
                    .find(|s| s.definition == *from_def)
                {
                    let entry = scope.occurrences.entry(occ_id).or_default();
                    entry.grounded = state.grounded;
                    entry.flexible = state.flexible;
                    entry.configuration = state.configuration;
                }
            }
        }
        if let Ok(feat_states) = ir.configured_feature_states(from_def, Some(active_id)) {
            for (feat_id, state) in feat_states {
                if let Some(feat) = ir.design.features.iter_mut().find(|f| f.id == feat_id) {
                    if let Some(suppressed) = state.suppressed {
                        feat.suppressed = Some(Dimension::Literal(suppressed));
                    }
                    if let Some(definition) = state.definition {
                        feat.definition = definition;
                    }
                }
            }
        }
    }

    let removed_cfgs: BTreeSet<ConfigurationId> = ir
        .design
        .configurations
        .iter()
        .filter(|c| c.scope == *from_def)
        .map(|c| c.id.clone())
        .collect();

    ir.design.configurations.retain(|c| c.scope != *from_def);
    if let Some(scope) = ir
        .design
        .scopes
        .iter_mut()
        .find(|s| s.definition == *from_def)
    {
        scope.active_configuration = None;
    }
    ir.design.evaluations.retain(|e| {
        if e.scope != *from_def {
            return true;
        }
        e.configuration == active_cfg
    });
    for eval in &mut ir.design.evaluations {
        if eval.scope == *from_def {
            eval.configuration = None;
        }
    }
    for arr in &mut ir.design.arrangements {
        if arr
            .configuration
            .as_ref()
            .is_some_and(|id| removed_cfgs.contains(id))
        {
            arr.configuration = None;
        }
    }
    for scope in &mut ir.design.scopes {
        for occ in scope.occurrences.values_mut() {
            if matches!(&occ.configuration, Some(ConfigurationRef::Local(id)) if removed_cfgs.contains(id))
            {
                occ.configuration = None;
            }
        }
    }
    for cfg in &mut ir.design.configurations {
        for occ in cfg.overrides.occurrences.values_mut() {
            if matches!(&occ.configuration, Some(ConfigurationRef::Local(id)) if removed_cfgs.contains(id))
            {
                occ.configuration = None;
            }
        }
    }
    for arr in &mut ir.design.arrangements {
        for occ in arr.overrides.occurrences.values_mut() {
            if matches!(&occ.configuration, Some(ConfigurationRef::Local(id)) if removed_cfgs.contains(id))
            {
                occ.configuration = None;
            }
        }
    }
    for def in &mut ir.model.product_definitions {
        if let Some(gen) = &mut def.generated_from {
            if matches!(&gen.configuration, Some(ConfigurationRef::Local(id)) if removed_cfgs.contains(id))
            {
                gen.configuration = None;
            }
        }
    }
    clear_removed_config_states(&mut ir.model, &removed_cfgs);
}

fn clear_removed_config_states(model: &mut Model, removed: &BTreeSet<ConfigurationId>) {
    let clear = |state: &mut Option<StateRef>| {
        if let Some(st) = state {
            if st
                .configuration
                .as_ref()
                .is_some_and(|id| removed.contains(id))
            {
                st.configuration = None;
            }
        }
    };
    for rec in &mut model.mass_properties {
        clear(&mut rec.target.state);
    }
    for rec in &mut model.rigid_bodies {
        clear(&mut rec.target.state);
    }
    for rec in &mut model.colliders {
        clear(&mut rec.target.state);
    }
    for rec in &mut model.articulations {
        clear(&mut rec.root.state);
    }
    for rec in &mut model.appearance_bindings {
        clear(&mut rec.target.state);
    }
    for rec in &mut model.attributes {
        clear(&mut rec.target.state);
    }
    for rec in &mut model.tessellations {
        clear(&mut rec.state);
    }
}

/// Rewrites `ParameterRef.through` paths after moving `moved_params` from
/// `from_def` into `to_def`.
fn rewrite_promoted_param_refs(
    ir: &mut CadIr,
    from_def: &ProductDefinitionId,
    to_def: &ProductDefinitionId,
    moved_params: &BTreeSet<ParameterId>,
    path_from_to: &[OccurrenceId],
) {
    let fix_expr = |expr: &mut Expression, in_from: bool, in_to: bool| {
        let fix_ref = |r: &mut ParameterRef| {
            let targets_moved = matches!(
                &r.target,
                RefTarget::Parameter(id) if moved_params.contains(id)
            );
            if targets_moved && (in_from || in_to) {
                r.through = None;
            } else if in_from {
                if let Some(through) = &mut r.through {
                    prefix_path(through, path_from_to);
                }
            }
        };
        match expr {
            Expression::Neutral(Neutral(node)) => {
                let mut stack = vec![node];
                while let Some(cur) = stack.pop() {
                    match cur {
                        Node::Reference(reference) => fix_ref(reference),
                        Node::Unary { operand, .. } => stack.push(operand.as_mut()),
                        Node::Binary { left, right, .. } => {
                            stack.push(left.as_mut());
                            stack.push(right.as_mut());
                        }
                        Node::Sum { first, rest } => {
                            stack.push(first.as_mut());
                            for (_, operand) in rest {
                                stack.push(operand);
                            }
                        }
                        Node::Product { first, rest } => {
                            stack.push(first.as_mut());
                            for (_, operand) in rest {
                                stack.push(operand);
                            }
                        }
                        Node::All(ops) | Node::Any(ops) | Node::Call { args: ops, .. } => {
                            stack.extend(ops.iter_mut());
                        }
                        Node::If { cases, otherwise } => {
                            for (cond, val) in cases {
                                stack.push(cond);
                                stack.push(val);
                            }
                            stack.push(otherwise.as_mut());
                        }
                        Node::Number { .. }
                        | Node::Constant(_)
                        | Node::Boolean(_)
                        | Node::Text(_)
                        | Node::Measure(_)
                        | Node::LawParameter
                        | Node::Bend(_) => {}
                    }
                }
            }
            Expression::Source {
                tokens, unplaced, ..
            } => {
                for tok in tokens {
                    if let ExpressionToken::Reference(reference) = tok {
                        fix_ref(reference);
                    }
                }
                for reference in unplaced {
                    fix_ref(reference);
                }
            }
        }
    };

    for param in &mut ir.design.parameters {
        let in_from = param.scope == *from_def;
        let in_to = param.scope == *to_def;
        if let ParameterDefinition::Expression(expr) = &mut param.definition {
            fix_expr(expr, in_from, in_to);
        }
    }
    for cfg in &mut ir.design.configurations {
        let in_from = cfg.scope == *from_def;
        let in_to = cfg.scope == *to_def;
        for entry in cfg.overrides.parameters.values_mut() {
            if let Some(expr) = &mut entry.expression {
                fix_expr(expr, in_from, in_to);
            }
        }
    }
    for arr in &mut ir.design.arrangements {
        let in_from = arr.scope == *from_def;
        let in_to = arr.scope == *to_def;
        for entry in arr.overrides.parameters.values_mut() {
            if let Some(expr) = &mut entry.expression {
                fix_expr(expr, in_from, in_to);
            }
        }
    }
}

fn prefix_path(path: &mut OccurrencePath, prefix: &[OccurrenceId]) {
    if prefix.is_empty() {
        return;
    }
    let mut steps: Vec<PathStep> = prefix
        .iter()
        .map(|id| PathStep::new(StepRef::Occurrence(id.clone())))
        .collect();
    steps.append(&mut path.0);
    path.0 = steps;
}

fn prefix_map_keys<V>(
    map: BTreeMap<OccurrencePath, V>,
    prefix: &[OccurrenceId],
) -> BTreeMap<OccurrencePath, V> {
    if prefix.is_empty() {
        return map;
    }
    map.into_iter()
        .map(|(mut path, value)| {
            prefix_path(&mut path, prefix);
            (path, value)
        })
        .collect()
}

fn prefix_pick_context(pick: &mut Picked, prefix: &[OccurrenceId]) {
    if let Some(PickContext::Occurrence(path)) = &mut pick.context {
        prefix_path(path, prefix);
    }
    if let Some(PickDomain::Limits { start, end }) = &mut pick.domain {
        if let Some(start) = start {
            prefix_pick_context(start, prefix);
        }
        if let Some(end) = end {
            prefix_pick_context(end, prefix);
        }
    }
}
