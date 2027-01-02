// SPDX-License-Identifier: Apache-2.0
//! Active-DAG analysis, budget checks, and top-down target selection for
//! repeated-subassembly unfolding.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use cadmpeg_core::decode::{u64_from_index, DecodeContext, ResourceDimension, ResourceLimit};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::{ConstructionInput, InputReference};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Coupling, Joint, JointConnector, JointKind};
use cadmpeg_ir::design::selection::{
    MemberOrder, Members, OccurrencePath, PickContext, PickDomain, Picked, Picks, Selection,
};
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::physics::PhysicsTarget;
use cadmpeg_ir::queries::design::DesignRecords;
use cadmpeg_ir::queries::{CurrentProducts, Shows};
use cadmpeg_ir::CadIr;

use super::{MAX_UNFOLDED_NODES, MAX_UNFOLD_DEPTH};

/// Summary of the active product DAG used for pre-flight budget checks.
pub(super) struct AnalysisPlan {
    /// Repeated subassemblies needing unfolding.
    pub(super) targets: Vec<ProductDefinitionId>,
    pub(super) max_depth: Option<usize>,
    pub(super) total_new_nodes: Option<usize>,
    pub(super) total_new_features: Option<usize>,
}

/// One active placement of a definition from a root.
#[derive(Debug, Clone)]
pub(super) struct ActivePlacement {
    /// Root definition id at the top of this chain.
    pub(super) root: ProductDefinitionId,
    /// Occurrence chain from `root` down to and including the occurrence that
    /// places the target definition.
    pub(super) chain: Vec<OccurrenceId>,
    /// The `CurrentProducts` entry index shown by the last occurrence of
    /// `chain`.
    pub(super) entry: usize,
}

/// The next top-level repeated subassembly to unfold.
pub(super) struct UnfoldTarget {
    pub(super) definition: ProductDefinitionId,
    pub(super) placements: Vec<ActivePlacement>,
}

/// Pre-flight O(V + E) analysis over `CurrentProducts` without mutating `ir`.
pub(super) fn analyze(ir: &CadIr) -> AnalysisPlan {
    let products = ir.current_products();
    let records = DesignRecords::new(ir);
    let directly_active = directly_active_definitions(ir, &products, &records);

    let root_tops: Vec<usize> = products
        .tops
        .iter()
        .copied()
        .filter(|&top| products.definitions[top].stored.is_root())
        .collect();
    if root_tops.is_empty() {
        return empty_plan();
    }

    let n = products.definitions.len();
    let mut reachable: Vec<bool> = products.definitions.iter().map(|_| false).collect();
    let mut stack = root_tops.clone();
    while let Some(entry) = stack.pop() {
        if reachable[entry] {
            continue;
        }
        reachable[entry] = true;
        for occ in &products.definitions[entry].occurrences {
            match occ.state.or_as_held().shows {
                Shows::Cyclic => return empty_plan(),
                Shows::Definition(child) => {
                    if !reachable[child] {
                        stack.push(child);
                    }
                }
                Shows::Nothing(_) | Shows::Unheld => {}
            }
        }
    }

    // `CurrentProducts::definitions` places each child before its parent.
    let mut contains_relation: Vec<bool> = products.definitions.iter().map(|_| false).collect();
    for entry in 0..n {
        if !reachable[entry] {
            continue;
        }
        let def = products.definitions[entry].stored;
        let mut active = directly_active.contains(&def.id);
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                if contains_relation[child] {
                    active = true;
                }
            }
        }
        contains_relation[entry] = active;
    }

    let mut entry_counts: Vec<Option<usize>> =
        products.definitions.iter().map(|_| Some(0)).collect();
    for &top in &root_tops {
        entry_counts[top] = Some(1);
    }
    for entry in (0..n).rev() {
        if !reachable[entry] {
            continue;
        }
        let count = entry_counts[entry];
        if count == Some(0) {
            continue;
        }
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                entry_counts[child] = match (entry_counts[child], count) {
                    (Some(a), Some(b)) => a.checked_add(b),
                    _ => None,
                };
            }
        }
    }

    let mut def_counts: BTreeMap<&ProductDefinitionId, Option<usize>> = BTreeMap::new();
    let mut def_active: BTreeSet<&ProductDefinitionId> = BTreeSet::new();
    for entry in 0..n {
        if !reachable[entry] {
            continue;
        }
        let def = products.definitions[entry].stored;
        if def.is_root() {
            continue;
        }
        let slot = def_counts.entry(&def.id).or_insert(Some(0));
        *slot = match (*slot, entry_counts[entry]) {
            (Some(a), Some(b)) => a.checked_add(b),
            _ => None,
        };
        if contains_relation[entry] {
            def_active.insert(&def.id);
        }
    }

    let mut feature_counts: HashMap<&ProductDefinitionId, usize> = HashMap::new();
    for feature in &ir.design.features {
        if matches!(
            feature.definition.operation,
            FeatureOperation::Joint(_) | FeatureOperation::RigidGroup(_)
        ) {
            if let Some(owner) = records.owner_definition(feature.id.as_str()) {
                let slot = feature_counts.entry(owner).or_insert(0);
                if let Some(next) = slot.checked_add(1) {
                    *slot = next;
                }
            }
        }
    }

    let mut targets = Vec::new();
    let mut target_set: HashSet<&ProductDefinitionId> = HashSet::new();
    let mut total_new_nodes: Option<usize> = Some(0);
    let mut total_new_features: Option<usize> = Some(0);

    for (def_id, count) in &def_counts {
        let repeated = match count {
            Some(c) => *c >= 2,
            None => true,
        };
        if !repeated || !def_active.contains(def_id) {
            continue;
        }
        let Some(def) = records.definitions.get(def_id.as_str()).copied() else {
            continue;
        };
        if def.occurrences.is_empty() {
            continue;
        }
        targets.push((*def_id).clone());
        target_set.insert(*def_id);

        let extra = count.and_then(|c| c.checked_sub(1));
        let per_copy_nodes = def.occurrences.len().checked_add(1);
        let added_nodes = extra
            .zip(per_copy_nodes)
            .and_then(|(e, p)| e.checked_mul(p));
        total_new_nodes = total_new_nodes
            .zip(added_nodes)
            .and_then(|(a, b)| a.checked_add(b));

        let feats = feature_counts.get(def_id).copied().unwrap_or(0);
        let added_feats = extra.and_then(|e| e.checked_mul(feats));
        total_new_features = total_new_features
            .zip(added_feats)
            .and_then(|(a, b)| a.checked_add(b));
    }

    let mut depth: Vec<Option<usize>> = products.definitions.iter().map(|_| Some(0)).collect();
    let mut max_depth: Option<usize> = Some(0);
    for entry in 0..n {
        if !reachable[entry] {
            continue;
        }
        let mut child_max: Option<usize> = Some(0);
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                child_max = match (child_max, depth[child]) {
                    (Some(a), Some(b)) => Some(a.max(b)),
                    _ => None,
                };
            }
        }
        let own = usize::from(target_set.contains(&products.definitions[entry].stored.id));
        let here = child_max.and_then(|c| c.checked_add(own));
        depth[entry] = here;
        max_depth = match (max_depth, here) {
            (Some(a), Some(b)) => Some(a.max(b)),
            _ => None,
        };
    }

    AnalysisPlan {
        targets,
        max_depth,
        total_new_nodes,
        total_new_features,
    }
}

fn empty_plan() -> AnalysisPlan {
    AnalysisPlan {
        targets: Vec::new(),
        max_depth: Some(0),
        total_new_nodes: Some(0),
        total_new_features: Some(0),
    }
}

/// Checks depth, node count, and session entity/recursion ceilings before any
/// mutation occurs.
pub(super) fn check_budget(ctx: &DecodeContext<'_>, plan: &AnalysisPlan) -> Result<(), CodecError> {
    let max_depth = match plan.max_depth {
        Some(depth) if depth <= MAX_UNFOLD_DEPTH => depth,
        Some(depth) => {
            return Err(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
                ResourceDimension::RecursionDepth,
                u64_from_index(MAX_UNFOLD_DEPTH),
                u64_from_index(depth),
                1,
                "unfold repeated subassembly",
            )));
        }
        None => {
            return Err(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
                ResourceDimension::RecursionDepth,
                u64_from_index(MAX_UNFOLD_DEPTH),
                u64_from_index(MAX_UNFOLD_DEPTH),
                1,
                "unfold repeated subassembly",
            )));
        }
    };
    let headroom = ctx.nesting_headroom();
    if u64_from_index(max_depth) > headroom {
        return Err(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
            ResourceDimension::RecursionDepth,
            headroom,
            u64_from_index(max_depth),
            1,
            "unfold repeated subassembly",
        )));
    }
    let nodes = match plan.total_new_nodes {
        Some(nodes) if nodes <= MAX_UNFOLDED_NODES => nodes,
        Some(nodes) => {
            return Err(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
                ResourceDimension::Entities,
                u64_from_index(MAX_UNFOLDED_NODES),
                0,
                u64_from_index(nodes),
                "unfold repeated subassembly",
            )));
        }
        None => {
            return Err(CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
                ResourceDimension::Entities,
                u64_from_index(MAX_UNFOLDED_NODES),
                0,
                u64::MAX,
                "unfold repeated subassembly",
            )));
        }
    };
    let features = plan.total_new_features.ok_or_else(|| {
        CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
            ResourceDimension::Entities,
            u64_from_index(MAX_UNFOLDED_NODES),
            0,
            u64::MAX,
            "unfold repeated subassembly",
        ))
    })?;
    let total_entities = u64_from_index(nodes)
        .checked_add(u64_from_index(features))
        .ok_or_else(|| {
            CodecError::ResourceLimit(ResourceLimit::budget_exceeded(
                ResourceDimension::Entities,
                u64_from_index(MAX_UNFOLDED_NODES),
                0,
                u64::MAX,
                "unfold repeated subassembly",
            ))
        })?;
    if total_entities > 0 {
        ctx.charge_entities(total_entities, "unfold repeated subassembly")?;
    }
    Ok(())
}

/// Finds a repeated subassembly needing unfolding that has no other repeated
/// candidate anywhere above it in the active DAG, along with all its active
/// placement chains from the root.
pub(super) fn next_target(ir: &CadIr) -> Option<UnfoldTarget> {
    let products = ir.current_products();
    let records = DesignRecords::new(ir);
    let directly_active = directly_active_definitions(ir, &products, &records);

    let root_tops: Vec<usize> = products
        .tops
        .iter()
        .copied()
        .filter(|&top| products.definitions[top].stored.is_root())
        .collect();
    if root_tops.is_empty() {
        return None;
    }

    let n = products.definitions.len();
    let mut reachable: Vec<bool> = products.definitions.iter().map(|_| false).collect();
    let mut stack = root_tops.clone();
    while let Some(entry) = stack.pop() {
        if reachable[entry] {
            continue;
        }
        reachable[entry] = true;
        for occ in &products.definitions[entry].occurrences {
            match occ.state.or_as_held().shows {
                Shows::Cyclic => return None,
                Shows::Definition(child) => {
                    if !reachable[child] {
                        stack.push(child);
                    }
                }
                Shows::Nothing(_) | Shows::Unheld => {}
            }
        }
    }

    let mut contains_relation: Vec<bool> = products.definitions.iter().map(|_| false).collect();
    for entry in 0..n {
        if !reachable[entry] {
            continue;
        }
        let def = products.definitions[entry].stored;
        let mut active = directly_active.contains(&def.id);
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                if contains_relation[child] {
                    active = true;
                }
            }
        }
        contains_relation[entry] = active;
    }

    let mut entry_counts: Vec<Option<usize>> =
        products.definitions.iter().map(|_| Some(0)).collect();
    for &top in &root_tops {
        entry_counts[top] = Some(1);
    }
    for entry in (0..n).rev() {
        if !reachable[entry] || entry_counts[entry] == Some(0) {
            continue;
        }
        let count = entry_counts[entry];
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                entry_counts[child] = match (entry_counts[child], count) {
                    (Some(a), Some(b)) => a.checked_add(b),
                    _ => None,
                };
            }
        }
    }

    let mut def_counts: BTreeMap<&ProductDefinitionId, Option<usize>> = BTreeMap::new();
    let mut def_active: BTreeSet<&ProductDefinitionId> = BTreeSet::new();
    for entry in 0..n {
        if !reachable[entry] || entry_counts[entry] == Some(0) {
            continue;
        }
        let def = products.definitions[entry].stored;
        if def.is_root() {
            continue;
        }
        let slot = def_counts.entry(&def.id).or_insert(Some(0));
        *slot = match (*slot, entry_counts[entry]) {
            (Some(a), Some(b)) => a.checked_add(b),
            _ => None,
        };
        if contains_relation[entry] {
            def_active.insert(&def.id);
        }
    }

    let is_candidate = |def_id: &ProductDefinitionId| -> bool {
        let repeated = match def_counts.get(def_id).copied() {
            Some(Some(c)) => c >= 2,
            Some(None) => true,
            None => false,
        };
        repeated
            && def_active.contains(def_id)
            && records
                .definitions
                .get(def_id.as_str())
                .is_some_and(|def| !def.occurrences.is_empty())
    };

    // Mark every entry reachable strictly beneath any candidate so we always
    // unfold top-level candidates first, even in diamond or mixed-depth DAGs.
    let mut under_candidate: Vec<bool> = products.definitions.iter().map(|_| false).collect();
    for entry in (0..n).rev() {
        if !reachable[entry] {
            continue;
        }
        let mark = under_candidate[entry] || is_candidate(&products.definitions[entry].stored.id);
        if !mark {
            continue;
        }
        for occ in &products.definitions[entry].occurrences {
            if let Shows::Definition(child) = occ.state.or_as_held().shows {
                under_candidate[child] = true;
            }
        }
    }

    let mut def_under_candidate: HashSet<&ProductDefinitionId> = HashSet::new();
    for entry in 0..n {
        if reachable[entry] && under_candidate[entry] {
            def_under_candidate.insert(&products.definitions[entry].stored.id);
        }
    }

    let definition = def_counts
        .keys()
        .copied()
        .find(|def_id| is_candidate(def_id) && !def_under_candidate.contains(def_id))?
        .clone();

    let mut placements: Vec<ActivePlacement> = Vec::new();
    let mut walk: Vec<(ProductDefinitionId, Vec<OccurrenceId>, usize)> = root_tops
        .iter()
        .map(|&top| (products.definitions[top].stored.id.clone(), Vec::new(), top))
        .collect();
    while let Some((root, chain, entry)) = walk.pop() {
        for occ in products.definitions[entry].occurrences.iter().rev() {
            let Shows::Definition(child) = occ.state.or_as_held().shows else {
                continue;
            };
            let child_def = &products.definitions[child].stored.id;
            let mut child_chain = chain.clone();
            child_chain.push(occ.stored.id.clone());
            if *child_def == definition {
                placements.push(ActivePlacement {
                    root: root.clone(),
                    chain: child_chain,
                    entry: child,
                });
            } else {
                walk.push((root.clone(), child_chain, child));
            }
        }
    }

    if placements.len() < 2 {
        return None;
    }
    placements.sort_by(|a, b| a.chain.cmp(&b.chain));
    Some(UnfoldTarget {
        definition,
        placements,
    })
}

/// Identifies definitions that directly own or are entered by mechanism
/// relations (joints, mates, couplings, rigid groups, groundings, rigid
/// bodies, or articulations).
fn directly_active_definitions(
    ir: &CadIr,
    products: &CurrentProducts<'_>,
    records: &DesignRecords<'_>,
) -> BTreeSet<ProductDefinitionId> {
    let mut active = BTreeSet::new();

    for feature in &ir.design.features {
        if feature.unstated.is_some() || feature.suppressed == Some(Dimension::Literal(true)) {
            continue;
        }
        let owner = records.owner_definition(feature.id.as_str());
        match &feature.definition.operation {
            FeatureOperation::Joint(joint) => {
                if let Some(owner) = owner {
                    if !is_root_def(records, owner) {
                        active.insert(owner.clone());
                    }
                }
                for path in joint_occurrence_paths(joint) {
                    mark_traversed_prototypes(records, path, &mut active);
                }
            }
            FeatureOperation::RigidGroup(group) => {
                if let Some(owner) = owner {
                    if !is_root_def(records, owner) {
                        active.insert(owner.clone());
                    }
                }
                for path in &group.members {
                    mark_traversed_prototypes(records, path, &mut active);
                }
            }
            _ => {}
        }
    }

    for entry in &products.definitions {
        if entry.stored.is_root() {
            continue;
        }
        if entry.occurrences.iter().any(|occ| {
            let state = occ.state.or_as_held();
            !matches!(state.shows, Shows::Nothing(_)) && state.grounded.is_some()
        }) {
            active.insert(entry.stored.id.clone());
        }
    }

    let mut rigid_defs: BTreeSet<&ProductDefinitionId> = BTreeSet::new();
    for target in ir
        .model
        .rigid_bodies
        .iter()
        .map(|record| &record.target)
        .chain(ir.model.articulations.iter().map(|record| &record.root))
    {
        if let Some(path) = &target.path {
            for step in &path.0 {
                if let Some(occ_id) = step.occurrence.occurrence_id() {
                    if let Some(proto) = records.prototype(occ_id.as_str()) {
                        if let Some(def) = records.definitions.get(proto) {
                            if !def.is_root() {
                                active.insert(def.id.clone());
                            }
                        }
                    }
                }
            }
        }
        match &target.entity {
            PhysicsTarget::Occurrence { occurrence } => {
                if let Some(owner_str) = records.occurrence_owner(occurrence.as_str()) {
                    if let Some(def) = records.definitions.get(owner_str) {
                        if !def.is_root() {
                            active.insert(def.id.clone());
                        }
                    }
                }
            }
            PhysicsTarget::Definition { definition } => {
                rigid_defs.insert(definition);
            }
            PhysicsTarget::Body { .. } => {}
        }
    }
    if !rigid_defs.is_empty() {
        for entry in &products.definitions {
            if entry.stored.is_root() {
                continue;
            }
            if entry.occurrences.iter().any(|occ| {
                let state = occ.state.or_as_held();
                !matches!(state.shows, Shows::Nothing(_)) && rigid_defs.contains(state.prototype)
            }) {
                active.insert(entry.stored.id.clone());
            }
        }
    }

    active
}

fn is_root_def(records: &DesignRecords<'_>, id: &ProductDefinitionId) -> bool {
    records
        .definitions
        .get(id.as_str())
        .is_some_and(|def| def.is_root())
}

/// Marks the prototype of every non-final step of `path` (which `path` enters
/// to reach a nested occurrence), plus the owning definition of step 0 if it is
/// not a root.
fn mark_traversed_prototypes(
    records: &DesignRecords<'_>,
    path: &OccurrencePath,
    active: &mut BTreeSet<ProductDefinitionId>,
) {
    let steps: Vec<&OccurrenceId> = path
        .0
        .iter()
        .filter_map(|step| step.occurrence.occurrence_id())
        .collect();
    if let Some(first) = steps.first() {
        if let Some(owner_str) = records.occurrence_owner(first.as_str()) {
            if let Some(def) = records.definitions.get(owner_str) {
                if !def.is_root() {
                    active.insert(def.id.clone());
                }
            }
        }
    }
    if let Some((_, parents)) = steps.split_last() {
        for &occ_id in parents {
            if let Some(proto_str) = records.prototype(occ_id.as_str()) {
                if let Some(def) = records.definitions.get(proto_str) {
                    if !def.is_root() {
                        active.insert(def.id.clone());
                    }
                }
            }
        }
    }
}

/// Collects every `OccurrencePath` named by a joint's connectors, width pair,
/// or cam tip.
fn joint_occurrence_paths(joint: &Joint) -> Vec<&OccurrencePath> {
    let mut paths = Vec::new();
    for connector in &joint.connectors {
        collect_connector_paths(connector, &mut paths);
    }
    match &joint.kind {
        JointKind::Width { pair, .. } => {
            for connector in pair.as_ref() {
                collect_connector_paths(connector, &mut paths);
            }
        }
        JointKind::Coupling {
            coupling: Coupling::Cam(cam),
            ..
        } => {
            if let Some(tip) = &cam.tip {
                collect_connector_paths(tip, &mut paths);
            }
        }
        _ => {}
    }
    paths
}

fn collect_connector_paths<'a>(connector: &'a JointConnector, out: &mut Vec<&'a OccurrencePath>) {
    match connector {
        JointConnector::Frame(c) => collect_construction_paths(&c.inputs, out),
        JointConnector::Plane(c) => collect_construction_paths(&c.inputs, out),
        JointConnector::Axis(c) => collect_construction_paths(&c.inputs, out),
        JointConnector::Direction(c) => collect_construction_paths(&c.inputs, out),
        JointConnector::Point(c) => collect_construction_paths(&c.inputs, out),
        JointConnector::Entity(sel) => collect_selection_paths(sel, out),
    }
}

fn collect_construction_paths<'a>(
    inputs: &'a [ConstructionInput],
    out: &mut Vec<&'a OccurrencePath>,
) {
    for input in inputs {
        match &input.reference {
            Some(InputReference::Picks(sel)) => collect_selection_paths(sel, out),
            Some(InputReference::Built(built)) => {
                collect_construction_paths(built.view().inputs(), out);
            }
            None => {}
        }
    }
}

fn collect_selection_paths<'a, O: MemberOrder>(
    selection: &'a Selection<O>,
    out: &mut Vec<&'a OccurrencePath>,
) {
    let mut pending: Vec<&'a Picked> = match &selection.picks {
        Picks::Named(members) => members.as_slice().iter().collect(),
        Picks::Rule {
            terms,
            excluded,
            resolved,
        } => terms
            .iter()
            .chain(excluded)
            .flat_map(|term| term.seeds.as_slice())
            .chain(resolved.iter().flat_map(Members::as_slice))
            .collect(),
        Picks::Unread => Vec::new(),
    };
    while let Some(pick) = pending.pop() {
        match &pick.context {
            Some(PickContext::Occurrence(path)) => out.push(path),
            Some(PickContext::InContext { own, target, .. }) => {
                if let Some(path) = own {
                    out.push(path);
                }
                if let Some(path) = target {
                    out.push(path);
                }
            }
            Some(PickContext::Definition(_)) | None => {}
        }
        if let Some(PickDomain::Limits { start, end }) = &pick.domain {
            if let Some(start) = start {
                pending.push(start);
            }
            if let Some(end) = end {
                pending.push(end);
            }
        }
    }
}
