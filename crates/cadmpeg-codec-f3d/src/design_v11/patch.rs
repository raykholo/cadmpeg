// SPDX-License-Identifier: Apache-2.0
//! Surface patches in the v11 design layer (§6.4).

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::surface::{Patch, PatchBounds, PatchEdge};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions, SectionCondition, SheetOutput};
use cadmpeg_ir::design::selection::Unordered;
use cadmpeg_ir::scalar::PositiveReal;

use super::body::Source;
use crate::records::feature::surface_ops::{
    DesignPatchContinuity, DesignSurfacePatchBoundary, DesignSurfacePatchNormalState,
};
use crate::records::topology::construction::DesignConstructionOperandGroup;
use crate::records::topology::extrude_selection::DesignOperandRole;

/// The stored tangent weight that selects the default weight.
const DEFAULT_WEIGHT_SENTINEL: f64 = -1.0;
/// The weight of a tangent or curvature boundary that stores the sentinel.
const DEFAULT_WEIGHT: f64 = 0.5;

/// How the patch meets the edge that `boundary` stores. A tangent or curvature
/// boundary names no support face in its settings record.
fn condition(boundary: &DesignSurfacePatchBoundary) -> SectionCondition {
    let weight = || {
        let stored = boundary.scale.get();
        PositiveReal::new(if stored == DEFAULT_WEIGHT_SENTINEL {
            DEFAULT_WEIGHT
        } else {
            stored
        })
        .map(Dimension::Literal)
    };
    match boundary.continuity {
        DesignPatchContinuity::Connected => SectionCondition::Free { support: None },
        DesignPatchContinuity::Tangent => SectionCondition::Tangent {
            support: None,
            weight: weight(),
            flip: None,
        },
        DesignPatchContinuity::Curvature => SectionCondition::Curvature {
            support: None,
            weight: weight(),
            flip: None,
        },
        DesignPatchContinuity::Unknown(_) => {
            SectionCondition::Native(cadmpeg_core::nonblank_literal!("f3d:patch-continuity"))
        }
    }
}

/// A patch stores one body group per boundary segment, each followed by the
/// settings record that its `rPatchModelRef` names, and the groups of the
/// elements it passes through.
pub(super) fn patch(source: &mut Source<'_>) -> Option<FeatureOperation> {
    let scope = source.scope;
    let groups = source.read.groups(scope).to_vec();
    let named = |record: u32, role: DesignOperandRole| {
        groups
            .iter()
            .copied()
            .find(|group| group.record_index == record && group.role() == role)
    };
    let boundaries = scope.surface_patch_boundaries();
    let bounds = if boundaries.is_empty() {
        match groups.as_slice() {
            [group] if group.role() == DesignOperandRole::BODIES_A => PatchBounds::Loops {
                outer: vec![PatchEdge {
                    curve: source.members(Some(*group), "the boundary curves"),
                    condition: None,
                }],
                inner: Vec::new(),
            },
            [group] if group.role() == DesignOperandRole::PROFILE => {
                let profile = source.read.profile(scope, group, None);
                PatchBounds::Profile(match profile {
                    Some(profile) => profile,
                    None => source.members(Some(*group), "the boundary profile"),
                })
            }
            _ => return None,
        }
    } else {
        let mut outer = Vec::new();
        let mut supported = false;
        for boundary in boundaries {
            let group = named(boundary.model_reference, DesignOperandRole::BODIES_A)?;
            supported |= boundary.continuity != DesignPatchContinuity::Connected;
            outer.push(PatchEdge {
                curve: source.members(Some(group), "a boundary curve"),
                condition: Some(condition(boundary)),
            });
        }
        if supported {
            source.unstated("the support faces of the boundary conditions");
        }
        PatchBounds::Loops {
            outer,
            inner: Vec::new(),
        }
    };
    let mut passing = Vec::new();
    for record in scope
        .surface_patch_selection()
        .map_or(&[][..], |selection| selection.interior_groups.as_slice())
    {
        let group: &DesignConstructionOperandGroup = named(*record, DesignOperandRole::ROLE_0X21)?;
        passing.extend(group.members().iter().map(|member| member.value));
    }
    let passing = (!passing.is_empty())
        .then(|| source.records::<Unordered>(passing, "the elements the patch passes through"));
    let mut source_settings = NativeOptions::new();
    match scope.surface_patch_normal() {
        Some(DesignSurfacePatchNormalState::Explicit { reversed }) => {
            source_settings.insert(
                cadmpeg_ir::codec_name!("f3d:reverse_normal"),
                NativeOption::Bool(Dimension::Literal(reversed.value)),
            );
        }
        Some(DesignSurfacePatchNormalState::Unsupported) => {
            source.unstated("the surface normal");
        }
        None => {}
    }
    source.unstated("the patch output and its planar and simplified settings");
    Some(FeatureOperation::Patch(Box::new(Patch {
        bounds,
        passing,
        planar: None,
        simplified: None,
        output: SheetOutput {
            solid: None,
            boolean: None,
        },
        native_options: NativeOptions::new(),
        source_settings,
    })))
}
