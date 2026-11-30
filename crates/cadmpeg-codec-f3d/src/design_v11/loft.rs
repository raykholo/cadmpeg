// SPDX-License-Identifier: Apache-2.0
//! Lofts in the v11 design layer (§6.3).

use cadmpeg_ir::design::construction::kinds;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::swept::{
    Guide, Loft, LoftShape, PointSection, Section, SectionForm, Spine,
};
use cadmpeg_ir::design::options::{BodyForm, NativeOptions, SolidOutput};

use super::body::{construction, input, Source};
use super::swept;
use crate::design::feature_project::sweep_loft::loft_groups;
use crate::records::feature::extrude::DesignExtrudeOperation;
use crate::records::feature::path_features::DesignLoftConstruction;
use crate::records::topology::construction::DesignConstructionOperandGroup;
use crate::records::topology::extrude_selection::DesignOperandRole;

/// The profile section that `group` stores.
fn section(group: &DesignConstructionOperandGroup, source: &mut Source<'_>) -> Section {
    let profile = (group.role() == DesignOperandRole::PROFILE)
        .then(|| source.read.profile(source.scope, group, None))
        .flatten();
    let profile = match profile {
        Some(profile) => profile,
        None => source.members(Some(group), "a section profile"),
    };
    Section {
        form: SectionForm::Profile(profile),
        flip: None,
        seam: None,
        condition: None,
        trim_support: None,
        spine_point: None,
    }
}

/// The point section that `group` stores.
fn point(group: &DesignConstructionOperandGroup, source: &mut Source<'_>) -> PointSection {
    let selection = source.members(Some(group), "a point section");
    PointSection {
        point: construction::<kinds::Point>(vec![input(selection, None)], None),
        condition: None,
    }
}

/// A loft stores its sections in the section list of its scope body and its
/// rails in the rail list, each list naming construction-operand groups. A
/// point section is the first or the last section.
pub(super) fn loft(
    stored: &DesignLoftConstruction,
    source: &mut Source<'_>,
) -> Option<FeatureOperation> {
    let groups = source.read.groups(source.scope).to_vec();
    let assigned = loft_groups(stored, &groups).ok()?;
    let mut sections = assigned.sections;
    let is_point =
        |group: &&DesignConstructionOperandGroup| group.role() == DesignOperandRole::ROLE_0X21;
    let end = if sections.last().is_some_and(is_point) {
        sections.pop()
    } else {
        None
    };
    let start = if sections.first().is_some_and(is_point) {
        Some(sections.remove(0))
    } else {
        None
    };
    if sections.is_empty() || sections.iter().any(is_point) {
        return None;
    }
    let start = start.map(|group| point(group, source));
    let end = end.map(|group| point(group, source));
    let sections: Vec<Section> = sections
        .into_iter()
        .map(|group| section(group, source))
        .collect();
    let (spine, guides) = match assigned.rails.as_slice() {
        [rail]
            if rail.role() == DesignOperandRole::ROLE_0X7 && stored.reference_target.is_none() =>
        {
            let path = source.members(Some(*rail), "the centerline");
            (
                Some(Spine::Centerline {
                    path,
                    sections: None,
                    stations: Vec::new(),
                }),
                Vec::new(),
            )
        }
        rails => (
            None,
            rails
                .iter()
                .map(|rail| Guide {
                    path: source.members(Some(*rail), "a guide"),
                    tangency: None,
                    influence: None,
                })
                .collect(),
        ),
    };
    let body = source.read.loft_form(source.feature).or_else(|| {
        (stored.operation != DesignExtrudeOperation::NewBody).then_some(BodyForm::Solid)
    });
    if body.is_none() {
        source.unstated("the body form");
    }
    // The three-flag prefix selects the closed, ruled and linearize settings,
    // which the records do not state.
    source.unstated("the loft settings");
    Some(FeatureOperation::Loft(Box::new(Loft {
        start,
        sections,
        end,
        cross: Vec::new(),
        spine,
        guides,
        correspondence: None,
        shape: LoftShape {
            style: None,
            max_degree: None,
            rebuild: None,
            ruled: None,
            closed: None,
            relimit: None,
            merge_tangent_faces: None,
            smoothing: None,
            section_law: None,
        },
        output: SolidOutput {
            body,
            ..swept::output(super::sweep::boolean(stored.operation), None)
        },
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    })))
}
