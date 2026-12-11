// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{MirrorLayout, PatternLayout};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use super::{mirror_plane, pattern, read_pattern_seed, seed_of, seeds};
use crate::extents::{named, slot};
use crate::features::{feature_id, operand_span, Kind, Listed};
use crate::layout::early_mirror_operands as mirror;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

fn read_mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let seed = seed_of(listed, slot(object, end, mirror::SEED)?)?;
    let (plane, class) = named(
        cluster,
        types,
        slot(object, end, mirror::PLANE)?,
        "mirror plane",
    )?;
    if class != "ReferencePlaneObject" {
        return Err(format!("the mirror plane object is of class {class}"));
    }
    Ok(pattern(
        seeds(&[seed])?,
        PatternLayout::Mirror(MirrorLayout {
            plane: mirror_plane(&plane)?,
            stitch_tolerance: None,
        }),
    ))
}

fn user_member_ids(object: &Object<'_>, end: usize) -> Result<Vec<u32>, String> {
    use crate::layout::early_user_pattern as layout;
    use cadmpeg_core::decode::View;
    let word = |offset| {
        View::u32_le_at(
            object.bytes,
            end.checked_add(offset)
                .ok_or("the member offset overflows")?,
        )
        .ok_or_else(|| "the user pattern list is truncated".to_owned())
    };
    if word(layout::TAG)? != layout::TAG_VALUE || word(layout::SCOPE)? != layout::SCOPE_VALUE {
        return Err("the user pattern list header does not read".to_owned());
    }
    let count =
        usize::try_from(word(layout::COUNT)?).map_err(|_| "the member count does not fit")?;
    let start = end
        .checked_add(layout::FIRST)
        .ok_or("the member offset overflows")?;
    if count == 0
        || count
            > object
                .bytes
                .len()
                .checked_sub(start)
                .ok_or("the member list is truncated")?
                / 20
    {
        return Err("the user pattern member count is invalid".to_owned());
    }
    (0..count)
        .map(|index| word(layout::FIRST + 20 * index))
        .collect()
}

fn read_user_pattern(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &CadIr,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    use crate::layout::hole_2d;
    use crate::sketches::{profile_frame, profile_members};
    use cadmpeg_ir::design::construction::{kinds, Construction};
    use cadmpeg_ir::design::names::InstanceIndex;
    use cadmpeg_ir::design::ops::body::{PatternInstances, PatternMember};
    use cadmpeg_ir::design::ops::shared::Locus;
    use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picked, Picks, Selection};
    let ids = user_member_ids(object, end)?;
    let mut picks = Vec::new();
    let mut members = Vec::new();
    let mut seed = None;
    let mut reference = None;
    let mut first_hole = None;
    let mut normal = None;
    for (index, id) in ids.into_iter().enumerate() {
        let id = seed_of(listed, id)?;
        let feature = ir
            .design
            .features
            .iter()
            .find(|f| f.id == feature_id(id))
            .ok_or("a user pattern member is not a stated feature")?;
        let FeatureOperation::Hole(hole) = &feature.definition.operation else {
            return Err("a user pattern member is not a typed hole".to_owned());
        };
        if let Some(first) = first_hole {
            if first != (&hole.shape, &hole.extent, &hole.thread, &hole.direction) {
                return Err("the user pattern hole definitions differ".to_owned());
            }
        } else {
            first_hole = Some((&hole.shape, &hole.extent, &hole.thread, &hole.direction));
        }
        let part = cluster
            .object(id)
            .ok_or("a user pattern member is absent")?;
        let (_, member_end) =
            operand_span(&part, types).ok_or("a member function does not read")?;
        let profile = slot(&part, member_end, crate::sketches::PROFILE_AFTER_NAME_SHORT)?;
        let frame = profile_frame(cluster, types, profile).ok_or("a member frame does not read")?;
        if normal.as_ref().is_some_and(|n| n != &frame.z_axis) {
            return Err("the user pattern member normals differ".to_owned());
        }
        normal = Some(frame.z_axis);
        let positions =
            profile_members(cluster, types, profile).ok_or("a member profile does not read")?;
        let points: Vec<_> = positions
            .into_iter()
            .filter_map(|id| cluster.object(id))
            .filter(|p| {
                matches!(
                    types.class_name(p.form, p.flags),
                    Some("CLSID_JHole2d" | "Hole2d Object")
                )
            })
            .collect();
        let [point] = points.as_slice() else {
            return Err("a user pattern member has no single point".to_owned());
        };
        if reference.is_none() {
            let u =
                crate::extents::real_at(point, hole_2d::X, "hole x")? * crate::extents::MM_PER_M;
            let v =
                crate::extents::real_at(point, hole_2d::Y, "hole y")? * crate::extents::MM_PER_M;
            reference = Some(Locus::Point(Box::new(Construction::<kinds::Point> {
                resolved: Some(super::finite_point(crate::extents::model_point(
                    &frame, u, v,
                ))?),
                ..crate::construction::empty()
            })));
        }
        let entity = crate::sketches::entity_id(point.id, None);
        if !ir.design.sketch_entities.iter().any(|p| p.id == entity) {
            return Err("a user pattern point is not a stated sketch entity".to_owned());
        }
        picks.push(Picked {
            target: PickTarget::SketchEntity(entity),
            context: None,
            native: None,
            domain: None,
            witness: None,
            resolved: None,
        });
        seed.get_or_insert(id);
        members.push(PatternMember {
            index: InstanceIndex(vec![
                i32::try_from(index).map_err(|_| "the instance index does not fit")?
            ]),
            features: vec![feature_id(id)],
        });
    }
    let layout = PatternLayout::Points {
        points: Selection {
            at: Anchor::Input,
            picks: Picks::Named(
                Members::new(picks).map_err(|_| "the user pattern points are invalid")?,
            ),
            native: None,
        },
        reference,
    };
    let mut operation = pattern(
        seeds(&[seed.ok_or("the user pattern has no seed")?])?,
        layout,
    );
    if let FeatureOperation::Pattern(pattern) = &mut operation {
        pattern.instances = PatternInstances::Members(members);
    }
    Ok(operation)
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Function(Some(name)) = &entry.kind else {
            continue;
        };
        let mirror = matches!(
            name.as_str(),
            "JMMirrorCopyFunction" | "JMFastMirrorFunction"
        );
        let user = name == "JMUserDefinedPatternFunction";
        if !mirror
            && !user
            && !matches!(
                name.as_str(),
                "JMSmartPatternFunction" | "JMFastPatternFunction"
            )
        {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = operand_span(&object, types) else {
            continue;
        };
        let operation = if user {
            read_user_pattern(cluster, types, listed, ir, &object, end)
        } else if mirror {
            read_mirror(cluster, types, listed, &object, end)
        } else {
            slot(&object, end, mirror::SEED)
                .and_then(|id| seed_of(listed, id))
                .and_then(|seed| read_pattern_seed(cluster, types, seed, &object, end))
        };
        match operation {
            Ok(operation) => {
                if user {
                    losses.push(SolidEdgeLossCode::FeatureEarlyUserPatternAssumed.note(
                        "the first member is assumed to be the seed; parallel equal holes are assumed to be translated copies at their stored profile points"
                    ));
                }
                if let Some(feature) = ir.design.features.iter_mut().find(|feature| feature.id == feature_id(entry.object)) {
                    feature.definition.operation = operation;
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeaturePatternUnread.note(format!(
                "the early pattern operands do not read: {reason}; the feature retains its previous operation"
            ))),
        }
    }
}

#[cfg(test)]
mod tests;
