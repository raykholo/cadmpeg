// SPDX-License-Identifier: Apache-2.0
//! Attach unique input-state faces to face-removal picks.

use cadmpeg_core::decode::ResourceLimits;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::refs::{EntityRef, Evaluated, Member, Position};
use cadmpeg_ir::design::selection::{Anchor, PickTarget, Picks};
use cadmpeg_ir::CadIr;

use super::{records::Records, states::Scope};

pub(super) fn bind(
    ir: &mut CadIr,
    records: &Records,
    scope: &Scope,
    spaces: &std::collections::BTreeMap<cadmpeg_ir::features::FeatureId, String>,
    limits: &ResourceLimits,
) {
    let mut updates = Vec::new();
    let mut previous = None;
    for member in &scope.members {
        let Member::Feature(feature) = member else {
            previous = None;
            continue;
        };
        let position = previous.replace(Position::After(member.clone()));
        let Some(position) = position else { continue };
        let Some(projected) = ir.design.features.iter().find(|item| &item.id == feature) else {
            continue;
        };
        let FeatureOperation::DeleteFaces(delete) = &projected.definition.operation else {
            continue;
        };
        if delete.faces.at != Anchor::Input {
            continue;
        }
        let Picks::Named(picks) = &delete.faces.picks else {
            continue;
        };
        let Some((stream, record)) = scope.items.get(feature) else {
            continue;
        };
        let mut native_scopes = records.design_parameter_scopes.iter().filter(|native| {
            crate::ids::native_stream(&native.id) == Some(stream.as_str())
                && u64::from(native.record_index) == *record
        });
        let Some(native_scope) = native_scopes.next() else {
            continue;
        };
        if native_scopes.next().is_some() {
            continue;
        }
        let Some(space) = spaces.get(feature) else {
            continue;
        };
        let Some(state_id) = native_scope.previous_history_state_id() else {
            continue;
        };
        let mut evaluations = ir.design.evaluations.iter().filter(|evaluation| {
            evaluation.scope == scope.definition
                && evaluation.of == Evaluated::State(position.clone())
        });
        let Some(evaluation) = evaluations.next() else {
            continue;
        };
        if evaluations.next().is_some() {
            continue;
        }
        let Ok(state) = ir.resolved_evaluation_state(&evaluation.id, limits) else {
            continue;
        };
        for (index, pick) in picks.as_slice().iter().enumerate() {
            if !matches!(pick.target, PickTarget::Native { within: None })
                || pick.resolved.is_some()
            {
                continue;
            }
            let Some(name) = &pick.native else { continue };
            let NativeNameValue::Integers(names) = &name.value else {
                continue;
            };
            let [operand_record] = names.as_slice() else {
                continue;
            };
            let mut operands = records.design_face_operands.iter().filter(|operand| {
                crate::ids::native_stream(&operand.id) == Some(stream.as_str())
                    && operand.scope_record_index == native_scope.record_index
                    && i64::from(operand.record_index()) == *operand_record
            });
            let Some(operand) = operands.next() else {
                continue;
            };
            if operands.next().is_some() {
                continue;
            }

            if !native_scope
                .input_states
                .iter()
                .any(|state| state.state_id == state_id)
            {
                continue;
            }
            if let Some(face) =
                resolved_face(&state.records().faces, space, &operand.resolved_face_slots)
            {
                updates.push((feature.clone(), index, EntityRef::Face(face)));
            }
        }
    }
    for (feature, index, face) in updates {
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|item| item.id == feature)
        else {
            continue;
        };
        let FeatureOperation::DeleteFaces(delete) = &mut feature.definition.operation else {
            continue;
        };
        let Picks::Named(picks) = &mut delete.faces.picks else {
            continue;
        };
        let mut members = picks.as_slice().to_vec();
        members[index].resolved = Some(vec![face]);
        if let Ok(replacement) = cadmpeg_ir::design::selection::Members::new(members) {
            *picks = replacement;
        }
    }
}

fn resolved_face(
    faces: &[cadmpeg_ir::topology::Face],
    space: &str,
    slots: &[i64],
) -> Option<cadmpeg_ir::ids::FaceId> {
    let [slot] = slots else { return None };
    unique_face(faces, space, *slot)
}

fn unique_face(
    faces: &[cadmpeg_ir::topology::Face],
    space: &str,
    slot: i64,
) -> Option<cadmpeg_ir::ids::FaceId> {
    let stem = if space.ends_with('/') { "brep:" } else { "" };
    let suffix = format!("{space}{stem}entity#{slot}");
    let mut matches = faces.iter().filter(|face| face.id.as_str() == suffix);
    let face = matches.next()?;
    matches.next().is_none().then(|| face.id.clone())
}

#[cfg(test)]
mod tests {
    use super::{resolved_face, unique_face};

    fn face(id: &str) -> cadmpeg_ir::topology::Face {
        cadmpeg_core::serde_erase::json::from_value(cadmpeg_core::json!({"id": id, "shell":"shell", "surface":"surface", "sense":"forward", "loops": {"kind":"unspecified", "loops":[]}})).unwrap()
    }

    #[test]
    fn input_slot_requires_one_face_in_the_bound_history_namespace() {
        let a = face("f3d:brep/a/brep:entity#12");
        let b = face("f3d:brep/b/brep:entity#12");
        assert_eq!(
            unique_face(std::slice::from_ref(&a), "f3d:brep/a/", 12),
            Some(a.id.clone())
        );
        assert_eq!(
            unique_face(&[a.clone(), a, b.clone()], "f3d:brep/a/", 12),
            None
        );
        assert_eq!(
            unique_face(&[face("f3d:brep:entity#112")], "f3d:brep:", 12),
            None
        );
        assert_eq!(unique_face(&[b], "f3d:brep/a/", 12), None);
        assert_eq!(unique_face(&[], "f3d:brep:", 12), None);
    }
    #[test]
    fn unresolved_and_multiple_recipe_slots_keep_the_native_pick() {
        let faces = [face("f3d:brep:entity#12")];
        assert_eq!(resolved_face(&faces, "f3d:brep:", &[]), None);
        assert_eq!(resolved_face(&faces, "f3d:brep:", &[12, 13]), None);
        assert_eq!(
            resolved_face(&faces, "f3d:brep:", &[12]),
            Some(faces[0].id.clone())
        );
    }
}
