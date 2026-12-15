// SPDX-License-Identifier: Apache-2.0
//! Registered origin axes whose component frame is read as the document frame.

use cadmpeg_ir::design::construction::{kinds, Construction, InputReference};
use cadmpeg_ir::design::selection::{Anchor, Members, PickTarget, Picks, PrincipalEntity};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::{integer_native_record, FeatureWalker};
use crate::loss::F3dLossCode;

impl FeatureWalker<'_> {
    pub(super) fn origin_axis(&mut self, axis: &mut Construction<kinds::Axis>) {
        let Some(value) = &axis.resolved else {
            return;
        };
        if value.origin != FinitePoint3::ZERO {
            return;
        }
        let [input] = axis.inputs.as_mut_slice() else {
            return;
        };
        let Some(InputReference::Picks(selection)) = &mut input.reference else {
            return;
        };
        if selection.at != Anchor::Input {
            return;
        }
        let Picks::Named(members) = &mut selection.picks else {
            return;
        };
        let [pick] = members.as_slice() else {
            return;
        };
        if pick.target != (PickTarget::Native { within: None })
            || pick.context.is_some()
            || pick.resolved.is_some()
            || pick.resolution.is_some()
        {
            return;
        }
        let Some(record) = integer_native_record(pick) else {
            return;
        };
        let Some(Some(ordinal)) =
            self.slots
                .origin_axes
                .get(&(self.stream, self.scope_record_index, record))
        else {
            return;
        };
        let (direction, entity) = match ordinal {
            0 => (UnitVector3::X_AXIS, PrincipalEntity::XAxis),
            1 => (UnitVector3::Y_AXIS, PrincipalEntity::YAxis),
            2 => (UnitVector3::Z_AXIS, PrincipalEntity::ZAxis),
            _ => return,
        };
        if value.direction != direction && value.direction != direction.negated() {
            return;
        }
        let mut pick = pick.clone();
        pick.target = PickTarget::Principal {
            entity,
            container: None,
        };
        let Ok(updated) = Members::new(vec![pick]) else {
            return;
        };
        *members = updated;
        self.changed = true;
        self.marks.push(super::Mark {
            feature: self.feature.clone(),
            field: "value.axis.inputs.0.reference.value.picks.value.0.target".to_owned(),
            exactness: cadmpeg_ir::Exactness::Inferred,
        });
        self.unresolved.push((
            F3dLossCode::FeatureRevolveOriginAxisAssumed,
            "the registered origin axis of the input selection is read in the document frame because its decoded axis has the same principal carrier; the component origin frame is assumed to equal the document frame".to_owned(),
        ));
    }
}
