// SPDX-License-Identifier: Apache-2.0
//! The bodies that a step picks by their `ATOM_ID_2001` identities.

use std::collections::BTreeSet;

use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::{Members, PickTarget, Picked, Picks, SetSelection};

use super::{one, Resolve};

impl Resolve<'_> {
    /// Resolve the bodies of `selection` where each pick names exactly one
    /// body of the state and no two picks name the same body.
    pub(super) fn picked_bodies(&mut self, selection: &mut SetSelection) {
        let Picks::Named(members) = &mut selection.picks else {
            return;
        };
        let picks = members.as_slice().iter().map(|pick| {
            let mut picked = pick.clone();
            picked.resolved = Some(vec![self.identified_body(pick)?]);
            Some(picked)
        });
        let Some(picks) = picks.collect::<Option<Vec<_>>>() else {
            return;
        };
        let distinct = picks
            .iter()
            .flat_map(|pick| pick.resolved.iter().flatten())
            .collect::<BTreeSet<_>>();
        if distinct.len() != picks.len() {
            return;
        }
        if let Ok(picks) = Members::new(picks) {
            *members = picks;
            self.stated = true;
        }
    }

    /// The one body of the state that carries the identity `pick` stores.
    fn identified_body(&self, pick: &Picked) -> Option<EntityRef> {
        if !matches!(pick.target, PickTarget::Native { .. }) {
            return None;
        }
        let native = pick.native.as_ref()?;
        if !matches!(&native.value, NativeNameValue::Integers(values) if values.len() == 1) {
            return None;
        }
        let bodies = self.state.records.bodies.iter();
        one(bodies
            .map(|body| EntityRef::Body(body.id.clone()))
            .filter(|body| {
                let entry = self.state.names.get(body);
                entry.is_some_and(|entry| entry.native.as_ref() == Some(native))
            }))
    }
}

#[cfg(test)]
mod tests;
