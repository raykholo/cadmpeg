// SPDX-License-Identifier: Apache-2.0
//! The occurrences that a `CutPaste` takes away and gives no other place.
//!
//! A `CutPaste` keeps the placement carrier of its occurrence and gives it a
//! further occurrence relation. Its removal half names the relation before it.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use super::{Removal, RemoveRecord};
use crate::design::decode::rolled_back_occurrences::Relation;
use crate::records::feature::scope::DesignScopeTailFlags;

/// The occurrence relations of a stream, `None` for one that is not read.
pub(super) type Relations = BTreeMap<u64, Option<Relation>>;

/// A removal half that no decoded `CutPaste` scope states.
pub(super) struct Cut {
    pub(super) record: RemoveRecord,
    pub(super) form_assumed: bool,
    pub(super) prefix_assumed: bool,
    half: Half,
}

/// What a removal half does to the relation that it names.
enum Half {
    /// It is suppressed or rolled back.
    Inactive,
    /// It takes the relation of the placement carrier away.
    Applied {
        carrier: u32,
        state: DesignScopeTailFlags,
    },
    /// Its state, its relation or its timeline is not read.
    Unread,
}

/// Where the occurrence of a removal half stands in the current state.
#[derive(Debug, PartialEq)]
pub(super) enum Place {
    /// Another relation that an active item states gives it a place, or the
    /// half does not act.
    Stated,
    /// No relation gives it a place, and a later half of the carrier says so.
    Before,
    /// No relation gives it a place.
    None {
        carrier: u32,
        state: DesignScopeTailFlags,
    },
    /// A relation or a state that decides is not read.
    Unread,
}

/// The removal halves of a stream and the relations that its records take away.
#[derive(Default)]
pub(super) struct Cuts {
    cuts: Vec<Cut>,
    /// The relations that an active Remove or removal half names.
    pub(super) taken: BTreeSet<u64>,
    /// A record of the Remove type is not read, so it can take any relation.
    unread: bool,
}

impl Cuts {
    /// Note the relation that `removal` takes away.
    pub(super) fn take(&mut self, removal: Option<Removal>) {
        match removal {
            Some(Removal::Moved(half)) => match half {
                Some(half) => self.take(Some(*half)),
                None => self.unread = true,
            },
            Some(Removal::Applied { relation, .. }) => {
                self.taken.insert(relation);
            }
            Some(Removal::Inactive(_)) => {}
            None => self.unread = true,
        }
    }

    /// Add the removal half `half` of `record`, whose relation names `carrier`.
    pub(super) fn push(
        &mut self,
        record: RemoveRecord,
        half: Option<Box<Removal>>,
        carrier: Option<u32>,
        form_assumed: bool,
    ) {
        let mut prefix_assumed = false;
        let read = match (half.as_deref(), carrier) {
            (
                Some(&Removal::Applied {
                    state,
                    other_prefix,
                    ..
                }),
                Some(carrier),
            ) => {
                prefix_assumed = other_prefix;
                Half::Applied { carrier, state }
            }
            (Some(Removal::Inactive(_)), _) => Half::Inactive,
            _ => Half::Unread,
        };
        self.take(Some(Removal::Moved(half)));
        self.cuts.push(Cut {
            record,
            form_assumed,
            prefix_assumed,
            half: read,
        });
    }

    /// Where the occurrence of each removal half stands. `inactive` tells
    /// whether an item is suppressed or rolled back.
    pub(super) fn places(
        self,
        relations: &Relations,
        inactive: &HashMap<u64, Option<bool>>,
    ) -> Vec<(Cut, Place)> {
        let Self {
            cuts,
            taken,
            unread,
        } = self;
        let any_unread = unread || relations.values().any(Option::is_none);
        let mut without = BTreeSet::new();
        let mut out = cuts
            .into_iter()
            .rev()
            .map(|cut| {
                let (carrier, state) = match cut.half {
                    Half::Inactive => return (cut, Place::Stated),
                    Half::Unread => return (cut, Place::Unread),
                    Half::Applied { carrier, state } => (carrier, state),
                };
                let mut open = any_unread;
                for (index, relation) in relations {
                    let Some(relation) = relation else { continue };
                    if relation.carrier != carrier || taken.contains(index) {
                        continue;
                    }
                    let step = inactive.get(&u64::from(relation.step)).copied().flatten();
                    let stored = relation
                        .stores_state
                        .then_some(relation.state != [false; 2]);
                    match (stored, step) {
                        (Some(true), _) | (_, Some(true)) => {}
                        (_, Some(false)) | (Some(false), None) => return (cut, Place::Stated),
                        (None, None) => open = true,
                    }
                }
                let place = if open {
                    Place::Unread
                } else if without.insert(carrier) {
                    Place::None { carrier, state }
                } else {
                    Place::Before
                };
                (cut, place)
            })
            .collect::<Vec<_>>();
        out.reverse();
        out
    }
}

#[cfg(test)]
mod tests;
