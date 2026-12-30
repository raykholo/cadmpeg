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
        relation: u64,
        carrier: u32,
        state: DesignScopeTailFlags,
        listed: bool,
    },
    /// Its state or its relation is not read.
    Unread,
}

/// What the stream tells of the relation that a removal half names.
pub(super) struct Source {
    /// The placement carrier of the relation, when the relation is read.
    pub(super) carrier: Option<u32>,
    /// Whether a timeline lists the removal half.
    pub(super) listed: bool,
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
    /// A relation or a state that decides is not read, or the records of the
    /// stream contradict each other.
    Unread,
}

/// The removal halves of a stream and the relations that its records take away.
#[derive(Default)]
pub(super) struct Cuts {
    cuts: Vec<Cut>,
    /// The relations that an active Remove or removal half names.
    taken: BTreeSet<u64>,
    /// The relations that an active record names which no timeline lists, or
    /// whose relation is not read.
    doubtful: BTreeSet<u64>,
    /// A record of the Remove type is not read, so it can take any relation.
    unread: bool,
}

impl Cuts {
    /// Note the relation that `removal` takes away. `certain` tells whether
    /// the stream states that it acts.
    pub(super) fn take(&mut self, removal: Option<Removal>, certain: bool) {
        match removal {
            Some(Removal::Moved(half)) => match half {
                Some(half) => self.take(Some(*half), certain),
                None => self.unread = true,
            },
            Some(Removal::Applied { relation, .. }) => {
                if certain {
                    self.taken.insert(relation);
                } else {
                    self.doubtful.insert(relation);
                }
            }
            Some(Removal::Inactive(_)) => {}
            None => self.unread = true,
        }
    }

    /// Add the removal half `half` of `record`, which names `source`.
    pub(super) fn push(
        &mut self,
        record: RemoveRecord,
        half: Option<Box<Removal>>,
        source: Source,
        form_assumed: bool,
    ) {
        let Source { carrier, listed } = source;
        let mut prefix_assumed = false;
        let read = match (half.as_deref(), carrier) {
            (
                Some(&Removal::Applied {
                    relation,
                    state,
                    other_prefix,
                    ..
                }),
                Some(carrier),
            ) => {
                prefix_assumed = other_prefix;
                Half::Applied {
                    relation,
                    carrier,
                    state,
                    listed,
                }
            }
            (Some(Removal::Inactive(_)), _) => Half::Inactive,
            _ => Half::Unread,
        };
        self.take(Some(Removal::Moved(half)), listed && carrier.is_some());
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
            doubtful,
            unread,
        } = self;
        let any_unread = unread || relations.values().any(Option::is_none);
        let mut without = BTreeSet::new();
        let mut out = cuts
            .into_iter()
            .rev()
            .map(|cut| {
                let (own, carrier, state, listed) = match cut.half {
                    Half::Inactive => return (cut, Place::Stated),
                    Half::Unread => return (cut, Place::Unread),
                    Half::Applied {
                        relation,
                        carrier,
                        state,
                        listed,
                    } => (relation, carrier, state, listed),
                };
                let mut open = any_unread;
                for (index, relation) in relations {
                    let Some(relation) = relation else { continue };
                    if relation.carrier != carrier || *index == own || taken.contains(index) {
                        continue;
                    }
                    if doubtful.contains(index) {
                        open = true;
                        continue;
                    }
                    let step = inactive.get(&u64::from(relation.step)).copied().flatten();
                    let stored = relation
                        .stores_state
                        .then_some(relation.state != [false; 2]);
                    match (stored, step) {
                        (Some(true), None | Some(true)) | (None, Some(true)) => {}
                        (Some(false), None | Some(false)) | (None, Some(false)) => {
                            return (cut, Place::Stated)
                        }
                        (None, None) | (Some(true), Some(false)) | (Some(false), Some(true)) => {
                            open = true;
                        }
                    }
                }
                let place = if open || !listed {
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
