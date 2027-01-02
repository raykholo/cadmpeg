// SPDX-License-Identifier: Apache-2.0
//! The state that the object of an operation holds.
//!
//! `siemens_nx.md` §7.1 "**The state of an operation.**" states it.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::class_fields::{stated_signature, Signature};
use super::section_frame::SectionObjects;
use super::TypeDefinition;

/// The state byte of one feature operation. The low digit is its state. The
/// high digit is `1` where the operation follows the current feature.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct OperationState(pub(crate) u8);

impl OperationState {
    fn digits(self) -> (u8, u8) {
        (self.0 >> 4, self.0 & 0x0f)
    }

    /// `None` for a state that does not tell it.
    pub(crate) fn suppressed(self) -> Option<bool> {
        match self.digits() {
            (0 | 1, 0x01 | 0x05) => Some(false),
            (0 | 1, 0x02 | 0x03) => Some(true),
            _ => None,
        }
    }

    pub(crate) fn follows_current_feature(self) -> bool {
        self.digits().0 == 1
    }

    /// Whether the construction failed or gives a warning.
    pub(crate) fn failed(self) -> bool {
        matches!(self.digits(), (0 | 1, 0x05))
    }
}

/// The last fields of an object of the class `UGS::FEATURE_RECORD`: the kind, a
/// number in some forms, the state, two shorts, and the flags. The last one is a
/// number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Layout {
    /// Whether a short with the value 1 or 2 stands between the kind and the
    /// state.
    has_number: bool,
    flags: usize,
}

const OLDEST: Layout = Layout {
    has_number: false,
    flags: 5,
};
const NEWER: Layout = Layout {
    has_number: true,
    flags: 5,
};
const NEWEST: Layout = Layout {
    has_number: true,
    flags: 6,
};
const LAYOUTS: [Layout; 3] = [OLDEST, NEWER, NEWEST];

/// The layout of each known signature of the class.
const FORMS: [(Signature, Layout); 4] = [
    ([0xf1, 0x65, 0x41, 0x11], OLDEST),
    ([0xdb, 0xc2, 0xcc, 0xf7], NEWER),
    ([0xae, 0x8b, 0xd4, 0x30], NEWER),
    ([0x60, 0x3b, 0x4c, 0x73], NEWEST),
];

/// The largest number of one byte.
const LARGEST_NUMBER: u8 = 0x7f;
/// The largest last number in the known objects.
const LARGEST_KNOWN: u8 = 0x01;

impl Layout {
    /// The state in `object`. `None` where one of the fields around it has
    /// another value than in every known object. The last number can be up to
    /// `largest`.
    fn state(self, object: &[u8], largest: u8) -> Option<OperationState> {
        let flags = object.len().checked_sub(self.flags)?;
        let (rest, flags) = object.split_at_checked(flags)?;
        let (last, flags) = flags.split_last()?;
        let (rest, [first, second]) = rest.split_last_chunk()?;
        let (state, rest) = rest.split_last()?;
        let rest = if self.has_number {
            let (number, rest) = rest.split_last()?;
            matches!(number, 0x01 | 0x02).then_some(rest)?
        } else {
            rest
        };
        let fits = matches!(rest.last(), Some(0x01 | 0x03))
            && matches!(first, 0x01..=0x04)
            && matches!(second, 0x01..=0x04)
            && flags.iter().all(|flag| *flag <= 1)
            && *last <= largest;
        // A short of one byte is below 80.
        (fits && state.is_ascii()).then_some(OperationState(*state))
    }
}

/// The states of the operations of a section.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct OperationStates {
    /// The state of each operation. One has none where its object does not fit.
    pub(crate) states: Vec<Option<OperationState>>,
    /// Whether the signature of the class is not known, and the layout is the
    /// one that fits every operation.
    pub(crate) form_assumed: bool,
}

/// The states of the operations whose headers lie at `headers` in `section`.
/// `types` are the classes of the section.
pub(crate) fn operation_states(
    types: &[TypeDefinition<'_>],
    section: &[u8],
    headers: &[usize],
) -> OperationStates {
    let signature = stated_signature(types, "UGS::FEATURE_RECORD");
    let objects = signature.and_then(|_| SectionObjects::parse(section));
    let states = |layout: Layout, largest| {
        let states = headers.iter().map(|header| {
            let object = objects.as_ref()?.containing(*header)?;
            layout.state(object, largest)
        });
        states.collect::<Vec<_>>()
    };
    let known = FORMS.iter().find(|(known, _)| Some(*known) == signature);
    if let Some((_, layout)) = known {
        return OperationStates {
            states: states(*layout, LARGEST_NUMBER),
            form_assumed: false,
        };
    }
    // The values choose the layout, so each one must be a known value.
    let fitting = LAYOUTS
        .into_iter()
        .map(|layout| states(layout, LARGEST_KNOWN))
        .filter(|states| states.iter().all(Option::is_some));
    super::unique_candidate(fitting).map_or_else(
        || OperationStates {
            states: vec![None; headers.len()],
            form_assumed: false,
        },
        |states| OperationStates {
            states,
            form_assumed: true,
        },
    )
}

#[cfg(test)]
mod tests;
