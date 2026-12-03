// SPDX-License-Identifier: Apache-2.0
use crate::layout::thread_hole_companion_tail as thread_companion_tail;
use crate::layout::typed_reference_parameter_scope_tail as typed_tail;
/// The associated-reference count and closing-reference presence of an
/// `Assemble` scope tail longer than the 88-byte fixed form: each associated
/// reference adds eleven bytes, and a closing reference to the scope adds ten
/// (its eleven bytes replace one of the two closing zero bytes).
pub(crate) fn assemble_extended_tail(tail_length: usize) -> Option<(usize, bool)> {
    let extra = tail_length.checked_sub(88)?;
    match (extra / 11, extra % 11) {
        (associated @ 1.., 0) => Some((associated, false)),
        (associated, 10) => Some((associated, true)),
        _ => None,
    }
}

pub(crate) fn parameter_scope_tail_length_is_valid(
    kind: impl AsRef<str>,
    tail_length: usize,
) -> bool {
    let kind = kind.as_ref();
    if (80..=590).contains(&tail_length) && tail_length.is_multiple_of(2) {
        return true;
    }
    match kind {
        "Assemble" => {
            matches!(tail_length, 72 | 76 | 77 | 78 | 87)
                || assemble_extended_tail(tail_length).is_some()
        }
        "CopyPasteBodies" => tail_length == 110,
        "Hole" => matches!(tail_length, 72 | 76 | 77 | 78 | 87 | 109 | 119),
        "CoilPrimitive" => matches!(tail_length, 72 | 76 | 77 | 78 | 87 | 88),
        _ => matches!(tail_length, 72 | 76 | 77 | 78 | 87),
    }
}

/// Tail byte that begins the second marked reference of an 87- or 88-byte fixed tail.
pub(crate) const FIXED_TAIL_SECOND_REFERENCE: usize = 30;

pub(crate) fn parameter_scope_previous_history_offset(
    kind: impl AsRef<str>,
    tail_length: usize,
    rigid_group: bool,
    second_tail_reference: bool,
) -> Option<usize> {
    if kind.as_ref() == "Thread"
        && tail_length == thread_companion_tail::LEN
        && !second_tail_reference
    {
        return Some(thread_companion_tail::PREVIOUS_HISTORY_STATE);
    }
    fixed_tail_previous_history_offset(
        kind.as_ref(),
        tail_length,
        rigid_group,
        second_tail_reference,
    )
}

pub(crate) fn named_reciprocal_hole_previous_history_offset(
    tail_length: usize,
    label_units: usize,
) -> Option<usize> {
    let label_bytes = label_units.checked_mul(2)?;
    let relative = match tail_length.checked_sub(label_bytes)? {
        110 => 53,
        120 => 63,
        _ => return None,
    };
    label_bytes.checked_add(relative)
}

pub(crate) fn typed_scope_previous_history_offset(kind: &str, tail_length: usize) -> Option<usize> {
    if tail_length == typed_tail::LEN {
        Some(typed_tail::PREVIOUS_HISTORY_STATE_ID)
    } else if kind == "Assemble"
        && tail_length == typed_tail::LEN + crate::bytes::TYPED_LOCAL_REFERENCE_LEN
    {
        Some(typed_tail::PREVIOUS_HISTORY_STATE_ID + crate::bytes::TYPED_LOCAL_REFERENCE_LEN)
    } else {
        None
    }
}

pub(crate) fn fixed_tail_previous_history_offset(
    kind: &str,
    tail_length: usize,
    rigid_group: bool,
    second_tail_reference: bool,
) -> Option<usize> {
    if rigid_group && kind == "As-built" {
        return crate::records::rigid_group::OrdinaryRigidGroupTail::for_length(tail_length)
            .map(|tail| tail.previous_history);
    }
    if kind == "Assemble" {
        if let Some((associated, _)) = assemble_extended_tail(tail_length) {
            return associated.checked_mul(11)?.checked_add(41);
        }
    }
    match (kind, tail_length) {
        ("As-built", crate::layout::ordinary_rigid_group_tail_88::LEN) => {
            Some(crate::layout::ordinary_rigid_group_tail_88::PREVIOUS_HISTORY_STATE_ID)
        }
        ("Hole", 98) => Some(42),
        ("Hole", 108) => Some(52),
        ("CopyPasteBodies", 110) | ("Hole", 109) => Some(53),
        ("Hole", 119) => Some(63),
        ("CoilPrimitive", 88) => None,
        (_, 72 | 76) => Some(30),
        (_, 77 | 78) => Some(31),
        (_, 87 | 88) if second_tail_reference => Some(41),
        (_, 87) => Some(31),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extended_assembly_tail_closes_on_reference_width() {
        assert_eq!(assemble_extended_tail(99), Some((1, false)));
        assert_eq!(assemble_extended_tail(98), Some((0, true)));
        assert_eq!(assemble_extended_tail(109), Some((1, true)));
        assert_eq!(assemble_extended_tail(100), None);
    }

    #[test]
    fn named_hole_history_follows_utf16_label() {
        assert_eq!(
            named_reciprocal_hole_previous_history_offset(116, 3),
            Some(59)
        );
        assert_eq!(
            named_reciprocal_hole_previous_history_offset(126, 3),
            Some(69)
        );
        assert_eq!(named_reciprocal_hole_previous_history_offset(117, 3), None);
        assert_eq!(
            named_reciprocal_hole_previous_history_offset(116, usize::MAX),
            None
        );
    }
}
