// SPDX-License-Identifier: Apache-2.0
//! The operand slots of an extruded feature that the decoder does not read
//! (`docs/formats/solidedge.md` §6.1).

use cadmpeg_core::decode::View;

use crate::layout::unread_extent_slots;

/// The two words before the identifier of a parameter slot that names an object.
const SLOT_MARKER: [u32; 2] = [16, 0x8000_0000];
/// Bytes from the first marker word to the second, and to the identifier.
const MARKER_BYTES: [usize; 2] = [4, 8];

/// The unread slots that name an object, as bytes after the function name of
/// the feature object `bytes`. The name ends at `end`, with the shift of
/// several profiles added. `limited` is whether the extent has kind `15`, and
/// `sheet` whether the feature is a sheet-metal cutout.
pub(super) fn named(bytes: &[u8], end: usize, limited: bool, sheet: bool) -> Vec<usize> {
    [
        (unread_extent_slots::OPERAND_212, true),
        (unread_extent_slots::OPERAND_352, !sheet),
        (unread_extent_slots::OPERAND_380, !limited),
        (unread_extent_slots::OPERAND_408, true),
    ]
    .into_iter()
    .filter(|(after, applies)| *applies && names_object(bytes, end, *after))
    .map(|(after, _)| after)
    .collect()
}

fn names_object(bytes: &[u8], end: usize, after: usize) -> bool {
    let [second, identifier] = MARKER_BYTES;
    let Some(at) = end
        .checked_add(after)
        .and_then(|at| at.checked_sub(identifier))
    else {
        return false;
    };
    let word = |offset: usize| {
        at.checked_add(offset)
            .and_then(|at| View::u32_le_at(bytes, at))
    };
    [word(0), word(second)] == SLOT_MARKER.map(Some) && word(identifier).is_some_and(|id| id != 0)
}

#[cfg(test)]
mod tests {
    use super::named;

    const END: usize = 30;

    const MARKER: [u32; 2] = [16, 0x8000_0000];

    /// A feature object whose slots at `slots` hold two marker words and an
    /// identifier.
    fn object(slots: &[(usize, [u32; 2], u32)]) -> Vec<u8> {
        let mut bytes = vec![0_u8; END + 412];
        for (after, [first, second], id) in slots {
            for (at, word) in [(after - 8, first), (after - 4, second), (*after, id)] {
                bytes[END + at..END + at + 4].copy_from_slice(&word.to_le_bytes());
            }
        }
        bytes
    }

    #[test]
    fn a_marked_slot_with_an_identifier_names_an_object() {
        let all = [212, 352, 380, 408];
        let bytes = object(&all.map(|after| (after, MARKER, 9)));
        assert_eq!(named(&bytes, END, false, false), all);
        assert_eq!(named(&bytes[..END + 300], END, false, false), [212]);
        for (marker, id) in [(MARKER, 0), ([16, 0], 9), ([0, 0x8000_0000], 9)] {
            let bytes = object(&all.map(|after| (after, marker, id)));
            assert_eq!(named(&bytes, END, false, false), [0_usize; 0]);
        }
    }

    #[test]
    fn known_uses_of_a_slot_are_not_unread() {
        let bytes = object(&[(352, MARKER, 9), (380, MARKER, 9)]);
        assert_eq!(named(&bytes, END, true, false), [352]);
        assert_eq!(named(&bytes, END, false, true), [380]);
    }
}
