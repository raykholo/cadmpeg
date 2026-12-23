// SPDX-License-Identifier: Apache-2.0
//! The result list of a group in an older document
//! (`docs/formats/solidedge.md` §4.2). Each occurrence and each result stores
//! its label with the byte count of that label.

use cadmpeg_core::decode::View;

use crate::layout::group_occurrences;

/// Bytes of one word.
const WORD: usize = 4;
/// The word before a label of an occurrence record, and before the form byte.
const ONE: u32 = 1;
/// The form whose entries store a `u32` label length, the label and the
/// identifier.
const FORM_WORD_LENGTH: u8 = 1;
/// The form whose entries store the identifier, a byte of four times the
/// label length, and the label.
const FORM_BYTE_LENGTH: u8 = 3;
/// The unit of the label length in [`FORM_BYTE_LENGTH`].
const BYTE_LENGTH_UNIT: u8 = 4;

/// The occurrences of a group and the objects that it lists as its results.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Results {
    /// The product of the two occurrence counts.
    pub(super) occurrences: usize,
    /// The result identifiers, in stored order.
    pub(super) ids: Vec<u32>,
}

/// A position in the bytes of a group.
struct Cursor<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl Cursor<'_> {
    fn word(&mut self) -> Option<u32> {
        let value = View::u32_le_at(self.bytes, self.at)?;
        self.at = self.at.checked_add(WORD)?;
        Some(value)
    }

    fn byte(&mut self) -> Option<u8> {
        let value = *self.bytes.get(self.at)?;
        self.at = self.at.checked_add(1)?;
        Some(value)
    }

    fn count(&mut self) -> Option<usize> {
        usize::try_from(self.word()?).ok()
    }

    /// Pass a label of `length` bytes that lies in the object.
    fn label(&mut self, length: usize) -> Option<()> {
        let end = self.at.checked_add(length)?;
        self.bytes.get(self.at..end)?;
        self.at = end;
        Some(())
    }
}

/// The result list of the group object `bytes`. `None` for another group form,
/// for no result, and where a record does not fit in the object.
pub(super) fn results(bytes: &[u8]) -> Option<Results> {
    let mut cursor = Cursor {
        bytes,
        at: group_occurrences::FIRST_COUNT,
    };
    let first = cursor.count()?;
    let occurrences = first.checked_mul(cursor.count()?)?;
    // Each record takes bytes of the object, so the object ends the loop.
    for _ in 0..occurrences {
        cursor.word()?;
        if cursor.word()? != ONE {
            return None;
        }
        let length = cursor.count()?;
        cursor.label(length)?;
    }
    if cursor.word()? != ONE {
        return None;
    }
    let form = cursor.byte()?;
    let count = cursor.count()?;
    let mut ids = Vec::new();
    match form {
        FORM_WORD_LENGTH => {
            for _ in 0..count {
                let length = cursor.count()?;
                cursor.label(length)?;
                ids.push(cursor.word()?);
            }
        }
        FORM_BYTE_LENGTH => {
            if cursor.byte()? != 0 {
                return None;
            }
            for _ in 0..count {
                ids.push(cursor.word()?);
                let length = cursor.byte()?;
                if !length.is_multiple_of(BYTE_LENGTH_UNIT) {
                    return None;
                }
                cursor.label(usize::from(length / BYTE_LENGTH_UNIT))?;
            }
        }
        _ => return None,
    }
    (occurrences > 0 && !ids.is_empty()).then_some(Results { occurrences, ids })
}

#[cfg(test)]
mod tests;
