// SPDX-License-Identifier: Apache-2.0
//! The draft words of an extrusion's block.
//!
//! The words follow the block's f64: whether each travel direction has a
//! draft, then whether the draft of each direction is outward. A drafted
//! block holds the display dimension of its draft angle in its pointer slot.

use super::extrusion_start::object_pointer_at;
use crate::layout::extrusion_draft_words as words;
use cadmpeg_core::decode::View;

/// The draft that an extrusion's block states: for each travel direction,
/// `None` without a draft, else whether the draft is outward.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct ExtrusionDraft {
    pub(crate) first: Option<bool>,
    pub(crate) second: Option<bool>,
}

/// The draft of the one drafted block inside `span` of the lane payload.
/// `None` where the span holds no such block or several.
pub(crate) fn extrusion_draft(
    payload: &[u8],
    span: std::ops::Range<usize>,
) -> Option<ExtrusionDraft> {
    let end = span.end.min(payload.len());
    // The lead overlaps itself at three bytes, so every offset is a candidate.
    let mut drafts = payload
        .get(span.start..end)?
        .windows(words::LEN)
        .filter_map(draft_at);
    let draft = drafts.next()?;
    drafts.next().is_none().then_some(draft)
}

/// The draft that `block`, the bytes of a block from its lead to its pointer
/// slot, states. A word other than `0` and `1` has no reading.
fn draft_at(block: &[u8]) -> Option<ExtrusionDraft> {
    let word = |at: usize| match View::u32_le_at(block, at)? {
        0 => Some(false),
        1 => Some(true),
        _ => None,
    };
    if !block.starts_with(&words::LEAD_VALUE)
        || !View::f64_le_at(block, words::SURFACE_OFFSET)?.is_finite()
        || block[words::ZEROS..words::POINTER_SLOT]
            .iter()
            .any(|byte| *byte != 0)
        || !object_pointer_at(block, words::POINTER_SLOT)
    {
        return None;
    }
    let first = word(words::FIRST_DRAFT)?;
    let second = word(words::SECOND_DRAFT)?;
    let outward = [word(words::FIRST_OUTWARD)?, word(words::SECOND_OUTWARD)?];
    (first || second).then_some(ExtrusionDraft {
        first: first.then_some(outward[0]),
        second: second.then_some(outward[1]),
    })
}

#[cfg(test)]
mod tests {
    use super::{extrusion_draft, ExtrusionDraft};

    /// A class token of the display dimension in the pointer slot.
    const DIMENSION: [u8; 2] = [0x4f, 0x82];

    /// A 76-byte block up to its pointer slot, which opens with `lead`.
    fn block(lead: [u8; 4], words: [u32; 4], slot: [u8; 2]) -> Vec<u8> {
        let mut bytes = lead.to_vec();
        bytes.extend_from_slice(&[0, 1, 0, 0]);
        bytes.extend_from_slice(&0.0_f64.to_le_bytes());
        for word in words {
            bytes.extend_from_slice(&word.to_le_bytes());
        }
        bytes.extend_from_slice(&[0; 8]);
        bytes.extend_from_slice(&slot);
        bytes
    }

    const PLAIN: [u8; 4] = [0, 0, 1, 0];

    fn read(blocks: &[Vec<u8>]) -> Option<ExtrusionDraft> {
        let payload = blocks.concat();
        extrusion_draft(&payload, 0..payload.len())
    }

    #[test]
    fn a_drafted_block_states_each_direction() {
        for (words, first, second) in [
            ([1, 0, 0, 0], Some(false), None),
            ([1, 0, 1, 0], Some(true), None),
            ([1, 1, 0, 1], Some(false), Some(true)),
            ([1, 1, 1, 1], Some(true), Some(true)),
        ] {
            assert_eq!(
                read(&[block(PLAIN, words, DIMENSION)]),
                Some(ExtrusionDraft { first, second })
            );
        }
    }

    /// The block of an end at a face follows two face identifiers in place of
    /// its first five bytes, and the 74-byte block follows a value.
    #[test]
    fn the_bytes_before_the_lead_do_not_matter() {
        for lead in [[0, 0x71, 0, 0], [0x7a, 0xbf, 1, 0]] {
            assert_eq!(
                read(&[block(lead, [1, 0, 1, 0], DIMENSION)]),
                Some(ExtrusionDraft {
                    first: Some(true),
                    second: None
                })
            );
        }
    }

    #[test]
    fn a_word_other_than_zero_and_one_has_no_reading() {
        for at in 0..4 {
            let mut words = [1, 1, 0, 0];
            words[at] = 2;
            assert_eq!(read(&[block(PLAIN, words, DIMENSION)]), None);
        }
    }

    #[test]
    fn a_block_without_a_draft_or_a_dimension_states_none() {
        assert_eq!(read(&[block(PLAIN, [0, 0, 1, 1], DIMENSION)]), None);
        assert_eq!(read(&[block(PLAIN, [1, 0, 0, 0], [0, 0])]), None);
    }

    #[test]
    fn two_drafted_blocks_have_no_reading() {
        let one = block(PLAIN, [1, 0, 0, 0], DIMENSION);
        let undrafted = block(PLAIN, [0, 0, 0, 0], [0, 0]);
        assert_eq!(read(&[one.clone(), one.clone()]), None);
        assert_eq!(
            read(&[undrafted, one]),
            Some(ExtrusionDraft {
                first: Some(false),
                second: None
            })
        );
    }

    #[test]
    fn a_block_outside_the_span_is_not_read() {
        let payload = block(PLAIN, [1, 0, 0, 0], DIMENSION);
        assert_eq!(extrusion_draft(&payload, 0..payload.len() - 1), None);
        assert_eq!(extrusion_draft(&payload, 5..payload.len()), None);
    }
}
