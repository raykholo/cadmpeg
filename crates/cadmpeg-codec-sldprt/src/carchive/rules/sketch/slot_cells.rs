// SPDX-License-Identifier: Apache-2.0
//! The handle cells of an `sgSlot_c` whose handles write no last u32.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::Reader;
use super::super::feature::objat;

/// The handle objects of a slot.
const CELLS: usize = 6;
/// The bytes of a handle's u16 index.
const INDEX: usize = 2;
/// The bytes of the i32 after it.
const MARK: usize = 4;
/// The i32 `-1` or `-2` that a handle writes there.
const MARKS: [u32; 2] = [0xffff_ffff, 0xffff_fffe];

/// Whether six packed handle cells stand at `at`: each an object tag, a u16 index and i32 `-1` or
/// `-2`, and the next cell at once.
pub(super) fn packed_at(reader: &Reader<'_>, at: usize) -> bool {
    let end = (0..CELLS).try_fold(at, |cell, _| {
        if !objat(reader, cell) {
            return None;
        }
        let mark_at = reader.body_at(cell).ok()?.checked_add(INDEX)?;
        let mark = reader.pu32(mark_at).ok()?;
        MARKS
            .contains(&mark)
            .then(|| mark_at.checked_add(MARK))
            .flatten()
    });
    end.is_some()
}

#[cfg(test)]
mod tests {
    use crate::carchive::rules::sketch::slot;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    const PACKED_VERSION: u32 = 4_700;
    const WORDED_VERSION: u32 = 12_000;
    const NEXT: &str = "00*4 11*8";
    const LEFT: usize = 12;

    /// The bytes left after a slot with a head of `head` bytes and six cells that end with `cell`.
    fn left(version: u32, head: usize, cell: &str) -> Option<usize> {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("u32:0 u32:1 ff*2 07 00 00*{}", head - 4),
        );
        for index in 0..6 {
            push_fields(&mut bytes, &format!("01 80 u16:{index} {cell}"));
        }
        push_fields(&mut bytes, NEXT);
        let classes = HashMap::from([(1, "sgLineHandle".into())]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            slot(reader).ok().map(|_| bytes.len() - reader.p)
        })
    }

    #[test]
    fn a_slot_with_packed_cells_reads_all_six_after_its_short_head() {
        assert_eq!(left(PACKED_VERSION, 64, "ff*4"), Some(LEFT));
        assert_eq!(left(PACKED_VERSION, 64, "i32:-2"), Some(LEFT));
    }

    #[test]
    fn a_slot_with_worded_cells_keeps_its_end() {
        assert_eq!(left(WORDED_VERSION, 64, "ff*4 00*4"), Some(LEFT));
        assert_eq!(left(WORDED_VERSION, 72, "ff*4 00*4"), Some(LEFT));
    }

    #[test]
    fn a_packed_cell_without_its_minus_one_is_refused() {
        assert_eq!(left(PACKED_VERSION, 64, "ff*3 00"), None);
    }
}
