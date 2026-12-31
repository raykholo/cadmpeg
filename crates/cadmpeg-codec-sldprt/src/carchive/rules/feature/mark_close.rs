//! The end of a mark record (`moPMarkRecord_c`) of the GUID form that holds a word.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::Reader;
use super::{isclass, objat, SUOBLIST};

const WORD: [u8; 4] = [1, 0, 0, 0];
/// The zero bytes after the word.
const ZEROS: usize = 10;
/// The zero bytes of a revolve between its mark record and the `suObList` of its axis.
const REVOLVE_ZEROS: usize = 9;

/// Whether the record ends at the reader's position with u32 `1` and ten zero bytes: an object
/// follows, or the nine zero bytes and the `suObList` of the revolve that owns the record.
pub(super) fn word_at(r: &Reader<'_>) -> bool {
    let end =
        r.p.checked_add(WORD.len())
            .filter(|&zeros_at| r.eq(r.p, &WORD) && r.zeros(zeros_at, ZEROS))
            .and_then(|zeros_at| zeros_at.checked_add(ZEROS));
    end.is_some_and(|end| {
        objat(r, end)
            || (r.zeros(end, REVOLVE_ZEROS)
                && end
                    .checked_add(REVOLVE_ZEROS)
                    .is_some_and(|at| isclass(r, at, SUOBLIST).unwrap_or(false)))
    })
}

#[cfg(test)]
mod tests {
    use super::word_at;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    #[test]
    fn a_mark_record_with_a_word_ends_before_an_object_or_the_axis_list_of_a_revolve() {
        for (fields, ends) in [
            ("01 00*13 02 80 00 00", true),
            ("01 00*13 00*9 01 80 00 00", true),
            ("01 00*13 00*9 02 80 00 00", false),
            ("01 00*13 00*8 01 80 00 00", false),
            ("01 00*13 00*10 01 80 00 00", false),
            ("02 00*13 00*9 01 80 00 00", false),
        ] {
            let mut bytes = Vec::new();
            push_fields(&mut bytes, fields);
            let classes = HashMap::from([(1, "suObList".into()), (2, "moDisplayDim_c".into())]);
            let read = read_with_classes(&bytes, classes, 9, Some(17_000), |reader| word_at(reader));
            assert_eq!(read, ends, "{fields}");
        }
    }
}
