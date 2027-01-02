// SPDX-License-Identifier: Apache-2.0
//! The empty mark record of a face move.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::{at_class_ok, Reader};

/// The bytes of a mark record that holds nothing: its null tag and the zero bytes of its range.
const EMPTY_MARK: usize = 64;
/// The distance and the angle of a face move, its motion words and the count of its faces.
const VALUES: usize = 2 * 8 + 14 + 2;

/// Where the values of a face move start when an empty mark record stands at `at`: its faces
/// follow the values.
pub(super) fn empty_mark_end(r: &Reader<'_>, at: usize) -> Option<usize> {
    let values = at.checked_add(EMPTY_MARK)?;
    let angle = values.checked_add(8)?;
    let count = values.checked_add(const { VALUES - 2 })?;
    (r.zeros(at, EMPTY_MARK)
        && [values, angle]
            .iter()
            .all(|&value| r.pf64(value).is_ok_and(f64::is_finite))
        && r.pu16(count).is_ok_and(|faces| faces > 0)
        && at_class_ok(r, values, VALUES, &["moCompFace_c"]))
    .then_some(values)
}

#[cfg(test)]
mod tests {
    use super::empty_mark_end;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    #[test]
    fn a_face_move_can_hold_an_empty_mark_record_before_its_values() {
        let end = |zeros: usize, count: u8, face: u16| {
            let mut bytes = vec![0; zeros];
            push_fields(&mut bytes, "f64:0.25 f64:0.5 u32:1 00 00 u32:0 u32:1");
            bytes.extend([count, 0]);
            bytes.extend((0x8000 | face).to_le_bytes());
            bytes.extend([0; 16]);
            let classes = HashMap::from([(1, "moCompFace_c".into()), (2, "moCompEdge_c".into())]);
            read_with_classes(&bytes, classes, 3, None, |reader| empty_mark_end(reader, 0))
        };
        assert_eq!(end(64, 2, 1), Some(64));
        assert_eq!(end(62, 2, 1), None);
        assert_eq!(end(64, 0, 1), None);
        assert_eq!(end(64, 2, 2), None);
    }
}
