//! The identifier list a silhouette component (`moCompSilhEdge_c`, `moCompSilhVertex_c`) can write
//! between its reference and the faces it bounds.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::Reader;
use super::isclass;

const ENTRIES: std::ops::RangeInclusive<u32> = 1..=8;
/// The bytes of an entry: a u32, an eight-byte identifier and a u32.
const ENTRY: usize = 16;

/// The length of the list at the reader's position: a little-endian u32 count and that many
/// entries, with a `moFaceRef_c` after them.
pub(super) fn len(r: &Reader<'_>) -> Option<usize> {
    let count = r.pu32(r.p).ok().filter(|count| ENTRIES.contains(count))?;
    let entries = usize::try_from(count).ok()?.checked_mul(ENTRY)?;
    let len = entries.checked_add(4)?;
    let face_at = r.p.checked_add(len)?;
    isclass(r, face_at, &["moFaceRef_c"])
        .unwrap_or(false)
        .then_some(len)
}

#[cfg(test)]
mod tests {
    use super::len;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    #[test]
    fn the_identifiers_of_a_silhouette_end_at_its_first_face() {
        const ENTRY: &str = "u32:7 11*8 u32:3";
        for (fields, expected) in [
            (format!("u32:2 {ENTRY} {ENTRY} 01 80 00 00"), Some(36)),
            (format!("u32:1 {ENTRY} 01 80 00 00"), Some(20)),
            ("01 80 00 00".to_owned(), None),
            (format!("u32:0 {ENTRY} 01 80 00 00"), None),
            (format!("u32:2 {ENTRY} 01 80 00*20"), None),
            (format!("u32:2 {ENTRY} {ENTRY} 00 00 01 80"), None),
            (format!("u32:2 {ENTRY} {ENTRY} 02 80 00 00"), None),
        ] {
            let mut bytes = Vec::new();
            push_fields(&mut bytes, &fields);
            let classes = HashMap::from([(1, "moFaceRef_c".into()), (2, "moEdgeRef_c".into())]);
            let read = read_with_classes(&bytes, classes, 9, Some(16_000), |reader| len(reader));
            assert_eq!(read, expected, "{fields}");
        }
    }
}
