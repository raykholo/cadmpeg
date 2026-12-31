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
    use crate::layout::identity_reference_header as header;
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

    /// A silhouette edge ends after its faces, with or without the identifiers before them.
    #[test]
    fn a_silhouette_edge_ends_after_the_faces_behind_its_identifiers() {
        let face = || {
            let mut bytes = Vec::new();
            push_fields(&mut bytes, "03 80 u32:1 00*34");
            bytes[2 + header::MARKER..][..header::MARKER_VALUE.len()]
                .copy_from_slice(&header::MARKER_VALUE);
            push_fields(&mut bytes, "00*8 u32:14000 00*4");
            bytes
        };
        for (identifiers, faces) in [
            ("", 2),
            ("u32:1 u32:7 11*8 u32:3", 1),
            ("u32:2 u32:7 11*8 u32:3 u32:8 12*8 u32:3", 2),
        ] {
            let mut bytes = Vec::new();
            // The unit component, a zero byte and a null reference.
            push_fields(&mut bytes, "01 80 02 80 02 00*42 00 00 00");
            push_fields(&mut bytes, identifiers);
            for _ in 0..faces {
                bytes.extend(face());
            }
            push_fields(&mut bytes, "04 80 11*8");
            let classes = HashMap::from([
                (1, "moCompSilhEdge_c".into()),
                (2, "moUnitComponent_c".into()),
                (3, "moFaceRef_c".into()),
                (4, "suObList".into()),
            ]);
            let left = read_with_classes(&bytes, classes, 9, Some(10_000), |reader| {
                reader.ptr(None).map(|_| bytes.len() - reader.p)
            });
            assert_eq!(left, Ok(10), "{identifiers}");
        }
    }
}
