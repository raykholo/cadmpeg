//! The face list a body mirror (`moMirrorSolid_c`) can write after its mark record, and a feature
//! pattern after a null one.

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::{bad, Ptr, Reader, Res};
use super::{isclass, PMARK_FACES, SUOBLIST};

const FACE_LIST_LEAD: usize = 40;
const FACE_LIST_HEAD: usize = FACE_LIST_LEAD + 4;
const FACE_LIST_TAIL: usize = 18;
/// The bytes of a null pointer in place of a mark record.
const NULL_MARK: usize = 2;

/// The face count of a face list at `at`: 40 zero bytes, a little-endian u32 count and a
/// `moCompFace_c`.
fn face_count_at(r: &Reader<'_>, at: usize) -> Option<u32> {
    let count_at = at.checked_add(FACE_LIST_LEAD)?;
    let class_at = count_at.checked_add(4)?;
    r.zeros(at, FACE_LIST_LEAD)
        .then(|| r.pu32(count_at).ok())
        .flatten()
        .filter(|n| (1..=PMARK_FACES).contains(n))
        .filter(|_| isclass(r, class_at, &["moCompFace_c"]).unwrap_or(false))
}

fn face_list_tail_at(r: &Reader<'_>, block: &[u8]) -> bool {
    r.p.checked_add(FACE_LIST_TAIL)
        .is_some_and(|at| r.zeros(r.p, FACE_LIST_TAIL) && r.eq(at, block))
}

/// Reads the face list, when one stands at the reader's position: 40 zero bytes, a count, that
/// many `moCompFace_c` objects and eighteen zero bytes before the body block, which opens with
/// `block`.
pub(super) fn face_list(r: &mut Reader<'_>, block: &[u8]) -> Res<Option<Vec<Ptr>>> {
    let Some(count) = face_count_at(r, r.p) else {
        return Ok(None);
    };
    r.skip(FACE_LIST_HEAD);
    let faces = (0..count)
        .map(|_| r.ptr(Some(&["moCompFace_c"])))
        .collect::<Res<Vec<_>>>()?;
    if !face_list_tail_at(r, block) {
        return Err(bad(format!("mirror face list tail at +{}", r.p)));
    }
    r.skip(FACE_LIST_TAIL);
    Ok(Some(faces))
}

/// Reads a feature pattern's null mark record and the face list after it, when both stand at the
/// reader's position: the `suObList` of the pattern's seeds follows the eighteen zero bytes.
/// Returns whether it read them. No operand of the pattern keeps the faces, so it reports them.
pub(super) fn face_list_after_null_mark(r: &mut Reader<'_>) -> Res<bool> {
    let count =
        r.p.checked_add(NULL_MARK)
            .filter(|_| r.zeros(r.p, NULL_MARK))
            .and_then(|at| face_count_at(r, at));
    let Some(count) = count else {
        return Ok(false);
    };
    r.skip(NULL_MARK);
    r.skip(FACE_LIST_HEAD);
    for _ in 0..count {
        r.ptr(Some(&["moCompFace_c"]))?;
    }
    let listed = match r.p.checked_add(FACE_LIST_TAIL) {
        Some(at) => r.zeros(r.p, FACE_LIST_TAIL) && isclass(r, at, SUOBLIST)?,
        None => false,
    };
    if !listed {
        return Err(bad(format!("pattern face list tail at +{}", r.p)));
    }
    r.skip(FACE_LIST_TAIL);
    r.layout_assumptions.push(format!(
        "a feature pattern lists {count} face(s) before its seed features: assume the seed \
         features state all that it repeats"
    ));
    Ok(true)
}

#[cfg(test)]
mod tests {
    use super::face_list_after_null_mark;
    use crate::carchive::reader::Stop;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    /// A face component of `swVersion` 10000 with a null reference.
    const FACE: &str = "01 80 02 80 02 00*42 00 00 00";

    /// Whether the fields hold a face list after a null mark record, the bytes after it and the
    /// number of assumptions that report the faces.
    fn read(fields: &str) -> Result<(bool, usize, usize), Stop> {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, fields);
        let classes = HashMap::from([
            (1, "moCompFace_c".into()),
            (2, "moUnitComponent_c".into()),
            (3, "suObList".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(10_000), |reader| {
            let read = face_list_after_null_mark(reader)?;
            let assumed = reader.layout_assumptions.len();
            Ok((read, bytes.len() - reader.p, assumed))
        })
    }

    #[test]
    fn a_face_list_after_a_null_mark_record_ends_before_the_seed_list() {
        let list = "03 80 00 00";
        assert_eq!(
            read(&format!("00*42 u32:2 {FACE} {FACE} 00*18 {list}")),
            Ok((true, 4, 1))
        );
        let empty = format!("00*64 {list}");
        assert_eq!(read(&empty), Ok((false, 68, 0)));
        let short = format!("00*41 u32:1 {FACE} 00*18 {list}");
        assert!(matches!(read(&short), Ok((false, _, 0))));
        for tail in ["00*17", "00*17 01"] {
            let stop = read(&format!("00*42 u32:1 {FACE} {tail} {list}"));
            assert!(
                matches!(&stop, Err(Stop::Bad(message)) if message.contains("face list tail")),
                "{tail}: {stop:?}"
            );
        }
    }
}
