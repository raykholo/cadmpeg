//! The plane through a point and parallel to the screen (`moPTSRefPlnData_c`).

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::{bad, Reader, Res, V};
use super::{f64s, list, objat};
use crate::carchive::rules::refs::{handle_only, handle_only_at};

pub(super) const CLASS: &str = "moPTSRefPlnData_c";
/// The kind word of the plane data.
pub(super) const KIND: u32 = 31;

/// Reads the point reference after the plane data. A reference that does not hold its point is
/// followed by its handle block and the point. The next object follows.
pub(super) fn point(r: &mut Reader<'_>) -> Res<V> {
    let reference = r.ptr(Some(&["moPointRef_w"]))?;
    if !reference.is_obj() {
        return Err(bad(format!("screen plane: no reference at +{}", r.p)));
    }
    let point = if handle_only_at(r) {
        handle_only(r)?;
        list(f64s(r, 3)?)
    } else {
        V::None
    };
    if r.p != r.len() && !objat(r, r.p) {
        return Err(bad(format!("screen plane: reference end at +{}", r.p)));
    }
    Ok(V::map([
        ("reference", V::from(reference)),
        ("point", point),
    ]))
}

#[cfg(test)]
mod tests {
    use super::super::ref_plane::refplndata;
    use super::{CLASS, KIND};
    use crate::carchive::reader::{Stop, Trace};
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    /// Reads a plane of `swVersion` 9000 with this kind word and `after` behind its point
    /// reference, and gives the number of bytes after the plane.
    fn plane(kind: u32, after: &str) -> Result<usize, Stop> {
        let mut bytes = vec![0; 6 * 8 + 1 + 4 * 8 + 1 + 4 * 8 + 6 + 4 + 4 + 1];
        push_fields(
            &mut bytes,
            &format!(
                "u32:{kind} 00*6 01 80 04 80 03 80 02 00 00 00 00*39 u32:7 u32:8 00 00 00*4 \
                 01 00 00 00 00*20 i32:-12345 i32:-12345 i32:-12345 00*4 u32:9000 00*12 ff*4 \
                 f64:1 f64:2 f64:3 {after}"
            ),
        );
        let classes = HashMap::from([
            (1, "moPointRef_w".into()),
            (3, "moUnitComponent_c".into()),
            (4, "moCompSketchEntHandle_c".into()),
            (5, "moDisplayDistanceDim_c".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(9_000), |reader| {
            reader.trace.push(Trace {
                class: CLASS.into(),
                body: 0,
                at: 0,
            });
            refplndata(reader).map(|_| bytes.len() - reader.p)
        })
    }

    #[test]
    fn a_plane_parallel_to_the_screen_ends_after_its_point() {
        assert_eq!(plane(KIND, "05 80 11*8"), Ok(10));
        assert!(matches!(plane(KIND - 1, "05 80 11*8"), Err(Stop::Bad(_))));
        assert_ne!(plane(KIND, "11 11 05 80 11*8"), Ok(10));
    }
}
