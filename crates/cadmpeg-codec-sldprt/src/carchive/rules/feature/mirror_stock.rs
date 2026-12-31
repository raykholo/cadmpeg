//! The mirrored part feature (`moMirrorStock_c`) and the inserted part feature (`moStock_c`).

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::super::super::reader::{bad, Reader, Res, V};
use super::{
    bodyhead, f64s, feature, framed_tail, hd_x_is_1, isblob, isclass, len_v, list, objat, u32s,
    units, PATTERN_INSTANCE_LIMIT, PMARK,
};

const MIRROR_STOCK_IDS: usize = 56;
const MIRROR_STOCK_ID_COUNT_AT: usize = 28;
const MIRROR_STOCK_ID_HEAD: usize = MIRROR_STOCK_ID_COUNT_AT + 4;
const MIRROR_STOCK_IDS_TAIL: usize = 20;
const MIRROR_STOCK_ID_COUNT: usize = 16;

/// The bytes between a mirror stock's scale and its identifier pairs: 28 bytes, a u32 count,
/// that many u32 identifiers and twenty zero bytes; 56 bytes when the count does not hold.
pub(super) fn mirror_stock_ids_len(r: &Reader<'_>) -> Res<usize> {
    let count_at =
        r.p.checked_add(MIRROR_STOCK_ID_COUNT_AT)
            .ok_or_else(|| bad("mirror stock identifier count"))?;
    let count =
        usize::try_from(r.pu32(count_at)?).map_err(|_| bad("mirror stock identifier count"))?;
    if !(1..=MIRROR_STOCK_ID_COUNT).contains(&count) {
        return Ok(MIRROR_STOCK_IDS);
    }
    let ids_len = count
        .checked_mul(4)
        .ok_or_else(|| bad("mirror stock identifier count"))?;
    let tail_rel = MIRROR_STOCK_ID_HEAD
        .checked_add(ids_len)
        .ok_or_else(|| bad("mirror stock identifier count"))?;
    let len = tail_rel
        .checked_add(MIRROR_STOCK_IDS_TAIL)
        .ok_or_else(|| bad("mirror stock identifier count"))?;
    let tail_at =
        r.p.checked_add(tail_rel)
            .ok_or_else(|| bad("mirror stock identifier count"))?;
    Ok(if r.zeros(tail_at, MIRROR_STOCK_IDS_TAIL) {
        len
    } else {
        MIRROR_STOCK_IDS
    })
}

/// The zero bytes before a mirror stock's references to its source features.
const MIRROR_STOCK_REFS_LEAD: usize = 6;
const MIRROR_STOCK_REFS_CLASS_AT: usize = MIRROR_STOCK_REFS_LEAD + 2;
const MIRROR_STOCK_ZEROS: usize = 36;
const MIRROR_STOCK_LINK_AT: usize = 26;
const MIRROR_STOCK_ZEROS_TAIL: usize = MIRROR_STOCK_ZEROS - MIRROR_STOCK_LINK_AT - 1;

/// `moMirrorStock_c`: the feature, its body head and mark record, sixteen
/// zero bytes, the source body, u16, a reference and the source document,
/// u32 `0`, the configuration name, eight zero bytes, a flag word, 36 zero
/// bytes, the transform (rotation, u32 `1`, an identifier, translation and
/// scale), 56 bytes, counted identifier pairs, u32 `0` and the mirror plane;
/// a block framed by the next named object follows.
pub(crate) fn mirrorstock(r: &mut Reader<'_>) -> Res<V> {
    let mut n = feature(r, "moMirrorStock_c")?;
    if r.p == r.len() {
        return Ok(n);
    }
    let hd = bodyhead(r, "moMirrorStock_c")?;
    if hd_x_is_1(&hd) {
        units(r)?;
    }
    r.ptr(Some(PMARK))?;
    r.expect_zeros(16, "mirror stock 16 zero")?;
    let body = r.ptr(Some(&["moBodyRef_w"]))?;
    r.u16()?;
    r.ptr(None)?;
    let mut bodies = 0_usize;
    while isblob(r, r.p)? {
        // A further source body: a compressed body, then a u16 and a pointer as after the first.
        super::super::sketch::blob(r)?;
        r.u16()?;
        r.ptr(None)?;
        bodies = bodies
            .checked_add(1)
            .ok_or_else(|| bad("mirror stock body count"))?;
    }
    let source = r.ptr(Some(&["moExtObject_c"]))?;
    r.expect_zeros(4, "mirror stock u32 0")?;
    let config = r.cstring()?;
    if r.zeros(r.p, MIRROR_STOCK_REFS_LEAD)
        && match r.p.checked_add(MIRROR_STOCK_REFS_CLASS_AT) {
            Some(at) => isclass(r, at, &["moDerivedFeatRef_w"])?,
            None => false,
        }
    {
        // Six zero bytes, a u16 count and that many references to the source part's
        // features, then the block's values and objects up to the next named feature.
        r.skip(MIRROR_STOCK_REFS_LEAD);
        let count = r.u16()?;
        let mut refs = Vec::new();
        for _ in 0..count {
            refs.push(V::from(r.ptr(Some(&["moDerivedFeatRef_w"]))?));
        }
        let mut parts = Vec::new();
        framed_tail(r, &mut parts, "mirror stock: no next object")?;
        n.set("body", V::from(body));
        n.set("source", V::from(source));
        n.set("config", V::from(config));
        n.set("references", V::List(refs));
        n.set("parts", V::from(parts));
        return Ok(n);
    }
    r.expect_zeros(8, "mirror stock 8 zero")?;
    let flags = r.u32()?;
    r.expect_zeros(MIRROR_STOCK_LINK_AT, "mirror stock 36 zero")?;
    let link = r.u8()?;
    if link > 1 {
        return Err(bad(format!("mirror stock link byte {link}")));
    }
    r.expect_zeros(MIRROR_STOCK_ZEROS_TAIL, "mirror stock 36 zero")?;
    let rotation = f64s(r, 9)?;
    r.expect_bytes(&[1, 0, 0, 0], "mirror stock u32 1")?;
    let id = r.u32()?;
    let translation = f64s(r, 3)?;
    if r.f64()? != 1.0 {
        return Err(bad("mirror stock scale"));
    }
    r.skip(mirror_stock_ids_len(r)?);
    let pairs = r.u32()?;
    if pairs > PATTERN_INSTANCE_LIMIT {
        return Err(bad("mirror stock pair count"));
    }
    let id_count = pairs
        .checked_mul(2)
        .ok_or_else(|| bad("mirror stock pair count"))?;
    let ids = u32s(r, id_count)?;
    r.expect_zeros(4, "mirror stock pairs u32 0")?;
    let plane = super::super::with_flag(
        r,
        |st| st.sk.mirror(),
        |st, v| st.sk.set_mirror(v),
        true,
        |r| r.ptr(None),
    )?;
    let mut parts = Vec::new();
    framed_tail(r, &mut parts, "mirror stock: no next object")?;
    n.set("body", V::from(body));
    n.set("source", V::from(source));
    n.set("config", V::from(config));
    n.set("flags", V::from(flags));
    n.set("link", V::from(link));
    n.set("bodies", len_v(bodies)?);
    n.set("rotation", list(rotation));
    n.set("id", V::from(id));
    n.set("translation", list(translation));
    n.set("pairs", list(ids));
    n.set("plane", V::from(plane));
    n.set("parts", V::from(parts));
    Ok(n)
}

/// The most zero bytes between an inserted part's mark record and its source body.
const STOCK_BODY_LEAD: usize = 16;
/// The zero bytes after an inserted part's identifier count when the count is `0`.
const STOCK_NO_IDS_TAIL: usize = 8;

/// `moStock_c`: the feature, then its body head, mark record, source body, references to the source
/// part's features and placement. A part without a source body ends with the feature.
pub(crate) fn stock(r: &mut Reader<'_>) -> Res<V> {
    let mut n = feature(r, "moStock_c")?;
    if r.p >= r.len() || objat(r, r.p) {
        return Ok(n);
    }
    n.set("part", stock_part(r)?);
    Ok(n)
}

fn stock_part(r: &mut Reader<'_>) -> Res<V> {
    let hd = bodyhead(r, "moStock_c")?;
    if hd_x_is_1(&hd) {
        units(r)?;
    }
    r.ptr(Some(PMARK))?;
    let lead = r.zero_run(r.p, STOCK_BODY_LEAD);
    r.skip(lead);
    let body = r.ptr(Some(&["moBodyRef_w"]))?;
    let mut part = V::map([("body", V::from(body))]);
    let count = if stock_source_at(r)? {
        let (source, config) = stock_source(r)?;
        part.set("source", source);
        part.set("config", config);
        r.u16()?
    } else {
        // The component of the body reads the values up to the first reference; the u16 count of
        // the references ends those values.
        let count_at =
            r.p.checked_sub(2)
                .ok_or_else(|| bad("inserted part reference count"))?;
        let count = r.pu16(count_at)?;
        if count == 0 {
            return Err(bad("inserted part reference count"));
        }
        count
    };
    let mut refs = Vec::new();
    for _ in 0..count {
        refs.push(V::from(r.ptr(Some(&["moDerivedFeatRef_w"]))?));
    }
    part.set("references", V::List(refs));
    part.set("placement", stock_placement(r)?);
    Ok(part)
}

/// The u16 between a source body that ends with its compressed body and the back-reference after
/// it.
const STOCK_BODY_WORD: [u8; 2] = [1, 0];

/// Whether the source document of an inserted part follows its source body at the reader: u16 `1`,
/// a back-reference and a `moExtObject_c`.
fn stock_source_at(r: &Reader<'_>) -> Res<bool> {
    let Some(reference_at) = r.p.checked_add(STOCK_BODY_WORD.len()) else {
        return Ok(false);
    };
    Ok(r.eq(r.p, &STOCK_BODY_WORD)
        && r.back_ref_at(reference_at).is_some()
        && isclass(r, r.tag_end(reference_at), &["moExtObject_c"])?)
}

/// Reads the source document of an inserted part and its configuration name, with the zero bytes
/// after them. The u16 count of the references to the source part's features follows.
fn stock_source(r: &mut Reader<'_>) -> Res<(V, V)> {
    r.expect_bytes(&STOCK_BODY_WORD, "inserted part body u16 1")?;
    r.ptr(None)?;
    let source = r.ptr(Some(&["moExtObject_c"]))?;
    r.expect_zeros(4, "inserted part u32 0")?;
    let config = r.cstring()?;
    r.expect_zeros(MIRROR_STOCK_REFS_LEAD, "inserted part 6 zero")?;
    Ok((V::from(source), V::from(config)))
}

/// The placement of an inserted part: a u32 flag word, u16 `0`, an offset (three f64), a byte `0`
/// or `1`, nine zero bytes, the rotation, u32 `1`, an identifier, the translation and the scale
/// `1`; 28 bytes, a u32 count and that many identifiers, zero bytes, counted identifier pairs and
/// u32 `0`. The next object or the end of the stream follows.
fn stock_placement(r: &mut Reader<'_>) -> Res<V> {
    let flags = r.u32()?;
    r.expect_zeros(2, "inserted part u16 0")?;
    let offset = f64s(r, 3)?;
    let link = r.u8()?;
    if link > 1 {
        return Err(bad(format!("inserted part link byte {link}")));
    }
    r.expect_zeros(9, "inserted part 9 zero")?;
    let rotation = f64s(r, 9)?;
    r.expect_bytes(&[1, 0, 0, 0], "inserted part u32 1")?;
    let id = r.u32()?;
    let translation = f64s(r, 3)?;
    if r.f64()? != 1.0 {
        return Err(bad("inserted part scale"));
    }
    let words = r.read_bytes(MIRROR_STOCK_ID_COUNT_AT)?;
    let id_count = r.u32()?;
    if usize::try_from(id_count).map_or(true, |count| count > MIRROR_STOCK_ID_COUNT) {
        return Err(bad("inserted part identifier count"));
    }
    let ids = u32s(r, id_count)?;
    let tail = if id_count == 0 {
        STOCK_NO_IDS_TAIL
    } else {
        MIRROR_STOCK_IDS_TAIL
    };
    r.expect_zeros(tail, "inserted part identifier zeros")?;
    let pair_count = r.u32()?;
    if pair_count > PATTERN_INSTANCE_LIMIT {
        return Err(bad("inserted part pair count"));
    }
    let pair_words = pair_count
        .checked_mul(2)
        .ok_or_else(|| bad("inserted part pair count"))?;
    let pairs = u32s(r, pair_words)?;
    r.expect_zeros(4, "inserted part pairs u32 0")?;
    if r.p != r.len() && !objat(r, r.p) {
        return Err(bad(format!("inserted part end at +{}", r.p)));
    }
    Ok(V::map([
        ("flags", V::from(flags)),
        ("offset", list(offset)),
        ("link", V::from(link)),
        ("rotation", list(rotation)),
        ("id", V::from(id)),
        ("translation", list(translation)),
        ("words", V::Bytes(words)),
        ("ids", list(ids)),
        ("pairs", list(pairs)),
    ]))
}

#[cfg(test)]
mod tests {
    use super::{stock, stock_placement, stock_source, stock_source_at};
    use crate::carchive::reader::Stop;
    use crate::test_support::carchive::{
        named_feature_object, read_with_classes, AFTER_NAMED_OBJECT,
    };
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    /// The bytes left after a placement with this scale and these fields after it.
    fn left_after(scale: &str, tail: &str) -> Result<usize, Stop> {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "u32:18874481 00 00 f64:0.5 f64:0.25 f64:2 00*10 f64:1 00*24 f64:1 00*24 f64:1 \
                 u32:1 u32:12 f64:3 f64:4 f64:5 {scale} {tail} 01 80 11*8"
            ),
        );
        let classes = HashMap::from([(1, "moProfileFeature_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(17_000), |reader| {
            stock_placement(reader).map(|_| bytes.len() - reader.p)
        })
    }

    /// The next feature can follow at once; other bytes after the feature stop the walk there.
    #[test]
    fn an_inserted_part_whose_body_has_another_form_is_refused() {
        let left_after_feature = |tail: &str| {
            let mut bytes = named_feature_object(false, true);
            bytes.truncate(bytes.len() - AFTER_NAMED_OBJECT.len());
            push_fields(&mut bytes, "00*4");
            push_fields(&mut bytes, tail);
            let classes =
                HashMap::from([(1, "moNodeName_c".into()), (2, "moProfileFeature_c".into())]);
            read_with_classes(&bytes, classes, 9, Some(17_000), |reader| {
                stock(reader).map(|_| bytes.len() - reader.p)
            })
        };
        assert_eq!(left_after_feature("02 80 11*8"), Ok(10));
        assert!(matches!(left_after_feature("03*40"), Err(Stop::Bad(_))));
    }

    /// The source document can follow the compressed source body. The count of the references
    /// stands after the configuration name.
    #[test]
    fn an_inserted_part_reads_its_source_document_after_its_source_body() {
        let read = |lead: &str, zeros: &str| {
            let mut bytes = Vec::new();
            push_fields(
                &mut bytes,
                &format!(
                    "{lead} 03 80 00 00 00 00 02 00 00 u32:7 ff fe ff 00 00*18 ff fe ff 00 00*16 \
                     00*4 ff fe ff 01 61 00 {zeros} 02 00 11*8"
                ),
            );
            let classes = HashMap::from([(3, "moExtObject_c".into())]);
            read_with_classes(&bytes, classes, 9, Some(17_000), |reader| {
                stock_source_at(reader)
                    .expect("the class at the reader")
                    .then(|| stock_source(reader).map(|_| bytes.len() - reader.p))
            })
        };
        assert_eq!(read("01 00 05 00", "00*6"), Some(Ok(10)));
        assert_eq!(read("01 00 ff 7f u32:40000", "00*6"), Some(Ok(10)));
        assert!(matches!(
            read("01 00 05 00", "00*4"),
            Some(Err(Stop::Bad(_)))
        ));
        for lead in ["02 00 05 00", "01 00 00 00", "05 00"] {
            assert_eq!(read(lead, "00*6"), None, "{lead}");
        }
    }

    #[test]
    fn an_inserted_part_reads_its_placement_up_to_the_next_feature() {
        let bare = "00*28 u32:0 00*8 u32:0 00*4";
        let listed = "00*28 u32:1 u32:7 00*20 u32:2 u32:3 u32:7 u32:4 u32:0 00*4";
        for tail in [bare, listed] {
            assert_eq!(left_after("f64:1", tail), Ok(10), "{tail}");
        }
        assert!(matches!(left_after("f64:2", bare), Err(Stop::Bad(_))));
        for tail in [
            "00*28 u32:0 00*8 u32:0 00*6",
            "00*28 u32:1 u32:7 00*8 u32:0 00*4",
            "00*28 u32:17 00*68 00*20 u32:0 00*4",
        ] {
            assert!(
                matches!(left_after("f64:1", tail), Err(Stop::Bad(_) | Stop::End(_))),
                "{tail}"
            );
        }
    }
}
