//! Where a sketch's record list, a dimension's parameter and a plane's trailer end.

use super::super::{
    arc_circle, arc_range_before_circle_at, dimension_groups, dimtext, line, list_trailer, oblist,
    planetrailer, pntpntdist, spline_flags, text_path_body, PathBlock,
};
use crate::carchive::reader::{Stop, WalkedSketch, V};
use crate::test_support::carchive::{inline_declaration, read_with, read_with_classes};
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;
use std::io::Write;

/// A dimension after the zero bytes states where they end. The shorter lengths of the list fit
/// too, as an empty count and further empty counts.
#[test]
fn the_zero_bytes_after_a_record_list_end_at_the_first_dimension() {
    let body = || V::map([("body", V::Bool(true))]);
    let arc = || V::map([("b", V::Int(1))]);
    let fit = || V::map([("fit", V::Bool(true))]);
    let line = || V::map([("b", V::Int(0))]);
    for (last, zeros) in [
        (body(), 12),
        (body(), 22),
        (body(), 36),
        (arc(), 22),
        (arc(), 36),
        (fit(), 20),
        (line(), 18),
    ] {
        let mut bytes = vec![0; zeros];
        push_fields(&mut bytes, "u16:1 01 80 00*8");
        let classes = HashMap::from([(1, "sgPntPntDist".into())]);
        let found = read_with_classes(&bytes, classes, 2, None, |reader| {
            list_trailer(reader, &[last]).expect("the trailer")
        });
        assert_eq!(found, zeros);
    }
}

/// Each line of a text path but the last is followed by its length, point, unit direction and a
/// zero byte before the next line's class tag.
#[test]
fn the_lines_of_a_text_path_hold_their_geometry_between_them() {
    let read = |direction: &str, end: &str, by_reference: bool| {
        let geometry = format!("00*4 f64:0.5 f64:0.25 f64:0.125 f64:2 {direction} {end}");
        let mut bytes = Vec::new();
        push_fields(&mut bytes, &format!("u16:2 01 80 00*2 {geometry}"));
        let next = bytes.len();
        push_fields(&mut bytes, &format!("01 80 00*2 {geometry} 11*8"));
        let classes = HashMap::from([(1, "moLineRef_w".into())]);
        read_with_classes(&bytes, classes, 2, Some(16_000), |reader| {
            reader.st.sk.set_byref(by_reference);
            let V::List(lines) = oblist(reader).expect("the path's references") else {
                panic!("a list of references")
            };
            assert_eq!(lines.len(), 2);
            // The last line's geometry stays with the text.
            reader.p == next + 4
        })
    };
    assert!(read("f64:-1 f64:0 f64:0", "00", true));
    assert!(read("f64:0 f64:0.6 f64:-0.8", "00", true));
    // No text path.
    assert!(!read("f64:-1 f64:0 f64:0", "00", false));
    // No unit direction, and no zero byte before the next line.
    assert!(!read("f64:-1 f64:0.5 f64:0", "00", true));
    assert!(!read("f64:-1 f64:0 f64:0", "01", true));
}

/// A text on a path of `directions.len()` lines ends after its second string, and no line's
/// geometry block needs an assumption.
#[test]
fn a_text_on_a_path_of_several_lines_is_read_to_its_end() {
    let read = |directions: &[&str]| {
        let mut encoder =
            flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        encoder.write_all(b"x").unwrap();
        let compressed = encoder.finish().unwrap();
        let length = u32::try_from(compressed.len()).unwrap();
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "ff fe ff 01 41 00 f64:0 f64:0 f64:0 u32:3 00 00 \
             u32:1 f64:0 f64:0 f64:0 f64:1 u32:0 u32:0 u32:1 u32:0 \
             f64:0.000001 f64:0.000001 00*18 f64:1 00*4",
        );
        push_fields(&mut bytes, &format!("02 80 u16:{}", directions.len()));
        for direction in directions {
            push_fields(
                &mut bytes,
                &format!("01 80 00*2 00*4 f64:0.5 f64:0.25 f64:0.125 f64:2 {direction} 00"),
            );
        }
        push_fields(
            &mut bytes,
            &format!("00 u32:{} 00 u32:{}", length + 29, length + 24),
        );
        bytes.extend(crate::carchive::rules::feature::BLOB_MARK);
        push_fields(&mut bytes, &format!("00*12 u32:1 u32:{length}"));
        bytes.extend(compressed);
        push_fields(&mut bytes, "ff fe ff 01 41 00 u32:1 u32:1");
        let end = bytes.len();
        push_fields(&mut bytes, "11*8");
        let classes = HashMap::from([(1, "moLineRef_w".into()), (2, "suObArray".into())]);
        read_with_classes(&bytes, classes, 3, Some(16_000), |reader| {
            dimtext(reader).map(|_| {
                assert!(reader.layout_assumptions.is_empty());
                assert!(!reader.st.sk.byref());
                let [text] = reader.texts.as_slice() else {
                    panic!("one text")
                };
                (end - reader.p, text.on_path)
            })
        })
    };
    let (along, back, tilted) = (
        "f64:1 f64:0 f64:0",
        "f64:-1 f64:0 f64:0",
        "f64:0 f64:0.6 f64:-0.8",
    );
    assert_eq!(read(&[along]), Ok((0, true)));
    assert_eq!(read(&[along, back]), Ok((0, true)));
    assert_eq!(read(&[back, tilted, tilted]), Ok((0, true)));
    let refused = read(&["f64:1 f64:1 f64:0", along]);
    assert!(matches!(refused, Err(Stop::Bad(_))), "{refused:?}");
}

/// The last line's block ends at the compressed body also when its direction has a third value.
#[test]
fn a_text_path_line_with_any_unit_direction_needs_no_search() {
    let form = |gap: &str, direction: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("{gap} f64:0.5 f64:0.25 f64:0.125 f64:2 {direction} 00"),
        );
        let body = bytes.len();
        push_fields(&mut bytes, "00 u32:25 00 u32:20 11*20");
        read_with(&bytes, None, |reader| {
            let (at, form) = text_path_body(reader, 0).expect("the body's header");
            assert_eq!(at, body);
            form
        })
    };
    for gap in ["", "00*4"] {
        assert_eq!(form(gap, "f64:1 f64:0 f64:0"), PathBlock::Line);
        assert_eq!(form(gap, "f64:0.6 f64:0 f64:-0.8"), PathBlock::Line);
        assert_eq!(form(gap, "f64:0.6 f64:0 f64:0.6"), PathBlock::Searched);
    }
}

/// Empty dimension groups stand between the zero bytes and the first relation.
#[test]
fn a_relation_after_a_record_list_leaves_the_stated_length() {
    let bytes = {
        let mut bytes = vec![0; 22 + 6];
        push_fields(&mut bytes, "u16:1 00*8 ff*4 00*8");
        bytes
    };
    let arc = V::map([("b", V::Int(1))]);
    let found = read_with(&bytes, None, |reader| {
        list_trailer(reader, &[arc]).expect("the trailer")
    });
    assert_eq!(found, 22);
}

/// Before `swVersion` 10000 the count of the operands stands two bytes nearer, and a trailer
/// whose placement word is `1` holds fifteen f64 before them.
#[test]
fn a_dimension_that_shares_its_parameter_holds_the_trailer_of_a_parameter() {
    let early = "00*22 u16:2 00*8";
    let placed = "00*24 u16:2 00*4 u16:1 11*120";
    for (version, trailer) in [(9000, early), (12_000, placed)] {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("00*4 05 00 00 00 {trailer} 06 00 06 00 11*34"),
        );
        let dimension_at = bytes.len();
        push_fields(&mut bytes, "01 80 00*8");
        let classes = HashMap::from([(1, "sgPntPntDist".into())]);
        let end = read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            reader.objs.insert(5, "moLengthParameter_c".into());
            reader.objs.insert(6, "sgPointHandle".into());
            pntpntdist(reader).expect("the dimension");
            reader.p
        });
        assert_eq!(end, dimension_at, "{version}");
    }
}

/// The two counts of a plane's trailer add up to more than a u16 holds.
#[test]
fn a_plane_trailer_reads_two_lists_of_32768_null_pointers() {
    let mut bytes = vec![0, 2, 0, 0, 0];
    push_fields(&mut bytes, "00*12 u32:1");
    for _ in 0..2 {
        bytes.extend(0x8000_u16.to_le_bytes());
        bytes.extend(vec![0; 2 * 0x8000]);
    }
    let end = bytes.len();
    push_fields(&mut bytes, "01 80 00*8");
    let classes = HashMap::from([(1, "suObList".into())]);
    read_with_classes(&bytes, classes, 2, None, |reader| {
        planetrailer(reader, false).expect("the trailer");
        assert_eq!(reader.p, end);
    });
}

/// A dimension's tag names the index one above its declaration, because the walk passed an object without a rule.
#[test]
fn a_dimension_group_reads_a_dimension_whose_class_took_a_later_index() {
    let dimension = "00*4 05 00 00 00 00*22 u16:2 00*8 06 00 06 00 11*34";
    let mut bytes = Vec::new();
    push_fields(&mut bytes, "u16:1");
    bytes.extend(inline_declaration("sgPntPntDist"));
    push_fields(
        &mut bytes,
        &format!("{dimension} u16:1 0a 80 {dimension} u16:0"),
    );
    read_with_classes(&bytes, HashMap::new(), 9, Some(9000), |reader| {
        reader.objs.insert(5, "moLengthParameter_c".into());
        reader.objs.insert(6, "sgPointHandle".into());
        let mut walked = WalkedSketch::default();
        assert_eq!(dimension_groups(reader, &mut walked), Ok(2));
        assert_eq!(reader.p, bytes.len());
        assert_eq!(reader.layout_assumptions.len(), 1);
    });
}

/// `docs/formats/sldprt.md`, "Sketch objects": the count `0` of an empty relation group can stand
/// between the short tail of the last dimension and the first group with a relation.
#[test]
fn a_short_dimension_tail_ends_before_empty_relation_groups() {
    use super::super::relations_after_short_tail;

    let relations = "00*8 ff ff ff ff";
    let classes = || HashMap::from([(1, "sgPointHandle".into())]);
    let ends = |tail: &str| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, tail);
        read_with_classes(&bytes, classes(), 9, Some(9000), |reader| {
            relations_after_short_tail(reader)
        })
    };
    let handle = "01 80 u16:3 i32:-1 u32:0";
    assert!(ends(&format!("{handle} u16:1 u16:0 u16:2 {relations}")));
    assert!(ends(&format!(
        "{handle} u16:1 u16:0 u16:0 u16:9 {relations}"
    )));
    assert!(!ends(&format!(
        "{handle} u16:0 u16:0 u16:0 u16:9 {relations}"
    )));
    assert!(!ends(&format!("{handle} u16:1 u16:0 00*32")));
}

#[test]
fn pntpntdist_records_a_layout_assumption_when_falling_back_to_34_bytes() {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, "00*4 01 80 00*4 11*40");
    let classes = HashMap::from([(1, "sgPGMLoopOffsetEdgeData_c".into())]);
    read_with_classes(&bytes, classes, 2, Some(12_000), |reader| {
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("fallback dimension tail");
        assert_eq!(reader.p, 44);
        assert_eq!(reader.layout_assumptions.len(), 1);
    });
}

#[test]
fn pntpntdist_dimlast_does_not_skip_32_on_undeclared_high_bit_word() {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, "00*4 01 80 00*4 11*32 u16:1 0a 80 11*4");
    let classes = HashMap::from([(1, "sgPGMLoopOffsetEdgeData_c".into())]);
    read_with_classes(&bytes, classes, 2, Some(12_000), |reader| {
        reader.st.sk.set_dimlast(true);
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("fallback 34-byte tail");
        assert_eq!(reader.p, 44);
        assert_eq!(reader.layout_assumptions.len(), 1);
    });
}

#[test]
fn pntpntdist_dimlast_recognizes_empty_groups_before_inline_relation_at_34() {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*4 01 80 00*4 01 00 01 00 01 00 00*28 00*4 u16:4 00*8 ff*4 00*8",
    );
    let classes = HashMap::from([(1, "sgPGMLoopOffsetEdgeData_c".into())]);
    read_with_classes(&bytes, classes, 2, Some(14_000), |reader| {
        reader.st.sk.set_dimlast(true);
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("dimlast empty groups before inline relation");
        assert_eq!(reader.p, 44);
        assert!(reader.layout_assumptions.is_empty());
    });
}

#[test]
fn pntpntdist_dimlast_recognizes_empty_groups_before_class_declaration_at_34() {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*4 01 80 00*4 01 00 01 00 01 00 00*28 00*2 u16:2 ff ff 01 00",
    );
    let classes = HashMap::from([(1, "sgPGMLoopOffsetEdgeData_c".into())]);
    read_with_classes(&bytes, classes, 2, Some(11_000), |reader| {
        reader.st.sk.set_dimlast(true);
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("dimlast empty groups before class declaration");
        assert_eq!(reader.p, 44);
        assert!(reader.layout_assumptions.is_empty());
    });
}

#[test]
fn pntpntdist_dimlast_recognizes_empty_groups_before_suoblist_at_34() {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*4 01 80 00*4 01 00 01 00 01 00 00*28 00*20 08 80 00*2",
    );
    let classes = HashMap::from([
        (1, "sgPGMLoopOffsetEdgeData_c".into()),
        (8, "suObList".into()),
    ]);
    read_with_classes(&bytes, classes, 9, Some(9_000), |reader| {
        reader.st.sk.set_dimlast(true);
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("dimlast empty groups before suObList");
        assert_eq!(reader.p, 44);
        assert!(reader.layout_assumptions.is_empty());
    });
}

#[test]
fn pntpntdist_recognizes_undeclared_class_tag_before_dim_zero_at_34() {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*4 01 80 00*4 01 00 01 00 01 00 00*28 75 84 00*4 01 80",
    );
    let classes = HashMap::from([(1, "sgPGMLoopOffsetEdgeData_c".into())]);
    read_with_classes(&bytes, classes, 2, Some(13_000), |reader| {
        reader.trace.push(crate::carchive::reader::Trace {
            class: "sgPntPntDist".into(),
            body: 0,
            at: 0,
        });
        pntpntdist(reader).expect("undeclared dim class tag before zero u32");
        assert_eq!(reader.p, 44);
        assert!(reader.layout_assumptions.is_empty());
    });
}

#[test]
fn contourchooser_u32_count_form_skips_zero_before_second_ob_array() {
    use super::super::contourchooser;

    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "u16:0 u32:0 u32:1 u32:42 u16:0 05 80 u16:0 u16:0 05 80 u16:0 u32:1 01 80",
    );
    let classes = HashMap::from([(1, "moRefPlane_c".into()), (5, "suObArray".into())]);
    read_with_classes(&bytes, classes, 6, Some(12_000), |reader| {
        let parsed = contourchooser(reader).expect("chooser u32-count form");
        assert_eq!(reader.p, bytes.len() - 2);
        assert_eq!(
            parsed,
            crate::carchive::reader::V::List(vec![
                crate::carchive::reader::V::Int(0),
                crate::carchive::reader::V::Int(1),
                crate::carchive::reader::V::List(vec![crate::carchive::reader::V::List(vec![
                    crate::carchive::reader::V::Int(42),
                    crate::carchive::reader::V::Int(0),
                    crate::carchive::reader::V::Int(0),
                ])]),
                crate::carchive::reader::V::Int(1),
            ])
        );
    });
}

/// The fields of a contour chooser without boxes up to the end of its one chain array, in the form
/// with a null box and in the form with a u32 count.
const CHOOSER_HEADS: [&str; 2] = [
    "u16:0 u32:1 u16:42 u32:1 u32:2 u16:1",
    "u16:0 u32:0 u32:1 u32:42 u16:1",
];
const CHOOSER_CHAIN: &str =
    "05 80 u16:1 06 80 u16:1 u32:7 u16:0 00*24 ff fe ff 00 u16:0 u32:1 u32:0 00*12 u32:0";

/// Where the chain array of the chooser of `head` ends before `ending` and a further object, where
/// the chooser ends, and its value.
fn chooser_end_before(head: &str, ending: &str) -> (usize, usize, V) {
    let (chains_end, read) = read_chooser_before(head, ending);
    let (end, value) = read.expect("the chooser");
    (chains_end, end, value)
}

fn read_chooser_before(head: &str, ending: &str) -> (usize, Result<(usize, V), Stop>) {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, head);
    push_fields(&mut bytes, CHOOSER_CHAIN);
    let chains_end = bytes.len();
    push_fields(&mut bytes, ending);
    push_fields(&mut bytes, "01 80");
    let classes = HashMap::from([
        (1, "moProfileFeature_c".into()),
        (5, "suObArray".into()),
        (6, "moSketchChain_c".into()),
        (7, "sgLineHandle".into()),
    ]);
    let read = read_with_classes(&bytes, classes, 8, None, |reader| {
        super::super::contourchooser(reader).map(|value| (reader.p, value))
    });
    (chains_end, read)
}

#[test]
fn a_chooser_ends_after_a_group_block_without_groups() {
    let hops = || V::List(vec![V::List(vec![V::Int(42), V::Int(0), V::Int(0)])]);
    let values = [
        V::List(vec![V::Int(0), hops()]),
        V::List(vec![V::Int(0), V::Int(1), hops()]),
    ];
    for (head, expected) in CHOOSER_HEADS.into_iter().zip(values) {
        for words in ["u32:0 u16:18", "u32:2 u16:18", "u32:64 u16:64"] {
            let ending = format!("{words} u16:0 u32:100000 u16:0");
            let (chains_end, end, value) = chooser_end_before(head, &ending);
            assert_eq!(end, chains_end + 14, "{head} {words}");
            assert_eq!(value, expected, "{head} {words}");

            // A handle object in place of the null handle.
            let ending = format!("{words} 07 80 u16:4 ff*4 00*4 u32:100000 u16:0");
            let (chains_end, end, value) = chooser_end_before(head, &ending);
            assert_eq!(end, chains_end + 24, "{head} {words}");
            assert_eq!(value, expected, "{head} {words}");
        }
    }
}

#[test]
fn a_chooser_with_empty_hop_lists_ends_after_them() {
    for head in CHOOSER_HEADS {
        for ending in [
            "u16:0 u16:0",
            // The words before and after the identifier of a block without groups.
            "u16:0 u16:0 u16:18 u16:0 u32:100001 u16:0",
            "u16:0 u16:0 u16:18 u16:0 u32:99999 u16:0",
            // The u16 `0` of the group block is not zero.
            "u16:0 u16:0 u16:18 u16:0 u32:100000 u16:1",
            // The u16 before the handle is zero or too large, or the handle is not null.
            "u16:0 u16:0 u16:0 u16:0 u32:100000 u16:0",
            "u16:0 u16:0 u16:65 u16:0 u32:100000 u16:0",
            "u16:0 u16:0 u16:18 u16:9 u32:100000 u16:0",
        ] {
            let (chains_end, end, _) = chooser_end_before(head, ending);
            assert_eq!(end, chains_end + 4, "{head} {ending}");
        }
    }
}

/// The u16 before the handle object then counts hops that the bytes do not hold.
#[test]
fn a_chooser_with_a_handle_object_before_another_word_is_refused() {
    for word in [99_999, 104_097] {
        let ending = format!("u32:0 u16:18 07 80 u16:4 ff*4 00*4 u32:{word} u16:0");
        let (_, read) = read_chooser_before(CHOOSER_HEADS[0], &ending);
        assert!(matches!(read, Err(Stop::Bad(_))), "{word}");
    }
}

/// The block of a loft cut with two sketches, each of which reuses the sketch of an earlier
/// profile feature and ends with a contour chooser.
#[test]
fn a_loft_cut_reads_both_sketches_whose_choosers_have_no_groups() {
    let block_end = "00*12 00*35 ff fe ff 00 00 ff ff 00*51 02 00 00*8";
    for ending in [
        "u16:0 u16:0",
        "u32:0 u16:18 u16:0 u32:100000 u16:0",
        "u32:0 u16:18 07 80 u16:4 ff*4 00*4 u32:100000 u16:0",
    ] {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, "00*4 u16:0 u16:2");
        for _ in 0..2 {
            push_fields(
                &mut bytes,
                "02 80 01 80 ff fe ff 01 61 00 u32:0 u16:0 00 40 u32:77 u32:0 ff fe ff 00 00*8",
            );
            push_fields(&mut bytes, block_end);
            push_fields(&mut bytes, "00*6 u32:3 u16:9 03 80");
            push_fields(&mut bytes, CHOOSER_HEADS[0]);
            push_fields(&mut bytes, CHOOSER_CHAIN);
            push_fields(&mut bytes, ending);
        }
        push_fields(&mut bytes, block_end);
        push_fields(&mut bytes, "01 80");
        let classes = HashMap::from([
            (1, "moNodeName_c".into()),
            (2, "moProfileFeature_c".into()),
            (3, "moContourChooser_c".into()),
            (5, "suObArray".into()),
            (6, "moSketchChain_c".into()),
            (7, "sgLineHandle".into()),
        ]);
        let (kids, end) = read_with_classes(&bytes, classes, 20, Some(10_000), |reader| {
            let kids = crate::carchive::rules::feature::block(reader, "moBlendCut_c", false)
                .expect("the block");
            (kids, reader.p)
        });
        assert_eq!(kids.as_list().map(<[V]>::len), Some(2), "{ending}");
        assert_eq!(end, bytes.len() - 2, "{ending}");
    }
}

/// A profile feature that takes the whole sketch of an earlier one ends after the group block that
/// stands behind its null chooser.
#[test]
fn a_reused_profile_can_have_no_chooser() {
    let read = |ending: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "02 80 01 80 ff fe ff 01 61 00 u32:0 u16:0 00 40 u32:77 u32:0 ff fe ff 00 00*8",
        );
        push_fields(
            &mut bytes,
            "00*12 00*35 ff fe ff 00 00 ff ff 00*51 02 00 00*8 00*6",
        );
        push_fields(&mut bytes, ending);
        let end = bytes.len();
        push_fields(&mut bytes, "02 80 00*8");
        let classes = HashMap::from([(1, "moNodeName_c".into()), (2, "moProfileFeature_c".into())]);
        read_with_classes(&bytes, classes, 20, Some(10_000), |reader| {
            reader.open.push(("moProfileFeature_c".into(), 3));
            reader.note_profile(&V::Str("Base".into()));
            reader.open.pop();
            reader.positions.insert(9, 3);
            reader.objs.insert(9, "moProfileFeature_c".into());
            reader.objs.insert(10, "moRefPlane_c".into());
            reader
                .ptr(Some(&["moProfileFeature_c"]))
                .map(|_| (end - reader.p, reader.reused_profiles.clone()))
        })
    };
    let reused = vec![("a".to_owned(), "Base".to_owned())];
    assert_eq!(
        read("u32:2 u16:9 u16:0 u16:19 u16:0 u32:100000 u16:0"),
        Ok((0, reused))
    );
    for ending in [
        // The source is no profile feature.
        "u32:2 u16:10 u16:0 u16:19 u16:0 u32:100000 u16:0",
        // The word before the null handle is zero.
        "u32:2 u16:9 u16:0 u16:0 u16:0 u32:100000 u16:0",
        // The group block states a group.
        "u32:2 u16:9 u16:0 u16:19 u16:0 u32:100001 u16:1",
    ] {
        let read = read(ending);
        assert!(matches!(read, Err(Stop::Bad(_))), "{ending}: {read:?}");
    }
}

/// Before `swVersion` 7000 neither handle of a slot handle writes a u32 after its i32.
#[test]
fn an_early_slot_handle_ends_after_its_second_cell() {
    use super::super::slothandle;

    let end = |version: u32, fields: &str| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, fields);
        let classes = HashMap::from([(1, "sgSlotHandle".into())]);
        read_with_classes(&bytes, classes, 3, Some(version), |reader| {
            slothandle(reader).ok().map(|_| (reader.p, reader.counter))
        })
    };
    let early = "03 00 ff*4 01 80 01 00 ff*4 00*8 ff*8 00*24";
    assert_eq!(end(6000, early), Some((14, 4)));
    let later = "03 00 ff*4 00*4 01 80 01 00 ff*4 00*12 ff*8 00*24";
    assert_eq!(end(7000, later), Some((22, 4)));
    // The second cell has no i32 `-1`.
    assert_eq!(
        end(6000, "03 00 ff*4 01 80 01 00 ff*3 00*9 ff*8 00*24"),
        None
    );
}

/// Before `swVersion` 9000 the point of a sketch point's reference follows the version of its
/// handle block at once.
#[test]
fn an_early_point_reference_ends_after_its_point() {
    let left = |version: u32, block: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "01 80 02 80 03 80 02 00 00 00 00*39 u32:7 u32:8 00 00 00*4 01 00 00 00 00*20 \
                 {block} 04 80 11*8"
            ),
        );
        let classes = HashMap::from([
            (1, "moPointRef_w".into()),
            (2, "moCompSketchEntHandle_c".into()),
            (3, "moUnitComponent_c".into()),
            (4, "moCirPattern_c".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            reader.ptr(None).ok().map(|_| bytes.len() - reader.p)
        })
    };
    let early = "i32:-12345 i32:-12345 00*4 u32:7000";
    for point in ["00*24", "f64:0.5 f64:0 f64:2"] {
        assert_eq!(left(7000, &format!("{early} {point}")), Some(10), "{point}");
    }
    let later = "i32:-12345 i32:-12345 i32:-12345 00*4 u32:10000 00*12 ff*4 f64:0.5 f64:0 f64:2";
    assert_eq!(left(10_000, later), Some(10));
    // Two more bytes before the next object: the block is no point block.
    assert_eq!(left(7000, &format!("{early} 00*26")), Some(16));
}

/// A byte `0` or two bytes `1` stand between an arc's parameter range and its circle.
#[test]
fn an_arc_circle_follows_its_parameter_range() {
    let end_with = |lead: &str, circle: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("f64:0.5 f64:2 {lead} ff*8 00*6 {circle} 00*4 00 00 11*8"),
        );
        read_with(&bytes, None, |reader| {
            arc_range_before_circle_at(reader, 0).then(|| {
                reader.p = 16;
                let (circle, flag) = arc_circle(reader).expect("the circle");
                let radius = circle.as_list().and_then(|values| values.last()?.as_f64());
                (radius, flag, bytes.len() - reader.p)
            })
        })
    };
    let end = |lead: &str| end_with(lead, "f64:1 f64:2 f64:3 f64:0 f64:0 f64:1 f64:0.25");
    for lead in ["00", "01 01"] {
        assert_eq!(end(lead), Some((Some(0.25), 0, 8)), "{lead}");
    }
    for lead in ["01", "01 00", "00 01", "01 02"] {
        assert_eq!(end(lead), None, "{lead}");
    }
    // A curve that is no circle ends with the two bytes and the mark: other records follow it.
    for other in [
        "u32:1 00*52",
        "f64:1 f64:2 f64:3 f64:0 f64:0 f64:0.5 f64:0.25",
        "f64:1 f64:2 f64:3 f64:0 f64:0 f64:1 f64:0",
    ] {
        assert_eq!(end_with("01 01", other), None, "{other}");
    }
}

#[test]
fn sketchextref_propagates_refused_budget_from_comp_ent_group_member() {
    use super::super::sketchextref;
    use crate::carchive::reader::{Reader, Stop};
    use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

    let mut bytes = Vec::new();
    // Inline moCompEntGroup_c (01 80) holding inline moUnitComponent_c (03 80, u16 2, u16 0, 39 lead bytes)
    // followed by moCompEdge_c (02 80).
    push_fields(&mut bytes, "01 80 03 80 u16:2 u16:0 00*39 00*4 u16:0 02 80");
    let arena = DecodeArena::new();
    let mut policy = DecodePolicy::desktop();
    policy.limits.max_entities = 2;
    let (ctx, _) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
    let classes = HashMap::from([
        (1, "moCompEntGroup_c".into()),
        (2, "moCompEdge_c".into()),
        (3, "moUnitComponent_c".into()),
    ]);
    let mut reader = Reader::new(&ctx, &bytes, 0, classes, 4, Some(9_000));
    reader.trace.push(crate::carchive::reader::Trace {
        class: "moGeneralCurveRef_w".into(),
        body: 0,
        at: 0,
    });
    assert!(matches!(sketchextref(&mut reader), Err(Stop::Refused(_))));
}

/// A dimension with its parameter by reference and no operands, then the next dimension.
#[test]
fn a_dimension_before_7000_can_end_at_its_operands() {
    const PARAMETER: u32 = 5;
    let mut bytes = Vec::new();
    push_fields(&mut bytes, "01 80 00*4 05 00 00 00 00*32");
    let end = bytes.len();
    push_fields(&mut bytes, "02 80 00*80");
    for (class, version, ends) in [
        ("sgSplineTanMagnitudeDim", 5_000, true),
        ("sgCircleDim", 5_000, true),
        ("sgSplineTanMagnitudeDim", 7_000, false),
        ("sgPntPntDist", 5_000, false),
    ] {
        let classes = HashMap::from([(1, class.into()), (2, "sgPntPntDist".into())]);
        let stands = read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            reader.objs.insert(PARAMETER, "moLengthParameter_c".into());
            reader.ptr(None).is_ok() && reader.p == end
        });
        assert_eq!(stands, ends, "{class} {version}");
    }
}

/// A line record before 11000 with no second endpoint, whose first endpoint has a small index or
/// one from `0x100` on.
#[test]
fn a_line_with_no_second_endpoint_names_its_first_after_the_header() {
    let read = |endpoints: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "ff ff 07 00 01 ff*8 00 00 80 bf u32:0 00 00 u16:5 u16:1 u16:2 u16:0 00 00 80 bf \
             00 00 0d 00 00*9 f64:1",
        );
        push_fields(&mut bytes, endpoints);
        push_fields(&mut bytes, "f64:-1 00 00 01 00 u32:0 u32:23");
        read_with(&bytes, Some(5_000), |reader| {
            let line = line(reader)?;
            assert_eq!(reader.p, bytes.len());
            assert_eq!(line.get("id"), &V::Int(23));
            assert_eq!(line.get("b"), &V::Int(0));
            Ok::<_, Stop>((line.get("i0").as_int(), line.get("i1").as_int()))
        })
    };
    let absent = "ff ff fe ff ff ff 00*4";
    for first in [0x2d, 0x22d] {
        let one = read(&format!("u16:{first} {absent}"));
        assert_eq!(one, Ok((Some(first), Some(0xffff))));
        let two = read(&format!("u16:{first} u16:7 u32:0"));
        assert_eq!(two, Ok((Some(first), Some(7))));
    }
    let stop = read("u16:0x22d ff ff fe ff ff ff 01 00*3");
    assert!(
        matches!(&stop, Err(Stop::Bad(message)) if message.contains("record zeros 2")),
        "{stop:?}"
    );
}

/// A parabola record holds the u32 index of its first point where other records hold a curve
/// type, so the index `0x40` is no style spline.
#[test]
fn a_parabola_whose_first_point_has_the_index_of_a_style_spline_is_a_parabola() {
    for (point, handles, parabola) in [
        (0x3e, "i32:-2 i32:-2", true),
        (0x40, "i32:-2 i32:-2", true),
        (0x40, "i32:-2 i32:-1", false),
    ] {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "ff ff 1f 00 03 ff*8 00 00 80 bf u32:1 00 00 u16:4 u16:2 u16:2 u16:0 00 00 80 bf \
             00 00 0c 00 00*9 f64:1 00*8 u16:62 u16:63 u32:0 f64:-1",
        );
        push_fields(
            &mut bytes,
            &format!("u32:{point} u32:65 {handles} f64:1 f64:0.5"),
        );
        push_fields(&mut bytes, "01 00 00 00 u32:49 u32:13");
        read_with(&bytes, Some(17_000), |reader| {
            let read = line(reader);
            if parabola {
                let read = read.expect("the parabola");
                assert!(!matches!(read.get("parabola"), V::None));
                assert_eq!(read.get("d"), &V::Int(49));
                assert_eq!(reader.p, bytes.len());
            } else {
                assert!(
                    matches!(&read, Err(Stop::Bad(message)) if message.contains("style spline")),
                    "{read:?}"
                );
            }
        });
    }
}

#[test]
fn the_word_32_of_a_spline_stands_before_its_two_values_of_minus_1000() {
    for (word, after, flags) in [
        (3, "f64:0 f64:0", true),
        (32, "f64:-1000 f64:-1000", true),
        (32, "f64:-1000 f64:0", false),
        (33, "f64:-1000 f64:-1000", false),
    ] {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, &format!("00*4 u32:{word} {after}"));
        let found = read_with(&bytes, None, |reader| spline_flags(reader, 0));
        assert_eq!(found, flags, "{word} {after}");
    }
}

/// The point reference of a plane through a point on a surface ends before the words of the plane.
#[test]
fn an_early_point_of_a_surface_plane_ends_before_the_words_of_the_plane() {
    let ends = |owner: &str, words: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00*4 u32:7 00*12 i32:-12345 i32:-12345 00*4 u32:6000 f64:0 f64:0.5 f64:2 \
                 {words} 04 80 11*8"
            ),
        );
        let classes = HashMap::from([(4, "moNodeName_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(6000), |reader| {
            for class in [owner, "moPointRef_w", "moCompSketchEntHandle_c"] {
                reader.open.push((class.into(), 0));
            }
            super::super::near_point_at(reader, 0)
        })
    };
    let plane = "moPntSurfRefPlnData_c";
    assert!(ends(plane, "u32:1 u32:1 00*4"));
    assert!(ends("moRefAxis_c", ""));
    assert!(!ends("moRefAxis_c", "u32:1 u32:1 00*4"));
    assert!(!ends(plane, "u32:1 u32:7 00*4"));
}

/// Before `swVersion` 9000 the point of a vertex follows the version of its handle block at once.
#[test]
fn an_early_vertex_reference_ends_with_its_point() {
    let lead = |version: u32, word: u32, after: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00 00 u32:{word} 00*4 u32:7 00*12 i32:-12345 i32:-12345 00*4 u32:{version} \
                 f64:0.25 f64:0.5 f64:-2 {after} 04 80 11*8"
            ),
        );
        let classes = HashMap::from([(4, "moNodeName_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            super::super::early_vertex_point(reader, 0)
        })
    };
    assert_eq!(lead(6000, 1, ""), Some(42));
    assert_eq!(lead(6000, 0, ""), Some(42));
    assert_eq!(lead(6000, 2, ""), None);
    assert_eq!(lead(6000, 1, "00*2"), None);
    assert_eq!(lead(9000, 1, ""), None);
}

/// Eight zero bytes stand before the f64 `1` of an early reference curve, sixteen from 9000.
#[test]
fn the_range_of_an_early_reference_curve_follows_the_version() {
    let end = |version: u32, zeros: usize| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("00*{zeros} f64:1 00 ff*8 00*9 01 00*8"),
        );
        crate::test_support::carchive::read_with(&bytes, Some(version), |reader| {
            super::super::ref_curve_tail_end(reader, 0)
        })
    };
    assert_eq!(end(6000, 8), Some(34));
    assert_eq!(end(6000, 16), Some(42));
    assert_eq!(end(12_000, 16), Some(42));
    assert_eq!(end(12_000, 8), None);
}

/// An edge writes 56 zero bytes before the same words and point.
#[test]
fn an_early_edge_reference_can_end_with_a_point() {
    let lead = |zeros: usize| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00*{zeros} 00 00 u32:1 00*4 u32:7 00*12 i32:-12345 i32:-12345 00*4 u32:6000 \
                 f64:0.25 f64:0 f64:-2 04 80 11*8"
            ),
        );
        let classes = HashMap::from([(4, "moNodeName_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(6000), |reader| {
            super::super::early_edge_point(reader, 0)
        })
    };
    assert_eq!(lead(56), Some(98));
    assert_eq!(lead(54), None);
}

/// A null pointer can stand in place of the backed-up geometry of an early reference.
#[test]
fn an_early_handle_block_can_end_with_a_null_pointer() {
    let left = |version: u32| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00 00 00 00 00*4 u32:7 00*12 i32:-12345 i32:-12345 00*4 u32:{version} 00*6 \
                 04 80 11*8"
            ),
        );
        let classes = HashMap::from([(4, "moSketchExtRef_w".into())]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            super::super::cseh_tail(reader, true)
                .ok()
                .map(|_| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(6000), Some(10));
    assert_ne!(left(9000), Some(10));
}
