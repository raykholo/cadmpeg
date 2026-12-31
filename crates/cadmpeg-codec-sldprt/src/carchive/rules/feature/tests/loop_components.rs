// SPDX-License-Identifier: Apache-2.0
use crate::carchive::reader::Stop;
use crate::test_support::carchive::read_with_classes;
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;

/// A loop component of `swVersion` 10000: its unit component, a zero byte and a null reference.
const LOOP: &str = "01 80 02 80 02 00*42 00 00 00";

/// Reads one object from `fields`, and gives the number of bytes after it.
fn left_after(fields: &str) -> Result<usize, Stop> {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, fields);
    let classes = HashMap::from([
        (1, "moCompLoop_c".into()),
        (2, "moUnitComponent_c".into()),
        (3, "suObList".into()),
    ]);
    read_with_classes(&bytes, classes, 9, Some(10_000), |reader| {
        reader.ptr(None).map(|_| bytes.len() - reader.p)
    })
}

#[test]
fn every_loop_of_a_list_ends_with_its_word() {
    for word in [1, 2] {
        let member = format!("{LOOP} u32:{word} 00*4");
        let list = format!("03 80 u16:2 {member} {member} 03 80");
        assert_eq!(left_after(&list), Ok(2), "{word}");
    }
    assert_eq!(
        left_after(&format!("03 80 u16:2 {LOOP} {LOOP} 03 80")),
        Ok(2)
    );
}

#[test]
fn a_loop_of_a_list_does_not_take_another_word() {
    for tail in ["u32:3 00*4", "u32:2 01 00*3", "u32:2 00*3"] {
        let list = format!("03 80 u16:1 {LOOP} {tail} 03 80");
        assert_ne!(left_after(&list), Ok(2), "{tail}");
    }
}

/// After a loop outside a list, u32 `2` and four zero bytes lead the next edge or display object.
#[test]
fn a_loop_outside_a_list_leaves_the_word_2() {
    assert_eq!(left_after(&format!("{LOOP} u32:2 00*4 03 80")), Ok(10));
    assert_eq!(left_after(&format!("{LOOP} u32:1 00*4 03 80")), Ok(2));
}

/// An edge component with a null reference.
const EDGE: &str = "04 80 02 80 02 00*42 00 00 00";

/// Reads a list of two edges, each with `zeros` zero bytes after it, held by the last of the nested
/// `holders`, and gives the number of bytes after the list.
fn edges_left(version: u32, holders: &[&'static str], zeros: usize) -> Result<usize, Stop> {
    let mut bytes = Vec::new();
    let edge = format!("{EDGE} 00*{zeros}");
    push_fields(&mut bytes, &format!("03 80 u16:2 {edge} {edge} 03 80"));
    let classes = HashMap::from([
        (2, "moUnitComponent_c".into()),
        (3, "suObList".into()),
        (4, "moCompEdge_c".into()),
    ]);
    read_with_classes(&bytes, classes, 9, Some(version), |reader| {
        for &holder in holders {
            reader.open.push((holder.into(), 0));
        }
        reader.ptr(None).map(|_| bytes.len() - reader.p)
    })
}

#[test]
fn a_listed_edge_of_a_chamfer_before_version_10000_ends_after_58_zero_bytes() {
    assert_eq!(edges_left(5000, &["Chamfer_c"], 58), Ok(2));
    assert_eq!(edges_left(5000, &["Chamfer_c"], 62), Ok(2));
    assert_eq!(edges_left(10_000, &["Chamfer_c"], 62), Ok(2));
    let marked = ["Chamfer_c", "moPMarkRecord_c"];
    assert_eq!(edges_left(5000, &marked, 58), Ok(2));
    for (version, holder, zeros) in [
        (10_000, "Chamfer_c", 58),
        (5000, "Fillet_c", 58),
        (5000, "moPMarkRecord_c", 58),
        (5000, "Chamfer_c", 57),
    ] {
        assert_ne!(
            edges_left(version, &[holder], zeros),
            Ok(2),
            "{version} {holder} {zeros}"
        );
    }
}
