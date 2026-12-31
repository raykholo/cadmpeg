// SPDX-License-Identifier: Apache-2.0
//! The cell of a slot handle and the tail of a sketch chain.

use super::super::{chain, slothandle};
use crate::carchive::reader::{Stop, V};
use crate::test_support::carchive::{read_with, read_with_classes};
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;
use std::sync::Arc;

#[test]
fn a_slot_handle_cell_ends_at_its_i32_before_7000() {
    let read = |cell: &str, version| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, cell);
        let end = bytes.len();
        push_fields(&mut bytes, "02 80 00 00 ff*4");
        let known = HashMap::from([(1, Arc::from("sgSlotHandle"))]);
        read_with_classes(&bytes, known, 9, Some(version), |reader| {
            slothandle(reader).map(|value| {
                assert_eq!(reader.p, end);
                assert_eq!(reader.counter, 10, "the cell is a further handle");
                value.as_list().map(<[V]>::len)
            })
        })
    };
    assert_eq!(read("00 00 ff*4 01 80 01 00 ff*4", 4_700), Ok(Some(3)));
    assert_eq!(
        read("00 00 ff*4 00*4 01 80 01 00 ff*4 00*4", 7_000),
        Ok(Some(3))
    );
    for (cell, version) in [
        ("00 00 ff*4 00*4 01 80 01 00 ff*4", 7_000),
        ("00 00 ff*4 01 80 01 00 fe ff*3", 4_700),
    ] {
        let stop = read(cell, version);
        assert!(
            matches!(&stop, Err(Stop::Bad(message)) if message.contains("slot handle cell")),
            "{stop:?}"
        );
    }
}

#[test]
fn a_sketch_chain_can_hold_one_word_among_its_last_zero_bytes() {
    let read = |tail: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "u16:2 u32:7 u32:1 u16:1 u32:0 u32:1 ff*12 u32:5 u32:5 ff fe ff 00 u16:0 u32:1 u32:0",
        );
        push_fields(&mut bytes, tail);
        read_with(&bytes, Some(11_000), |reader| {
            chain(reader)?;
            assert_eq!(reader.p, bytes.len());
            Ok::<_, Stop>(reader.sketch_chains[0].curves.clone())
        })
    };
    for tail in ["00*12 u32:0", "00*4 u32:10010 00*4 u32:0"] {
        assert_eq!(read(tail), Ok(vec![7, 1]), "{tail}");
    }
    for tail in ["00*4 u32:10011 00*4 u32:0", "00*4 u32:10010 01 00*3 u32:0"] {
        assert!(
            matches!(&read(tail), Err(Stop::Bad(message)) if message.contains("chain ")),
            "{tail}"
        );
    }
}
