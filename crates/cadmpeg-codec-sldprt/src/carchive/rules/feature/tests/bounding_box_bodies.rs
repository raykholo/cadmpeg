use crate::carchive::reader::Stop;
use crate::carchive::rules::feature::bbox;
use crate::test_support::carchive::declaration;
use crate::test_support::carchive::read_with_classes;
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;

fn bytes(count: u16) -> Vec<u8> {
    let mut bytes = 1_u32.to_le_bytes().to_vec();
    for value in [0.0_f64, 0.0, 0.0, 0.01] {
        bytes.extend(value.to_le_bytes());
    }
    push_fields(&mut bytes, "00*14 u16:9 00*6 u32:1");
    bytes.extend(count.to_le_bytes());
    for _ in 0..count {
        bytes.extend(declaration("moCompSolidBody_c"));
        bytes.extend(declaration("moUnitComponent_c"));
        push_fields(&mut bytes, "02 00 00 00 00*39 ff*16 00*20 00*2");
    }
    bytes.extend(1_u32.to_le_bytes());
    bytes.extend(103_u32.to_le_bytes());
    for value in [27_u32, 109, 53, 1] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend(0x8001_u16.to_le_bytes());
    bytes
}

#[test]
fn bounding_box_body_list_rejects_short_bodies_and_large_identifier_counts() {
    let mut bytes = bytes(1);
    let ids_at = bytes.len() - 26;
    bytes[ids_at..ids_at + 4].copy_from_slice(&4097_u32.to_le_bytes());
    for bytes in [&bytes[..], &bytes[..bytes.len() - 35]] {
        read_with_classes(bytes, HashMap::new(), 2, Some(16000), |reader| {
            assert!(bbox(reader).is_err());
            assert!(reader.native_body_lists.is_empty());
        });
    }
}

/// The first word of the box of a contour group states whether the identifier of a body follows.
#[test]
fn a_contour_group_box_can_name_no_body() {
    let read = |words: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!("u32:1 f64:0.1 f64:0.2 f64:0 f64:0.3 {words} u16:1 u32:100000"),
        );
        read_with_classes(&bytes, HashMap::new(), 2, Some(9_000), |reader| {
            reader.st.core.skbox = true;
            bbox(reader).map(|read| (bytes.len() - reader.p, read.get("id").as_int()))
        })
    };
    assert_eq!(read("u32:1 u16:214 u16:1 00*14 u32:0"), Ok((6, Some(214))));
    assert_eq!(read("u32:0 u16:1 00*14 u32:0"), Ok((6, None)));
    for words in [
        "u32:0 u16:0 00*14 u32:0",
        "u32:0 u16:1 00*12 u16:7 u32:0",
        "u32:0 u16:214 u16:1 00*14 u32:0",
    ] {
        let end = read(words);
        assert!(matches!(end, Err(Stop::Bad(_))), "{words}: {end:?}");
    }
}
