use std::collections::HashMap;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

use super::cseh_tail;
use crate::carchive::reader::{Reader, Stop, V};
use crate::carchive::rules::feature::M12345;

/// A framed UTF-16 `CString` of `text`.
fn cstring(text: &str) -> Vec<u8> {
    let mut bytes = vec![
        0xff,
        0xfe,
        0xff,
        u8::try_from(text.len()).expect("short text"),
    ];
    for unit in text.encode_utf16() {
        bytes.extend_from_slice(&unit.to_le_bytes());
    }
    bytes
}

/// The tail of a handle with a string: the u32, u16 `0`, a null pointer, the
/// 20 bytes before the two i32 `-12345`, a zero u32, the version, 18 zero
/// bytes and the entity name.
fn named_handle_tail(version: u32) -> Vec<u8> {
    let mut bytes = vec![0; 4];
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&[0; 20]);
    bytes.extend_from_slice(&M12345[..8]);
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&version.to_le_bytes());
    bytes.extend_from_slice(&[0; 18]);
    bytes.extend(cstring("e"));
    bytes
}

/// Reads the tail at the start of `bytes`; returns its entity name and where
/// the read ended.
fn read_tail(bytes: &[u8]) -> Result<(Option<String>, usize), Stop> {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 0, Some(11000));
    let tail = cseh_tail(&mut reader, false)?;
    let V::List(items) = tail else {
        panic!("a list");
    };
    let name = items.get(1).and_then(V::as_str).map(str::to_owned);
    Ok((name, reader.p))
}

#[test]
fn a_handle_tail_with_a_string_holds_a_version_from_4400() {
    for version in [4400, 5000, 6000, 7000, 9000, 17000] {
        let bytes = named_handle_tail(version);
        assert_eq!(
            read_tail(&bytes),
            Ok((Some("e".to_owned()), bytes.len())),
            "{version}"
        );
    }
}

#[test]
fn a_handle_tail_with_a_string_and_a_version_below_4400_stops() {
    for version in [4300, 0] {
        let bytes = named_handle_tail(version);
        assert!(matches!(read_tail(&bytes), Err(Stop::Bad(_))), "{version}");
    }
}

#[test]
fn a_handle_tail_with_a_string_and_a_version_that_is_not_a_hundred_stops() {
    let bytes = named_handle_tail(7050);
    assert!(matches!(read_tail(&bytes), Err(Stop::Bad(_))));
}
