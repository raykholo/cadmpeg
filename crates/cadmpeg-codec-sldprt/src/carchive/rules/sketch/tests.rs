use std::collections::HashMap;
use std::sync::Arc;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

use super::{core, cseh_tail, line, listed_point_follows, Rel};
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

/// The bytes of a relation with no operands in a file from 10000: eight zero bytes, i32 `-1`,
/// `zeros` zero bytes, `flag`, the relation type, a u32, a u16 and u32 `0xfffe`.
fn relation_bytes(zeros: usize, flag: &[u8]) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend_from_slice(&[0xff; 4]);
    bytes.extend(std::iter::repeat_n(0, zeros));
    bytes.extend_from_slice(flag);
    bytes.extend_from_slice(&17_u32.to_le_bytes());
    bytes.extend_from_slice(&2_u32.to_le_bytes());
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&0xfffe_u32.to_le_bytes());
    bytes
}

/// The bytes of a relation with no operands in a file before 10000: eight zero bytes, i32 `-1`,
/// fourteen zero bytes, the relation type, a u32, a u32 and u32 `0xfffe`.
fn relation_bytes_before_10000(third: u32) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend_from_slice(&[0xff; 4]);
    bytes.extend_from_slice(&[0; 14]);
    bytes.extend_from_slice(&17_u32.to_le_bytes());
    bytes.extend_from_slice(&2_u32.to_le_bytes());
    bytes.extend_from_slice(&third.to_le_bytes());
    bytes.extend_from_slice(&0xfffe_u32.to_le_bytes());
    bytes
}

/// Reads one relation from `bytes` followed by `tail` and padding, in a file of `version`;
/// returns where the read ended.
fn read_relation_then(bytes: &[u8], tail: &[u8], version: u32) -> Result<usize, Stop> {
    let mut padded = bytes.to_vec();
    padded.extend_from_slice(tail);
    padded.extend_from_slice(&[0; 64]);
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&padded, &arena, &DecodePolicy::desktop()).expect("context");
    let known = HashMap::from([(1, Arc::<str>::from("sgPointHandle"))]);
    let mut reader = Reader::new(&ctx, &padded, 0, known, 2, Some(version));
    let (group, kind) = core(&mut reader, 3)?;
    assert_eq!((group, kind), (3, Rel::Core));
    Ok(reader.p)
}

/// Reads one relation from `bytes` followed by padding, in a file of `version`.
fn read_relation(bytes: &[u8], version: u32) -> Result<usize, Stop> {
    read_relation_then(bytes, &[], version)
}

/// A handle of slot `slot` by its class tag (index 1).
fn point_handle(slot: u16) -> Vec<u8> {
    let mut bytes = vec![0x01, 0x80];
    bytes.extend_from_slice(&slot.to_le_bytes());
    bytes.extend_from_slice(&[0xff; 4]);
    bytes.extend_from_slice(&[0; 4]);
    bytes
}

#[test]
fn a_relation_before_10000_has_no_flag_word_and_a_u32_before_its_last_word() {
    for version in [6000, 9000] {
        for third in [0, 2] {
            let bytes = relation_bytes_before_10000(third);
            assert_eq!(read_relation(&bytes, version), Ok(bytes.len()), "{version}");
        }
    }
}

#[test]
fn a_relation_before_10000_reads_its_operand_handles_after_the_last_word() {
    let bytes = relation_bytes_before_10000(0);
    let mut tail = point_handle(5);
    tail.extend(point_handle(6));
    assert_eq!(
        read_relation_then(&bytes, &tail, 9000),
        Ok(bytes.len() + tail.len())
    );
}

#[test]
fn a_relation_from_10000_writes_a_flag_word_after_fourteen_zero_bytes() {
    for flag in [[0, 0], [1, 0]] {
        let bytes = relation_bytes(14, &flag);
        assert_eq!(read_relation(&bytes, 10000), Ok(bytes.len()), "{flag:?}");
        assert_eq!(read_relation(&bytes, 11000), Ok(bytes.len()), "{flag:?}");
    }
}

#[test]
fn a_relation_from_10000_in_the_form_before_10000_stops() {
    let bytes = relation_bytes_before_10000(0);
    for version in [10000, 11000] {
        assert!(
            matches!(read_relation(&bytes, version), Err(Stop::Bad(_))),
            "{version}"
        );
    }
}

#[test]
fn a_relation_from_18000_writes_a_seventeen_byte_run() {
    let bytes = relation_bytes(15, &[0, 0]);
    assert_eq!(read_relation(&bytes, 18000), Ok(bytes.len()));
}

/// The 17-byte attribute record every sketch record starts with.
fn attribute_record() -> Vec<u8> {
    let mut bytes = vec![0xff, 0xff, 0x1f, 0x00, 0x03];
    bytes.extend_from_slice(&[0xff; 8]);
    bytes.extend_from_slice(&[0x00, 0x00, 0x80, 0xbf]);
    bytes
}

/// A line record: the head, a null object pointer, `zeros` zero bytes, the endpoint indices,
/// a u32, f64 `-1`, curve type `0` and the ending.
fn line_bytes(zeros: usize, indices: [u16; 2]) -> Vec<u8> {
    let mut bytes = attribute_record();
    bytes.extend_from_slice(&2_u32.to_le_bytes());
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&[0xff, 0xff, 0xff, 0xff]);
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&[0x00, 0x00, 0x80, 0xbf]);
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&4_u16.to_le_bytes());
    bytes.extend_from_slice(&[0; 9]);
    bytes.extend_from_slice(&1.0_f64.to_le_bytes());
    bytes.extend(std::iter::repeat_n(0, zeros));
    for index in indices {
        bytes.extend_from_slice(&index.to_le_bytes());
    }
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&(-1.0_f64).to_le_bytes());
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.extend_from_slice(&9_u32.to_le_bytes());
    bytes
}

/// Reads one line record from `bytes` followed by padding; returns where the read ended.
fn read_line(bytes: &[u8], version: u32) -> Result<usize, Stop> {
    let mut padded = bytes.to_vec();
    padded.extend_from_slice(&[0; 64]);
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&padded, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &padded, 0, HashMap::new(), 0, Some(version));
    line(&mut reader)?;
    Ok(reader.p)
}

#[test]
fn a_line_before_11000_holds_its_endpoint_indices_at_once_for_any_first_index() {
    for indices in [[0, 1], [0, 0x40], [2, 3], [0x120, 4]] {
        let bytes = line_bytes(0, indices);
        assert_eq!(read_line(&bytes, 10000), Ok(bytes.len()), "{indices:?}");
    }
}

#[test]
fn a_line_from_11000_holds_eight_zero_bytes_before_its_endpoint_indices() {
    for indices in [[0, 1], [0, 0], [3, 4]] {
        let bytes = line_bytes(8, indices);
        assert_eq!(read_line(&bytes, 11000), Ok(bytes.len()), "{indices:?}");
    }
}

#[test]
fn a_line_with_a_short_zero_run_before_its_endpoint_indices_stops() {
    let bytes = line_bytes(4, [0, 1]);
    assert!(matches!(read_line(&bytes, 11000), Err(Stop::Bad(_))));
}

/// A record head up to the f64 `1` at +48 whose object pointer is an `sgExtEnt_c` holding a
/// null pointer.
fn projected_head() -> Vec<u8> {
    let mut bytes = attribute_record();
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&[0xff; 4]);
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&1_u16.to_le_bytes());
    bytes.extend_from_slice(&[0x00, 0x00, 0x80, 0xbf]);
    bytes.extend_from_slice(b"\xff\xff\x01\x00\x0a\x00sgExtEnt_c");
    bytes.extend_from_slice(&[0, 0]);
    bytes.extend_from_slice(&4_u16.to_le_bytes());
    bytes.extend_from_slice(&[0; 9]);
    bytes.extend_from_slice(&1.0_f64.to_le_bytes());
    bytes
}

/// Runs the probe on `bytes` and returns its answer and the read position after it.
fn probe_listed_point(bytes: &[u8]) -> (Result<bool, Stop>, usize) {
    let mut padded = bytes.to_vec();
    padded.extend_from_slice(&[0; 64]);
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&padded, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &padded, 0, HashMap::new(), 0, Some(11000));
    let found = listed_point_follows(&mut reader);
    (found, reader.p)
}

#[test]
fn a_projected_record_with_a_coordinate_mask_is_a_point_among_the_curves() {
    for mask in [0x001e_u16, 0x001f, 0x000e] {
        let mut bytes = projected_head();
        bytes.extend_from_slice(&[0; 8]);
        bytes.extend_from_slice(&mask.to_le_bytes());
        bytes.extend_from_slice(&0.25_f64.to_le_bytes());
        bytes.extend_from_slice(&0.5_f64.to_le_bytes());
        assert_eq!(probe_listed_point(&bytes), (Ok(true), 0), "{mask:#x}");
    }
}

#[test]
fn a_projected_record_with_endpoint_indices_and_f64_minus_one_is_a_curve() {
    let mut bytes = projected_head();
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(&0x001e_u16.to_le_bytes());
    bytes.extend_from_slice(&3_u16.to_le_bytes());
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    bytes.extend_from_slice(&(-1.0_f64).to_le_bytes());
    assert_eq!(probe_listed_point(&bytes), (Ok(false), 0));
}

#[test]
fn a_record_with_a_null_object_pointer_is_not_probed() {
    let bytes = line_bytes(8, [0x1e, 3]);
    assert_eq!(probe_listed_point(&bytes), (Ok(false), 0));
}
