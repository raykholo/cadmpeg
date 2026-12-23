use crate::carchive::reader::{Reader, Stop};
use crate::carchive::rules::feature::revolve_axis_tail;
use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use std::collections::HashMap;
use std::sync::Arc;

/// The map index of the class of the revolve's end specification.
const END_SPEC_CLASS: u16 = 5;

/// The bytes of the declaration of a `moRevEndSpec_c` class.
fn end_spec_declaration() -> Vec<u8> {
    let name = b"moRevEndSpec_c";
    let mut bytes = vec![0xff, 0xff, 0x01, 0x00];
    bytes.extend(
        u16::try_from(name.len())
            .expect("name length")
            .to_le_bytes(),
    );
    bytes.extend(name);
    bytes
}

/// The u32 `0` that files of `swVersion` 16000 and above write, seven f64 and a zero byte.
fn tail_bytes(with_u32: bool, values: [f64; 7]) -> Vec<u8> {
    let mut bytes = Vec::new();
    if with_u32 {
        bytes.extend([0; 4]);
    }
    for value in values {
        bytes.extend(value.to_le_bytes());
    }
    bytes.push(0);
    bytes
}

/// Reads the axis tail at the start of `bytes` for a file of `version`: the result and the position after it.
fn read(bytes: &[u8], version: u32) -> (Result<(), Stop>, usize) {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let known = HashMap::from([(u32::from(END_SPEC_CLASS), Arc::from("moRevEndSpec_c"))]);
    let mut reader = Reader::new(&ctx, bytes, 0, known, 0x40, Some(version));
    let result = revolve_axis_tail(&mut reader);
    (result, reader.p)
}

#[test]
fn the_tail_of_a_sketch_line_axis_is_read_before_the_end_specification() {
    let values = [0.0175, 0.031, 0.0, 0.0125, 0.0, 0.0, -1.0];
    for (version, with_u32) in [(15000, false), (16000, true), (19000, true)] {
        let mut bytes = tail_bytes(with_u32, values);
        let tail = bytes.len();
        bytes.extend(end_spec_declaration());
        let (result, end) = read(&bytes, version);
        assert_eq!(result, Ok(()), "{version}");
        assert_eq!(end, tail, "{version}");
    }
}

#[test]
fn a_reader_at_the_end_specification_has_no_tail_left_to_read() {
    let mut declared = end_spec_declaration();
    declared.extend([0x11; 64]);
    let mut tagged = (0x8000 | END_SPEC_CLASS).to_le_bytes().to_vec();
    tagged.extend([0x11; 64]);
    for version in [15000, 16000, 19000] {
        for bytes in [&declared, &tagged] {
            let (result, end) = read(bytes, version);
            assert_eq!(result, Ok(()), "{version}");
            assert_eq!(end, 0, "{version}");
        }
    }
}

#[test]
fn a_tail_that_lacks_its_zero_words_is_refused_where_no_end_specification_stands() {
    let mut bytes = tail_bytes(true, [0.5; 7]);
    bytes[0] = 1;
    bytes.extend(end_spec_declaration());
    let (result, _) = read(&bytes, 16000);
    assert!(matches!(result, Err(Stop::Bad(_))));
    let mut bytes = tail_bytes(false, [0.5; 7]);
    let last = bytes.len() - 1;
    bytes[last] = 1;
    bytes.extend(end_spec_declaration());
    let (result, _) = read(&bytes, 15000);
    assert!(matches!(result, Err(Stop::Bad(_))));
}

fn end_spec_body() -> Vec<u8> {
    let mut bytes = 1_u32.to_le_bytes().to_vec();
    bytes.extend([0; 24]);
    for value in [0.25_f64, 0.75] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend([0; 8]);
    bytes
}

fn read_end_slot_form(form: u8) {
    use crate::carchive::reader::Ptr;
    use crate::carchive::rules::feature::revolve_axis_end;

    let mut declared = end_spec_declaration();
    declared.extend(end_spec_body());
    let mut bytes = Vec::new();
    if form >= 2 {
        bytes.extend_from_slice(&declared);
    }
    let start = bytes.len();
    if form == 0 || form == 2 {
        bytes.extend(tail_bytes(false, [0.0; 7]));
    }
    match form {
        0 => bytes.extend([0; 2]),
        1 => bytes.extend_from_slice(&declared),
        2 => bytes.extend(2_u16.to_le_bytes()),
        _ => {
            bytes.extend(0x8001_u16.to_le_bytes());
            bytes.extend(end_spec_body());
        }
    }
    let end = bytes.len();
    bytes.extend(end_spec_declaration());
    bytes.extend(end_spec_body());
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &bytes, 0, HashMap::new(), 1, Some(11000));
    if form >= 2 {
        reader.ptr(Some(&["moRevEndSpec_c"])).expect("first object");
    }
    assert_eq!(reader.p, start);
    revolve_axis_end(&mut reader, &Ptr::Null).expect("end slot");
    assert_eq!(reader.p, end, "form {form}");
    reader
        .ptr(Some(&["moRevEndSpec_c"]))
        .expect("following object");
    assert_eq!(reader.p, bytes.len());
    assert_eq!(
        reader.known.get(&1).map(AsRef::as_ref),
        Some("moRevEndSpec_c")
    );
    let expected_counter = match form {
        0 => 3,
        3 => 6,
        _ => 5,
    };
    assert_eq!(reader.counter, expected_counter);
}

#[test]
fn revolve_axis_end_reads_a_null_slot() {
    read_end_slot_form(0);
}

#[test]
fn revolve_axis_end_reads_a_new_declaration() {
    read_end_slot_form(1);
}

#[test]
fn revolve_axis_end_reads_an_object_reference() {
    read_end_slot_form(2);
}

#[test]
fn revolve_axis_end_reads_a_reused_class_tag() {
    read_end_slot_form(3);
}

/// An axis line whose first value opens with zero bytes.
const ROUND_LINE: [f64; 7] = [1.0, 0.0, 0.25, 0.0, 0.0, -1.0, 0.0];

/// Two i32 `-12345`, u32 `0`, the version slot `0` and sixteen zero bytes.
fn zero_version_block() -> Vec<u8> {
    let mut bytes = crate::carchive::rules::feature::M12345[..8].to_vec();
    bytes.extend([0; 24]);
    bytes
}

/// The tail of a sketch-line handle before a revolve's axis `values`, and the end specification.
fn line_handle(values: [f64; 7]) -> Vec<u8> {
    let mut bytes = vec![0; 28];
    bytes.extend(zero_version_block());
    bytes.extend(tail_bytes(false, values));
    bytes.extend(end_spec_declaration());
    bytes.extend(end_spec_body());
    bytes
}

/// The offset of the axis values in [`line_handle`].
const LINE_HANDLE_VALUES: usize = 60;

/// Reads a sketch-line handle's tail in a file of `swVersion` 11000: the end of the tail, and the
/// result and the end of the revolve's axis slot after it.
fn read_line_handle(bytes: &[u8]) -> (usize, Result<(), Stop>, usize) {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 1, Some(11000));
    crate::carchive::rules::sketch::cseh_tail(&mut reader, false).expect("handle tail");
    let tail = reader.p;
    let result = crate::carchive::rules::feature::revolve_axis_end(
        &mut reader,
        &crate::carchive::reader::Ptr::Null,
    );
    (tail, result, reader.p)
}

#[test]
fn a_zero_version_line_handle_ends_before_an_axis_value_that_opens_with_zero_bytes() {
    let bytes = line_handle(ROUND_LINE);
    assert_eq!(
        read_line_handle(&bytes),
        (LINE_HANDLE_VALUES, Ok(()), bytes.len())
    );
}

#[test]
fn a_zero_version_line_handle_without_an_axis_line_keeps_its_longer_zero_run() {
    let mut direction = ROUND_LINE;
    direction[5] = 2.0;
    let (tail, _, _) = read_line_handle(&line_handle(direction));
    assert_eq!(tail, LINE_HANDLE_VALUES + 4);
    let truncated = &line_handle(ROUND_LINE)[..LINE_HANDLE_VALUES + 57];
    let (tail, result, _) = read_line_handle(truncated);
    assert_eq!(tail, LINE_HANDLE_VALUES + 4);
    assert!(result.is_err());
}

/// A `moCompRefAxis_c` with a zero version slot, the axis `values` and the end specification.
fn reference_axis(values: [f64; 7]) -> Vec<u8> {
    let mut bytes = crate::test_support::carchive::declaration("moCompRefAxis_c");
    bytes.extend(crate::test_support::carchive::declaration(
        "moUnitComponent_c",
    ));
    bytes.extend([2, 0, 0, 0]);
    bytes.extend([0; 39]);
    bytes.extend([0xff; 16]);
    bytes.extend([0; 8]);
    bytes.extend(17_u32.to_le_bytes());
    bytes.extend(0x5b00_0001_u32.to_le_bytes());
    bytes.extend([0; 12]);
    bytes.extend(zero_version_block());
    bytes.extend(tail_bytes(false, values));
    bytes.extend(end_spec_declaration());
    bytes.extend(end_spec_body());
    bytes
}

/// Reads a reference axis and the revolve's axis slot after it in a file of `swVersion` 11000.
fn read_reference_axis(bytes: &[u8]) -> (Result<(), Stop>, usize) {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 1, Some(11000));
    let result = reader
        .ptr(None)
        .and_then(|axis| crate::carchive::rules::feature::revolve_axis_end(&mut reader, &axis));
    (result, reader.p)
}

#[test]
fn a_zero_version_reference_axis_is_read_to_the_end_specification() {
    let bytes = reference_axis([0.0625, 0.0, 0.25, 0.0, 0.0, 0.0, 1.0]);
    assert_eq!(read_reference_axis(&bytes), (Ok(()), bytes.len()));
}

#[test]
fn a_zero_version_reference_axis_without_a_whole_line_is_refused() {
    let line = [0.0625, 0.0, 0.25, 0.0, 0.0, 0.0, 1.0];
    let mut direction = line;
    direction[6] = 0.5;
    let whole = reference_axis(line);
    let values_end = whole.len() - end_spec_declaration().len() - end_spec_body().len();
    for bytes in [&reference_axis(direction)[..], &whole[..values_end - 9]] {
        let (result, _) = read_reference_axis(bytes);
        assert!(matches!(result, Err(Stop::Bad(_))), "{result:?}");
    }
}

#[test]
fn an_end_specification_slot_refuses_a_reference_to_another_class() {
    let mut bytes = crate::test_support::carchive::declaration("moNodeName_c");
    bytes.extend(crate::test_support::carchive::name_body());
    let start = bytes.len();
    bytes.extend(tail_bytes(false, [0.0; 7]));
    bytes.extend(2_u16.to_le_bytes());
    bytes.extend(end_spec_declaration());
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &bytes, 0, HashMap::new(), 1, Some(11000));
    reader.ptr(None).expect("a name");
    assert_eq!(reader.p, start);
    let result = crate::carchive::rules::feature::revolve_axis_end(
        &mut reader,
        &crate::carchive::reader::Ptr::Null,
    );
    assert!(matches!(result, Err(Stop::Bad(_))), "{result:?}");
}
