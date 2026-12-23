use crate::carchive::reader::Stop;
use crate::carchive::rules::feature::dimension::refdimhandle;
use crate::carchive::rules::rule;
use crate::test_support::carchive::read_object;

/// A new-class declaration of `name`, whose object follows.
fn declaration(name: &str) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xff, 1, 0];
    bytes.extend_from_slice(
        &u16::try_from(name.len())
            .expect("name fits u16")
            .to_le_bytes(),
    );
    bytes.extend_from_slice(name.as_bytes());
    bytes
}

/// The prefix of a dimension handle in a file of `version` from 13000: 42 bytes, sixteen `ff` bytes, 20 bytes, the
/// optional version word, 14 bytes, a zero byte, i32 `-1` and six zero bytes.
fn handle_prefix(with_version: Option<u32>) -> Vec<u8> {
    let mut bytes = vec![0x05; 42];
    bytes.extend([0xff; 16]);
    bytes.extend([0; 20]);
    if let Some(version) = with_version {
        bytes.extend(version.to_le_bytes());
    }
    bytes.extend([0; 14]);
    bytes.extend([0x00, 0xff, 0xff, 0xff, 0xff]);
    bytes.extend([0; 6]);
    bytes
}

/// The body of a `moRefDim2E_c` object with `zeros` zero bytes before its first f64 `1`.
fn dimension_body(first: u32, second: u32, zeros: usize) -> Vec<u8> {
    let one = 1.0_f64.to_le_bytes();
    let mut bytes = Vec::new();
    for word in [2_u32, first, second] {
        bytes.extend(word.to_le_bytes());
    }
    bytes.extend(vec![0; zeros]);
    bytes.extend(one);
    bytes.extend([0, 1]);
    bytes.extend(one);
    bytes.extend([0; 17]);
    bytes.push(1);
    bytes.extend([0; 9]);
    bytes
}

/// A handle, the declaration of its dimension and the dimension's body.
fn handle_with_dimension(with_version: Option<u32>, body: &[u8]) -> Vec<u8> {
    let mut bytes = handle_prefix(with_version);
    bytes.extend(declaration("moRefDim2E_c"));
    bytes.extend_from_slice(body);
    bytes
}

#[test]
fn a_reference_dimension_handle_reads_its_dimension_with_41_zero_bytes_below_19000() {
    for version in [13000, 14000, 16000] {
        let bytes = handle_with_dimension(None, &dimension_body(0x31, 0x17, 41));
        let (result, end) = read_object(&bytes, Some(version), refdimhandle);
        assert!(result.is_ok(), "{version}: {result:?}");
        assert_eq!(end, bytes.len(), "{version}");
    }
}

#[test]
fn a_reference_dimension_handle_reads_its_dimension_with_42_zero_bytes_from_19000() {
    let bytes = handle_with_dimension(Some(19000), &dimension_body(0x29, 0x13, 42));
    let (result, end) = read_object(&bytes, Some(19000), refdimhandle);
    assert!(result.is_ok(), "{result:?}");
    assert_eq!(end, bytes.len());
}

/// The handle reads the dimension at `bytes` to its end in a file of `version`.
fn reads_to_the_end(bytes: &[u8], version: u32) {
    let (result, end) = read_object(bytes, Some(version), refdimhandle);
    assert!(result.is_ok(), "{version}: {result:?}");
    assert_eq!(end, bytes.len(), "{version}");
}

#[test]
fn the_shorter_zero_run_reads_from_19000_and_the_longer_one_does_not_read_before_19000() {
    reads_to_the_end(
        &handle_with_dimension(None, &dimension_body(0x31, 0x17, 41)),
        19000,
    );
    let long = handle_with_dimension(None, &dimension_body(0x31, 0x17, 42));
    let (_, end) = read_object(&long, Some(16000), refdimhandle);
    assert!(end < long.len());
}

#[test]
fn a_reference_dimension_reads_a_first_word_that_is_not_two() {
    let mut body = dimension_body(0x31, 0x17, 41);
    body[0] = 3;
    reads_to_the_end(&handle_with_dimension(None, &body), 16000);
}

#[test]
fn a_reference_dimension_keeps_a_changed_tail_in_its_body() {
    let mut body = dimension_body(0x31, 0x17, 41);
    let last = body.len() - 1;
    body[last] = 1;
    reads_to_the_end(&handle_with_dimension(None, &body), 16000);
}

#[test]
fn both_reference_dimension_classes_have_rules() {
    assert!(rule("moRefDimHandle_c").is_some());
    assert!(rule("moRefDim2E_c").is_some());
}

fn framed_dimension(version: u32, flag: u8) -> Vec<u8> {
    let mut bytes = Vec::new();
    for word in [2_u32, 0x39, 0x21] {
        bytes.extend(word.to_le_bytes());
    }
    bytes.extend([0; 16]);
    if version >= 19000 {
        bytes.push(0);
    }
    bytes.push(flag);
    for value in [
        0.0_f64, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0,
    ] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend(1.0_f64.to_le_bytes());
    bytes.extend([0, 1]);
    for value in [0.0_f64, 1.0, 0.0] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend([0, 1]);
    bytes.extend([0; 9]);
    bytes
}

#[test]
fn a_reference_dimension_retains_its_full_frame_and_direction() {
    use crate::carchive::rules::feature::dimension::refdim2e;

    for version in [14000, 16000, 19000] {
        let bytes = framed_dimension(version, 1);
        let (result, end) = read_object(&bytes, Some(version), refdim2e);
        let value = result.expect("full frame");
        assert_eq!(end, bytes.len());
        assert_eq!(value.get("a").as_int(), Some(0x39));
        assert_eq!(value.get("b").as_int(), Some(0x21));
        assert_eq!(value.get("frame_flag").as_int(), Some(1));
        let expected = [
            0.0_f64, -1.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0,
        ]
        .map(crate::carchive::reader::V::from);
        assert_eq!(value.get("frame").as_list().expect("frame"), expected);
        assert_eq!(
            value.get("direction").as_list().expect("direction"),
            [0.0_f64, 1.0, 0.0].map(crate::carchive::reader::V::from)
        );
    }
}

#[test]
fn an_unknown_reference_dimension_frame_flag_stops() {
    use crate::carchive::rules::feature::dimension::refdim2e;

    let bytes = framed_dimension(16000, 2);
    let (result, _) = read_object(&bytes, Some(16000), refdim2e);
    assert!(matches!(result, Err(Stop::Bad(_))));
}

#[test]
fn a_truncated_reference_dimension_frame_stops() {
    use crate::carchive::rules::feature::dimension::refdim2e;

    let bytes = framed_dimension(19000, 1);
    let (result, _) = read_object(&bytes[..80], Some(19000), refdim2e);
    assert!(matches!(result, Err(Stop::End(_))));
}

#[test]
fn a_reference_dimension_handle_can_open_a_one_entity_dimension() {
    let mut bytes = handle_prefix(None);
    bytes.extend(declaration("moRefDim1E_c"));
    bytes.extend(dimension_body(0x1167, 0x2cd, 41));
    let (result, end) = read_object(&bytes, Some(16000), refdimhandle);
    assert!(result.is_ok(), "{result:?}");
    assert_eq!(end, bytes.len());
}

/// A reference dimension body read by the general rule: u32 `2`, two words, seventeen zero
/// bytes, frame flag `1`, twelve f64, scale `1`, bytes `0`, `1`, a direction, then `tail`.
fn general_body(tail: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::new();
    for word in [2_u32, 0x1d5, 0x90] {
        bytes.extend(word.to_le_bytes());
    }
    bytes.extend([0; 17]);
    bytes.push(1);
    for value in [
        1.0_f64, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0,
    ] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend([0, 1]);
    for value in [0.0_f64, 1.0, 0.0] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend_from_slice(tail);
    bytes
}

#[test]
fn a_reference_dimension_can_write_a_second_direction() {
    let mut tail = vec![1];
    for value in [0.0_f64, 0.0, -1.0] {
        tail.extend(value.to_le_bytes());
    }
    tail.push(1);
    tail.extend([0; 9]);
    let mut bytes = general_body(&tail);
    let end = bytes.len();
    bytes.extend(declaration("moCompFace_c"));
    let (result, at) = read_object(&bytes, Some(18000), crate::carchive::rules::refdim::refdim);
    assert!(result.is_ok(), "{result:?}");
    assert_eq!(at, end);
}

#[test]
fn a_reference_dimension_without_a_second_direction_keeps_its_eleven_bytes() {
    let mut tail = vec![0, 1];
    tail.extend([0; 9]);
    let mut bytes = general_body(&tail);
    let end = bytes.len();
    bytes.extend(declaration("moCompFace_c"));
    let (result, at) = read_object(&bytes, Some(18000), crate::carchive::rules::refdim::refdim);
    assert!(result.is_ok(), "{result:?}");
    assert_eq!(at, end);
}

/// The version of the files the dimensions with a parameter are read in.
const PARAMETER_VERSION: u32 = 16000;

/// A declared `class` dimension that holds its parameter: u32 `1`, a declared
/// `moLengthParameter_c`, and the frame and direction of [`framed_dimension`].
fn parameter_dimension(class: &str) -> Vec<u8> {
    let mut bytes = declaration(class);
    bytes.extend(1_u32.to_le_bytes());
    bytes.extend(declaration("moLengthParameter_c"));
    bytes.extend(0x8001_u16.to_le_bytes());
    bytes.extend(crate::test_support::carchive::name_body());
    bytes.extend([0; 8]);
    bytes.extend([0xff; 4]);
    bytes.extend([0; 4]);
    crate::test_support::carchive::put_empty_cstring(&mut bytes);
    bytes.extend([0; 2]);
    bytes.extend(0.375_f64.to_le_bytes());
    bytes.push(0);
    bytes.extend([0; 2]);
    bytes.extend(23_u32.to_le_bytes());
    bytes.extend_from_slice(&framed_dimension(PARAMETER_VERSION, 1)[12..]);
    bytes
}

/// A reference plane operand: u16 `0`, kind `7` and a declared `moCompRefPlane_c` that ends after
/// its identifier, its stamp and one u32.
fn plane_operand(source: u32) -> Vec<u8> {
    let mut bytes = vec![0, 0, 7, 0];
    bytes.extend(declaration("moCompRefPlane_c"));
    bytes.extend(declaration("moUnitComponent_c"));
    bytes.extend([2, 0, 0, 0]);
    bytes.extend([0; 39]);
    bytes.extend([0xff; 16]);
    bytes.extend([0; 20]);
    for word in [source, 0x5b00_0002, 0] {
        bytes.extend(word.to_le_bytes());
    }
    bytes
}

/// A declared `moRefDimHandle_c` with a `class` dimension that holds its parameter, the head flag
/// `flag`, `operands` plane operands and the placement.
fn operand_handle(class: &str, flag: u32, operands: u32) -> Vec<u8> {
    let mut bytes = declaration("moRefDimHandle_c");
    bytes.extend(handle_prefix(None));
    bytes.extend(parameter_dimension(class));
    bytes.extend(9_u16.to_le_bytes());
    bytes.extend(flag.to_le_bytes());
    bytes.extend([0; 6]);
    for source in 0..operands {
        bytes.extend(plane_operand(source + 3));
    }
    bytes.extend([0; 18]);
    for gap in [0, 0, 0, 0, 262, 40] {
        bytes.extend(vec![0; gap]);
        crate::test_support::carchive::put_empty_cstring(&mut bytes);
    }
    bytes
}

fn read_operand_handle(bytes: &[u8]) -> (Result<crate::carchive::reader::V, Stop>, usize) {
    read_object(bytes, Some(PARAMETER_VERSION), |reader| {
        reader.ptr(None).map(crate::carchive::reader::V::from)
    })
}

#[test]
fn a_handle_whose_dimension_holds_its_parameter_reads_its_operands_and_placement() {
    for (class, operands) in [("moRefDim2E_c", 2), ("moRefDim1E_c", 1)] {
        let bytes = operand_handle(class, 1, operands);
        let (result, end) = read_operand_handle(&bytes);
        assert!(result.is_ok(), "{class}: {result:?}");
        assert_eq!(end, bytes.len(), "{class}");
    }
}

#[test]
fn a_handle_that_lacks_an_operand_or_its_head_flag_is_refused() {
    for bytes in [
        operand_handle("moRefDim2E_c", 1, 1),
        operand_handle("moRefDim2E_c", 2, 2),
    ] {
        let (result, _) = read_operand_handle(&bytes);
        assert!(matches!(result, Err(Stop::Bad(_))), "{result:?}");
    }
}

#[test]
fn a_truncated_handle_with_operands_is_refused() {
    let bytes = operand_handle("moRefDim2E_c", 1, 2);
    let (result, _) = read_operand_handle(&bytes[..bytes.len() - 330]);
    assert!(result.is_err(), "{result:?}");
}

#[test]
fn the_general_dimension_rule_refuses_a_dimension_that_holds_its_parameter() {
    let class = declaration("moRefDim2E_c").len();
    let bytes = parameter_dimension("moRefDim2E_c");
    let (result, _) = read_object(
        &bytes[class..],
        Some(PARAMETER_VERSION),
        crate::carchive::rules::refdim::refdim,
    );
    assert!(matches!(result, Err(Stop::Bad(_))), "{result:?}");
}
