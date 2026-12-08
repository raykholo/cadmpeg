use super::*;

const TAIL_LENGTH_ASSUMPTION: &str = "assume feature block tail length";
const LINK_WORD_ASSUMPTION: &str = "detail cabinet: assume link word directly after two f64";

/// The block tail length `block` prefers for a file of `version`.
fn preferred_length(version: u32) -> usize {
    match version {
        0..=9999 => 60,
        10000..=10999 => 64,
        _ => 68,
    }
}

/// A cabinet block, `pad` non-zero bytes more than the 60-byte tail (zero
/// bytes would read as a cabinet tail that starts early), the cabinet's
/// own fields and the next object.
fn cabinet_after_block(pad: usize) -> (Vec<u8>, usize) {
    let mut bytes = feature_bytes(9000);
    bytes.extend(vec![0x7f; pad]);
    let mut fields = cabinet_scalars();
    fields.extend([0, 0]);
    bytes.extend(fields);
    let end = bytes.len();
    bytes.extend(next_object());
    (bytes, end)
}

fn length_assumptions(assumptions: &[String]) -> Vec<&String> {
    assumptions
        .iter()
        .filter(|text| text.contains(TAIL_LENGTH_ASSUMPTION))
        .collect()
}

#[test]
fn a_cabinet_block_tail_of_the_preferred_length_charges_no_assumption() {
    for version in [9000, 10000, 11000, 17000] {
        let preferred = preferred_length(version);
        let (bytes, end) = cabinet_after_block(preferred - 60);
        let (result, _) = read_object(&bytes, Some(version), |reader| {
            let value = detailcabinet(reader)?;
            assert!(length_assumptions(&reader.layout_assumptions).is_empty());
            Ok(value)
        });
        assert!(result.is_ok(), "{version}");
        let (_, read_end) = read_object(&bytes, Some(version), detailcabinet);
        assert_eq!(read_end, end, "{version}");
    }
}

#[test]
fn a_cabinet_block_tail_of_another_length_charges_the_chosen_length() {
    for version in [9000, 10000, 11000] {
        let preferred = preferred_length(version);
        for length in [60, 64, 68] {
            if length == preferred {
                continue;
            }
            let (bytes, end) = cabinet_after_block(length - 60);
            let (result, read_end) = read_object(&bytes, Some(version), |reader| {
                let value = detailcabinet(reader)?;
                let found = length_assumptions(&reader.layout_assumptions);
                assert_eq!(
                    found,
                    [&format!(
                        "moDetailCabinet_c: {TAIL_LENGTH_ASSUMPTION} {length}"
                    )],
                    "{version} {length}"
                );
                Ok(value)
            });
            assert!(result.is_ok(), "{version} {length}");
            assert_eq!(read_end, end, "{version} {length}");
        }
    }
}

#[test]
fn a_cabinet_block_with_no_supported_tail_length_charges_the_preferred_length() {
    for version in [9000, 10000, 11000] {
        let preferred = preferred_length(version);
        let mut bytes = feature_bytes(9000);
        bytes.extend([0xff; 80]);
        let kind_end = feature_bytes(9000).len();
        let (result, end) = read_object(&bytes, Some(version), |reader| {
            let value = feature(reader, "moDetailCabinet_c")?;
            assert_eq!(
                length_assumptions(&reader.layout_assumptions),
                [&format!(
                    "moDetailCabinet_c: {TAIL_LENGTH_ASSUMPTION} {preferred}"
                )]
            );
            Ok(value)
        });
        assert!(result.is_ok(), "{version}");
        assert_eq!(end, kind_end + preferred - 60, "{version}");
    }
}

#[test]
fn probing_a_cabinet_tail_length_keeps_no_tail_and_no_link_assumption() {
    let mut fields = cabinet_scalars();
    fields.extend(634_u16.to_le_bytes());
    let mut bytes = detail_cabinet(9000, &fields);
    bytes.extend(next_object());
    let (result, _) = read_object(&bytes, Some(9000), |reader| {
        let value = feature(reader, "moDetailCabinet_c")?;
        assert!(reader.cabinet_tails.is_empty());
        assert!(reader.layout_assumptions.is_empty());
        Ok(value)
    });
    assert!(result.is_ok());
    let (result, _) = read_object(&bytes, Some(9000), |reader| {
        let value = detailcabinet(reader)?;
        assert_eq!(reader.cabinet_tails.len(), 1);
        assert_eq!(reader.cabinet_tails[0].word, 634);
        assert_eq!(reader.layout_assumptions, [LINK_WORD_ASSUMPTION]);
        Ok(value)
    });
    assert!(result.is_ok());
}

#[test]
fn a_cabinet_link_tail_at_a_shifted_block_length_is_returned_once() {
    let mut bytes = feature_bytes(9000);
    bytes.extend([0x7f; 4]);
    bytes.extend(cabinet_scalars());
    bytes.extend([0, 0]);
    bytes.extend(7_u16.to_le_bytes());
    let end = bytes.len();
    bytes.extend(next_object());
    let (result, read_end) = read_object(&bytes, Some(10000), |reader| {
        let value = detailcabinet(reader)?;
        assert_eq!(reader.cabinet_tails.len(), 1);
        assert_eq!(reader.cabinet_tails[0].word, 7);
        assert!(length_assumptions(&reader.layout_assumptions).is_empty());
        Ok(value)
    });
    assert!(result.is_ok());
    assert_eq!(read_end, end);
}
