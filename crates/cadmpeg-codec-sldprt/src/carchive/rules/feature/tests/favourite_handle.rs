use super::favourite_view::view_block;
use super::{display_known, favhandle, favourite_handle_head, flange_display};
use crate::carchive::reader::{Reader, Stop, Trace, V};
use crate::test_support::carchive::declaration;
use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use std::sync::Arc;

const EMPTY: [u8; 4] = [0xff, 0xfe, 0xff, 0];

/// The reader state after `favhandle` read `bytes`.
struct Read {
    result: Result<V, Stop>,
    end: usize,
    favflag: Option<usize>,
}

impl Read {
    fn strings(&self) -> usize {
        match &self.result {
            Ok(V::List(values)) => values.len(),
            other => panic!("the handle does not read: {other:?}"),
        }
    }
}

fn read_with(bytes: &[u8], version: Option<u32>, setup: impl FnOnce(&mut Reader<'_>)) -> Read {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, bytes, 0, display_known(), 0, version);
    setup(&mut reader);
    let result = favhandle(&mut reader);
    Read {
        result,
        end: reader.p,
        favflag: reader.favflag,
    }
}

fn read(bytes: &[u8], version: u32) -> Read {
    read_with(bytes, Some(version), |_| {})
}

/// The handle up to its flag word of a file at `swVersion` 11000 or later: the head, a 40-byte block and the last
/// string. Returns the bytes and the offset of the flag word.
fn body() -> (Vec<u8>, usize) {
    let mut bytes = favourite_handle_head(40);
    bytes.extend(EMPTY);
    let at = bytes.len();
    (bytes, at)
}

/// The handle with `tail` after its last string, and the offset where `tail` starts.
fn with_tail(tail: &[u8]) -> (Vec<u8>, usize) {
    let (mut bytes, at) = body();
    bytes.extend(tail);
    bytes.extend([0xaa; 32]);
    (bytes, at)
}

/// A flag word, `zeros` zero bytes and `next`, as the tail of a handle.
fn flagged(flag: u32, zeros: usize, next: &[u8]) -> Vec<u8> {
    let mut tail = flag.to_le_bytes().to_vec();
    tail.extend(vec![0; zeros]);
    tail.extend(next);
    tail
}

/// A 76-byte block that `is76` accepts and that does not start with a zero pair.
fn block76() -> Vec<u8> {
    let mut block = vec![0_u8; 76];
    block[1] = 0x11;
    block[5] = 1;
    block[64] = 1;
    block
}

#[test]
fn a_handle_under_a_pattern_count_parent_ends_after_its_last_string() {
    let (bytes, at) = with_tail(&[]);
    let result = read_with(&bytes, Some(12000), |r| {
        for (class, body) in [("moPattCnt_c", 0), ("moFavoriteHandle_c", 0)] {
            r.trace.push(Trace {
                class: Arc::from(class),
                body,
                at: body,
            });
        }
    });
    assert_eq!(result.end, at);
    assert_eq!(result.strings(), 8);
}

#[test]
fn a_handle_with_a_single_trace_entry_does_not_take_the_pattern_count_exit() {
    let (bytes, at) = with_tail(&[]);
    let result = read_with(&bytes, Some(12000), |r| {
        r.trace.push(Trace {
            class: Arc::from("moPattCnt_c"),
            body: 0,
            at: 0,
        });
    });
    assert!(result.end > at || result.result.is_err());
}

#[test]
fn a_handle_ends_where_an_object_starts() {
    let (bytes, at) = with_tail(&declaration("suObList"));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at);
    assert_eq!(result.strings(), 8);
    let (bytes, at) = with_tail(&[0x04, 0x80]);
    assert_eq!(read(&bytes, 12000).end, at);
}

#[test]
fn a_handle_skips_a_zero_pair_before_an_object() {
    let (bytes, at) = with_tail(&[&[0, 0][..], &declaration("suObList")].concat());
    assert_eq!(read(&bytes, 12000).end, at + 2);
}

#[test]
fn a_handle_skips_a_zero_run_before_a_76_byte_block() {
    for run in [54, 52, 50] {
        let tail = [vec![0; run], block76()].concat();
        let (bytes, at) = with_tail(&tail);
        assert_eq!(read(&bytes, 12000).end, at + run, "run {run}");
    }
}

#[test]
fn a_zero_run_of_another_length_before_a_76_byte_block_is_not_skipped() {
    let tail = [vec![0; 48], block76()].concat();
    let (bytes, at) = with_tail(&tail);
    assert_ne!(read(&bytes, 12000).end, at + 48);
}

#[test]
fn a_zero_flag_before_an_object_ends_the_handle_after_the_flag() {
    let (bytes, at) = with_tail(&flagged(0, 0, &declaration("suObList")));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at + 4);
    assert_eq!(result.favflag, None);
}

#[test]
fn a_zero_flag_before_a_view_marker_records_the_flag_position() {
    let mut marker = 8_u32.to_le_bytes().to_vec();
    marker.extend(0x0100_0000_u32.to_le_bytes());
    let next = declaration("suObList");
    let (bytes, at) = with_tail(&flagged(0, 0, &[&marker[..], &[0; 38], &next[..]].concat()));
    let result = read(&bytes, 12000);
    assert_eq!(result.favflag, Some(at));
    assert_eq!(result.end, at + 4 + 46);
}

#[test]
fn a_flag_before_a_display_class_ends_the_handle_after_the_flag() {
    let (bytes, at) = with_tail(&flagged(0x204, 0, &[0x06, 0x80, 0, 0]));
    assert_eq!(read(&bytes, 12000).end, at + 4);
}

#[test]
fn a_view_flag_skips_30_bytes_before_a_display_object() {
    let (bytes, at) = with_tail(&flagged(0x1_0000, 30, &flange_display()));
    assert_eq!(read(&bytes, 12000).end, at + 4 + 30);
}

#[test]
fn a_view_flag_without_a_display_object_at_30_skips_the_view_tail() {
    let (bytes, at) = with_tail(&flagged(0x1_0000, 100, &[]));
    assert_eq!(read(&bytes, 12000).end, at + 4 + 50 + 35);
}

#[test]
fn a_view_flag_reads_a_string_after_its_35_bytes_when_bit_0_is_set() {
    let mut after = vec![0; 4];
    after.extend([0xff, 0xfe, 0xff, 0]);
    let (bytes, at) = with_tail(&flagged(0x1_0001, 50 + 35, &after));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at + 4 + 50 + 35 + 8);
    assert_eq!(result.strings(), 9);
    let (bytes, at) = with_tail(&flagged(0x1_0000, 50 + 35, &after));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at + 4 + 50 + 35);
    assert_eq!(result.strings(), 8);
}

#[test]
fn a_plain_flag_reads_a_string_before_an_object_28_bytes_later() {
    let mut next = vec![0; 6];
    next.extend(EMPTY);
    next.extend([0; 28]);
    next.extend(declaration("suObList"));
    let (bytes, at) = with_tail(&flagged(0x204, 0, &next));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at + 4 + 6 + 4 + 28);
    assert_eq!(result.strings(), 9);
}

#[test]
fn a_plain_flag_leaves_the_string_unread_when_no_object_follows_it() {
    let mut next = vec![0; 6];
    next.extend(EMPTY);
    next.extend([0; 28]);
    next.extend([0xaa; 40]);
    let (bytes, at) = with_tail(&flagged(0x204, 0, &next));
    let result = read(&bytes, 12000);
    assert_eq!(result.end, at + 4 + 46);
    assert_eq!(result.strings(), 8);
}

#[test]
fn the_plain_gap_is_46_bytes_before_15000_and_50_from_15000() {
    for (version, gap) in [(12000, 46), (14999, 46), (15000, 50), (16000, 50)] {
        let (bytes, at) = with_tail(&flagged(0x204, gap, &declaration("suObList")));
        assert_eq!(read(&bytes, version).end, at + 4 + gap, "{version}");
    }
}

#[test]
fn a_plain_gap_shortens_to_28_or_30_bytes_before_an_object() {
    for gap in [28, 30] {
        let (bytes, at) = with_tail(&flagged(0x204, gap, &declaration("suObList")));
        assert_eq!(read(&bytes, 12000).end, at + 4 + gap, "{gap}");
    }
}

#[test]
fn a_flag_with_bit_7_takes_the_50_byte_gap_before_15000() {
    let (bytes, at) = with_tail(&flagged(0x96, 50 + 52, &[&EMPTY[..], &[0; 14]].concat()));
    assert_eq!(read(&bytes, 12000).end, at + 4 + 50 + 52 + 4 + 14);
}

#[test]
fn a_bit_7_tail_before_12000_ends_at_the_zero_run_before_an_object() {
    for run in [12, 13, 14] {
        let next = [vec![0; run], declaration("suObList")].concat();
        let (bytes, at) = with_tail(&flagged(0x96, 50 + 52, &[&EMPTY[..], &next[..]].concat()));
        assert_eq!(read(&bytes, 11000).end, at + 4 + 50 + 52 + 4 + run, "{run}");
    }
}

#[test]
fn a_bit_7_tail_before_12000_without_an_object_is_14_bytes() {
    let (bytes, at) = with_tail(&flagged(0x96, 50 + 52, &[&EMPTY[..], &[0; 14]].concat()));
    assert_eq!(read(&bytes, 11000).end, at + 4 + 50 + 52 + 4 + 14);
}

#[test]
fn a_bit_7_tail_from_12000_does_not_search_for_an_object() {
    let next = [vec![0; 12], declaration("suObList")].concat();
    let (bytes, at) = with_tail(&flagged(0x96, 50 + 52, &[&EMPTY[..], &next[..]].concat()));
    assert_eq!(read(&bytes, 12000).end, at + 4 + 50 + 52 + 4 + 14);
}

#[test]
fn a_bit_7_tail_in_a_sketch_before_10000_is_8_bytes() {
    let mut bytes = favourite_handle_head(36);
    bytes.extend(0x96_u32.to_le_bytes());
    let at = bytes.len();
    bytes.extend([0; 50 + 52]);
    bytes.extend(EMPTY);
    bytes.extend([0; 8]);
    bytes.extend(declaration("suObList"));
    let result = read_with(&bytes, Some(9000), |r| {
        r.open.push((Arc::from("sgSketch"), 0));
    });
    assert_eq!(result.end, at + 50 + 52 + 4 + 8);
}

#[test]
fn a_view_flag_pair_reads_its_view_block_after_the_gap() {
    for rotated in [false, true] {
        let view = view_block(rotated);
        let (bytes, at) = with_tail(&flagged(0x8800, 46, &view));
        let result = read(&bytes, 12000);
        assert_eq!(result.end, at + 4 + 46 + view.len(), "{rotated}");
    }
}

#[test]
fn a_view_flag_pair_without_a_view_block_is_refused() {
    let view = view_block(true);
    for len in [0, 84, view.len() - 1] {
        let (bytes, _) = with_tail(&flagged(0x8800, 46, &view[..len]));
        let result = read(&bytes, 12000);
        match result.result {
            Err(Stop::Bad(message)) => {
                assert_eq!(message, "favourite handle view block", "{len}")
            }
            other => panic!("{len}: {other:?}"),
        }
    }
}

#[test]
fn one_view_flag_alone_does_not_read_a_view_block() {
    let view = view_block(true);
    let (bytes, at) = with_tail(&flagged(0x800, 46, &view));
    assert_eq!(read(&bytes, 12000).end, at + 4 + 46);
}
