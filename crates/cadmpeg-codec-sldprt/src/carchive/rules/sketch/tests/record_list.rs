use std::collections::HashMap;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

use super::{attribute_record, line_bytes, projected_head};
use crate::carchive::reader::{Reader, Stop, V};
use crate::carchive::rules::sketch::{okat, record_list, trailer_zero_run};

const VERSION: u32 = 11000;

/// Runs `record_list` on `bytes` followed by `pad` zero bytes; returns the lines and the
/// read position.
fn list(bytes: &[u8], pad: usize) -> (Result<Vec<V>, Stop>, usize) {
    let mut padded = bytes.to_vec();
    padded.resize(bytes.len() + pad, 0);
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&padded, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &padded, 0, HashMap::new(), 0, Some(VERSION));
    let lines = record_list(&mut reader);
    (lines, reader.p)
}

/// One line record of 11000 and later.
fn line() -> Vec<u8> {
    line_bytes(8, [0, 1])
}

/// The bytes of a curve record up to its curve type word.
fn curve_prefix() -> Vec<u8> {
    let bytes = line();
    bytes[..bytes.len() - 12].to_vec()
}

/// A curve record of curve type `second`, then `body`, then the ten bytes of its ending.
fn curve(second: u16, body: &[u8]) -> Vec<u8> {
    let mut bytes = curve_prefix();
    bytes.extend_from_slice(&second.to_le_bytes());
    bytes.extend_from_slice(body);
    bytes.extend_from_slice(&[0; 2]);
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.extend_from_slice(&9_u32.to_le_bytes());
    bytes
}

fn words(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// An arc body: a u32 and four u32.
fn arc_body() -> Vec<u8> {
    [5_u32, 1, 2, 3, 4]
        .iter()
        .flat_map(|v| v.to_le_bytes())
        .collect()
}

/// An ellipse body: a zero u16, the centre index and four axis indices.
fn ellipse_body() -> Vec<u8> {
    words(&[0, 3, 4, 5, 6, 7])
}

/// A point record projected from outside the sketch, in the position of a curve record.
fn listed_point() -> Vec<u8> {
    let mut bytes = projected_head();
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(&0x1e_u16.to_le_bytes());
    bytes.extend_from_slice(&0.25_f64.to_le_bytes());
    bytes.extend_from_slice(&0.5_f64.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&[0; 6]);
    bytes.extend_from_slice(&0xffff_fffe_u32.to_le_bytes());
    bytes.extend_from_slice(&[0; 42]);
    bytes.extend_from_slice(&7_u32.to_le_bytes());
    bytes
}

fn lead_then_line(lead: &[u8]) -> Vec<u8> {
    let mut bytes = lead.to_vec();
    bytes.extend(line());
    bytes
}

/// The number of lines read and the read position.
fn counted(bytes: &[u8]) -> (usize, usize) {
    let (lines, at) = list(bytes, 64);
    (lines.expect("a list").len(), at)
}

#[test]
fn an_empty_list_ends_at_once() {
    assert_eq!(counted(&[]), (0, 0));
}

#[test]
fn consecutive_curve_records_are_all_read() {
    let mut bytes = line();
    bytes.extend(line());
    bytes.extend(line());
    assert_eq!(counted(&bytes), (3, bytes.len()));
}

#[test]
fn a_curve_record_before_11000_is_read_in_its_short_form() {
    let bytes = line_bytes(0, [0, 1]);
    let mut padded = bytes.clone();
    padded.resize(bytes.len() + 64, 0);
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(&padded, &arena, &DecodePolicy::desktop()).expect("context");
    let mut reader = Reader::new(&ctx, &padded, 0, HashMap::new(), 0, Some(10000));
    assert_eq!(record_list(&mut reader).expect("a list").len(), 1);
    assert_eq!(reader.p, bytes.len());
}

#[test]
fn a_listed_point_is_read_and_not_counted_as_a_curve() {
    let mut bytes = line();
    bytes.extend(listed_point());
    bytes.extend(line());
    assert_eq!(counted(&bytes), (2, bytes.len()));
}

#[test]
fn a_point_with_a_null_object_pointer_in_the_list_is_read_as_a_curve() {
    let (lines, _) = list(&line(), 64);
    assert_eq!(lines.expect("a list").len(), 1);
}

#[test]
fn a_curve_record_that_does_not_start_with_the_float_minus_one_stops() {
    let mut bytes = line();
    bytes[31..35].copy_from_slice(&[0; 4]);
    assert!(matches!(list(&bytes, 64).0, Err(Stop::Bad(_))));
}

#[test]
fn a_curve_record_without_its_f64_minus_one_stops() {
    let mut bytes = line();
    let at = bytes.len() - 12 - 8;
    bytes[at..at + 8].copy_from_slice(&2.0_f64.to_le_bytes());
    assert!(matches!(list(&bytes, 64).0, Err(Stop::Bad(_))));
}

#[test]
fn a_curve_of_an_unknown_type_stops() {
    for second in [3_u16, 7, 0x41, 0x7fff] {
        let bytes = curve(second, &[]);
        assert!(matches!(list(&bytes, 64).0, Err(Stop::Bad(_))), "{second}");
    }
}

#[test]
fn a_record_cut_short_ends_the_read() {
    let bytes = line();
    for cut in [20, 40, bytes.len() - 1] {
        assert!(list(&bytes[..cut], 0).0.is_err(), "{cut}");
    }
}

#[test]
fn a_four_byte_lead_before_a_twelve_byte_gap_is_skipped() {
    // [0,0], a u16, [0,0], one byte of the gap, a zero byte, eight bytes, the next record.
    let mut lead = vec![0, 0, 9, 0, 0, 0, 5, 0];
    lead.extend_from_slice(&[0xaa; 8]);
    let mut bytes = lead_then_line(&lead);
    assert_eq!(counted(&bytes), (0, 4));
    lead[6] = 0;
    bytes = lead_then_line(&lead);
    assert_eq!(counted(&bytes), (1, bytes.len()));
}

#[test]
fn the_four_byte_lead_requires_zero_words_and_a_zero_byte_at_seven() {
    for (index, value) in [(0, 1), (1, 1), (4, 1), (5, 1), (7, 1)] {
        let mut lead = vec![0, 0, 9, 0, 0, 0, 0, 0];
        lead.extend_from_slice(&[0xaa; 8]);
        lead[index] = value;
        let bytes = lead_then_line(&lead);
        assert_eq!(counted(&bytes).0, 0, "byte {index}");
    }
}

#[test]
fn a_twelve_byte_gap_with_a_small_type_byte_is_skipped() {
    for kind in 0..=2_u8 {
        let mut lead = vec![0, 0, kind, 0];
        lead.extend_from_slice(&1_u32.to_le_bytes());
        lead.extend_from_slice(&2_u32.to_le_bytes());
        let bytes = lead_then_line(&lead);
        assert_eq!(counted(&bytes), (1, bytes.len()), "{kind}");
    }
}

#[test]
fn a_twelve_byte_gap_refuses_a_large_type_byte_and_a_nonzero_fourth_byte() {
    for (kind, fourth) in [(3_u8, 0_u8), (0, 1)] {
        let mut lead = vec![0, 0, kind, fourth];
        lead.extend_from_slice(&1_u32.to_le_bytes());
        lead.extend_from_slice(&2_u32.to_le_bytes());
        let bytes = lead_then_line(&lead);
        assert_eq!(counted(&bytes), (0, 0), "{kind} {fourth}");
    }
}

#[test]
fn a_twelve_byte_gap_needs_a_record_after_it() {
    let mut lead = vec![0, 0, 1, 0];
    lead.extend_from_slice(&1_u32.to_le_bytes());
    lead.extend_from_slice(&2_u32.to_le_bytes());
    lead.extend_from_slice(&[0, 0]);
    assert_eq!(counted(&lead).0, 0);
}

/// The 24-byte gap: ten zero bytes, u16 1, two zero bytes, six bytes, u32 1.
fn gap24() -> Vec<u8> {
    let mut gap = vec![0; 10];
    gap.extend_from_slice(&[1, 0, 0, 0]);
    gap.extend_from_slice(&[0xaa; 6]);
    gap.extend_from_slice(&[1, 0, 0, 0]);
    gap
}

#[test]
fn a_twenty_four_byte_gap_is_skipped() {
    let bytes = lead_then_line(&gap24());
    assert_eq!(counted(&bytes), (1, bytes.len()));
}

#[test]
fn a_twenty_four_byte_gap_refuses_each_changed_fixed_field() {
    for (index, value) in [
        (3, 1_u8),
        (10, 2),
        (11, 1),
        (12, 1),
        (13, 1),
        (20, 2),
        (21, 1),
    ] {
        let mut gap = gap24();
        gap[index] = value;
        let bytes = lead_then_line(&gap);
        assert_eq!(counted(&bytes), (0, 0), "byte {index}");
    }
}

#[test]
fn a_two_byte_lead_is_skipped() {
    let bytes = lead_then_line(&[0, 0]);
    assert_eq!(counted(&bytes), (1, bytes.len()));
}

#[test]
fn a_two_byte_lead_needs_zero_bytes_and_a_record_behind_them() {
    for lead in [[1_u8, 0], [0, 1]] {
        let bytes = lead_then_line(&lead);
        assert_eq!(counted(&bytes), (0, 0), "{lead:?}");
    }
    assert_eq!(counted(&[0, 0, 0xaa, 0xaa]), (0, 0));
}

#[test]
fn a_u32_lead_below_65536_is_skipped() {
    for lead in [1_u32, 2, 0x1234, 0xffff] {
        let bytes = lead_then_line(&lead.to_le_bytes());
        assert_eq!(counted(&bytes), (1, bytes.len()), "{lead}");
    }
}

#[test]
fn a_u32_lead_of_zero_or_from_65536_is_not_skipped() {
    for lead in [0_u32, 0x1_0000, 0x8000_0001, u32::MAX] {
        let bytes = lead_then_line(&lead.to_le_bytes());
        assert_eq!(counted(&bytes), (0, 0), "{lead:#x}");
    }
}

#[test]
fn a_u32_lead_needs_a_record_behind_it() {
    assert_eq!(counted(&5_u32.to_le_bytes()), (0, 0));
    let mut bytes = 5_u32.to_le_bytes().to_vec();
    bytes.extend_from_slice(&attribute_record()[1..]);
    assert_eq!(counted(&bytes), (0, 0));
}

#[test]
fn leads_and_records_alternate_until_nothing_matches() {
    let mut bytes = lead_then_line(&[0, 0]);
    bytes.extend(lead_then_line(&7_u32.to_le_bytes()));
    bytes.extend(lead_then_line(&gap24()));
    let (count, at) = counted(&bytes);
    assert_eq!((count, at), (3, bytes.len()));
}

#[test]
fn a_curve_record_reports_its_type_for_the_trailer_choice() {
    let (lines, _) = list(&curve(1, &arc_body()), 64);
    assert_eq!(lines.expect("arc")[0].get("b"), &V::Int(1));
    let (lines, _) = list(&curve(0xffff, &arc_body()), 64);
    assert_eq!(lines.expect("arc")[0].get("b"), &V::Int(0xffff));
    let (lines, _) = list(&line(), 64);
    assert_eq!(lines.expect("line")[0].get("b"), &V::Int(0));
}

#[test]
fn an_ellipse_record_carries_its_centre_and_axes() {
    let (lines, at) = list(&curve(1, &ellipse_body()), 64);
    let lines = lines.expect("ellipse");
    assert_eq!(at, curve(1, &ellipse_body()).len());
    assert_eq!(
        lines[0].get("ell"),
        &V::List(vec![
            V::Int(3),
            V::List([4_i64, 5, 6, 7].map(V::Int).to_vec())
        ])
    );
}

/// A stream of `zeros` zero bytes and a following tagged pointer.
fn trailer_stream(zeros: usize) -> Vec<u8> {
    let mut bytes = vec![0; zeros];
    bytes.extend_from_slice(&[1, 0, 0x01, 0x80]);
    bytes.extend_from_slice(&[0; 8]);
    bytes
}

fn run(bytes: &[u8], lines: &[V]) -> Result<usize, Stop> {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 0, Some(VERSION));
    trailer_zero_run(&reader, lines)
}

fn plain() -> Vec<V> {
    vec![V::map([("b", V::Int(0))])]
}

fn arc() -> Vec<V> {
    vec![V::map([("b", V::Int(1))])]
}

fn ellipse() -> Vec<V> {
    vec![V::map([("ell", V::List(vec![]))])]
}

#[test]
fn the_trailer_run_is_tried_longest_first_after_a_line() {
    assert_eq!(run(&trailer_stream(36), &plain()), Ok(36));
    assert_eq!(run(&trailer_stream(34), &plain()), Ok(34));
    assert_eq!(run(&trailer_stream(22), &plain()), Ok(22));
    assert_eq!(run(&trailer_stream(24), &plain()), Ok(24));
    assert_eq!(run(&trailer_stream(36), &[]), Ok(36));
}

#[test]
fn the_trailer_run_is_tried_shortest_first_after_an_arc() {
    for tag in [1_u16, 0xffff] {
        let lines = vec![V::map([("b", V::Int(i64::from(tag)))])];
        assert_eq!(run(&trailer_stream(36), &lines), Ok(22), "{tag}");
        assert_eq!(run(&trailer_stream(24), &lines), Ok(24), "{tag}");
        assert_eq!(run(&trailer_stream(22), &lines), Ok(22), "{tag}");
    }
}

#[test]
fn the_trailer_run_after_an_ellipse_tries_twenty_first() {
    assert_eq!(run(&trailer_stream(36), &ellipse()), Ok(20));
    assert_eq!(run(&trailer_stream(20), &ellipse()), Ok(20));
    assert_eq!(run(&trailer_stream(24), &ellipse()), Ok(24));
    assert_eq!(run(&trailer_stream(22), &ellipse()), Ok(22));
}

#[test]
fn an_ellipse_wins_over_an_arc_marker_in_the_last_record() {
    let lines = vec![V::map([("b", V::Int(1)), ("ell", V::List(vec![]))])];
    assert_eq!(run(&trailer_stream(36), &lines), Ok(20));
}

#[test]
fn only_the_last_record_selects_the_trailer_order() {
    let mut lines = arc();
    lines.extend(plain());
    assert_eq!(run(&trailer_stream(36), &lines), Ok(36));
    let mut lines = plain();
    lines.extend(arc());
    assert_eq!(run(&trailer_stream(36), &lines), Ok(22));
}

#[test]
fn a_text_curve_or_another_type_selects_the_order_of_a_line() {
    for b in [V::from("text"), V::Int(2), V::Int(0x40), V::None] {
        let lines = vec![V::map([("b", b.clone())])];
        assert_eq!(run(&trailer_stream(36), &lines), Ok(36), "{b:?}");
    }
}

#[test]
fn a_trailer_run_that_the_next_word_does_not_follow_is_refused() {
    let mut not_a_tag = vec![0; 22];
    not_a_tag.extend_from_slice(&[1, 0, 5, 0]);
    not_a_tag.extend_from_slice(&[0xaa; 8]);
    for lines in [plain(), arc(), ellipse(), vec![]] {
        assert_eq!(
            run(&not_a_tag, &lines),
            Err(Stop::Bad("sketch list trailer".to_owned()))
        );
    }
}

#[test]
fn a_zero_run_shorter_than_every_choice_is_refused() {
    let bytes = trailer_stream(19);
    for lines in [plain(), arc(), ellipse()] {
        assert_eq!(
            run(&bytes, &lines),
            Err(Stop::Bad("sketch list trailer".to_owned()))
        );
    }
}

#[test]
fn a_trailer_run_reads_the_word_after_it_past_the_end_as_a_stop() {
    assert!(matches!(run(&[0; 22], &plain()), Err(Stop::End(_))));
}

fn okat_in(bytes: &[u8], at: usize) -> Result<bool, Stop> {
    let arena = DecodeArena::new();
    let (ctx, _root) =
        DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop()).expect("context");
    let reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 0, Some(VERSION));
    okat(&reader, at)
}

#[test]
fn okat_accepts_a_count_followed_by_a_tag_word() {
    for tag in [0xffff_u16, 0x8000, 0x8001, 0xc123] {
        let mut bytes = vec![0xaa, 0xbb, 3, 0];
        bytes.extend_from_slice(&tag.to_le_bytes());
        assert_eq!(okat_in(&bytes, 2), Ok(true), "{tag:#x}");
    }
}

#[test]
fn okat_refuses_a_count_followed_by_a_word_that_is_not_a_tag() {
    for word in [0_u16, 1, 0x7fff] {
        let mut bytes = vec![3, 0];
        bytes.extend_from_slice(&word.to_le_bytes());
        assert_eq!(okat_in(&bytes, 0), Ok(false), "{word:#x}");
    }
}

#[test]
fn okat_accepts_a_zero_count_followed_by_four_zero_bytes() {
    assert_eq!(okat_in(&[0; 6], 0), Ok(true));
}

#[test]
fn okat_refuses_a_zero_count_followed_by_a_nonzero_byte() {
    for index in 2..6 {
        let mut bytes = vec![0; 6];
        bytes[index] = 1;
        assert_eq!(okat_in(&bytes, 0), Ok(false), "{index}");
    }
    assert_eq!(okat_in(&[0; 5], 0), Ok(false));
}

#[test]
fn okat_stops_at_the_end_of_the_stream() {
    assert!(matches!(okat_in(&[0], 0), Err(Stop::End(_))));
    assert!(matches!(okat_in(&[3, 0], 0), Err(Stop::End(_))));
}
