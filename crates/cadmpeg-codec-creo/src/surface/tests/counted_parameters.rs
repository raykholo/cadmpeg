// SPDX-License-Identifier: Apache-2.0

use crate::scalar;
use crate::surface::admitted_counted_parameter_body;
use crate::surface::counted_parameter_scalar_slots;
use crate::surface::ScalarBodyRefusal;

#[test]
fn a_counted_parameter_body_whose_values_start_past_the_body_is_refused() {
    let body = [0xf8u8, 0x03, 0xe6];

    // One byte past the body states no value bytes at all. The record is
    // refused rather than read as "zero bytes remain".
    assert_eq!(
        admitted_counted_parameter_body(&body, body.len() + 1, 0),
        None
    );
    assert_eq!(admitted_counted_parameter_body(&body, usize::MAX, 0), None);

    // The values start on the last byte of the body, so one byte remains and
    // states at most three slots.
    assert_eq!(
        admitted_counted_parameter_body(&body, body.len() - 1, 3),
        Some(&body[body.len() - 1..])
    );
    assert_eq!(
        admitted_counted_parameter_body(&body, body.len() - 1, 4),
        None
    );
}

#[test]
fn a_counted_parameter_body_admits_three_slots_per_remaining_byte() {
    // `f8 09` declares nine slots; the three `e6` run tokens state three zero
    // slots each.
    const VALUES_START: usize = 2;
    const SLOTS: usize = 9;
    let body = [0xf8u8, 0x09, 0xe6, 0xe6, 0xe6];

    assert_eq!(body.len() - VALUES_START, SLOTS / 3);
    assert_eq!(
        admitted_counted_parameter_body(&body, VALUES_START, 9),
        Some(&body[VALUES_START..])
    );
    // One slot above the densest parse the walk can answer.
    assert_eq!(
        admitted_counted_parameter_body(&body, VALUES_START, 10),
        None
    );
    assert_eq!(
        admitted_counted_parameter_body(&body, VALUES_START, u32::MAX),
        None
    );

    // The bound is the density `counted_parameter_scalar_slots` reaches over
    // those same bytes.
    let cache = scalar::ScalarCache::default();
    let slots = counted_parameter_scalar_slots(
        &body[VALUES_START..],
        SLOTS,
        &cache,
        &mut ScalarBodyRefusal::default(),
    );
    assert_eq!(
        slots.as_ref().map(std::vec::Vec::len),
        Some(SLOTS),
        "three run tokens state nine slots"
    );
    assert_eq!(
        counted_parameter_scalar_slots(
            &body[VALUES_START..],
            SLOTS + 1,
            &cache,
            &mut ScalarBodyRefusal::default()
        ),
        None
    );
}

#[test]
fn counted_parameters_expand_compact_zero_runs() {
    let body = [0xe4, 0xe5, 0x0f, 0xe6];

    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            7,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        Some(vec![
            (Some(1.0), vec![0xe4]),
            (Some(0.0), vec![0xe5]),
            (Some(0.0), vec![]),
            (Some(0.0), vec![0x0f]),
            (Some(0.0), vec![0xe6]),
            (Some(0.0), vec![]),
            (Some(0.0), vec![]),
        ])
    );
}

#[test]
fn counted_parameters_refuse_a_walk_past_the_step_limit() {
    let limit = crate::surface::MAX_COUNTED_PARAMETER_PARSE_STEPS;
    let cache = scalar::ScalarCache::default();
    let body = vec![0xe4; limit + 1];
    let mut refusal = ScalarBodyRefusal::default();

    assert!(counted_parameter_scalar_slots(&body[..limit], limit, &cache, &mut refusal).is_some());
    assert_eq!(refusal.reason(), None);
    assert_eq!(
        counted_parameter_scalar_slots(&body, limit + 1, &cache, &mut refusal),
        None
    );
    assert!(refusal
        .reason()
        .is_some_and(|reason| reason.contains("parse steps")));
}

#[test]
fn counted_parameter_decodes_one_unit_token() {
    let body = [0xe4];
    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            1,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        Some(vec![(Some(1.0), vec![0xe4])])
    );
}

#[test]
fn counted_parameter_zero_run_fills_the_following_slot() {
    let body = [0xe5];
    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            2,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        Some(vec![(Some(0.0), vec![0xe5]), (Some(0.0), vec![])])
    );
}

#[test]
fn counted_parameter_decodes_unit_then_zero_tokens() {
    let body = [0xe4, 0x18];
    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            2,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        Some(vec![(Some(1.0), vec![0xe4]), (Some(0.0), vec![0x18])])
    );
}

#[test]
fn counted_parameters_use_the_exact_extent_to_select_cache_or_zero() {
    let cache = scalar::ScalarCache::from_section(&[0x46, 0, 0, 0, 0, 0, 0, 0]);

    assert_eq!(
        counted_parameter_scalar_slots(&[0x18, 0x00], 1, &cache, &mut ScalarBodyRefusal::default()),
        Some(vec![(Some(2.0), vec![0x18, 0x00])])
    );
    assert_eq!(
        counted_parameter_scalar_slots(
            &[0x18, 0, 1, 2, 3, 4, 5, 6],
            2,
            &cache,
            &mut ScalarBodyRefusal::default()
        ),
        Some(vec![
            (Some(0.0), vec![0x18]),
            (
                Some(f64::from_be_bytes([0x40, 0x75, 1, 2, 3, 4, 5, 6])),
                vec![0, 1, 2, 3, 4, 5, 6],
            ),
        ])
    );
}

#[test]
fn counted_parameters_reject_multiple_complete_tokenizations() {
    let cache = scalar::ScalarCache::from_section(&[0x46, 0, 0, 0, 0, 0, 0, 0]);
    let body = [0x18, 0, 0xe5, 0x29, 0x18, 4, 0x29, 5, 0xe6];

    assert_eq!(
        counted_parameter_scalar_slots(&body, 5, &cache, &mut ScalarBodyRefusal::default()),
        None
    );
}

#[test]
fn counted_parameters_require_exact_zero_run_cardinality() {
    let body = [0xe4, 0xe5, 0x0f, 0xe6];

    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            6,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        None
    );
    assert_eq!(
        counted_parameter_scalar_slots(
            &body,
            8,
            &scalar::ScalarCache::default(),
            &mut ScalarBodyRefusal::default()
        ),
        None
    );
}
