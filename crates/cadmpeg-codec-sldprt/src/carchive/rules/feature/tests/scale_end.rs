// SPDX-License-Identifier: Apache-2.0
//! Where a scale that lists no body ends.

use super::read_scale_tail;

#[test]
fn a_scale_with_no_body_can_end_the_stream_after_its_body_count() {
    assert_eq!(read_scale_tail(&[0, 0]), (Ok(()), 2));
}

#[test]
fn a_scale_cut_short_inside_its_body_count_is_refused() {
    assert!(read_scale_tail(&[0]).0.is_err());
}

#[test]
fn a_body_count_at_the_stream_end_must_be_zero_and_the_last_bytes() {
    assert!(read_scale_tail(&[1, 0]).0.is_err());
    assert!(read_scale_tail(&[0, 0, 0]).0.is_err());
}
