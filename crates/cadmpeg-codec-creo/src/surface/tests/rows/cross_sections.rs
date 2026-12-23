// SPDX-License-Identifier: Apache-2.0

use crate::surface::complete_surface_array_bounds;
use crate::surface::cross_section_rows;
use crate::surface::rows;

#[test]
fn cross_section_rows_and_frame_completeness_share_one_reading() {
    // The packed reading forms two boundary-01 rows; the compact one forms one
    // boundary-00 row, which the cross-section filter keeps.
    let payload = b"srf_array\0\xf8\x02\
        \x05\x22\xc5\x01\x00\x01\x01\x00\
        \xe3\xc0\x4e\x85\x22\x04\x01\x01\x00";
    let (decoded, readings) = crate::surface::cross_section_rows_with_packed_readings(payload);
    assert_eq!(
        decoded.iter().map(|row| row.id).collect::<Vec<_>>(),
        vec![5]
    );
    assert!(readings.is_empty());
    assert_eq!(
        rows(payload).iter().map(|row| row.id).collect::<Vec<_>>(),
        vec![5]
    );
    assert!(complete_surface_array_bounds(payload).is_empty());
}

#[test]
fn cross_section_filter_keeps_the_unframed_compact_row() {
    let payload = b"Sld_Xsections\0\x05\x22\x04\x01\x00\x00\
        srf_array\0\xf8\x01\x07\x22\xc5\x01\x01\x01\x00\x00";
    assert_eq!(
        cross_section_rows(payload)
            .iter()
            .map(|row| row.id)
            .collect::<Vec<_>>(),
        vec![5]
    );
}

#[test]
fn cross_section_filter_keeps_a_frame_the_packed_reading_overfills() {
    let payload = b"srf_array\0\xf8\x01\
        \x05\x22\x04\x01\x00\x00\x07\x22\xc5\x01\x01\x01\x00\x00";
    assert_eq!(
        cross_section_rows(payload)
            .iter()
            .map(|row| row.id)
            .collect::<Vec<_>>(),
        vec![5]
    );
}
