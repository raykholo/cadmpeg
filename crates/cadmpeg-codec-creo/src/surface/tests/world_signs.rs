// SPDX-License-Identifier: Apache-2.0

//! Value readings of model plane and cylinder row slots.

use super::parameter_records;
use crate::surface::active_datum_parameter_records;

fn row(type_byte: u8, body: &[u8]) -> Vec<u8> {
    let mut payload = vec![7, type_byte, 4, 0x01, 0, 0];
    payload.extend_from_slice(body);
    payload.push(0xe3);
    payload
}

fn model_values(type_byte: u8, body: &[u8]) -> Vec<f64> {
    parameter_records(&row(type_byte, body))
        .remove(0)
        .scalar_values()
}

#[test]
fn model_plane_and_cylinder_rows_read_2d_positive_and_46_negative() {
    // `40 1c` is 7 and `c0 08` is -3.
    let body = [0x2d, 0x1c, 0, 0, 0, 0, 0, 0, 0x46, 0x08, 0, 0, 0, 0, 0, 0];
    for type_byte in [0x22, 0x24] {
        assert_eq!(model_values(type_byte, &body), [7.0, -3.0]);
    }
    assert_eq!(model_values(0x25, &body), [-7.0, 3.0]);

    let payload = row(0x24, &body);
    let datum = super::with_decode_ctx(&payload, |ctx| {
        active_datum_parameter_records(
            ctx,
            &payload,
            &crate::surface::rows(&payload),
            &mut Vec::new(),
        )
    });
    assert_eq!(datum[0].scalar_values(), [-7.0, 3.0]);
}

#[test]
fn model_plane_and_cylinder_rows_read_the_dict_leads() {
    // The second IEEE byte is the lead plus `75`; the first is `3f` when that
    // byte is at least `80` and `40` otherwise.
    for (lead, high, low) in [
        (0x6b, 0x3f, 0xe0),
        (0x72, 0x3f, 0xe7),
        (0x82, 0x3f, 0xf7),
        (0x8b, 0x40, 0x00),
        (0x8f, 0x40, 0x04),
        (0x99, 0x40, 0x0e),
        (0x9a, 0x40, 0x0f),
        (0x9d, 0x40, 0x12),
        (0x9e, 0x40, 0x13),
    ] {
        let expected = f64::from_be_bytes([high, low, 0, 0, 0, 0, 0, 0]);
        for type_byte in [0x22, 0x24] {
            assert_eq!(
                model_values(type_byte, &[lead, 0, 0, 0, 0, 0, 0]),
                [expected],
                "lead {lead:02x}"
            );
        }
    }
}

#[test]
fn model_rows_read_no_dict_value_inside_an_unread_field() {
    // The `6b` belongs to the eight bytes opened by `32`; reading it would
    // take the first four bytes of the `2d` token with it.
    let body = [0x32, 0, 0, 0x6b, 0, 0, 0, 0, 0x2d, 0x1c, 0, 0, 0, 0, 0, 0];
    assert_eq!(model_values(0x22, &body), [7.0]);
}
