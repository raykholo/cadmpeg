// SPDX-License-Identifier: Apache-2.0
//! An extrusion from the bytes of a part to its design.

use super::decode;
use crate::test_support::{allfeatur_row, build_prt, test_design as design};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::scalar::Length;

/// A positional coordinate: `18` is zero, and `2f` and `48` head the two bytes
/// that follow the sign and exponent byte of a positive and a negative double.
fn coordinate(value: f64) -> Vec<u8> {
    if value == 0.0 {
        return vec![0x18];
    }
    let bytes = value.abs().to_be_bytes();
    assert_eq!((bytes[0], &bytes[3..]), (0x40, [0; 5].as_slice()));
    let head = if value > 0.0 { 0x2f } else { 0x48 };
    vec![head, bytes[1], bytes[2]]
}

/// A plane face of `feature` at the station `y`, with its stored envelope and
/// local system.
fn face(id: u8, feature: u8, y: f64) -> Vec<u8> {
    let mut row = vec![id, 0x22, feature, 1, 0, 0, 0x18, 0xe4];
    row.extend(
        [4.0, 3.0, -2.0, y, -3.0, 2.0, y, 6.0]
            .map(coordinate)
            .concat(),
    );
    // The local system: x, the normal y, and the origin.
    row.extend_from_slice(b"\xe3\x0f\x18\xe6\x0f\x18\x10\x18\x18");
    row.extend(coordinate(y));
    row.extend_from_slice(b"\x18\xe3");
    row
}

/// A part whose feature 7 is a `protextrude` between the cap faces 11 at
/// `y = 3` and 12 at `y = 8`. Its generated table lists the class `start` for
/// face 11.
fn extruded_part(start: u8) -> Vec<u8> {
    let mut visible = b"srf_array\0\xf8\x02".to_vec();
    visible.extend(face(11, 7, 3.0));
    visible.extend(face(12, 7, 8.0));
    // Classes 204 and 203 are the caps; class 200 is a side from entity 4.
    let mut table = b"\x01\xf8\x03\xf7\x1d\xfb\xe3\x0b\x80".to_vec();
    table.push(start);
    table.extend_from_slice(b"\xe3\x0c\x80\xcb\xe3\x0d\x80\xc8\x04\x00\xe3");
    build_prt(
        "c",
        &[
            ("VisibGeom", visible),
            ("AllFeatur", allfeatur_row(7, [0xeb, 0x04], 917, &table)),
            (
                "MdlStatus",
                b"Protrusion id 7\0\
                    \xf7\x01\x07\x83\x95\xf6\x01Extrude 1\0\xf6\x00protextrude\0"
                    .to_vec(),
            ),
        ],
    )
}

fn extrusion_span(data: Vec<u8>) -> Option<Span<Length>> {
    let result = decode(data);
    let step = &design::feature(result.ir(), 7).definition.operation;
    let FeatureOperation::Extrude(extrude) = step else {
        panic!("an extrusion: {step:#?}");
    };
    extrude.span.clone()
}

#[test]
fn an_extrusion_between_two_cap_faces_states_their_distance() {
    let depth = Length::new(5.0).expect("depth");
    assert_eq!(
        extrusion_span(extruded_part(0xcc)),
        Some(Span::Between {
            start: Box::new(Limit::AtOrigin),
            end: Box::new(Limit::Amount(Dimension::Literal(depth))),
        })
    );
    // Without a start cap in the table, no two faces state the depth.
    assert_eq!(extrusion_span(extruded_part(0xcb)), None);
}
