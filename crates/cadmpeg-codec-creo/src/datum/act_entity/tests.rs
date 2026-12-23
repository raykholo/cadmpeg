// SPDX-License-Identifier: Apache-2.0
//! Synthetic `ActEntity` datum point and datum curve records.

use super::{chain_spline, datum_curve, datum_points, DatumPointRecord, Stored};

/// Compact scalar `20`.
const TWENTY: &[u8] = b"\x2f\x34\x00";
/// Compact scalar `10`.
const TEN: &[u8] = b"\x2f\x24\x00";
const TAIL: &[u8] = b"\x01\x00\x18\xe5\x07\x10\x10\xe2\x10";

/// Two datum points of feature 7.
pub(crate) fn point_payload() -> Vec<u8> {
    [
        b"\xe0\x00entity_ptr(point)\0\xe3\xe0\x01id\0\x09\xe0\x01type\0\x01".as_slice(),
        b"\xe0\x00gen_info\0\xe2\xf7\x28\x02\xe0\x01flip\0\x01",
        b"\xe0\x02pnt\0\xf8\x03\x18\xe5\xe0\x01ref_id\0\x00\xe0\x01feat_id\0\x07",
        b"\xf1\xf7\x30\xe3\x21A\0",
        TAIL,
        b"\xe0\x00entity(point)\0\xf1\xe3\xf7\x3c",
        b"\x0a\x01\xe2\x02\x01",
        TWENTY,
        b"\x18\xe4\x00\x07\xe3\x21B\0",
        TAIL,
        b"\xf2",
    ]
    .concat()
}

/// A one-component composite curve through two points.
pub(crate) fn curve_payload() -> Vec<u8> {
    [
        b"\xe0\x00entity_ptr(compcrv)\0\xe3\xe0\x00comprefs\0\xf8\x01\xf7\x0c\xfb\xe2".as_slice(),
        b"\xe0\x01component_ptr\0\x0c",
        b"\xe0\x00entity(spline)\0\xf1\xe3\xe0\x01id\0\x0c\xe0\x01type\0\x0c",
        b"\xe0\x00gen_info\0\xe2\xf7\x28\x0d\xe0\x01flip\0\x01\xe0\x01tan_cond\0\x00",
        b"\xe0\x02i_pnts\0\xf9\x02\x03\x18\xe5",
        TWENTY,
        b"\x18\xe4",
        b"\xe0\x02end_tangts\0\xf9\x02\x03\x0f\x18\xe4\x0f\x18\xe4",
        b"\xe0\x02params\0\xf8\x02\x18",
        TWENTY,
    ]
    .concat()
}

/// The chain record of a sweep definition with a straight spline of length 20
/// along X.
pub(crate) fn chain_payload() -> Vec<u8> {
    [
        b"data(subft_crvedge_chn)\0\xe3\xe0\x01chain_idx\0\x00".as_slice(),
        b"\xe0\x00backup_ents(spline)\0\xe3\xe0\x01id\0\x00\xe0\x01type\0\x0c",
        b"\xe0\x00gen_info\0\xe2\xe0\x01flip\0\xf1\x01\xe0\x01tan_cond\0\x00",
        b"\xe0\x02i_pnts\0\xf9\x02\x03\x18\xe5",
        TWENTY,
        b"\x18\xe4",
        b"\xe0\x02end_tangts\0\xf9\x02\x03\x0f\x18\xe4\x0f\x18\xe4",
        b"\xe0\x02params\0\xf8\x02\x18",
        TWENTY,
        b"\xe0\x01attributes\0",
    ]
    .concat()
}

#[test]
fn the_chain_backup_states_its_spline() {
    let Stored::Read(spline) = chain_spline(&chain_payload()) else {
        panic!("complete chain record");
    };
    assert_eq!(spline.points, [[0.0; 3], [20.0, 0.0, 0.0]]);
    assert_eq!(spline.end_tangents, [[1.0, 0.0, 0.0]; 2]);
    assert_eq!(spline.parameters, [0.0, 20.0]);
    assert_eq!(chain_spline(b"no records"), Stored::Absent);
}

#[test]
fn another_chain_layout_is_unread() {
    let replace = |from: &[u8], to: &[u8]| {
        let mut payload = chain_payload();
        let at = payload
            .windows(from.len())
            .position(|window| window == from)
            .expect("field");
        payload[at..at + to.len()].copy_from_slice(to);
        payload
    };
    let mut truncated = chain_payload();
    truncated.pop();
    for payload in [
        replace(b"(spline)", b"(splinf)"),
        replace(b"type\0\x0c", b"type\0\x0d"),
        replace(b"tan_cond\0\x00", b"tan_cond\0\x03"),
        replace(b"\xf8\x02\x18", b"\xf8\x03\x18"),
        [chain_payload(), chain_payload()].concat(),
        truncated,
    ] {
        assert_eq!(chain_spline(&payload), Stored::Unread);
    }
}

#[test]
fn point_rows_state_positions_and_owners() {
    assert_eq!(
        datum_points(&point_payload()),
        Stored::Read(vec![
            DatumPointRecord {
                feature_id: 7,
                position: [0.0; 3],
            },
            DatumPointRecord {
                feature_id: 7,
                position: [20.0, 0.0, 0.0],
            },
        ])
    );
    assert_eq!(datum_points(b"no records"), Stored::Absent);
}

#[test]
fn a_point_table_with_an_unknown_row_end_is_unread() {
    let mut payload = point_payload();
    *payload.last_mut().expect("terminator") = 0x55;
    assert_eq!(datum_points(&payload), Stored::Unread);
    let repeated = [point_payload(), point_payload()].concat();
    assert_eq!(datum_points(&repeated), Stored::Unread);
    let mut truncated = point_payload();
    truncated.truncate(truncated.len() - TAIL.len());
    assert_eq!(datum_points(&truncated), Stored::Unread);
}

#[test]
fn the_component_spline_states_points_tangents_and_parameters() {
    let Stored::Read(spline) = datum_curve(&curve_payload()) else {
        panic!("complete spline record");
    };
    assert_eq!(spline.id, 12);
    assert_eq!(spline.points, [[0.0; 3], [20.0, 0.0, 0.0]]);
    assert_eq!(spline.end_tangents, [[1.0, 0.0, 0.0]; 2]);
    assert_eq!(spline.parameters, [0.0, 20.0]);
    assert_eq!(datum_curve(b"no records"), Stored::Absent);
}

#[test]
fn another_component_or_tangent_condition_leaves_the_curve_unread() {
    let replace = |from: &[u8], to: &[u8]| {
        let mut payload = curve_payload();
        let at = payload
            .windows(from.len())
            .position(|window| window == from)
            .expect("field");
        payload[at..at + to.len()].copy_from_slice(to);
        payload
    };
    for payload in [
        replace(b"component_ptr\0\x0c", b"component_ptr\0\x0d"),
        replace(b"tan_cond\0\x00", b"tan_cond\0\x03"),
        replace(b"\xf8\x01\xf7", b"\xf8\x02\xf7"),
    ] {
        assert_eq!(datum_curve(&payload), Stored::Unread);
    }
}
