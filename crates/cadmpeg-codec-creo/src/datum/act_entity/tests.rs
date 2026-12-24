// SPDX-License-Identifier: Apache-2.0
//! Synthetic `ActEntity` datum point, coordinate-system and datum curve records.

use super::{
    chain_spline, coordinate_systems, datum_curve, datum_points, DatumPointRecord, Stored,
};

/// Compact scalar `20`.
const TWENTY: &[u8] = b"\x2f\x34\x00";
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

/// The `local_sys` scalars of the unit axes at the origin.
pub(crate) const UNIT_FRAME: &[u8] = b"\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe5";

/// A coordinate-system record named `CS0` with these `local_sys` scalars.
pub(crate) fn coordinate_system_payload(feature_id: u8, scalars: &[u8]) -> Vec<u8> {
    [
        b"\xe0\x00entity_ptr(coord_sys)\0\xe3\xe0\x01id\0\x08\xe0\x01type\0\x12".as_slice(),
        b"\xe0\x00gen_info\0\xe2\xe0\x01color\0\x18\xe0\x01sys_type\0\xf1\xf6",
        b"\xe0\x01ref_csys_type\0\xf6\xe0\x02radius\0\x18",
        b"\xe0\x02local_sys\0\xf9\x04\x03",
        scalars,
        b"\xe0\x02length\0\x10\xe0\x01disp_flags\0\x00\xe0\x01feat_id\0",
        &[feature_id],
        b"\xe0\x00entity(text)\0\xf1\xe3\xe0\x01text_type\0\x22",
        b"\xe0\x0atext_value\0CS0\0",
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
                id: 9,
                offset: 0,
                feature_id: 7,
                position: [0.0; 3],
            },
            DatumPointRecord {
                id: 10,
                offset: point_payload()
                    .windows(3)
                    .position(|window| window == b"\x0a\x01\xe2")
                    .expect("second point"),
                feature_id: 7,
                position: [20.0, 0.0, 0.0],
            },
        ])
    );
    assert_eq!(datum_points(b"no records"), Stored::Absent);
}

#[test]
fn a_point_table_can_state_null_references_and_one_display_class() {
    let table = |class: &[u8], row_display: &[u8]| {
        [
            b"\xe0\x00entity_ptr(point)\0\xe3\xe0\x01id\0\x09\xe0\x01type\0\x01".as_slice(),
            b"\xe0\x00gen_info\0\xe2\xf7\x28\x02\xe0\x01flip\0\x01",
            b"\xe0\x02pnt\0\xf8\x03\x18\xe5\xe0\x01ref_id\0\xf6\xe0\x01feat_id\0\x07",
            b"\xf1\xf7\x30\xe3\x21A\0\x01\x00\x18\xe5",
            class,
            b"\x07\x10\x10\xe2\x10",
            b"\xe0\x00entity(point)\0\xf1\xe3\xf7\x3c",
            b"\x0a\x01\xe2\x02\x01",
            TWENTY,
            b"\x18\xe4\xf6\x07\xe3\x21B\0",
            row_display,
            b"\xf2",
        ]
        .concat()
    };
    let positions = |payload: &[u8]| match datum_points(payload) {
        Stored::Read(points) => points.iter().map(|point| point.position).collect(),
        _ => Vec::new(),
    };
    let expected = [[0.0; 3], [20.0, 0.0, 0.0]];
    assert_eq!(positions(&table(b"\xf7\x36", TAIL)), expected);
    assert_eq!(positions(&table(b"", TAIL)), expected);
    // The rows state another feature, or a class that the named record omits.
    let other = b"\x01\x00\x18\xe5\x08\x10\x10\xe2\x10";
    assert!(positions(&table(b"\xf7\x36", other)).is_empty());
    let classed = b"\x01\x00\x18\xe5\xf7\x36\x07\x10\x10\xe2\x10";
    assert!(positions(&table(b"", classed)).is_empty());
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

#[test]
fn a_coordinate_system_states_its_feature_name_and_local_system() {
    let origin = [
        b"\x0f\x18\xe5\x0f\x18\xe5\x0f".as_slice(),
        TWENTY,
        b"\x18\xe4",
    ]
    .concat();
    for (scalars, x) in [(UNIT_FRAME, 0.0), (origin.as_slice(), 20.0)] {
        let payload = coordinate_system_payload(7, scalars);
        let read = coordinate_systems(&payload);
        assert!(!read.unread);
        let [record] = read.records.as_slice() else {
            panic!("one record: {read:?}");
        };
        assert_eq!(record.feature_id, 7);
        assert_eq!(record.name, Some(b"CS0".as_slice()));
        assert_eq!(
            record.local_system.expect("twelve scalars").get(),
            [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, x, 0.0, 0.0]
        );
    }
    assert_eq!(coordinate_systems(b"no records"), Default::default());
}

#[test]
fn a_local_system_without_twelve_scalars_is_absent_from_its_record() {
    for scalars in [
        &UNIT_FRAME[..6],
        b"",
        b"\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe5\x18",
        b"\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe6",
    ] {
        let payload = coordinate_system_payload(7, scalars);
        let read = coordinate_systems(&payload);
        assert!(!read.unread);
        assert_eq!(read.records.len(), 1);
        assert_eq!(read.records[0].feature_id, 7);
        assert_eq!(read.records[0].local_system, None);
    }
}

#[test]
fn another_coordinate_system_layout_is_unread() {
    let complete = coordinate_system_payload(7, UNIT_FRAME);
    let replace = |from: &[u8], to: &[u8]| {
        let mut payload = complete.clone();
        let at = payload
            .windows(from.len())
            .position(|window| window == from)
            .expect("field");
        payload[at..at + to.len()].copy_from_slice(to);
        payload
    };
    let feature = complete
        .windows(8)
        .position(|window| window == b"feat_id\0")
        .expect("feature field");
    for payload in [
        replace(b"type\0\x12", b"type\0\x13"),
        replace(b"feat_id", b"feat_ie"),
        complete[..feature + 8].to_vec(),
        b"\xe0\x00entity(coord_sys)\0\xf1\xe3".to_vec(),
    ] {
        let read = coordinate_systems(&payload);
        assert!(read.unread);
        assert!(read.records.is_empty());
    }
}
