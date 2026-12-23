// SPDX-License-Identifier: Apache-2.0
//! `0x2a` rows whose two rails are interpolation splines.

use super::fillet::{push_full_scalar, push_points, push_positional_spline};
use super::parameter_records;
use crate::surface::ruled_spline::RuledSplineCarrier;
use crate::surface::{ExtrusionVariant, SurfaceBodyBoundary, SurfaceKind};

const POINTS: [[f64; 3]; 3] = [[0.0, 0.0, 5.0], [2.0, 1.0, 5.0], [4.0, 0.0, 5.0]];
const FAR_POINTS: [[f64; 3]; 4] = [
    [0.0, 0.0, 8.0],
    [1.5, 1.0, 8.0],
    [3.0, 1.5, 8.0],
    [4.0, 0.0, 8.0],
];
const PARAMS: [f64; 3] = [0.0, 0.5, 1.0];
const FAR_PARAMS: [f64; 4] = [0.0, 0.25, 0.75, 1.0];
/// `-pi/2` with its low byte replaced by `61`.
const TURN: [u8; 3] = [0x00, 0x16, 0x61];

fn turn() -> f64 {
    let mut raw = (-std::f64::consts::FRAC_PI_2).to_be_bytes();
    raw[7] = 0x61;
    f64::from_be_bytes(raw)
}

fn push_envelope(out: &mut Vec<u8>) {
    for value in [0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 5.0, 4.0, 1.0, 8.0] {
        push_full_scalar(out, value);
    }
}

/// The tangents `(turn, 0, 0)` and `(0, turn, 0)`.
fn push_tangents(out: &mut Vec<u8>) {
    out.extend_from_slice(&TURN);
    out.extend_from_slice(&[0x18, 0xe4]);
    out.push(0x18);
    out.extend_from_slice(&TURN);
    out.push(0x18);
}

fn push_far_rail(out: &mut Vec<u8>) {
    out.extend_from_slice(&[0xf6, 0x0c, 0xe2, 0x01, 0x03, 0xfc, 4]);
    push_points(out, &FAR_POINTS);
    push_tangents(out);
    out.extend_from_slice(&[0xf8, 4]);
    for parameter in FAR_PARAMS {
        push_full_scalar(out, parameter);
    }
}

/// The parts of a positional row that a refusal replaces.
struct Row<'a> {
    id: u8,
    count: Option<u8>,
    points: &'a [[f64; 3]],
    params: &'a [f64],
    frame: &'a [u8],
    height: u8,
    end: &'a [u8],
}

const ROW: Row<'static> = Row {
    id: 7,
    count: Some(3),
    points: &POINTS,
    params: &PARAMS,
    frame: &[0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5],
    height: 0x18,
    end: &[0xf2, 0xf7, 0x0e, 0xe3],
};

fn positional(row: &Row<'_>) -> Vec<u8> {
    let mut out = vec![row.id, 0x2a, 4, 0x01, 0, 0];
    push_envelope(&mut out);
    out.extend_from_slice(&[0xf7, 0x1c, 0xe3]);
    out.extend_from_slice(row.frame);
    out.extend_from_slice(&[row.height, 0xe3]);
    push_positional_spline(
        &mut out,
        0x03,
        row.count,
        row.points,
        &[[1.0, 2.0, 0.0], [1.0, -2.0, 0.0]],
        row.params,
    );
    out.extend_from_slice(&[0xf1, 0xf7, 0x28, 0xe3]);
    push_far_rail(&mut out);
    out.extend_from_slice(row.end);
    out
}

fn named() -> Vec<u8> {
    let mut out = vec![6, 0x2a, 4, 0x01, 0, 7];
    push_envelope(&mut out);
    out.extend_from_slice(b"\xe0\x00srf_prim_ptr(ruled_srf)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03");
    out.extend_from_slice(ROW.frame);
    out.extend_from_slice(
        b"\xe0\x02height\0\x18\xe0\x00curve_1(spline)\0\xe3\xe0\x01id\0\xf6\xe0\x01type\0\x0c\
          \xe0\x00gen_info\0\xe2\xe0\x01flip\0\xf1\x01\xe0\x01tan_cond\0\x03\xe0\x02i_pnts\0\xf9\x03\x03",
    );
    push_points(&mut out, &POINTS);
    out.extend_from_slice(b"\xe0\x02end_tangts\0\xf9\x02\x03");
    push_tangents(&mut out);
    out.extend_from_slice(b"\xe0\x02params\0\xf8\x03");
    for parameter in PARAMS {
        push_full_scalar(&mut out, parameter);
    }
    out.extend_from_slice(b"\xe0\x00curve_2(spline)\0\xf1\xe3\xf7\x20");
    push_far_rail(&mut out);
    out.extend_from_slice(ROW.end);
    out
}

fn assert_rails(carrier: &RuledSplineCarrier, first_points: &[[f64; 3]], first_params: &[f64]) {
    assert_eq!(carrier.first.points, first_points);
    assert_eq!(carrier.first.params, first_params);
    assert_eq!(carrier.second.points, FAR_POINTS);
    assert_eq!(carrier.second.params, FAR_PARAMS);
    assert_eq!(
        carrier.second.end_tangents,
        [[turn(), 0.0, 0.0], [0.0, turn(), 0.0]]
    );
}

#[test]
fn a_ruled_row_reads_its_two_spline_rails_in_both_forms() {
    let records = parameter_records(&positional(&ROW));
    let [record] = records.as_slice() else {
        panic!("one row");
    };
    assert_eq!(
        record.kind(),
        SurfaceKind::Extrusion(ExtrusionVariant::Linear)
    );
    assert_eq!(record.boundary, SurfaceBodyBoundary::CompoundClose);
    assert!(record.ruled_arc_z_frame().is_none());
    let carrier = record.ruled_spline_carrier().expect("spline rails");
    assert_rails(carrier, &POINTS, &PARAMS);
    assert_eq!(
        carrier.first.end_tangents,
        [[1.0, 2.0, 0.0], [1.0, -2.0, 0.0]]
    );

    let records = parameter_records(&named());
    let [record] = records.as_slice() else {
        panic!("one named row");
    };
    assert_eq!(record.boundary, SurfaceBodyBoundary::NamedRecord);
    let carrier = record.ruled_spline_carrier().expect("named spline rails");
    assert_rails(carrier, &POINTS, &PARAMS);
    assert_eq!(
        carrier.first.end_tangents,
        [[turn(), 0.0, 0.0], [0.0, turn(), 0.0]]
    );
}

#[test]
fn a_rail_without_a_count_has_the_count_of_the_spline_before_it() {
    let inherited = Row {
        count: None,
        points: &FAR_POINTS,
        params: &FAR_PARAMS,
        ..ROW
    };
    let payload = [named(), positional(&inherited)].concat();
    let records = parameter_records(&payload);
    let [_, record] = records.as_slice() else {
        panic!("two rows");
    };
    let carrier = record.ruled_spline_carrier().expect("inherited count");
    assert_rails(carrier, &FAR_POINTS, &FAR_PARAMS);

    // No spline comes before the row.
    let records = parameter_records(&positional(&inherited));
    assert!(records
        .iter()
        .all(|record| record.ruled_spline_carrier().is_none()));
}

#[test]
fn a_ruled_row_with_another_layout_states_no_rails() {
    for (case, row) in [
        (
            "a frame that is not the model frame",
            Row {
                frame: &[0x18, 0x0f, 0x18, 0x10, 0x18, 0xe6, 0x0f, 0x18, 0xe5],
                ..ROW
            },
        ),
        (
            "a height",
            Row {
                height: 0x0f,
                ..ROW
            },
        ),
        (
            "stations that do not ascend",
            Row {
                params: &[0.0, 1.0, 1.0],
                ..ROW
            },
        ),
        (
            "rails with different parameter ends",
            Row {
                params: &[0.0, 0.25, 0.5],
                ..ROW
            },
        ),
        (
            "a compound that does not close",
            Row {
                end: &[0xf2, 0xf7, 0x0e, 0x18],
                ..ROW
            },
        ),
    ] {
        let records = parameter_records(&positional(&row));
        assert!(
            records
                .iter()
                .all(|record| record.ruled_spline_carrier().is_none()),
            "{case}"
        );
    }
}
