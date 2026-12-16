// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{edge_line, edge_selection, vertex_point, EdgeLine};
use crate::psm::Object;
use cadmpeg_ir::design::selection::{PickDomain, Picks, SetSelection};
use cadmpeg_ir::geometry::InlineCurve;

/// Agreement of a computed millimetre value with the hand-computed one.
const EPS_MM: f64 = 1e-9;

/// A proxy of `len` bytes whose geometry record is a straight edge with the
/// fields in metres. The geometry class identifier ends at offset 104 + 16.
fn proxy(len: usize, start: [f64; 3], direction: [f64; 3], length: f64) -> Vec<u8> {
    const IDENTIFIER_AT: usize = 104;
    let tail = [0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02];
    let mut bytes = vec![0_u8; len];
    bytes[IDENTIFIER_AT + 6..IDENTIFIER_AT + 16].copy_from_slice(&tail);
    bytes[IDENTIFIER_AT + 16] = 3;
    let mut put = |at: usize, values: &[f64]| {
        for (index, value) in values.iter().enumerate() {
            let start = at + index * 8;
            bytes[start..start + 8].copy_from_slice(&value.to_le_bytes());
        }
    };
    put(121, &start);
    put(145, &direction);
    put(177, &[length]);
    bytes
}

#[test]
fn a_straight_edge_reads_in_millimetres() {
    let bytes = proxy(559, [0.010, 0.020, 0.030], [0.0, 1.0, 0.0], 0.040);
    let line = edge_line(&bytes).unwrap();
    assert!((line.start.x - 10.0).abs() <= EPS_MM);
    assert!((line.start.y - 20.0).abs() <= EPS_MM);
    assert!((line.start.z - 30.0).abs() <= EPS_MM);
    assert!((line.length - 40.0).abs() <= EPS_MM);
    let end = line.end();
    assert!((end.x - 10.0).abs() <= EPS_MM);
    assert!((end.y - 60.0).abs() <= EPS_MM);
    assert!((end.z - 30.0).abs() <= EPS_MM);
}

#[test]
fn a_proxy_of_another_size_reads_by_its_geometry_record() {
    // The geometry record, not the object length, selects the reader (§7.6).
    let bytes = proxy(560, [0.0; 3], [1.0, 0.0, 0.0], 0.010);
    let line = edge_line(&bytes).unwrap();
    assert!((line.length - 10.0).abs() <= EPS_MM);
}

#[test]
fn a_proxy_without_a_geometry_class_identifier_is_not_an_edge() {
    assert_eq!(edge_line(&[0_u8; 559]), None);
}

#[test]
fn a_vertex_proxy_reads_its_point_in_millimetres() {
    let mut bytes = vec![0_u8; 40];
    bytes[6..16].copy_from_slice(&[0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02]);
    for (index, value) in [0.001_f64, 0.002, 0.003].iter().enumerate() {
        let at = 16 + index * 8;
        bytes[at..at + 8].copy_from_slice(&value.to_le_bytes());
    }
    let point = vertex_point(&bytes).unwrap();
    assert!((point.x - 1.0).abs() <= EPS_MM);
    assert!((point.y - 2.0).abs() <= EPS_MM);
    assert!((point.z - 3.0).abs() <= EPS_MM);
}

#[test]
fn a_direction_that_is_not_a_unit_vector_is_not_an_edge() {
    let bytes = proxy(559, [0.0; 3], [2.0, 0.0, 0.0], 0.010);
    assert_eq!(edge_line(&bytes), None);
}

#[test]
fn a_zero_length_is_not_an_edge() {
    let bytes = proxy(559, [0.0; 3], [1.0, 0.0, 0.0], 0.0);
    assert_eq!(edge_line(&bytes), None::<EdgeLine>);
}

/// An arc proxy with the reals of its geometry record in stored order.
fn arc_proxy(reals: [f64; 12]) -> Vec<u8> {
    let mut bytes = vec![0x16, 0x66, 0x43, 0x6b, 0x16, 0x3a];
    bytes.extend([0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02]);
    bytes.push(16);
    bytes.extend(reals.iter().flat_map(|value| value.to_le_bytes()));
    bytes
}

/// A quarter arc of radius 5 mm about the z axis.
const QUARTER: [f64; 12] = [
    0.010,
    0.020,
    0.030,
    0.0,
    0.0,
    1.0,
    0.005,
    0.0,
    0.0,
    1.0,
    0.0,
    std::f64::consts::FRAC_PI_2,
];

#[test]
fn an_arc_states_its_circle_in_millimetres_and_its_angle_interval() {
    let bytes = arc_proxy(QUARTER);
    let proxy = Object {
        id: 42,
        form: 0,
        flags: 0,
        bytes: &bytes,
    };
    let (selection, stated): (SetSelection, _) = edge_selection(&proxy);
    assert!(stated);
    let Picks::Named(picks) = selection.picks else {
        panic!("expected a named pick")
    };
    let [pick] = picks.as_slice() else {
        panic!("expected one pick")
    };
    let Some(PickDomain::EdgeInterval { start, end }) = &pick.domain else {
        panic!("expected an interval")
    };
    assert!(start.get().abs() <= EPS_MM);
    assert!((end.get() - std::f64::consts::FRAC_PI_2).abs() <= EPS_MM);
    let [InlineCurve::Circle(circle)] = pick.witness.as_ref().unwrap().curves.as_slice() else {
        panic!("expected one circle")
    };
    assert!((circle.radius().get() - 5.0).abs() <= EPS_MM);
}

#[test]
fn an_arc_record_that_does_not_read_stays_unread() {
    let changed = |index: usize, value: f64| {
        let mut reals = QUARTER;
        reals[index] = value;
        arc_proxy(reals)
    };
    let mut other_kind = arc_proxy(QUARTER);
    other_kind[16] = 15;
    let mut short = arc_proxy(QUARTER);
    short.pop();
    for bytes in [
        changed(5, 2.0),
        changed(6, 0.0),
        changed(9, 2.0),
        changed(10, 1.0),
        changed(11, 0.0),
        changed(11, f64::NAN),
        other_kind,
        short,
    ] {
        let proxy = Object {
            id: 42,
            form: 0,
            flags: 0,
            bytes: &bytes,
        };
        let (selection, stated): (SetSelection, _) = edge_selection(&proxy);
        assert!(!stated);
        assert!(matches!(selection.picks, Picks::Unread));
    }
}
