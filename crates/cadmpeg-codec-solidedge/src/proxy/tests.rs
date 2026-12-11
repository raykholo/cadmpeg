// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::{edge_line, vertex_point, EdgeLine};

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
fn a_proxy_that_ends_inside_its_edge_record_is_not_an_edge() {
    let bytes = proxy(559, [0.010, 0.020, 0.030], [0.0, 1.0, 0.0], 0.040);
    assert_eq!(edge_line(&bytes[..177]), None);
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

/// A proxy of `len` bytes whose geometry record starts at `len` - 439.
fn tailed_proxy(len: usize, start: [f64; 3], direction: [f64; 3], length: f64) -> Vec<u8> {
    let tail = [0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02];
    let mut bytes = vec![0_u8; len];
    let base = len - 438;
    bytes[base - 11..base - 1].copy_from_slice(&tail);
    bytes[base - 1] = 3;
    let mut put = |at: usize, values: &[f64]| {
        for (index, value) in values.iter().enumerate() {
            let start = at + index * 8;
            bytes[start..start + 8].copy_from_slice(&value.to_le_bytes());
        }
    };
    put(base, &start);
    put(base + 24, &direction);
    put(base + 56, &[length]);
    bytes
}

#[test]
fn proxies_of_563_and_575_bytes_read_by_their_geometry_record() {
    for len in [563, 575] {
        let bytes = tailed_proxy(len, [0.010, 0.020, 0.030], [-1.0, 0.0, 0.0], 0.040);
        let line = edge_line(&bytes).unwrap();
        assert!((line.start.y - 20.0).abs() <= EPS_MM);
        assert!((line.direction.x + 1.0).abs() <= EPS_MM);
        assert!((line.length - 40.0).abs() <= EPS_MM);
    }
}

#[test]
fn planar_face_selection_keeps_the_carrier_in_millimetres() {
    use cadmpeg_ir::design::selection::{Picks, SetSelection};
    use cadmpeg_ir::geometry::InlineSurface;
    let mut bytes = vec![0_u8; 89];
    bytes[6..16].copy_from_slice(&super::GEOMETRY_TAIL);
    bytes[16] = 14;
    for (index, value) in [0.001_f64, 0.002, 0.003, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0]
        .into_iter()
        .enumerate()
    {
        let at = 17 + index * 8;
        bytes[at..at + 8].copy_from_slice(&value.to_le_bytes());
    }
    let object = crate::psm::Object {
        id: 1,
        form: 0,
        flags: 0,
        bytes: &bytes,
    };
    let (selection, stated): (SetSelection, bool) = super::face_selection(&object);
    assert!(stated);
    let Picks::Named(members) = selection.picks else {
        panic!("expected plane pick")
    };
    let Some(InlineSurface::Plane(plane)) = members.as_slice()[0]
        .witness
        .as_ref()
        .unwrap()
        .surface
        .as_ref()
    else {
        panic!("expected plane carrier")
    };
    assert!((plane.origin().get().z - 3.0).abs() <= EPS_MM);
    bytes[65..73].copy_from_slice(&0.0_f64.to_le_bytes());
    let invalid = crate::psm::Object {
        id: 1,
        form: 0,
        flags: 0,
        bytes: &bytes,
    };
    let (_, stated): (SetSelection, bool) = super::face_selection(&invalid);
    assert!(!stated);
}

#[test]
fn a_trace_reads_every_geometry_record_and_rejects_a_partial_read() {
    let mut bytes = proxy(559, [0.0; 3], [1.0, 0.0, 0.0], 0.010);
    bytes.extend(proxy(559, [0.010, 0.0, 0.0], [0.0, 1.0, 0.0], 0.020));
    bytes[104..110].copy_from_slice(&[0x74, 0x0c, 0x54, 0x25, 0x15, 0x3a]);
    bytes[559 + 104..559 + 110].copy_from_slice(&[0x74, 0x0c, 0x54, 0x25, 0x15, 0x3a]);
    let lines = super::edge_lines(&bytes).unwrap();
    assert_eq!(lines.len(), 2);
    assert!((lines[0].length - 10.0).abs() < EPS_MM);
    assert!((lines[1].length - 20.0).abs() < EPS_MM);
    bytes[559 + 177..559 + 185].copy_from_slice(&0.0_f64.to_le_bytes());
    assert!(super::edge_lines(&bytes).is_none());
}

#[test]
fn a_proxy_source_must_be_unique_in_the_selected_feature_scope() {
    use std::collections::BTreeSet;
    let bytes: Vec<u8> = [0x10_u32, 0x80000000, 10, 0x10, 0x80000000, 20]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect();
    assert_eq!(
        super::source_feature(&bytes, &BTreeSet::from([10, 20])),
        None
    );
    assert_eq!(
        super::source_feature(&bytes, &BTreeSet::from([20])),
        Some(20)
    );
}

#[test]
fn a_counted_curve_cache_retains_prefixes_and_rejects_incomplete_records() {
    use crate::test_support::native_operations::{line_geometry, LINES};
    let mut bytes = 2_u32.to_le_bytes().to_vec();
    for line in LINES {
        bytes.extend_from_slice(&[1, 2, 3, 4, 5, 6]);
        bytes.extend(line_geometry(line));
    }
    let lines = super::cached_lines(&bytes, 0).unwrap();
    assert_eq!(lines.len(), 2);
    assert_eq!(lines[0].1, [1, 2, 3, 4, 5, 6]);
    assert!((lines[1].0.length - 20.0).abs() < EPS_MM);
    assert!(super::cached_lines(&bytes[..bytes.len() - 1], 0).is_none());
    bytes[4 + 71 + 6] = 14;
    assert!(super::cached_lines(&bytes, 0).is_none());
    bytes[..4].copy_from_slice(&u32::MAX.to_le_bytes());
    assert!(super::cached_lines(&bytes, 0).is_none());
}

#[test]
fn straight_edge_selection_keeps_the_creating_feature() {
    use cadmpeg_ir::design::selection::{NativeOwner, PickTarget, Picks, Unordered};
    let mut bytes = proxy(559, [0.0; 3], [0.0, 1.0, 0.0], 0.007);
    bytes[360..364].copy_from_slice(&16_u32.to_le_bytes());
    bytes[364..368].copy_from_slice(&0x80000000_u32.to_le_bytes());
    bytes[368..372].copy_from_slice(&47_u32.to_le_bytes());
    let creating = super::creating_feature(&bytes);
    assert_eq!(creating, Some(47));
    let object = crate::psm::Object {
        id: 90,
        form: 0,
        flags: 0,
        bytes: &bytes,
    };
    let (selection, read) = super::edge_selection::<Unordered>(&object, creating);
    assert!(read);
    let Picks::Named(picks) = selection.picks else {
        panic!("expected named edge")
    };
    assert_eq!(
        picks.as_slice()[0].target,
        PickTarget::Native {
            within: Some(NativeOwner::Feature(crate::features::feature_id(47)))
        }
    );
    bytes[364..368].fill(0);
    assert_eq!(super::creating_feature(&bytes), None);
}
