// SPDX-License-Identifier: Apache-2.0
//! Synthetic `ActEntity` composite curves of lines and arcs.

use super::{named_composites, positional_composites, ComponentShape, CompositeFault};

/// The point `(20, 0, 0)`.
const RIGHT: &[u8] = b"\x2f\x34\x00\x18\xe4";
/// The point `(-20, 0, 0)`.
const LEFT: &[u8] = b"\x48\x34\x00\x18\xe4";
const TWENTY: &[u8] = b"\x2f\x34\x00";
const Z: &[u8] = b"\x18\xe4\x0f";

/// The positional half circle `id` of radius 20 about the origin, with a null
/// `flip`.
fn arc(id: u8, start: &[u8], end: &[u8]) -> Vec<u8> {
    [
        b"\xf7\x46\xe3".as_slice(),
        &[id],
        b"\x0f\xe2\x0a\xf7\x4a\xf6\x18\xe5",
        TWENTY,
        start,
        end,
        b"\x18\x11",
        Z,
    ]
    .concat()
}

/// Composite 44 of the half circles 52 and 53. The record of 53 is labelled.
pub(crate) fn named_payload() -> Vec<u8> {
    [
        b"\xe0\x00entity_ptr(compcrv)\0\xe3\xe0\x01id\0\x2c\xe0\x01type\0\x29".as_slice(),
        b"\xe0\x00gen_info\0\xe2\xf7\x28\x0a\xe0\x01always_1\0\x01",
        b"\xe0\x00comprefs\0\xf8\x02\xf7\x40\xfb\xe2\xe0\x01component_ptr\0\x34",
        b"\xe0\x01component_flip\0\x01\xe0\x01copied\0\x01\xf1\xf7\x40\xe2\x35\x01\x01",
        b"\xe0\x01closed\0\xf2\x01\xe0\x01attributes\0\x01",
        b"\xe0\x00entity(arc_z)\0\xf1\xe3\xe0\x01id\0\x35\xe0\x01type\0\x0f",
        b"\xe0\x00gen_info\0\xe2\xf7\x28\x0a\xe0\x01flip\0\xf6",
        b"\xe0\x02center\0\xf8\x03\x18\xe5\xe0\x02radius\0",
        TWENTY,
        b"\xe0\x02end1\0\xf8\x03",
        LEFT,
        b"\xe0\x02end2\0\xf8\x03",
        RIGHT,
        b"\xe0\x02t0\0\x18\xe0\x02t1\0\x11\xe0\x02z_vec\0\xf8\x03",
        Z,
        b"\xf1",
        &arc(0x34, RIGHT, LEFT),
    ]
    .concat()
}

fn positional_header(closed: u8) -> Vec<u8> {
    [
        b"\xe3\xf7\x3c\x32\x29\xe2\x0a\xf7\x3f\x01\xf8\x02\xf7\x40\xfb\xe2".as_slice(),
        b"\xf7\x41\x3d\x01\x01\xf1\xf7\x40\xe2\x3e\x01\x01\xf2\xf7\x44",
        &[closed],
        b"\x01",
    ]
    .concat()
}

/// The positional line `id`, which omits its `flip`.
fn line(id: u8, start: &[u8], end: &[u8]) -> Vec<u8> {
    [
        b"\xf7\x20\xe3".as_slice(),
        &[id],
        b"\xe2\x0a\xf7\x1e",
        start,
        end,
    ]
    .concat()
}

/// Composite 50 of the line 61 and the half circle 62, which both start at
/// `(-20, 0, 0)`.
pub(crate) fn positional_payload() -> Vec<u8> {
    [
        positional_header(1),
        arc(0x3e, LEFT, RIGHT),
        line(0x3d, LEFT, RIGHT),
        b"\xf2\xf7\x02".to_vec(),
    ]
    .concat()
}

/// The one fault of the positional composite 50 in `payload`.
fn fault(payload: &[Vec<u8>]) -> CompositeFault {
    let read = positional_composites(&payload.concat());
    let [Err(unread)] = read.as_slice() else {
        panic!("one unread composite: {read:?}");
    };
    assert_eq!(unread.id, Some(50));
    unread.fault
}

#[test]
fn the_named_composite_states_two_half_circles() {
    let read = named_composites(&named_payload());
    let [Ok(composite)] = read.as_slice() else {
        panic!("one composite: {read:?}");
    };
    assert_eq!((composite.id, composite.offset), (44, 0));
    let [first, second] = composite.components.as_slice() else {
        panic!("two components");
    };
    assert_eq!((first.id, first.forward), (52, false));
    assert_eq!((second.id, second.forward), (53, false));
    assert_eq!(second.ends, [[-20.0, 0.0, 0.0], [20.0, 0.0, 0.0]]);
    for component in [first, second] {
        assert_eq!(
            component.shape,
            ComponentShape::Arc {
                center: [0.0; 3],
                radius: 20.0,
                axis: [0.0, 0.0, 1.0],
                sweep: std::f64::consts::PI,
            }
        );
    }
    assert!(positional_composites(&named_payload()).is_empty());
}

#[test]
fn a_positional_composite_states_its_run_through_a_line_and_an_arc() {
    let read = positional_composites(&positional_payload());
    let [Ok(composite)] = read.as_slice() else {
        panic!("one composite: {read:?}");
    };
    let [line, arc] = composite.components.as_slice() else {
        panic!("two components");
    };
    assert_eq!((composite.id, line.id, arc.id), (50, 61, 62));
    assert_eq!(line.shape, ComponentShape::Line);
    assert_eq!((line.forward, arc.forward), (true, false));
}

#[test]
fn an_unread_composite_names_what_differs() {
    let arc_row = arc(0x3e, LEFT, RIGHT);
    let line_row = line(0x3d, LEFT, RIGHT);
    let head = positional_header(1);
    assert_eq!(
        fault(&[positional_header(0), arc_row.clone(), line_row.clone()]),
        CompositeFault::NotClosed
    );
    // The records do not stand in the reverse order of the array.
    assert_eq!(
        fault(&[head.clone(), line_row.clone(), arc_row.clone()]),
        CompositeFault::Component(62)
    );
    // The arc does not end where its angle puts the end.
    assert_eq!(
        fault(&[head.clone(), arc(0x3e, LEFT, LEFT), line_row]),
        CompositeFault::ArcEnds(62)
    );
    // The line does not return to the arc.
    assert_eq!(
        fault(&[head.clone(), arc_row.clone(), line(0x3d, LEFT, b"\x18\xe5")]),
        CompositeFault::Run
    );
    // The ends join, but not in the stored direction of the line.
    let mut reversed = line(0x3d, LEFT, RIGHT);
    let class = reversed.len() - LEFT.len() - RIGHT.len();
    reversed.insert(class, 0xf6);
    assert_eq!(fault(&[head, arc_row, reversed]), CompositeFault::Run);
}

#[test]
fn an_arc_with_another_first_angle_is_unread() {
    let mut row = arc(0x3e, LEFT, RIGHT);
    let angles = row
        .windows(2)
        .position(|window| window == b"\x18\x11")
        .expect("angles");
    row[angles] = 0x12;
    assert_eq!(
        fault(&[positional_header(1), row, line(0x3d, LEFT, RIGHT)]),
        CompositeFault::Component(62)
    );
}

#[test]
fn a_named_composite_of_another_layout_has_no_identifier() {
    let payload = named_payload();
    let closed = payload
        .windows(7)
        .position(|window| window == b"closed\0")
        .expect("closed field");
    let mut renamed = payload;
    renamed[closed] = b'k';
    let read = named_composites(&renamed);
    let [Err(unread)] = read.as_slice() else {
        panic!("one unread composite: {read:?}");
    };
    assert_eq!((unread.id, unread.fault), (None, CompositeFault::Header));
    assert!(named_composites(b"no records").is_empty());
}
