// SPDX-License-Identifier: Apache-2.0
//! A double pyramid over a twelve-sided ring, closed and with missing faces.

use cadmpeg_ir::topology::BodyKind;

use super::Gap;
use crate::brep::{AsmBrep, DecodePurpose};
use crate::test_support::polyhedron::{decode_text, sat_text, with_token};

const RING: [[i32; 3]; 12] = [
    [20, 0, 0],
    [17, 10, 0],
    [10, 17, 0],
    [0, 20, 0],
    [-10, 17, 0],
    [-17, 10, 0],
    [-20, 0, 0],
    [-17, -10, 0],
    [-10, -17, 0],
    [0, -20, 0],
    [10, -17, 0],
    [17, -10, 0],
];

/// The double pyramid without `missing` of the upper faces, no two of them
/// adjacent.
fn pyramid(missing: usize, sides: &'static str) -> AsmBrep {
    decode_text(&pyramid_text(missing, |_| sides), DecodePurpose::Model)
}

fn pyramid_text(missing: usize, sides: impl Fn(usize) -> &'static str) -> String {
    let mut points = RING.to_vec();
    points.extend([[0, 0, 30], [0, 0, -30]]);
    let mut faces = Vec::new();
    for at in 0..RING.len() {
        let next = (at + 1) % RING.len();
        faces.push([at, next, 12]);
        faces.push([next, at, 13]);
    }
    let mut at = 0..faces.len();
    faces.retain(|_| at.next().is_none_or(|at| at % 4 != 0 || at / 4 >= missing));
    sat_text(&points, &faces, sides)
}

#[test]
fn a_solid_with_one_face_missing_is_named_with_its_open_edges() {
    let brep = pyramid(1, "single");
    assert_eq!(brep.bodies[0].kind, BodyKind::Sheet);
    let [open] = brep.nearly_closed_bodies.as_slice() else {
        panic!("{:?}", brep.nearly_closed_bodies)
    };
    assert_eq!(open.body, brep.bodies[0].id);
    assert_eq!((open.faces, open.open_edges, open.edges), (23, 3, 36));
    assert_eq!((open.one_sided_inner_faces, open.gap), (0, Gap::Stored));
}

#[test]
fn a_double_sided_face_does_not_hide_an_open_body() {
    let text = pyramid_text(1, |face| if face == 5 { "double out" } else { "single" });
    let brep = decode_text(&text, DecodePurpose::Model);
    let [open] = brep.nearly_closed_bodies.as_slice() else {
        panic!("{:?}", brep.nearly_closed_bodies)
    };
    assert_eq!((open.faces, open.open_edges), (23, 3));
    assert_eq!(open.gap, Gap::Stored);
}

#[test]
fn a_face_that_the_decode_leaves_out_is_told_from_one_the_source_lacks() {
    // Record 3 is the first face. Its token 8 names its surface.
    let text = with_token(&pyramid_text(0, |_| "single"), 3, 8, "$9999");
    for purpose in [DecodePurpose::Model, DecodePurpose::Neutral] {
        let brep = decode_text(&text, purpose);
        let [open] = brep.nearly_closed_bodies.as_slice() else {
            panic!("{:?}", brep.nearly_closed_bodies)
        };
        assert_eq!((open.faces, open.open_edges), (23, 3));
        assert_eq!(open.gap, Gap::LeftOut);
    }
}

#[test]
fn a_closed_body_and_a_sheet_are_not_named() {
    let closed = pyramid(0, "single");
    assert_eq!(closed.bodies[0].kind, BodyKind::Solid);
    assert!(closed.nearly_closed_bodies.is_empty());
    // Six missing faces leave more than one open edge in ten.
    let wide = pyramid(6, "single");
    assert_eq!(wide.bodies[0].kind, BodyKind::Sheet);
    assert!(wide.nearly_closed_bodies.is_empty());
    // The records state a sheet: void on both sides of each face.
    let stated = pyramid(1, "double out");
    assert_eq!(stated.bodies[0].kind, BodyKind::Sheet);
    assert!(stated.nearly_closed_bodies.is_empty());
}
