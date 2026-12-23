// SPDX-License-Identifier: Apache-2.0
//! The plane that a body mirror names beside the faces of its bodies.

use cadmpeg_ir::design::construction::InputReference;
use cadmpeg_ir::design::ops::shared::PatternLayout;
use cadmpeg_ir::design::selection::{Ordered, Picks};

use super::{pattern, Stored};

/// The picks of a body mirror's plane and whether the plane has a stored frame.
fn body_mirror_plane(stored: Stored<'_>) -> (Picks<Ordered>, bool) {
    let mut plane = None;
    pattern("moMirrorSolid_c", &[], stored, |pattern, _, _| {
        let PatternLayout::Mirror(layout) = &pattern.layout else {
            panic!("mirror layout");
        };
        let [input] = layout.plane.inputs.as_slice() else {
            panic!("one plane input");
        };
        let Some(InputReference::Picks(selection)) = &input.reference else {
            panic!("plane selection");
        };
        plane = Some((selection.picks.clone(), layout.plane.resolved.is_some()));
    });
    plane.expect("a plane")
}

#[test]
fn a_body_mirror_takes_the_face_of_its_plane_reference_and_not_a_face_of_its_body() {
    let alone = body_mirror_plane(Stored {
        face: true,
        ..Stored::default()
    });
    assert!(matches!(alone.0, Picks::Named(_)));
    let beside_a_body = body_mirror_plane(Stored {
        face: true,
        body_face: true,
        plane_face: true,
        ..Stored::default()
    });
    assert_eq!(beside_a_body, alone);
    assert!(!beside_a_body.1);
}

#[test]
fn a_body_mirror_with_two_faces_and_no_plane_reference_face_leaves_its_plane_unread() {
    let plane = body_mirror_plane(Stored {
        face: true,
        body_face: true,
        ..Stored::default()
    });
    assert_eq!(plane, (Picks::Unread, false));
}
