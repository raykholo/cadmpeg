// SPDX-License-Identifier: Apache-2.0
//! An insertion that stands at its current pose, with a part moved inside it.

use super::{placed_reference_edit, reference, retained, translation};
use crate::loss::F3dLossCode;
use crate::records::xref::{XrefContainedPose, XrefCurrentPose, XrefReference};

const INSERTION: usize = 3;
const FIRST: usize = 5;
const SECOND: usize = 6;

/// An insertion that its own carrier 11 puts at x = 100 mm.
fn standing(poses: Vec<XrefContainedPose>) -> XrefReference {
    let mut reference = reference(poses);
    reference.current_pose = Some(XrefCurrentPose {
        carrier_record_index: 11,
        frame_bytes: Vec::new().into(),
        transform: Some(translation(10.0, 0.0, 0.0).try_into().unwrap()),
        last_operation_record_index: None,
        last_operation_transform: None,
        superseded: false,
    });
    reference
}

/// The pose of part `part`, `x` centimetres along X.
fn part(carrier: u64, part: u64, x: f64) -> XrefContainedPose {
    retained(carrier, part, &[], translation(x, 0.0, 0.0))
}

/// Where the insertion at the document root and its two parts stand, in millimetres and each in
/// what holds it. With `nested`, the second part sits in the first one, at the same place.
fn places(
    reference: XrefReference,
    nested: bool,
) -> ([f64; 3], Vec<cadmpeg_ir::report::loss::LossKind>) {
    let (ir, losses, _) = placed_reference_edit(reference, 100.0, |ir, parents| {
        parents[INSERTION].1 = Some("f3d:model:occurrence#root".to_owned());
        if nested {
            parents[SECOND].1 = Some(parents[FIRST].0.clone());
            ir.model.occurrences[SECOND].transform =
                super::occurrence("f3d:model:occurrence#at", None, -60.0).transform;
        }
    });
    let x = |position: usize| ir.model.occurrences[position].transform.unwrap().rows()[0][3];
    ([x(INSERTION), x(FIRST), x(SECOND)], losses)
}

fn near(found: [f64; 3], expected: [f64; 3]) -> bool {
    found
        .iter()
        .zip(expected)
        .all(|(found, expected)| (found - expected).abs() < 1e-9)
}

#[test]
fn a_part_moved_inside_an_insertion_takes_its_own_pose() {
    // The first part stands where the insertion holds it, the second one 2 mm further.
    let poses = vec![part(12, 496, 13.0), part(13, 497, 7.2)];
    let (found, losses) = places(standing(poses), false);
    assert!(near(found, [100.0, 30.0, -28.0]), "{found:?}");
    assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()]);
}

#[test]
fn a_part_that_stayed_keeps_its_place_when_its_holder_moved() {
    let poses = vec![part(12, 496, 13.2), part(13, 497, 7.0)];
    let (found, losses) = places(standing(poses), true);
    assert!(near(found, [100.0, 32.0, -62.0]), "{found:?}");
    assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()]);
}

#[test]
fn parts_that_differ_without_proof_of_a_move_stay() {
    let poses = || vec![part(12, 496, 13.0), part(13, 497, 7.2)];
    let mut superseded = standing(poses());
    superseded.current_pose.as_mut().unwrap().superseded = true;
    let mut moved_later = standing(poses());
    let current = moved_later.current_pose.as_mut().unwrap();
    current.last_operation_record_index = Some(20);
    current.last_operation_transform = Some(translation(10.0, 0.0, 0.0).try_into().unwrap());
    for (case, reference) in [
        ("no current pose", reference(poses())),
        ("an outdated current pose", superseded),
        ("carriers from before the last move", moved_later),
        (
            "a carrier from before the current pose",
            standing(vec![part(12, 496, 13.0), part(10, 497, 7.2)]),
        ),
        (
            "the place under the first placement",
            standing(vec![part(12, 496, 13.0), part(13, 497, -3.0)]),
        ),
        (
            "no part where the insertion holds it",
            standing(vec![part(12, 496, 13.1), part(13, 497, 7.2)]),
        ),
        (
            "two places of one part",
            standing(vec![
                part(12, 496, 13.0),
                part(13, 497, 7.2),
                part(14, 497, 7.3),
            ]),
        ),
        (
            "a part both moved and not",
            standing(vec![part(12, 497, 7.0), part(13, 497, 7.2)]),
        ),
    ] {
        let (found, losses) = places(reference, false);
        assert!(near(found, [100.0, 30.0, -30.0]), "{case}: {found:?}");
        assert_eq!(
            losses,
            [F3dLossCode::XrefContainedPoseDisagrees.kind()],
            "{case}"
        );
    }
}
