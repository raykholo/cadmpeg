// SPDX-License-Identifier: Apache-2.0
//! An insertion that stands at its current pose, with a part moved inside it.

use super::{placed_reference_edit, reference, retained, translation};
use crate::loss::F3dLossCode;
use crate::records::entity_header::{BaseTypeGuid, SegmentType, SegmentTypeData};
use crate::records::identity::ReferenceRun;
use crate::records::xref::{XrefContainedPose, XrefCurrentPose, XrefReference};

const INSERTION: usize = 3;
const FIRST: usize = 5;
const SECOND: usize = 6;
const FOLDER: &str = "Fusion[Active]/Design1";
/// The insertion is step 8, a Position step is step 20.
const STEPS: &[u64] = &[8, 20];

/// An insertion that its own carrier 11 puts at x = 100 mm.
fn standing(poses: Vec<XrefContainedPose>) -> XrefReference {
    let mut reference = in_design(reference(poses));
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

fn in_design(mut reference: XrefReference) -> XrefReference {
    reference.placement_source.as_mut().unwrap().stream =
        crate::ids::native_scope(&format!("{FOLDER}/BulkStream.dat"));
    reference
}

/// The type table entry of the Position steps `records`.
fn position_steps(records: &[u64]) -> SegmentType {
    SegmentType::try_new(
        crate::ids::native_design_type_id(&format!("{FOLDER}/MetaStream.dat"), 10),
        SegmentTypeData {
            byte_offset: 10,
            type_guid: crate::design::decode::scopes::position::TYPE_GUID
                .to_owned()
                .try_into()
                .unwrap(),
            type_guid_offset: 0,
            base_type_guid: BaseTypeGuid::Absent,
            version: 6,
            version_offset: 0,
            module: "Fusion".into(),
            entities: ReferenceRun::unlocated(records.to_vec()),
        },
    )
    .unwrap()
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
    places_among(reference, nested, STEPS, &[20])
}

/// [`places`] in a design with the timeline steps `steps`, of which `positions` are Position steps.
fn places_among(
    reference: XrefReference,
    nested: bool,
    steps: &[u64],
    positions: &[u64],
) -> ([f64; 3], Vec<cadmpeg_ir::report::loss::LossKind>) {
    let (ir, losses, _) = placed_reference_edit(reference, 100.0, |ir, parents| {
        parents[INSERTION].1 = Some("f3d:model:occurrence#root".to_owned());
        crate::test_support::native_fixture::update_f3d_native(ir, |native| {
            native.design_types = vec![position_steps(positions)];
            native.design_feature_timelines =
                vec![crate::test_support::reverse_normal::timeline_in(
                    &crate::ids::native_scope(&format!("{FOLDER}/BulkStream.dat")),
                    steps,
                )];
        });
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
fn an_insertion_stays_when_only_its_moved_parts_have_a_record() {
    for (poses, expected) in [
        (vec![part(13, 497, 7.2)], [100.0, 30.0, -28.0]),
        (
            vec![part(12, 496, 13.1), part(13, 497, 7.2)],
            [100.0, 31.0, -28.0],
        ),
        // Both moved by the same distance.
        (
            vec![part(12, 496, 13.2), part(13, 497, 7.2)],
            [100.0, 32.0, -28.0],
        ),
    ] {
        let (found, losses) = places(standing(poses), false);
        assert!(near(found, expected), "{found:?}");
        assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()]);
    }
}

#[test]
fn a_part_that_stayed_when_its_insertion_moved_keeps_its_first_place() {
    // The insertion moved by 100 mm; the second part stands where the first placement held it.
    let poses = vec![part(12, 496, 13.0), part(13, 497, -3.0)];
    let (found, losses) = places(standing(poses), false);
    assert!(near(found, [100.0, 30.0, -130.0]), "{found:?}");
    assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()]);
}

#[test]
fn records_that_no_position_step_wrote_together_prove_no_move() {
    let poses = || vec![part(12, 496, 13.0), part(13, 497, 7.2)];
    for (case, steps, positions) in [
        ("no Position step", &[8, 20][..], &[][..]),
        ("another step wrote them", &[8, 20, 30], &[30]),
        ("a step between them", &[8, 12, 20], &[12, 20]),
        ("no step after them", &[8], &[20]),
    ] {
        let (found, losses) = places_among(standing(poses()), false, steps, positions);
        assert!(near(found, [100.0, 30.0, -30.0]), "{case}: {found:?}");
        assert_eq!(
            losses,
            [F3dLossCode::XrefContainedPoseDisagrees.kind()],
            "{case}"
        );
    }
    // One record alone then places the whole insertion, as without a current pose.
    let (found, _) = places_among(standing(vec![part(13, 497, 7.2)]), false, STEPS, &[]);
    assert!(near(found, [102.0, 30.0, -30.0]), "{found:?}");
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
    current.last_operation_record_index = Some(18);
    current.last_operation_transform = Some(translation(10.0, 0.0, 0.0).try_into().unwrap());
    for (case, reference) in [
        ("no current pose", in_design(reference(poses()))),
        ("an outdated current pose", superseded),
        ("carriers from before the last move", moved_later),
        (
            "a carrier from before the insertion",
            standing(vec![part(12, 496, 13.0), part(7, 497, 7.2)]),
        ),
        (
            "only places under the first placement",
            standing(vec![part(12, 496, 3.0), part(13, 497, -3.0)]),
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
