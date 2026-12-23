// SPDX-License-Identifier: Apache-2.0
//! The operations of the features that move and delete faces.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation as Operation;
use cadmpeg_ir::design::ops::body::{Heal, TransformStep};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::math::Vector3;

use super::super::dressup::{dressed, unread};
use super::super::noted;
use crate::loss::SldprtLossCode;
use crate::test_support::direct_edits;

/// The step and the native options of the Move Face whose object is `object`,
/// with the codes of the losses among `codes` that name it.
fn face_move(
    object: &[u8],
    dimension: &str,
    codes: &[SldprtLossCode],
) -> (TransformStep, NativeOptions, Vec<SldprtLossCode>) {
    let mut read = None;
    dressed(
        ("Feature", "moMoveFace_c"),
        &[("D1", dimension)],
        |_| vec![direct_edits::lane("Edge1", 9, object)],
        |feature, _, typed| {
            let Operation::MoveFaces(moved) = &feature.definition.operation else {
                panic!("expected face move")
            };
            let named = codes.iter().copied().filter(|&code| {
                noted(&typed.operations, code)
                    .is_some_and(|note| note.message.contains(feature.id.as_str()))
            });
            read = Some((
                moved.transformation.steps[0].clone(),
                moved.native_options.clone(),
                named.collect(),
            ));
        },
    );
    read.unwrap()
}

#[test]
fn a_face_move_states_the_translation_that_its_record_stores() {
    let faces = [direct_edits::face(
        [4, 4],
        9,
        1,
        direct_edits::Document::Reference,
    )];
    let codes = [SldprtLossCode::DesignFaceOffsetNative];
    for (line, sense, expected) in [
        (Some([0.0, -1.0, 0.0]), 0, Some(-1.0)),
        (Some([0.0, -1.0, 0.0]), 1, Some(1.0)),
        (None, 0, None),
    ] {
        let object = direct_edits::move_list(1, line, sense, 1, &faces);
        let (step, options, losses) = face_move(&object, "2mm", &codes);
        let TransformStep::Translate {
            direction,
            distance,
        } = step
        else {
            panic!("expected translation")
        };
        assert_eq!(
            direction.resolved.map(|direction| *direction.as_raw()),
            expected.map(|y| Vector3::new(0.0, y, 0.0))
        );
        assert!(matches!(distance, Some(Dimension::Parameter(_))));
        assert!(options.is_empty());
        assert!(losses.is_empty());
    }
}

#[test]
fn a_face_offset_stays_native_with_its_distance_sense_and_loss() {
    let faces = [direct_edits::face(
        [4, 4],
        9,
        1,
        direct_edits::Document::Reference,
    )];
    let codes = [SldprtLossCode::DesignFaceOffsetNative];
    for sense in [0, 1] {
        let object = direct_edits::move_list(0, None, sense, 1, &faces);
        let (step, options, losses) = face_move(&object, "2mm", &codes);
        let TransformStep::Native(name) = step else {
            panic!("expected native step")
        };
        assert_eq!(name.as_str(), "sldprt:move-face-offset");
        assert!(matches!(
            options.get(&cadmpeg_ir::codec_name!("sldprt:offset_distance")),
            Some(NativeOption::Length(Dimension::Parameter(_)))
        ));
        assert_eq!(
            options.get(&cadmpeg_ir::codec_name!("sldprt:offset_reversed")),
            Some(&NativeOption::Bool(Dimension::Literal(sense == 1)))
        );
        assert_eq!(losses, codes);
    }
}

#[test]
fn a_face_rotation_by_its_record_keeps_its_axis_unread() {
    let faces = [direct_edits::face(
        [4, 4],
        9,
        1,
        direct_edits::Document::Reference,
    )];
    let object = direct_edits::move_list(2, None, 1, 1, &faces);
    let (step, _, losses) = face_move(&object, "15°", &[SldprtLossCode::DesignOperandUnread]);
    assert!(matches!(
        step,
        TransformStep::Rotate {
            angle: Some(Dimension::Parameter(_)),
            ..
        }
    ));
    assert_eq!(losses, [SldprtLossCode::DesignOperandUnread]);
}

#[test]
fn a_face_deletion_extends_the_neighbours_by_the_form_of_its_record() {
    let faces = [direct_edits::face(
        [4, 4],
        9,
        1,
        direct_edits::Document::Reference,
    )];
    let known = direct_edits::delete_list(1, &faces);
    let mut other = known.clone();
    let tail = other.len() - 8 - crate::layout::delete_face_list_tail::LEN;
    other[tail + 12] = 2;
    for (object, extends) in [(known, true), (other, false)] {
        dressed(
            ("Feature", "moDelFace_c"),
            &[],
            |_| vec![direct_edits::lane("Edge1", 9, &object)],
            |feature, _, typed| {
                let Operation::DeleteFaces(delete) = &feature.definition.operation else {
                    panic!("expected face deletion")
                };
                assert_eq!(delete.heal, extends.then_some(Heal::Extend));
                let assumed = noted(&typed.operations, SldprtLossCode::DesignFaceHealAssumed);
                assert_eq!(assumed.is_some(), extends);
                assert_eq!(
                    unread(feature, typed).contains("how a face deletion closes the gap"),
                    !extends
                );
            },
        );
    }
}
