// SPDX-License-Identifier: Apache-2.0
//! A blend step from the bytes of a part to its design.

use super::{assert_valid, decode};
use crate::loss::CreoLossCode;
use crate::test_support::blend::{blend_part, BlendPart, BOTH_CAPS, START_CAP};
use crate::test_support::test_design as design;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sketch::{Sketch, SketchPlane};
use cadmpeg_ir::design::ops::swept::{Loft, SectionForm};
use cadmpeg_ir::design::options::{BodyForm, Boolean};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::EditableDecodeResult;

const TOLERANCE: f64 = 1e-9;

fn charged(result: &EditableDecodeResult, code: CreoLossCode) -> bool {
    let kind = code.kind();
    result.report().losses.iter().any(|loss| loss.code == kind)
}

fn loft(ir: &CadIr) -> &Loft {
    match &design::feature(ir, 42).definition.operation {
        FeatureOperation::Loft(loft) => loft,
        operation => panic!("a loft: {operation:#?}"),
    }
}

/// The sketches that the sections of the loft pick, in section order.
fn section_sketches<'a>(ir: &'a CadIr, loft: &Loft) -> Vec<&'a Sketch> {
    loft.sections
        .iter()
        .map(|section| {
            let SectionForm::Profile(profile) = &section.form else {
                panic!("a profile: {:#?}", section.form);
            };
            let Picks::Named(picks) = &profile.picks else {
                panic!("a named pick: {:#?}", profile.picks);
            };
            let [pick] = picks.as_slice() else {
                panic!("one pick: {picks:#?}");
            };
            let PickTarget::Sketch(id) = &pick.target else {
                panic!("a sketch: {:#?}", pick.target);
            };
            ir.design
                .sketches
                .iter()
                .find(|sketch| sketch.id == *id)
                .expect("section sketch")
        })
        .collect()
}

/// The origin and the direction of the z axis of the sketch frame, without its
/// sign, when the sketch is placed.
fn origin_and_axis(sketch: &Sketch) -> Option<[[f64; 3]; 2]> {
    let SketchPlane::Placed(plane) = &sketch.plane else {
        panic!("a sketch plane: {:#?}", sketch.plane);
    };
    plane.resolved.as_ref().map(|frame| {
        let origin = *frame.origin.as_raw();
        let normal = Vector3::from(frame.z_axis);
        [
            [origin.x, origin.y, origin.z],
            [normal.x, normal.y, normal.z.abs()],
        ]
    })
}

#[test]
fn a_blend_states_its_two_placed_sections() {
    let result = decode(blend_part(&BlendPart::default()));
    let ir = result.ir();
    let loft = loft(ir);
    let sketches = section_sketches(ir, loft);
    assert_eq!(sketches.len(), 2);
    assert_ne!(sketches[0].id, sketches[1].id);
    for (sketch, height) in sketches.into_iter().zip([0.0, 20.0]) {
        assert_eq!(sketch.owner.as_str(), "creo:model:feature#42");
        let stated = origin_and_axis(sketch).expect("section frame");
        for (value, expected) in stated
            .into_iter()
            .flatten()
            .zip([0.0, 0.0, height, 0.0, 0.0, 1.0])
        {
            assert!((value - expected).abs() <= TOLERANCE, "{stated:?}");
        }
    }
    assert_eq!(loft.output.boolean, Some(Boolean::NewBody));
    assert!(charged(
        &result,
        CreoLossCode::FeatureBlendSectionAxesInferred
    ));
    assert!(charged(
        &result,
        CreoLossCode::FeatureBlendSectionOrderAssumed
    ));
    assert!(charged(&result, CreoLossCode::FeatureSweepIncomplete));
    assert_valid(&result);
}

#[test]
fn a_blend_section_with_other_reference_flips_stays_unplaced() {
    let result = decode(blend_part(&BlendPart {
        later_flip: 1,
        ..BlendPart::default()
    }));
    let sketches = section_sketches(result.ir(), loft(result.ir()));
    let placed = sketches
        .into_iter()
        .map(|sketch| origin_and_axis(sketch).is_some())
        .collect::<Vec<_>>();
    assert_eq!(placed, [true, false]);
    assert!(!charged(
        &result,
        CreoLossCode::FeatureBlendSectionAxesInferred
    ));
    assert_valid(&result);
}

#[test]
fn a_blend_is_a_solid_only_with_a_cap_at_both_ends() {
    for (row_tail, solid) in [
        (BOTH_CAPS, true),
        (START_CAP, false),
        (b"".as_slice(), false),
    ] {
        let result = decode(blend_part(&BlendPart {
            row_tail,
            ..BlendPart::default()
        }));
        assert_eq!(
            loft(result.ir()).output.body,
            solid.then_some(BodyForm::Solid)
        );
        assert_eq!(
            charged(&result, CreoLossCode::FeatureSweepSolidInferred),
            solid
        );
    }
}

#[test]
fn a_name_record_confirms_the_blend_form() {
    for (recipe, form_only) in [(None, true), (Some("protblend"), false)] {
        let result = decode(blend_part(&BlendPart {
            recipe,
            ..BlendPart::default()
        }));
        assert_eq!(loft(result.ir()).sections.len(), 2);
        assert_eq!(
            charged(&result, CreoLossCode::FeatureSweepBlendFormOnly),
            form_only
        );
    }
}

#[test]
fn a_blend_that_is_refused_stays_native_and_charges_no_assumption() {
    let part = BlendPart::default;
    for (refused, kind) in [
        (
            BlendPart {
                sections: 1,
                ..part()
            },
            "creo:917",
        ),
        (
            BlendPart {
                sections: 3,
                ..part()
            },
            "creo:917",
        ),
        (
            BlendPart {
                recipe: Some("featvarswp"),
                ..part()
            },
            "creo:917",
        ),
        // No recipe name of a blend cut is known, so a record refuses it.
        (
            BlendPart {
                cut: true,
                recipe: Some("protblend"),
                ..part()
            },
            "creo:916",
        ),
    ] {
        let result = decode(blend_part(&refused));
        assert_eq!(
            design::native_kind(design::feature(result.ir(), 42)),
            kind,
            "{} sections, {:?}",
            refused.sections,
            refused.recipe
        );
        for code in [
            CreoLossCode::FeatureBlendSectionOrderAssumed,
            CreoLossCode::FeatureSweepSolidInferred,
        ] {
            assert!(!charged(&result, code));
        }
    }
}
