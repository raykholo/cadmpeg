// SPDX-License-Identifier: Apache-2.0
//! A lofted construction surface and its place in the predecessor chain
//! (`docs/formats/solidedge.md` §4.2, §12.1).
#![allow(clippy::unwrap_used)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ops::swept::{Loft, SectionForm};
use cadmpeg_ir::design::options::{BodyForm, Boolean, NativeOption};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::topology::Unstated;

use super::decode;
use crate::features::feature_id;
use crate::sketches::sketch_id;
use crate::test_support::{
    cluster_and_map, document, part_body, profile_group, type_table, Member2d, Object,
    ProfileFrame, SKETCH_CLASSES,
};

const FLANGE: u32 = 20;
const SURFACE: u32 = 30;
/// The first profile set: section `k` is the group `SET + 10 * k`.
const SET: u32 = 100;

const PART_FORM: u16 = 1;
const OWNER_FORM: u16 = 3;
const DOUBLE_FORM: u16 = 15;
const CONSTRUCTION_FORM: u16 = 16;

fn object(id: u32, form: u16, body: Vec<u8>) -> Object {
    Object {
        id,
        form,
        flags: 0,
        body,
    }
}

/// A `Double Value Object`.
fn double(id: u32, value: f64) -> Object {
    object(id, DOUBLE_FORM, value.to_le_bytes().to_vec())
}

/// The profile object of section `index`.
fn section(index: u32) -> u32 {
    SET + 10 * index + 1
}

/// A lofted feature of `function` through the first `sections` sections, with
/// `words` at their offsets after the section list. Each offset is that of a
/// feature with no section. The operands end 444 bytes after the name.
fn lofted(function: &str, sections: u32, words: &[(usize, u32)]) -> Vec<u8> {
    let span = 20 * usize::try_from(sections).unwrap();
    let mut body = part_body(function);
    let end = body.len();
    body.resize(end + span + 444, 0);
    let mut put = |after: usize, word: u32| {
        body[end + after..end + after + 4].copy_from_slice(&word.to_le_bytes());
    };
    put(60, 0x8000_0010);
    put(64, sections);
    put(68, 0x8000_0000);
    for index in 0..sections {
        put(72 + 20 * usize::try_from(index).unwrap(), section(index));
    }
    // A list of one vertex map, three slots, an empty list, a list of one value,
    // one slot, an empty list, a list of one value, and five slots.
    for list in [72, 196, 264] {
        put(list + span, 0x8000_0010);
        put(list + span + 4, 1);
        put(list + span + 8, 0x8000_0000);
    }
    for empty in [188, 256] {
        put(empty + span, 0x8000_0010);
    }
    for slot in [104, 132, 160, 228, 296, 324, 352, 380, 408] {
        put(slot + span, 0x10);
        put(slot + span + 4, 0x8000_0000);
    }
    put(440 + span, 1);
    for &(after, word) in words {
        put(after + span, word);
    }
    body
}

/// The body of a surface through `sections` sections that names `part`, with
/// both end kinds from object `kind`.
fn surface(sections: u32, kind: u32, part: u32) -> Vec<u8> {
    lofted(
        "JMLoftedSurfaceAssocFunc",
        sections,
        &[
            (112, kind),
            (140, kind),
            (168, 402),
            (208, 404),
            (236, 403),
            (276, 404),
            (416, part),
        ],
    )
}

/// A part owner that states the last built feature `last` (§4.3).
fn owner(id: u32, last: u32) -> Object {
    let mut body = b"JMTransmigrateAssocFunction\0".to_vec();
    let end = body.len();
    body.resize(end + 72, 0);
    for (after, word) in [(60, 16_u32), (64, 0x8000_0000), (68, last)] {
        body[end + after..end + after + 4].copy_from_slice(&word.to_le_bytes());
    }
    object(id, OWNER_FORM, body)
}

/// A document of `features` with no feature navigator. It holds `sections`
/// open line sections on parallel planes and the values that [`surface`] names.
fn stored(sections: u32, features: Vec<Object>) -> DecodeResult {
    let mut objects: Vec<Object> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    for index in 0..sections {
        let step = f64::from(index);
        let frame = ProfileFrame {
            origin: [0.0, 0.0, 0.010 * step],
            normal: [0.0, 0.0, 1.0],
            x_axis: [1.0, 0.0, 0.0],
        };
        let line = [Member2d::Line([0.0, 0.001 * step, 0.050, 0.001 * step])];
        objects.extend(profile_group(
            SET + 10 * index,
            &frame,
            1,
            SET + 10 * index + 5,
            &line,
        ));
    }
    objects.extend([
        double(400, 44.0),
        double(401, 13.0),
        double(402, 1.5),
        double(403, 2.5),
        double(404, 1.0),
    ]);
    objects.extend(features);
    objects.sort_by_key(|object| object.id);
    let (cluster, map) = cluster_and_map(&objects);
    let mut classes = SKETCH_CLASSES.to_vec();
    classes.extend(["Double Value Object", "Construction object"]);
    decode(document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ]))
}

fn alone(sections: u32, kind: u32) -> DecodeResult {
    let body = surface(sections, kind, 0);
    stored(
        sections,
        vec![object(SURFACE, CONSTRUCTION_FORM, body), owner(7, 0)],
    )
}

/// A lofted flange through two sections and a surface through three that
/// names `part`. Each has its own part owner.
fn after_flange(part: u32) -> DecodeResult {
    stored(
        3,
        vec![
            object(FLANGE, PART_FORM, lofted("JMLoftedFlangeAssocFunc", 2, &[])),
            object(SURFACE, CONSTRUCTION_FORM, surface(3, 400, part)),
            owner(7, 0),
            owner(8, 0),
        ],
    )
}

fn charges(result: &DecodeResult, code: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == code)
}

fn feature(result: &DecodeResult, object: u32) -> &Feature {
    let id = feature_id(object);
    let features = &result.ir().design.features;
    features.iter().find(|feature| feature.id == id).unwrap()
}

fn loft(result: &DecodeResult) -> &Loft {
    match &feature(result, SURFACE).definition.operation {
        FeatureOperation::Loft(loft) => loft,
        other => panic!("expected a loft, found {other:?}"),
    }
}

fn section_targets(loft: &Loft) -> Vec<PickTarget> {
    loft.sections
        .iter()
        .map(|section| {
            let SectionForm::Profile(profile) = &section.form else {
                panic!("expected a profile section");
            };
            let Picks::Named(members) = &profile.picks else {
                panic!("expected a named selection");
            };
            let [pick] = members.as_slice() else {
                panic!("expected one pick");
            };
            pick.target.clone()
        })
        .collect()
}

fn sketches(count: u32) -> Vec<PickTarget> {
    (0..count)
        .map(|index| PickTarget::Sketch(sketch_id(section(index))))
        .collect()
}

fn assert_valid(result: &DecodeResult) {
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(
        !report
            .findings
            .iter()
            .any(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error),
        "{:?}",
        report.findings
    );
}

#[test]
fn a_document_with_one_construction_object_states_a_lofted_sheet() {
    let result = alone(4, 400);
    assert_eq!(result.ir().design.features.len(), 1);
    let loft = loft(&result);
    assert_eq!(section_targets(loft), sketches(4));
    assert!(loft.guides.is_empty());
    assert_eq!(loft.output.body, Some(BodyForm::Sheet));
    assert_eq!(loft.output.boolean, Some(Boolean::NewBody));
    assert_eq!(loft.shape.closed, Some(Dimension::Literal(false)));
    let values: Vec<(&str, f64)> = loft
        .native_options
        .iter()
        .map(|(key, option)| {
            let NativeOption::Real(Dimension::Literal(value)) = option else {
                panic!("expected a real value");
            };
            (key.as_str(), value.get())
        })
        .collect();
    assert_eq!(
        values,
        [
            ("solidedge:loft_first_end_value", 1.5),
            ("solidedge:loft_last_end_value", 2.5),
        ]
    );
    assert_eq!(feature(&result, SURFACE).unstated, None);
    assert!(charges(&result, "feature.construction-loft-assumed"));
    assert!(charges(&result, "feature.chain-assumed"));
    assert!(!charges(&result, "feature.construction-loft-unread"));
    assert!(!charges(&result, "feature.navigator-absent"));
    assert!(!charges(&result, "feature.rollback-unread"));
    assert_valid(&result);
}

#[test]
fn a_surface_that_names_the_last_feature_follows_it_and_shares_its_sketches() {
    let result = after_flange(FLANGE);
    let ids: Vec<_> = result
        .ir()
        .design
        .features
        .iter()
        .map(|feature| feature.id.clone())
        .collect();
    assert_eq!(ids, [feature_id(FLANGE), feature_id(SURFACE)]);
    assert_eq!(section_targets(loft(&result)), sketches(3));
    let owners: Vec<_> = result
        .ir()
        .design
        .sketches
        .iter()
        .map(|sketch| sketch.owner.clone())
        .collect();
    assert_eq!(
        owners,
        [feature_id(FLANGE), feature_id(FLANGE), feature_id(SURFACE)]
    );
    assert!(!charges(&result, "sketch.unread"));
    assert!(!charges(&result, "feature.rollback-unread"));
    assert_valid(&result);
}

#[test]
fn a_surface_that_names_another_object_has_no_place_in_the_chain() {
    for part in [0, 1] {
        let result = after_flange(part);
        let features = &result.ir().design.features;
        assert_eq!(features.len(), 1);
        assert_eq!(features[0].id, feature_id(FLANGE));
        assert!(charges(&result, "feature.chain-assumed"));
        assert!(!charges(&result, "feature.construction-loft-assumed"));
    }
}

#[test]
fn an_unknown_end_kind_leaves_the_closed_option_unstated() {
    let result = alone(2, 401);
    assert_eq!(loft(&result).shape.closed, None);
    assert_eq!(feature(&result, SURFACE).unstated, Some(Unstated::Members));
    assert!(charges(&result, "feature.construction-loft-unread"));
}

#[test]
fn a_surface_with_one_section_stays_unresolved() {
    let result = alone(1, 400);
    let surface = feature(&result, SURFACE);
    assert!(matches!(
        surface.definition.operation,
        FeatureOperation::Unresolved { .. }
    ));
    assert_eq!(surface.unstated, Some(Unstated::Members));
    assert!(charges(&result, "feature.construction-loft-unread"));
    assert!(!charges(&result, "feature.construction-loft-assumed"));
}
