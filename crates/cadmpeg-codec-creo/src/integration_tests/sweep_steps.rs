// SPDX-License-Identifier: Apache-2.0
//! A sweep step from the bytes of a part to its design.

use super::{assert_valid, decode};
use crate::loss::CreoLossCode;
use crate::test_support::{allfeatur_row, build_prt, test_design as design};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sketch::Sketch;
use cadmpeg_ir::design::ops::swept::SweepSection;
use cadmpeg_ir::design::options::Boolean;
use cadmpeg_ir::design::selection::{MemberOrder, PickTarget, Picks};
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::EditableDecodeResult;

pub(super) fn targets<O: MemberOrder + std::fmt::Debug>(picks: &Picks<O>) -> Vec<&PickTarget> {
    match picks {
        Picks::Named(picks) => picks.as_slice().iter().map(|pick| &pick.target).collect(),
        picks => panic!("named picks: {picks:?}"),
    }
}

/// The sketches that the feature owns, in stored order.
pub(super) fn owned_sketches(ir: &CadIr, id: u32) -> Vec<&Sketch> {
    let owner = format!("creo:model:feature#{id}");
    ir.design
        .sketches
        .iter()
        .filter(|sketch| sketch.owner.as_str() == owner)
        .collect()
}

/// The section entity numbers of `sketch` in ascending order.
pub(super) fn section_entities(ir: &CadIr, sketch: &Sketch) -> Vec<u32> {
    let mut numbers = ir
        .design
        .sketch_entities
        .iter()
        .filter(|entity| entity.sketch == sketch.id)
        .filter_map(|entity| {
            let id = entity.id.as_str();
            id.starts_with("creo:featdefs:sketch_entity#")
                .then(|| id.rsplit(':').next()?.parse().ok())
                .flatten()
        })
        .collect::<Vec<_>>();
    numbers.sort_unstable();
    numbers
}

fn reports(result: &EditableDecodeResult, code: CreoLossCode) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == code.kind())
}

/// One `segtab` line row from point `start` to point `end`, with no `verhor`.
pub(super) fn line([start, end, external_id]: [u8; 3]) -> [u8; 13] {
    [
        2,
        0,
        0,
        0,
        start,
        end,
        0xf6,
        0,
        0xf6,
        0xf6,
        0xf6,
        external_id,
        0xe2,
    ]
}

/// The body of a labelled section with solved points, numbered from 1, and
/// lines between them.
fn solved_section(name: &[u8], points: &[[f64; 2]], lines: &[[u8; 3]]) -> Vec<u8> {
    let count = |count: usize| u8::try_from(count).expect("fixture count fits u8");
    let mut section = b"var_arr\0\xf8".to_vec();
    section.push(count(2 * points.len()));
    section.extend_from_slice(b"\xf7\x01\xfb\xe2\xf1\xf7\x01\xe2");
    let mut variable = 1;
    for (point, values) in (1..).zip(points) {
        for (axis, value) in (1..).zip(values) {
            section.extend([axis, point]);
            let mut bytes = value.to_be_bytes();
            assert_eq!(bytes[0], 0x40);
            bytes[0] = 0x2d;
            section.extend(bytes);
            section.extend([0x0f, 1, 0, variable, 0xe2]);
            variable += 1;
        }
    }
    section.extend_from_slice(b"segtab_ptr\0\xf8");
    section.push(count(lines.len()));
    section.extend_from_slice(b"\xf7\x01\xfb\xe2schema\xf2\xf7\x01\xe2");
    for row in lines {
        section.extend(line(*row));
        section.push(0xe3);
    }
    section.extend_from_slice(b"gsec_ptr\0\xe0\x0aname\0");
    section.extend_from_slice(name);
    section.push(0);
    section
}

/// A part whose feature 7 sweeps its triangle along the lines 5, 6 and 9 of
/// sketch feature 67. `terminator` ends the source of the table entry of the
/// curve that line 9 draws.
fn swept_part(terminator: u8) -> Vec<u8> {
    // The reference list of feature 7 names the curves 72, 71 and 73.
    let references = b"\xe3\x07\xf6\xf8\x01\xf7\x20\xfb\xe3\xf7\x21\
        \x05\x03\x43PATH\0\x05\x05\x00\xf8\x03\x48\x47\x49\xe3";
    // Section entities 5, 6 and 9 draw the curves 71, 72 and 73.
    let mut curves = b"\xf8\x03\xf7\x51\xfb\xe3\
        \x47\x82\x15\x05\xf6\xe3\x48\x82\x15\x06\xf6\xe3\x49\x82\x15\x09"
        .to_vec();
    curves.extend([terminator, 0xe3]);
    let mut rows = allfeatur_row(67, [0xeb, 0x04], 949, &curves);
    rows.extend(allfeatur_row(7, [0xeb, 0x04], 917, &[4]));

    let mut definitions = b"feat_defs_40\0".to_vec();
    definitions.extend(solved_section(
        b"PATH",
        &[[3.0, 4.0], [3.0, 9.0], [8.0, 9.0], [8.0, 12.0]],
        &[[1, 2, 5], [2, 3, 6], [3, 4, 9]],
    ));
    definitions.extend_from_slice(b"feat_defs_41\0\xe0\x01feat_id\0\x07\xe0\x00ref_model_info\0");
    definitions.extend(solved_section(
        b"SECT",
        &[[2.0, 2.0], [6.0, 2.0], [2.0, 5.0]],
        &[[1, 2, 5], [2, 3, 6], [3, 1, 8]],
    ));
    build_prt(
        "c",
        &[
            ("MdlRefInfo", references.to_vec()),
            ("AllFeatur", rows),
            ("FeatDefs", definitions),
            (
                "MdlStatus",
                b"Sketch id 67\0Protrusion id 7\0\
                    \xf7\x01\x07\x83\x95\xf6\x01Sweep 1\0\xf6\x00featvarswp\0"
                    .to_vec(),
            ),
        ],
    )
}

#[test]
fn a_sweep_states_its_section_and_the_run_of_its_path() {
    let result = decode(swept_part(0xf6));
    let ir = result.ir();
    let FeatureOperation::Sweep(sweep) = &design::feature(ir, 7).definition.operation else {
        panic!("a sweep: {:#?}", design::feature(ir, 7));
    };
    let [section] = owned_sketches(ir, 7)[..] else {
        panic!("one section: {:#?}", ir.design.sketches);
    };
    assert_eq!(section_entities(ir, section), [5, 6, 8]);
    let SweepSection::Profile(profile) = &sweep.section else {
        panic!("a profile: {:#?}", sweep.section);
    };
    assert_eq!(
        targets(&profile.picks),
        [&PickTarget::Sketch(section.id.clone())]
    );

    let [path] = owned_sketches(ir, 67)[..] else {
        panic!("one path sketch: {:#?}", ir.design.sketches);
    };
    let run = targets(&sweep.path.picks)
        .into_iter()
        .map(|target| match target {
            PickTarget::SketchEntity(curve) => {
                let entity = ir
                    .design
                    .sketch_entities
                    .iter()
                    .find(|entity| entity.id == *curve)
                    .expect("path curve");
                assert_eq!(entity.sketch, path.id);
                curve.as_str().rsplit(':').next().expect("entity number")
            }
            target => panic!("a path curve: {target:?}"),
        })
        .collect::<Vec<_>>();
    assert_eq!(run, ["5", "6", "9"]);
    assert_eq!(sweep.output.boolean, Some(Boolean::NewBody));
    assert!(reports(&result, CreoLossCode::FeatureSweepPathInferred));
    assert_valid(&result);
}

#[test]
fn a_sweep_whose_path_curve_names_no_section_entity_keeps_its_section() {
    let result = decode(swept_part(0x01));
    let feature = design::feature(result.ir(), 7);
    let FeatureOperation::Sweep(sweep) = &feature.definition.operation else {
        panic!("a sweep: {feature:#?}");
    };
    assert_eq!(sweep.path.picks, Picks::Unread);
    let SweepSection::Profile(profile) = &sweep.section else {
        panic!("a profile: {:#?}", sweep.section);
    };
    assert!(matches!(
        targets(&profile.picks)[..],
        [PickTarget::Sketch(_)]
    ));
    assert!(!reports(&result, CreoLossCode::FeatureSweepPathInferred));
}
