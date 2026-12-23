// SPDX-License-Identifier: Apache-2.0
//! Extrusion, mirror, sweep, and blend steps from the bytes of a part to its design.

use cadmpeg_ir::design::construction::{InputReference, PlaneValue};
use cadmpeg_ir::design::container::Container;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::PatternSeeds;
use cadmpeg_ir::design::ops::shared::{Limit, PatternLayout, Span};
use cadmpeg_ir::design::ops::sketch::{Sketch, SketchPlane};
use cadmpeg_ir::design::ops::swept::{SectionForm, SweepSection};
use cadmpeg_ir::design::options::Boolean;
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::selection::{MemberOrder, PickTarget, Picks};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::EditableDecodeResult;

use super::{assert_valid, decode};
use crate::loss::CreoLossCode;
use crate::test_support::{allfeatur_row, build_prt, test_design as design};

const TOLERANCE: f64 = 1e-9;

fn targets<O: MemberOrder + std::fmt::Debug>(picks: &Picks<O>) -> Vec<&PickTarget> {
    match picks {
        Picks::Named(picks) => picks.as_slice().iter().map(|pick| &pick.target).collect(),
        picks => panic!("named picks: {picks:?}"),
    }
}

fn assert_near(stated: [f64; 3], expected: [f64; 3]) {
    assert!(
        stated
            .iter()
            .zip(expected)
            .all(|(stated, expected)| (stated - expected).abs() <= TOLERANCE),
        "{stated:?} is not {expected:?}"
    );
}

/// The sketches that the feature owns, in stored order.
fn owned_sketches(ir: &CadIr, id: u32) -> Vec<&Sketch> {
    let owner = format!("creo:model:feature#{id}");
    ir.design
        .sketches
        .iter()
        .filter(|sketch| sketch.owner.as_str() == owner)
        .collect()
}

/// The section entity numbers of `sketch` in ascending order.
fn section_entities(ir: &CadIr, sketch: &Sketch) -> Vec<u32> {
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

/// A positional coordinate: `18` is zero, and `2f` and `48` head the two bytes
/// that follow the sign and exponent byte of a positive and a negative double.
fn coordinate(value: f64) -> Vec<u8> {
    if value == 0.0 {
        return vec![0x18];
    }
    let bytes = value.abs().to_be_bytes();
    assert_eq!((bytes[0], &bytes[3..]), (0x40, [0; 5].as_slice()));
    let head = if value > 0.0 { 0x2f } else { 0x48 };
    vec![head, bytes[1], bytes[2]]
}

/// A plane face of `feature` at the station `y`, with its stored envelope and
/// local system.
fn face(id: u8, feature: u8, y: f64) -> Vec<u8> {
    let mut row = vec![id, 0x22, feature, 1, 0, 0, 0x18, 0xe4];
    row.extend(
        [4.0, 3.0, -2.0, y, -3.0, 2.0, y, 6.0]
            .map(coordinate)
            .concat(),
    );
    // The local system: x, the normal y, and the origin.
    row.extend_from_slice(b"\xe3\x0f\x18\xe6\x0f\x18\x10\x18\x18");
    row.extend(coordinate(y));
    row.extend_from_slice(b"\x18\xe3");
    row
}

/// A part whose feature 7 is a `protextrude` between the cap faces 11 at
/// `y = 3` and 12 at `y = 8`. Its generated table lists the class `start` for
/// face 11.
fn extruded_part(start: u8) -> Vec<u8> {
    let mut visible = b"srf_array\0\xf8\x02".to_vec();
    visible.extend(face(11, 7, 3.0));
    visible.extend(face(12, 7, 8.0));
    // Classes 204 and 203 are the caps; class 200 is a side from entity 4.
    let mut table = b"\x01\xf8\x03\xf7\x1d\xfb\xe3\x0b\x80".to_vec();
    table.push(start);
    table.extend_from_slice(b"\xe3\x0c\x80\xcb\xe3\x0d\x80\xc8\x04\x00\xe3");
    build_prt(
        "c",
        &[
            ("VisibGeom", visible),
            ("AllFeatur", allfeatur_row(7, [0xeb, 0x04], 917, &table)),
            (
                "MdlStatus",
                b"Protrusion id 7\0\
                    \xf7\x01\x07\x83\x95\xf6\x01Extrude 1\0\xf6\x00protextrude\0"
                    .to_vec(),
            ),
        ],
    )
}

fn extrusion_span(data: Vec<u8>) -> Option<Span<Length>> {
    let result = decode(data);
    let step = &design::feature(result.ir(), 7).definition.operation;
    let FeatureOperation::Extrude(extrude) = step else {
        panic!("an extrusion: {step:#?}");
    };
    extrude.span.clone()
}

#[test]
fn an_extrusion_between_two_cap_faces_states_their_distance() {
    let depth = Length::new(5.0).expect("depth");
    assert_eq!(
        extrusion_span(extruded_part(0xcc)),
        Some(Span::Between {
            start: Box::new(Limit::AtOrigin),
            end: Box::new(Limit::Amount(Dimension::Literal(depth))),
        })
    );
    // Without a start cap in the table, no two faces state the depth.
    assert_eq!(extrusion_span(extruded_part(0xcb)), None);
}

/// A part whose feature 9 copies feature 7 about datum plane 4, the plane
/// `y = 0`. The face of feature 7 lies at `y = 3` and that of feature 9 at
/// `y = copy`.
///
/// The record of feature 9 names the group with the header `group`. The section
/// after it has a label that names feature 7.
fn mirrored_part(icon: &[u8], copy: f64, group: u8) -> Vec<u8> {
    let mut visible = b"srf_array\0\xf8\x02".to_vec();
    visible.extend(face(11, 7, 3.0));
    visible.extend(face(12, 9, copy));

    let mut datum = b"srf_array\0\xf8\x01".to_vec();
    datum.extend([4, 0x22, 4, 1, 1, 0]);
    datum.extend([0x0f; 4]);
    for value in [2.0_f64, 0.0, 3.0, -2.0, 0.0, -3.0] {
        if value == 0.0 {
            datum.push(0x0f);
        } else {
            let mut bytes = value.to_be_bytes();
            bytes[0] = if value < 0.0 { 0x2d } else { 0x46 };
            datum.extend(bytes);
        }
    }

    // The operands of the copy: plane 4 (type 98) and feature 7 (type 909).
    let mut definition = b"feat_defs_917\0template\0\
        \xe3\x09\xf6\x02\xe3\xe0\x01id\0\x00\xe0\x01type\0\x49\xe0\x01head_feat_id\0"
        .to_vec();
    definition.push(group);
    definition.extend_from_slice(
        b"\xe0\x00more_info\0\xe1\xf1\
        \xe3\x62\x18\xf6\xf6\x04\xf6\xe3\x83\x8d\x18\xf6\xf6\x07\xf6\
        \xe0\x01feat_id\0\x07\xe0\x00ref_model_info\0\xe1",
    );

    let mut status = b"Datum Plane id 4\0Protrusion id 7\0\
        \xf7\x2d\x08\x84\x50\xf6\x07Mirror 1\0\xf6\x01"
        .to_vec();
    status.extend_from_slice(icon);
    status.extend_from_slice(
        b"\0\xf1\xf7\x4f\xe3\x09\x83\x95\xf6\x08Copy\0\x08\x00protextrude\0\xf3",
    );
    build_prt(
        "c",
        &[
            ("VisibGeom", visible),
            ("ActDatums", datum),
            ("AllFeatur", allfeatur_row(9, [0xeb, 0x04], 917, &[1])),
            ("FeatDefs", definition),
            ("MdlStatus", status),
        ],
    )
}

#[test]
fn a_mirrored_copy_states_its_source_and_its_plane() {
    let result = decode(mirrored_part(b"mirrorgeom", -3.0, 8));
    let ir = result.ir();
    let FeatureOperation::Pattern(pattern) = &design::feature(ir, 9).definition.operation else {
        panic!("a pattern: {:#?}", design::feature(ir, 9));
    };
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("a seed feature: {:#?}", pattern.seeds);
    };
    let source = design::feature(ir, 7).id.clone();
    assert_eq!(
        targets(&features.picks),
        [&PickTarget::FeatureResult(source)]
    );
    let PatternLayout::Mirror(mirror) = &pattern.layout else {
        panic!("a mirror: {:#?}", pattern.layout);
    };
    let PlaneValue { origin, normal, .. } = mirror.plane.resolved.as_ref().expect("mirror plane");
    let origin = *origin.as_raw();
    assert_near([origin.x, origin.y, origin.z], [0.0; 3]);
    let normal = Vector3::from(*normal);
    assert_near([normal.x, normal.y.abs(), normal.z], [0.0, 1.0, 0.0]);
    let [input] = mirror.plane.inputs.as_slice() else {
        panic!("one plane input: {:#?}", mirror.plane.inputs);
    };
    let Some(InputReference::Picks(plane)) = &input.reference else {
        panic!("a picked plane: {input:#?}");
    };
    let datum = design::feature(ir, 4).id.clone();
    assert_eq!(targets(&plane.picks), [&PickTarget::FeatureResult(datum)]);

    // The copy follows the plane and the source.
    let listed = ir
        .design
        .containers
        .iter()
        .find_map(|container| match container {
            Container::Ordered { members, .. } => Some(members),
            _ => None,
        })
        .expect("timeline");
    let place = |id| {
        let feature = Member::Feature(design::feature(ir, id).id.clone());
        listed
            .iter()
            .position(|member| *member == feature)
            .expect("listed step")
    };
    assert!(place(4) < place(9) && place(7) < place(9), "{listed:?}");
    assert_valid(&result);
}

#[test]
fn a_copy_of_a_pattern_or_beside_its_reflection_is_no_mirror() {
    for (icon, copy, group) in [
        (b"pattern".as_slice(), -3.0, 8),
        (b"mirrorgeom".as_slice(), 6.0, 8),
        (b"mirrorgeom".as_slice(), -4.0, 8),
        // The record of the copy names another group.
        (b"mirrorgeom".as_slice(), -3.0, 10),
    ] {
        let result = decode(mirrored_part(icon, copy, group));
        let operation = &design::feature(result.ir(), 9).definition.operation;
        assert!(
            !matches!(operation, FeatureOperation::Pattern(_)),
            "{operation:#?}"
        );
    }
}

/// One `segtab` line row from point `start` to point `end`, with no `verhor`.
fn line([start, end, external_id]: [u8; 3]) -> [u8; 13] {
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

/// A part whose feature 42 is a blend (form 8) of `sections` triangles. The
/// first stores its frame. The others lie on plane 119, at `z = 20`, and refer
/// to the datum planes 2 and 4 as the first does.
fn blended_part(sections: usize) -> Vec<u8> {
    let datum = |id: u8, axis: usize| {
        let mut slots: [&[u8]; 6] = [b"\x46\x08\0\0\0\0\0\0"; 6];
        for slot in slots.iter_mut().skip(3) {
            *slot = b"\x2d\x08\0\0\0\0\0\0";
        }
        for offset in [axis, axis + 3] {
            slots[offset] = b"\x18";
        }
        let mut plane = b"\xe0\x01geom_id\0".to_vec();
        plane.push(id);
        plane.extend_from_slice(b"\xe0\x01feat_id\0");
        plane.push(id - 1);
        plane.extend_from_slice(b"outline\0\xf9\x02\x03");
        plane.extend(slots.concat());
        plane
    };
    let identity = b"\x0f\x18\xe4\x18\x0f\x18\x18\x18\x0f";
    let mut plane = b"srf_array\0\xf8\x01\x77\x22\x03\x01\xf6\x00\x18\xe3".to_vec();
    plane.extend_from_slice(identity);
    plane.extend_from_slice(b"\x18\x18\x2f\x34\x00\xe1\xe3");
    // A positional segment table whose first row fills the prototype frame.
    let mut segments = b"\xe3S2D0001\0\xf8\x03\xf7\x4d\xfb\xe2\xf7\x4e".to_vec();
    segments.extend(line([1, 2, 5]));
    segments.extend_from_slice(b"\xf1\xf7\x58\xe3\xe2\x00\xf6\xf2\xf7\x4d\xe2");
    segments.extend(line([2, 3, 6]));
    segments.extend_from_slice(b"\xe3\xe2\x00\xf6\xe2");
    segments.extend(line([3, 1, 7]));
    segments.extend_from_slice(b"\xe3\xe2\x00\xf6");
    let placement = |name: &[u8], sketch_plane: u8| {
        let mut record = vec![7];
        record.extend_from_slice(name);
        record.extend_from_slice(&[0, 0, 0xf6, 0xe1, 0xf6, sketch_plane, 0]);
        record.extend_from_slice(b"\xf8\x02\xf7\x80\x91\xfb\xe2\xf7\x80\x92");
        record.extend_from_slice(&[2, 5, 0xf6, 0, 0xf6, 0, 0xf2, 0xf7, 0x80, 0x91, 0xe2]);
        record.extend_from_slice(&[4, 5, 0xf6, 1, 0xf6, 0, 0xe3]);
        record
    };
    let instance = b"\xe0\x01feat_id\0\x2a\xe0\x00ref_model_info\0";
    let mut definitions = b"feat_defs_917\0template\0".to_vec();
    for section in 0..sections {
        definitions.extend_from_slice(instance);
        definitions.extend_from_slice(&segments);
        if section == 0 {
            definitions.extend(placement(b"NONAME", 6));
            definitions.extend_from_slice(b"\xf7\x80\x93");
            definitions.extend_from_slice(identity);
            definitions.extend_from_slice(b"\x18\x18\x18\xe1\xe3\xe1\xe3");
        } else {
            definitions.extend(placement(b"S2D0004", 0x77));
        }
    }
    build_prt(
        "c",
        &[
            ("ActDatums", datum(2, 0)),
            ("ActDatums", datum(4, 1)),
            ("ActDatums", datum(6, 2)),
            ("NovisGeom", plane),
            (
                "AllFeatur",
                vec![42, 0xeb, 0x04, 0xe3, 0xf6, 0x83, 0x95, 0xe1, 8],
            ),
            ("FeatDefs", definitions),
            ("MdlStatus", b"Protrusion id 42\0".to_vec()),
        ],
    )
}

#[test]
fn a_blend_states_its_two_placed_sections() {
    let result = decode(blended_part(2));
    let ir = result.ir();
    let FeatureOperation::Loft(loft) = &design::feature(ir, 42).definition.operation else {
        panic!("a loft: {:#?}", design::feature(ir, 42));
    };
    let sketches = owned_sketches(ir, 42);
    assert_eq!(sketches.len(), 2);
    assert_eq!(loft.sections.len(), 2);
    for ((section, sketch), height) in loft.sections.iter().zip(sketches).zip([0.0, 20.0]) {
        let SectionForm::Profile(profile) = &section.form else {
            panic!("a profile: {:#?}", section.form);
        };
        assert_eq!(
            targets(&profile.picks),
            [&PickTarget::Sketch(sketch.id.clone())]
        );
        assert_eq!(section_entities(ir, sketch), [5, 6, 7]);
        let SketchPlane::Placed(plane) = &sketch.plane else {
            panic!("a sketch plane: {:#?}", sketch.plane);
        };
        let frame = plane.resolved.as_ref().expect("section frame");
        let origin = *frame.origin.as_raw();
        assert_near([origin.x, origin.y, origin.z], [0.0, 0.0, height]);
        let normal = Vector3::from(frame.z_axis);
        assert_near([normal.x, normal.y, normal.z.abs()], [0.0, 0.0, 1.0]);
    }
    assert_eq!(loft.output.boolean, Some(Boolean::NewBody));
    assert_valid(&result);
}

#[test]
fn a_blend_of_one_or_three_sections_stays_native() {
    for sections in [1, 3] {
        let result = decode(blended_part(sections));
        let feature = design::feature(result.ir(), 42);
        assert_eq!(design::native_kind(feature), "creo:917", "{sections}");
    }
}
