// SPDX-License-Identifier: Apache-2.0
//! An extrusion and a mirror step from the bytes of a part to its design.

use super::{assert_valid, decode};
use crate::test_support::{allfeatur_row, build_prt, test_design as design};
use cadmpeg_ir::design::construction::{InputReference, PlaneValue};
use cadmpeg_ir::design::container::Container;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::PatternSeeds;
use cadmpeg_ir::design::ops::shared::{Limit, PatternLayout, Span};
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::selection::{MemberOrder, PickTarget, Picks};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::Length;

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
