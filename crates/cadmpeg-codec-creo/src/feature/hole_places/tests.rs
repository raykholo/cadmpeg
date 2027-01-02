// SPDX-License-Identifier: Apache-2.0
use super::{hole_places, HoleStart};

const FRAME: [f64; 12] = [1., 0., 0., 0., 1., 0., 0., 0., 1., 10., 20., 30.];

fn integer(bytes: &mut Vec<u8>, value: u16) {
    if value < 128 {
        bytes.push(u8::try_from(value).expect("one-byte integer"));
    } else {
        let [high, low] = value.to_be_bytes();
        bytes.extend([high | 0x80, low]);
    }
}

fn entry(key: u16, frame: [f64; 12], rows: &[(u16, f64)], count: u8) -> Vec<u8> {
    let mut bytes = Vec::new();
    integer(&mut bytes, key);
    bytes.extend([0xf6, 2, 0xe1, 0xe3]);
    for scalar in frame {
        bytes.push(0xed);
        bytes.extend(scalar.to_be_bytes());
    }
    bytes.extend([0xf6, 0, 0xf8, count, 0xf7, 4, 0xfb, 0xe3, 0xf7, 5]);
    for (ordinal, (kind, value)) in rows.iter().enumerate() {
        if ordinal > 0 {
            bytes.push(0xe3);
        }
        integer(&mut bytes, *kind);
        bytes.push(0xed);
        bytes.extend(value.to_be_bytes());
        bytes.extend([0xf6, 0xf6, 0xf6, 0xf6, 0, 0, 0, 0xe6]);
        bytes.extend([0xf8, 1, 0xf7, 6, 0xfb, 0xe3, 0xf7, 7, 0x5d, 0xe1]);
    }
    bytes.extend([0xf2, 0xf7, 8, 0xf8, 1, 0xf7, 8, 0xfb, 0xe3]);
    bytes
}

fn feat_defs(entries: &[Vec<u8>], count: u8) -> Vec<u8> {
    let mut bytes = b"#FeatDefs\n\xe0\x00feat_defs_911\0\xf2".to_vec();
    bytes.extend([0xf8, count, 0xf7, 2, 0xfb, 0xe3, 0xf7, 3]);
    for (ordinal, entry) in entries.iter().enumerate() {
        if ordinal > 0 {
            bytes.push(0xe3);
        }
        bytes.extend(entry);
    }
    bytes.extend(b"\xe0\x00feat_defs_912\0");
    bytes
}

fn one(frame: [f64; 12], rows: &[(u16, f64)]) -> Vec<u8> {
    feat_defs(
        &[entry(333, frame, rows, u8::try_from(rows.len()).unwrap())],
        1,
    )
}

fn place(bytes: &[u8]) -> ([f64; 3], [f64; 3]) {
    let places = hole_places(bytes);
    let [place] = places.as_slice() else {
        panic!("one readable entry required");
    };
    assert_eq!(place.feature_id, 333);
    (
        place.position.get().into(),
        cadmpeg_ir::math::Vector3::from(place.direction).into(),
    )
}

#[test]
fn feat_defs_plain_hole_starts_at_the_origin_along_positive_z() {
    assert_eq!(
        place(&one(FRAME, &[(5104, 4.)])),
        ([10., 20., 30.], [0., 0., 1.])
    );
    assert!(hole_places(&one(FRAME, &[(5104, 4.), (5528, 118.)])).is_empty());
    let mut bytes = one(FRAME, &[(5104, 4.)]);
    let scalar = bytes.iter().position(|byte| *byte == 0xed).unwrap();
    *bytes.get_mut(scalar).unwrap() = 0xe1;
    assert!(hole_places(&bytes).is_empty());
}

#[test]
fn feat_defs_profile_with_point_moves_from_wall_to_axis_then_to_start() {
    assert_eq!(
        place(&one(FRAME, &[(5104, 4.), (5528, 118.), (5538, 7.)])),
        ([8., 27., 30.], [0., -1., 0.])
    );
    assert!(hole_places(&one(FRAME, &[(5104, 0.), (5528, 118.), (5538, 7.)])).is_empty());
    assert!(hole_places(&one(FRAME, &[(5528, 118.), (5538, 7.)])).is_empty());
}

#[test]
fn feat_defs_profile_without_point_already_has_an_origin_on_axis() {
    assert_eq!(
        place(&one(FRAME, &[(5104, 0.), (5538, 7.)])),
        ([10., 27., 30.], [0., -1., 0.])
    );
    assert!(hole_places(&one(FRAME, &[(5538, 0.)])).is_empty());
    assert!(hole_places(&one(FRAME, &[(5538, -7.)])).is_empty());
}

#[test]
fn feat_defs_frame_axes_are_columns_not_rows() {
    let rotated = [0., 0., 1., 1., 0., 0., 0., 1., 0., 10., 20., 30.];
    assert_eq!(
        place(&one(rotated, &[(5104, 4.), (5528, 118.), (5538, 7.)])),
        ([10., 18., 37.], [0., 0., -1.])
    );
    let nonorthogonal = [1., 1., 0., 0., 0., 0., 0., 0., 1., 10., 20., 30.];
    assert!(hole_places(&one(nonorthogonal, &[(5104, 4.)])).is_empty());
}

#[test]
fn feat_defs_walks_unknown_instructions_and_requires_the_declared_count() {
    let rows = [(5536, 0.25), (5104, 4.), (6, 99.)];
    assert_eq!(place(&one(FRAME, &rows)), ([10., 20., 30.], [0., 0., 1.]));
    for count in [2, 4] {
        assert!(hole_places(&feat_defs(&[entry(333, FRAME, &rows, count)], 1)).is_empty());
    }
    let mut malformed = entry(333, FRAME, &rows, 3);
    let last = malformed.iter().rposition(|byte| *byte == 0xed).unwrap();
    *malformed.get_mut(last).unwrap() = 0xe1;
    assert!(hole_places(&feat_defs(&[malformed], 1)).is_empty());
}

#[test]
fn feat_defs_requires_unique_keys_and_exact_array_count() {
    let a = entry(333, FRAME, &[(5104, 4.)], 1);
    let b = entry(406, FRAME, &[(5104, 4.)], 1);
    assert_eq!(hole_places(&feat_defs(&[a.clone(), b.clone()], 2)).len(), 2);
    assert!(hole_places(&feat_defs(&[a.clone(), a.clone()], 2)).is_empty());
    assert!(hole_places(&feat_defs(&[a.clone(), b], 1)).is_empty());
    assert!(hole_places(&feat_defs(&[a], 2)).is_empty());
    let partial = feat_defs(
        &[
            entry(333, FRAME, &[(5104, 4.)], 2),
            entry(406, FRAME, &[(5104, 4.)], 1),
        ],
        2,
    );
    let places = hole_places(&partial);
    assert_eq!(
        places
            .iter()
            .map(|place| place.feature_id)
            .collect::<Vec<_>>(),
        vec![406]
    );
}

#[test]
fn feat_defs_repeated_placement_values_leave_the_entry_unread() {
    assert!(hole_places(&one(FRAME, &[(5538, 7.), (5538, 7.)])).is_empty());
    assert_eq!(
        place(&one(FRAME, &[(5538, 7.)])),
        ([10., 27., 30.], [0., -1., 0.])
    );
}

#[test]
fn feat_defs_frame_repeats_use_the_main_scalar_lane() {
    let mut bytes = b"#FeatDefs\n\xe0\x00feat_defs_911\0\xf4\x06\xf8\x01\xf7\x02\xfb\xe3\xf7\x03\x81\x4d\xf6\x02\xe1\xe3".to_vec();
    bytes.extend([
        0x10, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x10, 0x48, 0x64, 0, 0x2f, 0x46, 0x80, 0x18,
    ]);
    let full = entry(333, FRAME, &[(5104, 25.)], 1);
    let tail = full
        .windows(4)
        .position(|bytes| bytes == [0xf6, 0, 0xf8, 1])
        .unwrap();
    bytes.extend(full.get(tail..).unwrap());
    assert_eq!(place(&bytes), ([-160., 45., 0.], [0., 0., -1.]));
    let mut bad = bytes;
    let at = bad.iter().position(|byte| *byte == 0xe5).unwrap();
    *bad.get_mut(at).unwrap() = 0xe6;
    assert!(hole_places(&bad).is_empty());
}

#[test]
fn feat_defs_accepts_three_attributes_and_no_instructions() {
    let mut three = entry(333, FRAME, &[(5104, 4.)], 1);
    let at = three.iter().position(|byte| *byte == 0xe6).unwrap();
    *three.get_mut(at).unwrap() = 0xe5;
    assert_eq!(
        place(&feat_defs(&[three], 1)),
        ([10., 20., 30.], [0., 0., 1.])
    );
    assert_eq!(place(&one(FRAME, &[])), ([10., 20., 30.], [0., 0., 1.]));
    assert!(hole_places(&feat_defs(&[entry(333, FRAME, &[], 1)], 1)).is_empty());
}

/// An instruction by its type, its value, and the bytes of its first geometry
/// identifier.
type Named<'a> = (u16, f64, &'a [u8]);

/// A transform by its type, its entity and its frame.
type Stored = (u8, u8, [f64; 12]);

/// An entry whose transforms are `frames`, after the one that repeats the
/// placement frame.
fn named_entry(rows: &[Named<'_>], frames: &[Stored]) -> Vec<u8> {
    let mut transforms = vec![(12, 0, FRAME)];
    transforms.extend(frames);
    entry_with(rows, &transforms)
}

fn entry_with(rows: &[Named<'_>], transforms: &[Stored]) -> Vec<u8> {
    let slots = |bytes: &mut Vec<u8>, frame: [f64; 12]| {
        for scalar in frame {
            bytes.push(0xed);
            bytes.extend(scalar.to_be_bytes());
        }
    };
    let count = |length: usize| u8::try_from(length).expect("one-byte count");
    let mut bytes = Vec::new();
    integer(&mut bytes, 333);
    bytes.extend([0xf6, 2, 0xe1, 0xe3]);
    slots(&mut bytes, FRAME);
    bytes.extend([0xf6, 0, 0xf8, count(rows.len()), 0xf7, 4, 0xfb, 0xe3]);
    bytes.extend([0xf7, 5]);
    for (ordinal, (kind, value, geometry)) in rows.iter().enumerate() {
        if ordinal > 0 {
            bytes.push(0xe3);
        }
        integer(&mut bytes, *kind);
        bytes.push(0xed);
        bytes.extend(value.to_be_bytes());
        bytes.extend([0xf6, 0xf6]);
        bytes.extend(*geometry);
        bytes.extend([0xf6, 0, 0, 0, 0xe6, 0xf6]);
    }
    bytes.extend([0xf2, 0xf7, 8, 0xf8, count(transforms.len())]);
    bytes.extend([0xf7, 8, 0xfb, 0xe3, 0xf7, 9]);
    for (ordinal, (kind, entity, frame)) in transforms.iter().enumerate() {
        if ordinal > 0 {
            bytes.extend([0xf1, 0xf7, 8, 0xe3]);
        }
        bytes.extend([*kind, 0xf6, *entity]);
        slots(&mut bytes, *frame);
    }
    bytes
}

fn start(rows: &[Named<'_>], frames: &[Stored]) -> Option<HoleStart> {
    start_of(named_entry(rows, frames)).0
}

/// The start of an entry, and whether the entry names one that is unconfirmed.
fn start_of(entry: Vec<u8>) -> (Option<HoleStart>, bool) {
    let places = hole_places(&feat_defs(&[entry], 1));
    let [place] = places.as_slice() else {
        panic!("the placement is read");
    };
    (place.start, place.start_unconfirmed)
}

/// The placement frame with its origin moved along its normal.
const ABOVE: [f64; 12] = [1., 0., 0., 0., 1., 0., 0., 0., 1., 10., 20., 31.];
/// A frame whose third axis is y and whose plane holds y = 27.
const SIDE: [f64; 12] = [0., 1., 0., 0., 0., 1., 1., 0., 0., 0., 27., 0.];

#[test]
fn feat_defs_names_the_start_face_that_no_stored_frame_contradicts() {
    let named: &[Named<'_>] = &[(5104, 4., b"\xf6"), (5, 0., b"\x28")];
    let beside = [-1., 0., 0., 0., 1., 0., 0., 0., -1., -7., 3., 30.];
    for (frames, found) in [
        (vec![], true),
        (vec![(29, 0x28, FRAME)], true),
        (vec![(29, 0x28, beside)], true),
        (vec![(29, 0x28, ABOVE)], false),
        (vec![(29, 0x28, SIDE)], false),
        (vec![(29, 0x28, FRAME), (29, 0x28, ABOVE)], false),
        (vec![(29, 0x29, ABOVE), (40, 0x28, ABOVE)], true),
    ] {
        assert_eq!(
            start(named, &frames),
            found.then_some(HoleStart::Face(0x28)),
            "{frames:?}"
        );
    }
}

#[test]
fn feat_defs_checks_the_start_face_at_the_start_and_not_at_the_profile_end() {
    let named: &[Named<'_>] = &[(5538, 7., b"\xf6"), (5, 0., b"\x28")];
    assert_eq!(
        start(named, &[(29, 0x28, SIDE)]),
        Some(HoleStart::Face(0x28))
    );
    let end = [0., 1., 0., 0., 0., 1., 1., 0., 0., 0., 20., 0.];
    assert_eq!(start(named, &[(29, 0x28, end)]), None);
}

#[test]
fn feat_defs_names_a_start_plane_or_a_mirrored_face_only_with_its_frame() {
    let plane: &[Named<'_>] = &[(26, 0., b"\x28")];
    let mirrored: &[Named<'_>] = &[(5, 0., b"\x28"), (98, 0., b"\x02")];
    for (rows, found) in [
        (plane, HoleStart::DatumPlane(0x28)),
        (mirrored, HoleStart::Face(0x28)),
    ] {
        assert_eq!(start(rows, &[(29, 0x28, FRAME)]), Some(found));
        assert_eq!(start(rows, &[(29, 0x28, ABOVE)]), None);
        assert_eq!(start(rows, &[]), None);
    }
}

#[test]
fn feat_defs_names_the_face_of_a_pattern_leader_only_for_a_copy_in_its_start_plane() {
    let named: &[Named<'_>] = &[(5, 0., b"\x28")];
    let copy = (20, 0, FRAME);
    let beside = [1., 0., 0., 0., 1., 0., 0., 0., 1., -7., 3., 30.];
    let reversed = [-1., 0., 0., 0., 1., 0., 0., 0., -1., 10., 20., 30.];
    for (transforms, found) in [
        (vec![(12, 0, beside), copy], true),
        (vec![(12, 0, FRAME), copy], true),
        (vec![(12, 0, ABOVE), copy], false),
        (vec![(12, 0, SIDE), copy], false),
        (vec![(12, 0, reversed), copy], false),
        (vec![(12, 0, [0.; 12]), copy], false),
        (vec![copy], false),
        (vec![(12, 0, beside), (12, 0, beside), copy], false),
        // A frame of the face decides before the leader does.
        (vec![(12, 0, ABOVE), copy, (29, 0x28, FRAME)], true),
        (vec![(12, 0, beside), copy, (29, 0x28, ABOVE)], false),
        // Without a copy transform, the hole is not a pattern copy.
        (vec![(12, 0, ABOVE)], true),
    ] {
        assert_eq!(
            start_of(entry_with(named, &transforms)),
            (found.then_some(HoleStart::Face(0x28)), !found),
            "{transforms:?}"
        );
    }
}

#[test]
fn feat_defs_measures_a_pattern_copy_from_the_start_of_its_leader() {
    // The profile of each hole starts 7 along y from its frame.
    let named: &[Named<'_>] = &[(5538, 7., b"\xf6"), (5, 0., b"\x28")];
    let moved = |y, z| [1., 0., 0., 0., 1., 0., 0., 0., 1., 10., y, z];
    for (leader, found) in [(moved(20., 90.), true), (moved(21., 30.), false)] {
        assert_eq!(
            start_of(entry_with(named, &[(12, 0, leader), (20, 0, FRAME)])),
            (found.then_some(HoleStart::Face(0x28)), !found)
        );
    }
}

#[test]
fn feat_defs_names_no_start_without_one_exact_instruction_and_identifier() {
    let face: Named<'_> = (5, 0., b"\x28");
    let unnamed: [&[Named<'_>]; 6] = [
        &[face, face],
        &[face, (26, 0., b"\x28")],
        &[(5, 0.5, b"\x28")],
        &[(5, 0., b"\xf6")],
        &[(5, 0., b"\xf5\x28")],
        &[(183, 0., b"\x28")],
    ];
    for rows in unnamed {
        assert_eq!(
            start_of(named_entry(rows, &[(29, 0x28, FRAME)])),
            (None, false),
            "{rows:?}"
        );
    }
    assert_eq!(
        start(&[(5, 0., b"\x81\x4f")], &[]),
        Some(HoleStart::Face(335))
    );
}

#[test]
fn feat_defs_with_an_unread_transform_keeps_the_placement_without_a_start() {
    let mut entry = named_entry(&[(5, 0., b"\x28")], &[]);
    entry.truncate(entry.len() - 1);
    let bytes = feat_defs(&[entry], 1);
    assert_eq!(place(&bytes), ([10., 20., 30.], [0., 0., 1.]));
    let places = hole_places(&bytes);
    assert!(places
        .iter()
        .all(|place| place.start.is_none() && place.start_unconfirmed));
}
