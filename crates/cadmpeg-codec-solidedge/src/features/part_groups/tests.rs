// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use crate::features::{chain_order, feature_id, navigator, Kind, Navigator};
use crate::layout::{
    feature_predecessor, group_member_slots as slots, group_mirror_slots as mirror,
    reference_plane, smart_pattern_slots,
};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::{
    cluster_and_map, older_pattern_classes, part_body, pattern_profile_objects, type_table,
    Member2d, Object, PatternSpec, ProfileFrame, PATTERN_PROFILE,
};

/// The forms of the objects in [`older_pattern_classes`].
const PLANE_FORM: u16 = 0;
const PART_FORM: u16 = 1;
const GROUP_FORM: u16 = 2;
const OWNER_FORM: u16 = 3;
/// The mirror plane of [`mirror_group`].
const PLANE: u32 = 600;

fn put(body: &mut Vec<u8>, at: usize, value: u32) {
    if body.len() < at + 4 {
        body.resize(at + 4, 0);
    }
    body[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

/// A part with the function `function` after the item `previous`.
fn part(id: u32, function: &str, previous: u32) -> Object {
    let mut body = part_body(function);
    let end = body.len();
    put(&mut body, end + feature_predecessor::PREVIOUS, previous);
    Object {
        id,
        form: PART_FORM,
        flags: 0,
        body,
    }
}

/// A pattern group that lists `members` after the item `previous`.
fn pattern_group(id: u32, members: &[u32], previous: u32) -> Object {
    const NAME: &[u8] = b"JMUserDefinedPatternFunction\0";
    let mut body = vec![0; 239];
    let count_at = body.len() - 4;
    put(&mut body, count_at, u32::try_from(NAME.len()).unwrap());
    body.extend_from_slice(NAME);
    let end = body.len();
    put(&mut body, end + slots::TAG, slots::TAG_VALUE);
    put(
        &mut body,
        end + slots::COUNT,
        u32::try_from(members.len()).unwrap(),
    );
    put(&mut body, end + slots::MARK, slots::MARK_VALUE);
    for (index, &member) in members.iter().enumerate() {
        put(&mut body, end + slots::FIRST_MEMBER + 20 * index, member);
    }
    put(&mut body, end + 52 + 20 * members.len(), previous);
    Object {
        id,
        form: GROUP_FORM,
        flags: 0,
        body,
    }
}

/// The two forms of a result list.
#[derive(Debug, Clone, Copy)]
pub(super) enum Form {
    /// A `u32` label length, the label and the identifier.
    Word,
    /// The identifier, a byte of four times the label length and the label.
    Byte,
}

/// A label with its zero byte. Each index gives another length.
fn label(index: usize) -> Vec<u8> {
    let mut text = b"Copy_00".to_vec();
    text.extend(std::iter::repeat_n(b'x', 3 * index));
    text.push(0);
    text
}

/// The start of a group object of `occurrences`, frame excluded, with the
/// result list `ids` in the form `form`.
pub(super) fn result_list(occurrences: u32, form: Form, ids: &[u32]) -> Vec<u8> {
    let word = |value: usize| u32::try_from(value).unwrap().to_le_bytes();
    let mut body = vec![0; 40 - 8];
    body.extend_from_slice(&occurrences.to_le_bytes());
    body.extend_from_slice(&word(1));
    for index in 0..usize::try_from(occurrences).unwrap() {
        let text = label(index);
        for value in [usize::from(index > 0), 1, text.len()] {
            body.extend_from_slice(&word(value));
        }
        body.extend_from_slice(&text);
    }
    body.extend_from_slice(&word(1));
    body.push(match form {
        Form::Word => 1,
        Form::Byte => 3,
    });
    body.extend_from_slice(&word(ids.len()));
    if matches!(form, Form::Byte) {
        body.push(0);
    }
    for (index, id) in ids.iter().enumerate() {
        let text = label(index + 1);
        match form {
            Form::Word => {
                body.extend_from_slice(&word(text.len()));
                body.extend_from_slice(&text);
                body.extend_from_slice(&id.to_le_bytes());
            }
            Form::Byte => {
                body.extend_from_slice(&id.to_le_bytes());
                body.push(u8::try_from(4 * text.len()).unwrap());
                body.extend_from_slice(&text);
            }
        }
    }
    body
}

/// The result list `results` with the function name `name`, and the length of
/// both.
fn named_group(results: Vec<u8>, name: &[u8]) -> (Vec<u8>, usize) {
    let mut body = results;
    body.resize(body.len() + 98, 0);
    body.extend_from_slice(&u32::try_from(name.len()).unwrap().to_le_bytes());
    body.extend_from_slice(name);
    let end = body.len();
    (body, end)
}

/// A mirror group with the result list `results`, which copies `seeds` after
/// the part `previous`.
fn mirror_group(id: u32, results: Vec<u8>, seeds: &[u32], previous: u32) -> Object {
    let (mut body, end) = named_group(results, b"JMMirrorCopyFunction\0");
    put(&mut body, end + feature_predecessor::PREVIOUS, previous);
    put(&mut body, end + mirror::PLANE, PLANE);
    put(&mut body, end + mirror::TAG, mirror::TAG_VALUE);
    put(
        &mut body,
        end + mirror::COUNT,
        u32::try_from(seeds.len()).unwrap(),
    );
    put(&mut body, end + mirror::MARK, mirror::MARK_VALUE);
    for (index, &seed) in seeds.iter().enumerate() {
        put(&mut body, end + mirror::FIRST_SEED + 20 * index, seed);
    }
    Object {
        id,
        form: GROUP_FORM,
        flags: 0,
        body,
    }
}

/// A group with no function name that lists `ids`.
fn result_group(id: u32, form: Form, ids: &[u32]) -> Object {
    Object {
        id,
        form: GROUP_FORM,
        flags: 0,
        body: result_list(u32::try_from(ids.len()).unwrap(), form, ids),
    }
}

/// The plane x = 20 mm.
fn plane() -> Object {
    let mut body = vec![0; reference_plane::NORMAL + 24 - 8];
    body[reference_plane::POINT - 8..reference_plane::POINT]
        .copy_from_slice(&0.02_f64.to_le_bytes());
    body[reference_plane::NORMAL - 8..reference_plane::NORMAL]
        .copy_from_slice(&1.0_f64.to_le_bytes());
    Object {
        id: PLANE,
        form: PLANE_FORM,
        flags: 0,
        body,
    }
}

/// A part owner that states the last built feature `last`.
fn owner(last: u32) -> Object {
    use crate::layout::part_owner_rollback as rollback;
    let mut body = b"JMTransmigrateAssocFunction\0".to_vec();
    let end = body.len();
    put(&mut body, end + rollback::MARKER, 16);
    put(&mut body, end + rollback::FLAGS, 0x8000_0000);
    put(&mut body, end + rollback::LAST_FEATURE, last);
    Object {
        id: 500,
        form: OWNER_FORM,
        flags: 0,
        body,
    }
}

fn read<T>(objects: &[Object], with: impl Fn(&Cluster<'_>, &TypeTable) -> T) -> T {
    let (bytes, map) = cluster_and_map(objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let types = TypeTable::parse(&type_table(&older_pattern_classes(), &[])).unwrap();
    with(&cluster, &types)
}

/// Each listed object with the members of its group, if it is a group.
type Order = Vec<(u32, Option<Vec<u32>>)>;

/// The objects in the feature order, each with the members of a folder, and
/// the last built feature.
fn order(objects: &[Object]) -> (Order, u32) {
    let Navigator::Features { listed, last, .. } = read(objects, navigator) else {
        panic!("expected chain order");
    };
    let entries = listed
        .into_iter()
        .map(|entry| {
            let members = match entry.kind {
                Kind::Folder(members) => members,
                _ => None,
            };
            (entry.object, members)
        })
        .collect();
    (entries, last)
}

fn ids(objects: &[Object]) -> Vec<u32> {
    order(objects).0.into_iter().map(|(id, _)| id).collect()
}

/// A protrusion and three holes, in the chain 90, 40, 10, 20.
fn holes() -> Vec<Object> {
    vec![
        part(10, "JMHoleFunction", 40),
        part(20, "JMHoleFunction", 10),
        part(40, "JMHoleFunction", 90),
        part(90, "JMProtrusionFunction", 0),
    ]
}

#[test]
fn a_pattern_group_is_a_folder_over_the_parts_that_it_lists() {
    let mut objects = holes();
    objects.push(pattern_group(300, &[40, 10], 90));
    assert_eq!(
        order(&objects).0,
        vec![
            (90, None),
            (300, Some(vec![40, 10])),
            (40, None),
            (10, None),
            (20, None),
        ]
    );
}

#[test]
fn a_pattern_group_can_follow_another_pattern_group() {
    let mut objects = holes();
    objects.push(pattern_group(300, &[20], 310));
    objects.push(pattern_group(310, &[40, 10], 90));
    assert_eq!(ids(&objects), vec![90, 310, 40, 10, 300, 20]);
}

#[test]
fn a_pattern_group_can_start_the_chain() {
    let objects = [
        part(10, "JMProtrusionFunction", 0),
        part(20, "JMHoleFunction", 10),
        pattern_group(300, &[10, 20], 0),
    ];
    assert_eq!(ids(&objects), vec![300, 10, 20]);
}

#[test]
fn a_pattern_group_that_contradicts_the_chain_has_no_place() {
    for (members, previous) in [
        (&[40, 20][..], 90),
        (&[10, 40][..], 90),
        (&[40, 10][..], 20),
        (&[40, 99][..], 90),
        (&[][..], 90),
    ] {
        let mut objects = holes();
        objects.push(pattern_group(300, members, previous));
        assert_eq!(
            ids(&objects),
            vec![90, 40, 10, 20],
            "{members:?} {previous}"
        );
    }
}

#[test]
fn a_truncated_pattern_group_has_no_place() {
    let mut objects = holes();
    let mut group = pattern_group(300, &[40, 10], 90);
    group.body.pop();
    objects.push(group);
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
}

#[test]
fn pattern_groups_that_share_a_member_have_no_place() {
    let mut objects = holes();
    objects.push(pattern_group(300, &[40, 10], 90));
    objects.push(pattern_group(310, &[10, 20], 40));
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
}

#[test]
fn a_pattern_group_with_no_stated_predecessor_has_a_place() {
    let mut objects = holes();
    objects.push(pattern_group(300, &[40, 10], 0));
    assert_eq!(ids(&objects), vec![90, 300, 40, 10, 20]);
}

#[test]
fn a_mirror_group_replaces_the_part_that_it_created() {
    for form in [Form::Byte, Form::Word] {
        let mut objects = holes();
        objects.push(plane());
        objects.push(mirror_group(400, result_list(2, form, &[10]), &[40], 40));
        assert_eq!(ids(&objects), vec![90, 40, 400, 20], "{form:?}");
    }
}

#[test]
fn a_mirror_group_replaces_the_parts_of_its_result_group() {
    for form in [Form::Byte, Form::Word] {
        let mut objects = holes();
        objects.push(plane());
        objects.push(pattern_group(300, &[40], 90));
        objects.push(result_group(410, form, &[20, 10]));
        objects.push(mirror_group(
            400,
            result_list(2, Form::Byte, &[410]),
            &[300],
            40,
        ));
        assert_eq!(ids(&objects), vec![90, 300, 40, 400], "{form:?}");
        assert_eq!(order(&objects).1, 0);
        objects.push(owner(20));
        assert_eq!(order(&objects).1, 400, "{form:?}");
    }
}

#[test]
fn a_mirror_group_that_contradicts_the_chain_leaves_its_parts_in_the_order() {
    for (results, seeds, previous) in [
        (&[20][..], &[40][..], 40),
        (&[10][..], &[40][..], 10),
        (&[10][..], &[20][..], 40),
        (&[10][..], &[10][..], 40),
        (&[10][..], &[][..], 40),
    ] {
        let mut objects = holes();
        objects.push(plane());
        objects.push(mirror_group(
            400,
            result_list(2, Form::Byte, results),
            seeds,
            previous,
        ));
        assert_eq!(ids(&objects), vec![90, 40, 10, 20], "{results:?} {seeds:?}");
    }
    let mut objects = holes();
    objects.push(mirror_group(
        400,
        result_list(2, Form::Byte, &[10]),
        &[40],
        40,
    ));
    assert_eq!(ids(&objects), vec![90, 40, 10, 20], "no plane");
}

#[test]
fn mirror_groups_that_share_a_created_part_have_no_place() {
    let mut objects = holes();
    objects.push(plane());
    for id in [400, 401] {
        objects.push(mirror_group(
            id,
            result_list(2, Form::Byte, &[10]),
            &[40],
            40,
        ));
    }
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
}

#[test]
fn a_mirror_group_reads_its_plane_and_the_members_of_a_seed_group() {
    use cadmpeg_ir::codec::{Codec, DecodeOptions};
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::ops::body::PatternSeeds;
    use cadmpeg_ir::design::ops::shared::PatternLayout;
    use cadmpeg_ir::design::selection::{PickTarget, Picks};

    let objects = [
        part(10, "JMHoleFunction", 40),
        part(20, "JMHoleFunction", 10),
        part(40, "JMHoleFunction", 90),
        part(90, "JMProtrusionFunction", 0),
        plane(),
        pattern_group(300, &[40, 10], 90),
        mirror_group(400, result_list(2, Form::Byte, &[20]), &[300], 10),
    ];
    let (cluster, map) = cluster_and_map(&objects);
    let file = crate::test_support::document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&older_pattern_classes(), &[])),
    ]);
    let result = crate::SolidEdgeCodec
        .decode(&mut std::io::Cursor::new(file), &DecodeOptions::default())
        .unwrap();
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == feature_id(400))
        .unwrap();
    let FeatureOperation::Pattern(pattern) = &feature.definition.operation else {
        panic!("expected a pattern");
    };
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    let targets: Vec<_> = members.as_slice().iter().map(|pick| &pick.target).collect();
    assert_eq!(
        targets,
        [
            &PickTarget::FeatureResult(feature_id(40)),
            &PickTarget::FeatureResult(feature_id(10))
        ]
    );
    let PatternLayout::Mirror(layout) = &pattern.layout else {
        panic!("expected a mirror layout");
    };
    let plane = layout.plane.resolved.as_ref().unwrap();
    assert!((plane.origin.get().x - 20.0).abs() < 1e-9);
    assert!((plane.normal.as_raw().x - 1.0).abs() < 1e-9);
    let losses = &result.report().losses;
    assert!(losses
        .iter()
        .any(|loss| loss.code.local_code() == "feature.mirror-layout-assumed"));
    let assumed = losses
        .iter()
        .find(|loss| loss.code.local_code() == "feature.chain-assumed")
        .unwrap();
    assert!(assumed
        .message
        .contains("1 mirror group(s) with no carrier"));
    assert!(!assumed.message.contains("have no place"));
    assert!(losses
        .iter()
        .all(|loss| loss.code.local_code() != "feature.unlisted"));
}

/// A smart-pattern group with the result list `results`, which copies `seeds`
/// after the part `previous`.
fn smart_group(id: u32, results: Vec<u8>, seeds: &[u32], previous: u32) -> Object {
    let (mut body, end) = named_group(results, b"JMSmartPatternFunction\0");
    put(&mut body, end + feature_predecessor::PREVIOUS, previous);
    put(
        &mut body,
        end + smart_pattern_slots::PROFILE,
        PATTERN_PROFILE,
    );
    let list = end + smart_pattern_slots::SEEDS;
    put(&mut body, list, mirror::TAG_VALUE);
    put(&mut body, list + 4, u32::try_from(seeds.len()).unwrap());
    put(&mut body, list + 8, mirror::MARK_VALUE);
    for (index, &seed) in seeds.iter().enumerate() {
        put(&mut body, list + 12 + 20 * index + 16, 0);
        put(&mut body, list + 12 + 20 * index, seed);
    }
    Object {
        id,
        form: GROUP_FORM,
        flags: 0,
        body,
    }
}

/// The profile of a circular pattern of `count` instances.
fn circular_profile(count: u32) -> Vec<Object> {
    pattern_profile_objects(&PatternSpec {
        frame: &ProfileFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            x_axis: [1.0, 0.0, 0.0],
        },
        seed: 0,
        kind: 2,
        counts: [count, 1],
        steps: [0.5, 0.0],
        geometry: &[Member2d::Arc([0.01, 0.02, 0.01, 0.0, 1.0])],
        guid: true,
    })
}

/// The holes, where the hole 40 is the seed of a smart pattern of `occurrences`
/// whose layout has `instances`, and the holes 10 and 20 are its copies.
fn smart_holes(occurrences: u32, instances: u32, form: Form) -> Vec<Object> {
    let mut objects = holes();
    objects.extend(circular_profile(instances));
    objects.push(result_group(410, form, &[10]));
    objects.push(result_group(411, form, &[20]));
    objects.push(smart_group(
        400,
        result_list(occurrences, form, &[410, 411]),
        &[40],
        40,
    ));
    objects
}

#[test]
fn a_smart_pattern_group_replaces_the_copies_of_its_seed() {
    for form in [Form::Byte, Form::Word] {
        let mut objects = smart_holes(3, 3, form);
        assert_eq!(ids(&objects), vec![90, 40, 400], "{form:?}");
        objects.push(owner(20));
        assert_eq!(order(&objects).1, 400, "{form:?}");
    }
}

#[test]
fn a_smart_pattern_group_replaces_the_copies_of_two_seeds() {
    let mut objects = vec![
        part(90, "JMProtrusionFunction", 0),
        part(40, "JMHoleFunction", 90),
        part(41, "JMCutoutFunction", 40),
        part(10, "JMCutoutFunction", 41),
        part(11, "JMHoleFunction", 10),
        part(12, "JMRoundFunction", 11),
        result_group(410, Form::Byte, &[10, 11]),
        smart_group(400, result_list(2, Form::Byte, &[410]), &[40, 41], 41),
    ];
    objects.extend(circular_profile(2));
    assert_eq!(ids(&objects), vec![90, 40, 41, 400, 12]);
}

#[test]
fn a_smart_pattern_group_that_its_copies_contradict_has_no_place() {
    // The layout, then the occurrence records, state another count.
    for (occurrences, instances) in [(3, 4), (4, 3), (4, 4)] {
        let objects = smart_holes(occurrences, instances, Form::Byte);
        assert_eq!(
            ids(&objects),
            vec![90, 40, 10, 20],
            "{occurrences} {instances}"
        );
    }
    // A copy has another function than the seed.
    let mut objects = smart_holes(3, 3, Form::Byte);
    objects.retain(|object| object.id != 20);
    objects.push(part(20, "JMCutoutFunction", 10));
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
    // The copies do not follow the part that the group names.
    let mut objects = smart_holes(3, 3, Form::Byte);
    objects.retain(|object| object.id != 400);
    objects.push(smart_group(
        400,
        result_list(3, Form::Byte, &[410, 411]),
        &[40],
        90,
    ));
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
    // The layout does not read.
    let mut objects = smart_holes(3, 3, Form::Byte);
    objects.retain(|object| object.id != PATTERN_PROFILE);
    assert_eq!(ids(&objects), vec![90, 40, 10, 20]);
}

#[test]
fn a_smart_pattern_group_reads_as_a_pattern_of_its_seed() {
    use cadmpeg_ir::codec::{Codec, DecodeOptions};
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::ops::shared::PatternLayout;

    let (cluster, map) = cluster_and_map(&smart_holes(3, 3, Form::Byte));
    let file = crate::test_support::document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&older_pattern_classes(), &[])),
    ]);
    let result = crate::SolidEdgeCodec
        .decode(&mut std::io::Cursor::new(file), &DecodeOptions::default())
        .unwrap();
    let features = &result.ir().design.features;
    for copy in [10, 20] {
        assert!(features
            .iter()
            .all(|feature| feature.id != feature_id(copy)));
    }
    let feature = features
        .iter()
        .find(|feature| feature.id == feature_id(400))
        .unwrap();
    let FeatureOperation::Pattern(pattern) = &feature.definition.operation else {
        panic!("expected a pattern");
    };
    assert!(matches!(pattern.layout, PatternLayout::Circular(_)));
    let losses = &result.report().losses;
    let has = |code: &str| losses.iter().any(|loss| loss.code.local_code() == code);
    assert!(has("feature.pattern-occurrences-assumed"));
    assert!(!has("feature.unlisted"));
    let assumed = losses
        .iter()
        .find(|loss| loss.code.local_code() == "feature.chain-assumed")
        .unwrap();
    assert!(assumed
        .message
        .contains("1 smart-pattern group(s) with no carrier"));
    assert!(!assumed.message.contains("have no place"));
}

#[test]
fn a_rollback_to_a_pattern_group_is_after_its_last_member() {
    let mut objects = holes();
    objects.push(pattern_group(300, &[40, 10], 90));
    objects.push(owner(300));
    assert_eq!(order(&objects).1, 10);
}

#[test]
fn two_groups_that_name_one_carrier_leave_the_order_unread() {
    let carried = |id: u32| {
        let mut body = Vec::new();
        put(&mut body, 107 - 8, 20);
        Object {
            id,
            form: GROUP_FORM,
            flags: 0,
            body,
        }
    };
    let objects = [
        part(20, "JMFastPatternFunction", 90),
        part(90, "JMProtrusionFunction", 0),
        carried(300),
        carried(310),
    ];
    assert_eq!(
        read(&objects, chain_order),
        Err("two groups name the same carrier")
    );
}
