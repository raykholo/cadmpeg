// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::PatternSeeds;
use cadmpeg_ir::design::ops::shared::PatternLayout;
use cadmpeg_ir::design::selection::{PickTarget, Picks};

use super::decode;
use crate::test_support::{
    cluster_and_map, document, feature_document_streams, navigator_body, navigator_body_sections,
    part_body, role_partition, type_table, Feature, NavigatorSection, Object,
};

const ROLE: &str = "MONIKER/BODY_ID_ATTRIB";
const DESIGN: &str = "SE 7.0.0.1 Type86";
const CONSTRUCTION: &str = "SE 7.0.0.1 Type96";

fn messages(result: &cadmpeg_ir::codec::DecodeResult, code: &str) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .map(|loss| loss.message.clone())
        .collect()
}

/// A document that stores one part function, one group and one mirror carrier
/// that the group names, with a navigator that lists `listed`.
fn stored_parts(listed: &[u32]) -> Vec<u8> {
    let classes = [
        "ReferencePlaneObject",
        "CLSID_JMPart",
        "CLSID_JMGroup",
        "FeatureNavigatorObject",
    ];
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let mut group = vec![0; 120];
    // The carrier identifier stands at group offset 106, after the 8-byte frame.
    group[98..102].copy_from_slice(&12_u32.to_le_bytes());
    let mut objects: Vec<_> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    objects.push(object(10, 1, part_body("JMProtrusionFunction")));
    objects.push(object(11, 2, group));
    objects.push(object(12, 1, part_body("JMMirrorCopyFunction")));
    objects.push(object(5000, 3, navigator_body([1, 2, 3], listed)));
    let (cluster, map) = cluster_and_map(&objects);
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

#[test]
fn feature_objects_outside_the_list_are_charged() {
    let empty = decode(stored_parts(&[]));
    assert!(empty.ir().design.features.is_empty());
    let found = messages(&empty, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("1 CLSID_JMGroup, 1 JMMirrorCopyFunction, 1 JMProtrusionFunction"));

    let partial = decode(stored_parts(&[10]));
    assert_eq!(partial.ir().design.features.len(), 1);
    let found = messages(&partial, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("(1 CLSID_JMGroup, 1 JMMirrorCopyFunction)"));

    let complete = decode(stored_parts(&[10, 11]));
    assert!(messages(&complete, "feature.unlisted").is_empty());
}

/// A part of `function` whose predecessor slot names `previous`.
fn chained(function: &str, previous: u32) -> Vec<u8> {
    let mut body = part_body(function);
    body.extend_from_slice(&[0; 40]);
    body.extend_from_slice(&previous.to_le_bytes());
    body
}

/// A document whose listed mirror group of `seeds` cutouts names a result
/// group. The copy list names one part for each entry of `results`: the
/// object offset of the identifier and the predecessor of the part.
fn group_results(seeds: u32, results: &[(usize, u32)]) -> Vec<u8> {
    named_group_results(b"JMMirrorCopyFunction\0", seeds, seeds, results)
}

/// Write `value` at the object offset `at`. The frame takes the first 8 bytes
/// of each object.
fn put(body: &mut [u8], at: usize, value: u32) {
    body[at - 8..at - 4].copy_from_slice(&value.to_le_bytes());
}

/// [`group_results`] for a group that stores the function name `function` and
/// the word `count` at offset 92.
fn named_group_results(
    function: &[u8],
    count: u32,
    seeds: u32,
    results: &[(usize, u32)],
) -> Vec<u8> {
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let mut objects: Vec<_> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    let mut listed: Vec<u32> = (10..10 + seeds).collect();
    let mut group = vec![0; 300];
    put(&mut group, 92, count);
    for (index, &id) in listed.iter().enumerate() {
        let previous = if index == 0 { 0 } else { id - 1 };
        objects.push(object(id, 1, chained("JMCutoutFunction", previous)));
        put(&mut group, 96 + 4 * index, id);
    }
    let shift = 4 * usize::try_from(count).unwrap();
    put(&mut group, 106 + shift, 40);
    put(
        &mut group,
        232 + shift,
        u32::try_from(function.len()).unwrap(),
    );
    group[228 + shift..228 + shift + function.len()].copy_from_slice(function);
    objects.push(object(20, 2, group));
    listed.push(20);
    let mut named = vec![0; 260];
    for (id, &(at, previous)) in (30..).zip(results) {
        put(&mut named, at, id);
        objects.push(object(id, 1, chained("JMCutoutFunction", previous)));
    }
    objects.push(object(40, 2, named));
    objects.push(object(5000, 3, navigator_body([1, 2, 3], &listed)));
    let (cluster, map) = cluster_and_map(&objects);
    let classes = [
        "ReferencePlaneObject",
        "CLSID_JMPart",
        "CLSID_JMGroup",
        "FeatureNavigatorObject",
    ];
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

#[test]
fn the_results_of_a_listed_group_are_not_omitted_features() {
    let cases: [(u32, &[(usize, u32)]); 3] = [
        (1, &[(80, 10)]),
        (2, &[(102, 11), (117, 30)]),
        (3, &[(155, 31), (140, 12), (125, 30)]),
    ];
    for (seeds, results) in cases {
        let result = decode(group_results(seeds, results));
        assert_eq!(
            result.ir().design.features.len(),
            usize::try_from(seeds).unwrap() + 1
        );
        assert!(
            messages(&result, "feature.unlisted").is_empty(),
            "{seeds} seeds"
        );
    }
    // A named part that follows no seed or result stays an omitted feature.
    let result = decode(group_results(1, &[(80, 10), (200, 99)]));
    let found = messages(&result, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("(1 JMCutoutFunction)"));
}

#[test]
fn a_group_of_another_form_states_no_result_group() {
    let results = [(80, 10)];
    for count in [0, 1] {
        for function in [
            &b"JMFastPatternFunction\0"[..],
            b"JMFastMirrorFunction\0",
            b"",
        ] {
            let result = decode(named_group_results(function, count, 1, &results));
            let found = messages(&result, "feature.unlisted");
            assert_eq!(found.len(), 1, "word {count} at offset 92");
            assert!(found[0].contains("1 CLSID_JMGroup, 1 JMCutoutFunction"));
        }
    }
}

/// A list of form 3 of the objects `entries`, each with its name.
fn named_list(entries: &[(u32, &str)]) -> Vec<u8> {
    let mut list = vec![3];
    list.extend_from_slice(&u32::try_from(entries.len()).unwrap().to_le_bytes());
    list.resize(list.len() + entries.len().div_ceil(8), 0);
    for (id, name) in entries {
        list.extend_from_slice(&id.to_le_bytes());
        list.push(u8::try_from(4 * (name.len() + 1)).unwrap());
        list.extend_from_slice(name.as_bytes());
        list.push(0);
    }
    list
}

/// A document whose listed smart pattern group 20 patterns the listed cutout
/// 10. The part `100 + k` of the result group `200 + k` follows the object
/// `previous[k]`. The listed hole 11 follows the last part.
fn smart_pattern(function: &[u8], previous: &[u32]) -> Vec<u8> {
    smart_pattern_of(&SmartPattern {
        function,
        counts: [u32::try_from(previous.len()).unwrap() + 1, 1],
        features: &[10],
        seeds: &[10],
        previous,
        mirror: &[],
    })
}

struct SmartPattern<'a> {
    function: &'a [u8],
    counts: [u32; 2],
    /// The cutouts that the navigator lists before the pattern.
    features: &'a [u32],
    seeds: &'a [u32],
    /// The predecessors of the copies, one for each seed in each result group.
    previous: &'a [u32],
    /// The seeds of the listed mirror group 21 about the plane 4.
    mirror: &'a [u32],
}

fn smart_pattern_of(spec: &SmartPattern<'_>) -> Vec<u8> {
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let counted = |body: &mut Vec<u8>, name: &[u8]| {
        body.extend_from_slice(&u32::try_from(name.len()).unwrap().to_le_bytes());
        body.extend_from_slice(name);
    };
    let names: Vec<String> = (0..spec.counts[0])
        .flat_map(|row| (0..spec.counts[1]).map(move |column| format!("OccR{row}C{column}")))
        .collect();
    let mut objects: Vec<_> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    // The frame takes the first 8 bytes of each object.
    let mut group = vec![0; 48];
    group[32..36].copy_from_slice(&spec.counts[0].to_le_bytes());
    group[36..40].copy_from_slice(&spec.counts[1].to_le_bytes());
    for name in &names {
        counted(&mut group, format!("{name}\0").as_bytes());
        group.extend_from_slice(&[0; 8]);
    }
    // The last word of the last entry is the seed count.
    let seed_count = group.len() - 4;
    group[seed_count..].copy_from_slice(&u32::try_from(spec.seeds.len()).unwrap().to_le_bytes());
    for seed in spec.seeds {
        group.extend_from_slice(&seed.to_le_bytes());
    }
    let mut before = 0;
    for &feature in spec.features {
        objects.push(object(feature, 1, chained("JMCutoutFunction", before)));
        before = feature;
    }
    group.extend_from_slice(&1_u32.to_le_bytes());
    let made = spec.previous.len() / spec.seeds.len();
    let results: Vec<(u32, &str)> = (200..)
        .zip(names.iter().skip(1).map(String::as_str))
        .take(made)
        .collect();
    group.extend_from_slice(&named_list(&results));
    group.extend_from_slice(&[0; 40]);
    counted(&mut group, spec.function);
    objects.push(object(20, 2, group));
    let parts: Vec<(u32, u32)> = (100..).zip(spec.previous.iter().copied()).collect();
    for (id, parts) in (200..).zip(parts.chunks(spec.seeds.len())) {
        for &(part, before) in parts {
            objects.push(object(part, 1, chained("JMCutoutFunction", before)));
        }
        let mut result = vec![0; 48];
        for _ in 1..spec.seeds.len() {
            counted(&mut result, b"Result 1\0");
            result.extend_from_slice(&[0; 8]);
        }
        counted(&mut result, b"Result 12\0");
        result.extend_from_slice(&1_u32.to_le_bytes());
        let parts: Vec<_> = parts.iter().map(|&(part, _)| (part, "")).collect();
        result.extend_from_slice(&named_list(&parts));
        objects.push(object(id, 2, result));
    }
    let last = 99 + u32::try_from(spec.previous.len()).unwrap();
    objects.push(object(11, 1, chained("JMHoleFunction", last)));
    let mut listed = spec.features.to_vec();
    listed.extend([20, 11]);
    if !spec.mirror.is_empty() {
        let mut plane = vec![0; 61 - 8];
        plane[37 - 8..37].copy_from_slice(&1.0_f64.to_le_bytes());
        objects.push(object(4, 0, plane));
        let shift = 4 * spec.mirror.len();
        let mut group = vec![0; 345 - 8 + shift];
        put(&mut group, 92, u32::try_from(spec.mirror.len()).unwrap());
        for (index, &seed) in spec.mirror.iter().enumerate() {
            put(&mut group, 96 + 4 * index, seed);
        }
        put(&mut group, 325 + shift, 4);
        objects.push(object(21, 2, group));
        listed.push(21);
    }
    objects.push(object(5000, 3, navigator_body([1, 2, 3], &listed)));
    objects.sort_by_key(|object| object.id);
    let (cluster, map) = cluster_and_map(&objects);
    let classes = [
        "ReferencePlaneObject",
        "CLSID_JMPart",
        "CLSID_JMGroup",
        "FeatureNavigatorObject",
    ];
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

const SMART: &[u8] = b"JMSmartPatternFunction\0";

#[test]
fn the_copies_of_a_smart_pattern_are_not_omitted_features() {
    // Eleven copies have names of two lengths and two bitmap bytes.
    let eleven: Vec<u32> = std::iter::once(10).chain(100..110).collect();
    for previous in [&[10][..], &[10, 100], &[101, 10], &eleven[..]] {
        let result = decode(smart_pattern(SMART, previous));
        assert_eq!(result.ir().design.features.len(), 3);
        assert!(
            messages(&result, "feature.unlisted").is_empty(),
            "{previous:?}"
        );
    }
}

#[test]
fn a_smart_pattern_of_two_directions_and_two_seeds_states_its_copies() {
    // Five copies of the seed 10 follow the cutout 12, which is not a seed.
    // Then three pairs of copies of two seeds. The third pattern has a
    // suppressed occurrence with no result group.
    let cases: [(&[u32], [u32; 2], &[u32]); 3] = [
        (&[10], [3, 2], &[12, 100, 101, 102, 103]),
        (&[10, 12], [2, 2], &[12, 100, 101, 102, 103, 104]),
        (&[10, 12], [2, 2], &[12, 100, 101, 102]),
    ];
    for (seeds, counts, previous) in cases {
        let result = decode(smart_pattern_of(&SmartPattern {
            function: SMART,
            counts,
            features: &[10, 12],
            seeds,
            previous,
            mirror: &[],
        }));
        assert_eq!(result.ir().design.features.len(), 4);
        assert!(
            messages(&result, "feature.unlisted").is_empty(),
            "{counts:?} of {seeds:?}"
        );
    }
}

#[test]
fn the_copies_of_a_smart_pattern_are_the_seed_of_a_mirror_image() {
    let mirror = |seeds: &[u32]| {
        let result = decode(smart_pattern_of(&SmartPattern {
            function: SMART,
            counts: [3, 1],
            features: &[10],
            seeds: &[10],
            previous: &[10, 100],
            mirror: seeds,
        }));
        let id = crate::features::feature_id(21);
        let features = &result.ir().design.features;
        let feature = features.iter().find(|feature| feature.id == id).unwrap();
        match &feature.definition.operation {
            FeatureOperation::Pattern(pattern) => Some(pattern.clone()),
            _ => None,
        }
    };
    let pattern = mirror(&[100, 101]).unwrap();
    assert!(matches!(pattern.layout, PatternLayout::Mirror(_)));
    let PatternSeeds::Features { features, .. } = &pattern.seeds else {
        panic!("expected feature seeds");
    };
    let Picks::Named(members) = &features.picks else {
        panic!("expected named picks");
    };
    let picks = members.as_slice();
    assert_eq!(picks.len(), 1);
    assert_eq!(
        picks[0].target,
        PickTarget::FeatureResult(crate::features::feature_id(20))
    );
    // One of the two copies does not stand for the pattern.
    assert!(mirror(&[100]).is_none());
}

#[test]
fn a_smart_pattern_with_a_part_outside_its_chain_states_no_copies() {
    let result = decode(smart_pattern(SMART, &[10, 99]));
    let found = messages(&result, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("(2 CLSID_JMGroup, 2 JMCutoutFunction)"));

    let result = decode(smart_pattern(b"JMOtherPatternFunction\0", &[10]));
    let found = messages(&result, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("(1 CLSID_JMGroup, 1 JMCutoutFunction)"));
}

/// A document with one listed feature and a part owner of the name `name` that
/// holds the parts `held`, which have no function name.
fn named_owner(name: &[u8], held: &[u32]) -> Vec<u8> {
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let mut objects: Vec<_> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    objects.push(object(10, 1, part_body("JMProtrusionFunction")));
    // The frame takes the first 8 bytes of the object.
    let mut owner = vec![0; 4];
    owner.extend_from_slice(&u32::try_from(name.len() + 1).unwrap().to_le_bytes());
    owner.extend_from_slice(name);
    owner.extend_from_slice(&[0; 10]);
    owner.extend_from_slice(&u32::try_from(held.len()).unwrap().to_le_bytes());
    owner.resize(owner.len() + held.len().div_ceil(8), 0);
    for id in held {
        for word in [*id, 0x0102_042c, 50, *id] {
            owner.extend_from_slice(&word.to_le_bytes());
        }
        objects.push(object(*id, 1, vec![0; 278]));
    }
    objects.push(object(50, 2, owner));
    objects.push(object(5000, 3, navigator_body([1, 2, 3], &[10])));
    let (cluster, map) = cluster_and_map(&objects);
    let classes = [
        "ReferencePlaneObject",
        "CLSID_JMPart",
        "CLSID_JMPartOwner",
        "FeatureNavigatorObject",
    ];
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

#[test]
fn a_section_view_is_not_an_omitted_feature() {
    for held in [&[30][..], &[30, 31]] {
        let result = decode(named_owner(b"SECTIONVIEWMANAGER", held));
        assert_eq!(result.ir().design.features.len(), 1);
        assert!(messages(&result, "feature.unlisted").is_empty());
    }
    let result = decode(named_owner(b"SECTIONVIEWMANAGES", &[30]));
    let found = messages(&result, "feature.unlisted");
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("(1 CLSID_JMPart)"));
}

/// A document with a solver navigator of `sections`, the owner of the
/// synchronous section having `bodies` body entries.
fn sectioned(sections: &[NavigatorSection<'_>], bodies: u32) -> Vec<u8> {
    let functions = [
        (10, "JMCutoutFunction"),
        (11, "JMRoundFunction"),
        (12, "SEDirectEditFeatureAssocFunc"),
        (13, "JMSimplifiedBaseFeatureAssocCFunction"),
        (20, "JMSimplifiedBaseFeatureAssocCFunction"),
        (21, "JMSyncFlatFeatureAssocFunction"),
    ];
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let mut objects: Vec<_> = (1..=3).map(|id| object(id, 0, vec![0; 8])).collect();
    // The entry count stands at owner offset 33, after the 8-byte frame.
    let mut owner = vec![0; 40];
    owner[25..29].copy_from_slice(&bodies.to_le_bytes());
    objects.push(object(7, 3, owner));
    objects.extend(functions.map(|(id, function)| object(id, 1, part_body(function))));
    objects.push(object(5000, 2, navigator_body_sections(sections)));
    let classes = [
        "ReferencePlaneObject",
        "CLSID_JMPart",
        "FeatureNavigatorObject",
        "CLSID_JMPartOwner",
    ];
    let (cluster, map) = cluster_and_map(&objects);
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&classes, &[])),
    ])
}

const ORDERED: NavigatorSection<'_> = NavigatorSection {
    kind: 1,
    last: 11,
    entries: &[(1, 13), (0, 10), (0, 11)],
};
const SYNCHRONOUS: NavigatorSection<'_> = NavigatorSection {
    kind: 2,
    last: 12,
    entries: &[(0, 1), (0, 2), (0, 3), (0, 12)],
};
const FLAT: NavigatorSection<'_> = NavigatorSection {
    kind: 0,
    last: 21,
    entries: &[(1, 20), (0, 21)],
};

/// The timeline members and the rollback position of a decoded document.
fn timeline(
    result: &cadmpeg_ir::codec::DecodeResult,
) -> (
    &[cadmpeg_ir::design::refs::Member],
    Option<&cadmpeg_ir::design::container::Rollback>,
) {
    let cadmpeg_ir::design::container::Container::Ordered {
        members, rollback, ..
    } = &result.ir().design.containers[0]
    else {
        panic!("the timeline is an ordered container");
    };
    (members, rollback.as_ref())
}

fn feature(object: u32) -> cadmpeg_ir::design::refs::Member {
    cadmpeg_ir::design::refs::Member::Feature(crate::features::feature_id(object))
}

#[test]
fn navigator_sections_state_one_timeline_in_build_order() {
    use cadmpeg_ir::design::container::Rollback;
    for sections in [[ORDERED, SYNCHRONOUS, FLAT], [SYNCHRONOUS, ORDERED, FLAT]] {
        for (bodies, expected, empty) in [
            (0, vec![feature(10), feature(11)], 1),
            (1, vec![feature(12), feature(10), feature(11)], 0),
        ] {
            let result = decode(sectioned(&sections, bodies));
            assert_eq!(
                timeline(&result),
                (expected.as_slice(), Some(&Rollback::End))
            );
            for (code, count) in [
                ("feature.synchronous-empty-assumed", empty),
                ("feature.flat-section-unread", 1),
                ("feature.unlisted", 0),
                ("feature.storage-unread", 0),
                ("feature.navigator-tail-unread", 0),
            ] {
                assert_eq!(messages(&result, code).len(), count, "{code}");
            }
        }
    }
}

#[test]
fn the_ordered_section_states_the_rollback_position() {
    use cadmpeg_ir::design::container::Rollback;
    let ordered = NavigatorSection {
        last: 10,
        ..ORDERED
    };
    let result = decode(sectioned(&[ordered, SYNCHRONOUS, FLAT], 0));
    let (_, rollback) = timeline(&result);
    assert_eq!(rollback, Some(&Rollback::Before(feature(11))));
}

#[test]
fn a_rollback_at_a_section_object_that_is_not_an_item_keeps_its_position() {
    use cadmpeg_ir::design::container::Rollback;
    // The ordered section states no last feature, so the synchronous section
    // states the omitted direct-edit feature. The other ordered section states
    // its link entry.
    for last in [0, 13] {
        let ordered = NavigatorSection { last, ..ORDERED };
        let result = decode(sectioned(&[ordered, SYNCHRONOUS, FLAT], 0));
        let (_, rollback) = timeline(&result);
        assert_eq!(rollback, Some(&Rollback::Before(feature(10))), "{last}");
        assert!(messages(&result, "feature.rollback-unread").is_empty());
    }
}

#[test]
fn an_unknown_or_repeated_section_kind_leaves_the_navigator_unread() {
    let unknown = NavigatorSection { kind: 3, ..ORDERED };
    let repeated = NavigatorSection { kind: 1, ..FLAT };
    for sections in [
        [unknown, SYNCHRONOUS, FLAT],
        [ORDERED, SYNCHRONOUS, repeated],
    ] {
        let result = decode(sectioned(&sections, 0));
        assert!(result.ir().design.features.is_empty());
        assert_eq!(messages(&result, "feature.storage-unread").len(), 1);
    }
}

#[test]
fn a_design_body_without_a_creating_feature_is_charged() {
    let code = "feature.body-source-unread";
    let cases: [(&[Feature<'_>], &str, usize); 6] = [
        (&[], DESIGN, 1),
        (&[Feature::Other("CLSID_JProfile")], DESIGN, 1),
        (
            &[Feature::PartState("JMProtrusionFunction", 0x10)],
            DESIGN,
            1,
        ),
        (&[Feature::Part("JMProtrusionFunction")], DESIGN, 0),
        (&[Feature::Part("JMMysteryFunction")], DESIGN, 0),
        (&[], CONSTRUCTION, 0),
    ];
    for (features, role, expected) in cases {
        let partition = ("PARASOLID/STREAM0.P_B", role_partition(ROLE, role));
        let result = decode(feature_document_streams(features, None, &[], &[partition]));
        assert_eq!(result.ir().geometry.bodies.len(), 1);
        assert_eq!(messages(&result, code).len(), expected, "{role}");
    }
    let sketches = decode(feature_document_streams(
        &[Feature::Other("CLSID_JProfile")],
        None,
        &[],
        &[],
    ));
    assert!(messages(&sketches, code).is_empty());
}

#[test]
fn partitions_that_are_not_primary_are_charged() {
    let code = "partition.other-unread";
    let partition = |name| (name, role_partition(ROLE, DESIGN));
    let primary = decode(feature_document_streams(
        &[],
        None,
        &[],
        &[partition("PARASOLID/STREAM0.P_B")],
    ));
    assert!(messages(&primary, code).is_empty());

    let result = decode(feature_document_streams(
        &[],
        None,
        &[],
        &[
            partition("PARASOLID/STREAM0.P_B"),
            partition("PARASOLID/SKETCH.P_B"),
            partition("PARASOLID/STREAM0FLAT1.P_B"),
        ],
    ));
    assert_eq!(result.ir().geometry.bodies.len(), 1);
    let found = messages(&result, code);
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("PARASOLID/SKETCH.P_B"));
    assert!(found[0].contains("PARASOLID/STREAM0FLAT1.P_B"));
}
