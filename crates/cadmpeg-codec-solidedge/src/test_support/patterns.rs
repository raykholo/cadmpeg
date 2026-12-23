// SPDX-License-Identifier: Apache-2.0
//! Synthetic pattern and mirror documents (`docs/formats/solidedge.md` §8).

use super::{
    cluster_and_map, document, navigator_body, part_body, part_body_with_profile, profile_group,
    put_reals, put_words, type_table, Member2d, Object, ProfileFrame, DRESSUP_CLASSES,
};

/// The class names of a pattern document, by form.
const PATTERN_CLASSES: [&str; 21] = [
    DRESSUP_CLASSES[0],
    DRESSUP_CLASSES[1],
    DRESSUP_CLASSES[2],
    DRESSUP_CLASSES[3],
    DRESSUP_CLASSES[4],
    DRESSUP_CLASSES[5],
    DRESSUP_CLASSES[6],
    DRESSUP_CLASSES[7],
    DRESSUP_CLASSES[8],
    DRESSUP_CLASSES[9],
    DRESSUP_CLASSES[10],
    DRESSUP_CLASSES[11],
    DRESSUP_CLASSES[12],
    DRESSUP_CLASSES[13],
    DRESSUP_CLASSES[14],
    DRESSUP_CLASSES[15],
    DRESSUP_CLASSES[16],
    DRESSUP_CLASSES[17],
    DRESSUP_CLASSES[18],
    DRESSUP_CLASSES[19],
    "CLSID_JPattern2d",
];

/// The GUID that precedes the pattern parameters, in stored byte order.
const PATTERN_GUID: [u8; 16] = [
    0xc0, 0xee, 0x45, 0x01, 0x02, 0x16, 0xce, 0x11, 0xb7, 0xee, 0x08, 0x00, 0x36, 0x01, 0xe5, 0x3b,
];

/// The seed feature, the pattern group and the fast-pattern part.
const SEED: u32 = 10;
/// The second seed feature of a mirror of two seeds.
const SECOND_SEED: u32 = 13;
const GROUP: u32 = 11;
const FAST_PART: u32 = 12;
/// The profile group of the fast-pattern part, and its first member.
const PATTERN_SET: u32 = 100;
const FIRST_MEMBER: u32 = 200;
/// The mirror plane object.
const PLANE: u32 = 20;
/// The form of `CLSID_JPattern2d` in [`PATTERN_CLASSES`].
const PATTERN_2D_FORM: u16 = 20;
/// Bytes of a group object, the frame included.
const GROUP_LEN: usize = 341;

/// A pattern group. The seed feature is object 10 and the group is object 11.
pub(crate) struct PatternSpec<'a> {
    pub(crate) frame: &'a ProfileFrame,
    /// The seed identifier the group stores.
    pub(crate) seed: u32,
    /// The pattern kind word.
    pub(crate) kind: u32,
    pub(crate) counts: [u32; 2],
    pub(crate) steps: [f64; 2],
    /// The curves the pattern references, in order, after the pattern member.
    pub(crate) geometry: &'a [Member2d],
    /// Whether the parameter GUID is present.
    pub(crate) guid: bool,
}

/// The bytes after the frame of a `CLSID_JPattern2d` object that references
/// `references` objects by triples.
fn pattern_2d_body(spec: &PatternSpec<'_>) -> Vec<u8> {
    let mut object = vec![0_u8; 8 + 20];
    for index in 0..spec.geometry.len() {
        let id = FIRST_MEMBER + 1 + u32::try_from(index).unwrap();
        for word in [0x10_u32, 0x8000_0000, id] {
            object.extend_from_slice(&word.to_le_bytes());
        }
    }
    if spec.guid {
        object.extend_from_slice(&PATTERN_GUID);
    }
    let after = object.len();
    object.resize(after + 50, 0);
    object[after + 14..after + 18].copy_from_slice(&spec.kind.to_le_bytes());
    object[after + 26..after + 30].copy_from_slice(&spec.counts[0].to_le_bytes());
    object[after + 30..after + 34].copy_from_slice(&spec.counts[1].to_le_bytes());
    object[after + 34..after + 42].copy_from_slice(&spec.steps[0].to_le_bytes());
    object[after + 42..after + 50].copy_from_slice(&spec.steps[1].to_le_bytes());
    object.split_off(8)
}

fn group_body() -> Vec<u8> {
    vec![0_u8; GROUP_LEN - 8]
}

/// The lists of a mirror or smart-pattern group (§8.3).
struct GroupLists<'a> {
    function: &'a str,
    /// The occurrence counts. The group adds one occurrence less than their
    /// product.
    grid: [u32; 2],
    /// The seed count that the group stores.
    count: u32,
    seeds: &'a [u32],
    /// The result groups, the first ones of the added occurrences.
    results: &'a [u32],
    /// The object that the slot 68 bytes after the function name holds.
    operand: u32,
    /// Bytes from the function name to the list of picked features.
    picks_at: usize,
    picks: &'a [u32],
}

/// The body of the group that `lists` states.
fn listing_group_body(lists: &GroupLists<'_>) -> Vec<u8> {
    let occurrences = usize::try_from(lists.grid[0] * lists.grid[1]).unwrap();
    let mut group = vec![0_u8; 40 - 8];
    let mut push = |words: &[u32]| {
        for word in words {
            group.extend_from_slice(&word.to_le_bytes());
        }
    };
    push(&lists.grid);
    for index in 0..occurrences {
        // A flag, one counted label and its text.
        push(&[u32::from(index > 0), 1, 8, 0x4342_4128, 0x0031_3064]);
    }
    push(&[0, lists.count]);
    push(lists.seeds);
    let after_seeds = group.len() + 8;
    let added = occurrences - 1;
    group.resize(group.len() + 13 * added + 123, 0);
    put_words(
        &mut group,
        after_seeds + 5,
        &[u32::try_from(added).unwrap()],
    );
    for (index, result) in lists.results.iter().enumerate() {
        put_words(&mut group, after_seeds + 10 + 13 * index, &[*result]);
    }
    group.extend_from_slice(
        &u32::try_from(lists.function.len() + 1)
            .unwrap()
            .to_le_bytes(),
    );
    group.extend_from_slice(lists.function.as_bytes());
    group.push(0);
    let end = group.len() + 8;
    group.resize(group.len() + 400, 0);
    put_words(&mut group, end + 68, &[lists.operand]);
    put_words(&mut group, end + lists.picks_at, &list_words(lists.picks));
    group
}

/// The mirror group of `seeds` about the plane object `plane`, which names
/// the result group `result`.
fn mirror_body(seeds: &[u32], picks: &[u32], plane: u32, result: u32) -> Vec<u8> {
    listing_group_body(&GroupLists {
        function: "JMMirrorCopyFunction",
        grid: [2, 1],
        count: u32::try_from(seeds.len()).unwrap(),
        seeds,
        results: &[result],
        operand: plane,
        picks_at: 88,
        picks,
    })
}

/// The plane object [`PLANE`] at `point`.
fn plane_object(point: [f64; 3], normal: [f64; 3]) -> Object {
    let mut body = vec![0_u8; 61 - 8];
    put_reals(&mut body, 13, &point);
    put_reals(&mut body, 37, &normal);
    Object {
        id: PLANE,
        form: 0,
        flags: 0,
        body,
    }
}

/// The document of `objects` plus the seed feature, the group `group` and the
/// base planes, whose navigator lists the seed and the group.
fn assemble(group: Vec<u8>, extra: Vec<Object>) -> Vec<u8> {
    assemble_listed(group, extra, &[SEED, GROUP])
}

/// As [`assemble`], with a navigator that lists `listed`.
fn assemble_listed(group: Vec<u8>, extra: Vec<Object>, listed: &[u32]) -> Vec<u8> {
    assemble_with_classes(group, extra, listed, &PATTERN_CLASSES)
}

/// As [`assemble_listed`], with the class names `classes`.
fn assemble_with_classes(
    group: Vec<u8>,
    mut extra: Vec<Object>,
    listed: &[u32],
    classes: &[&str],
) -> Vec<u8> {
    let mut objects = Vec::new();
    for id in 1..=3 {
        objects.push(Object {
            id,
            form: 0,
            flags: 0,
            body: vec![0; 8],
        });
    }
    objects.push(Object {
        id: SEED,
        form: 1,
        flags: 0,
        body: part_body("JMProtrusionFunction"),
    });
    objects.push(Object {
        id: GROUP,
        form: 2,
        flags: 0,
        body: group,
    });
    objects.push(Object {
        id: 7,
        form: 3,
        flags: 0,
        body: vec![0; 8],
    });
    if listed.contains(&SECOND_SEED) {
        objects.push(Object {
            id: SECOND_SEED,
            form: 1,
            flags: 0,
            body: part_body("JMProtrusionFunction"),
        });
    }
    let mut listed = listed.to_vec();
    if extra.iter().any(|object| object.id == PLANE) {
        listed.push(PLANE);
    }
    objects.push(Object {
        id: 5000,
        form: 4,
        flags: 0,
        body: navigator_body([1, 2, 3], &listed),
    });
    objects.append(&mut extra);
    objects.sort_by_key(|object| object.id);
    let (cluster, map) = cluster_and_map(&objects);
    document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(classes, &[])),
    ])
}

/// The profile objects of a pattern: the profile group of the pattern part,
/// whose first member is the `CLSID_JPattern2d` object [`FIRST_MEMBER`].
pub(super) fn pattern_profile_objects(spec: &PatternSpec<'_>) -> Vec<Object> {
    let mut members = vec![Member2d::Constraint];
    members.extend(spec.geometry.iter().map(|member| match member {
        Member2d::Line(values) => Member2d::Line(*values),
        Member2d::Arc(values) => Member2d::Arc(*values),
        Member2d::DirectedArc(values, direction) => Member2d::DirectedArc(*values, *direction),
        _ => panic!("a pattern references lines and arcs"),
    }));
    let mut extra = profile_group(PATTERN_SET, spec.frame, 1, FIRST_MEMBER, &members);
    // The first member stands for the pattern object.
    for object in &mut extra {
        if object.id == FIRST_MEMBER {
            object.form = PATTERN_2D_FORM;
            object.body = pattern_2d_body(spec);
        }
    }
    extra
}

/// The class names of a pattern document, by form, and the identifier of the
/// pattern object.
pub(super) const fn pattern_class_names() -> [&'static str; 21] {
    PATTERN_CLASSES
}

/// The identifier of the `CLSID_JPattern2d` object of [`pattern_profile_objects`].
pub(super) const PATTERN_2D_OBJECT: u32 = FIRST_MEMBER;

/// A document with a pattern group over the seed feature.
pub(crate) fn pattern_document(spec: &PatternSpec<'_>) -> Vec<u8> {
    pattern_document_listing(spec, &[], &[])
}

/// As [`pattern_document`]. The pattern object stores the occurrence entries
/// `occurrences`, each with its two indices and its state, and the pattern
/// part lists `seeds` (§8.1). An empty slice stores no table or list.
pub(crate) fn pattern_document_listing(
    spec: &PatternSpec<'_>,
    occurrences: &[([u16; 2], u32)],
    seeds: &[u32],
) -> Vec<u8> {
    let mut group = group_body();
    put_words(&mut group, 106, &[FAST_PART]);
    put_words(&mut group, 337, &[spec.seed]);
    let mut extra = pattern_profile_objects(spec);
    if !occurrences.is_empty() {
        let object = extra
            .iter_mut()
            .find(|object| object.id == PATTERN_2D_OBJECT)
            .unwrap();
        // The parameters end 50 bytes after the GUID; the count is at 74.
        object.body.resize(object.body.len() + 24, 0);
        let count = u32::try_from(occurrences.len()).unwrap();
        object.body.extend_from_slice(&count.to_le_bytes());
        for (indices, state) in occurrences {
            for index in indices {
                object.body.extend_from_slice(&index.to_le_bytes());
            }
            for _ in 0..2 {
                object.body.extend_from_slice(&state.to_le_bytes());
            }
        }
    }
    let mut part = part_body_with_profile("JMFastPatternFunction", 68, PATTERN_SET + 1);
    if !seeds.is_empty() {
        let end = part_body("JMFastPatternFunction").len() + 8;
        part.resize(end - 8 + 128 + 20 * seeds.len(), 0);
        let count = u32::try_from(seeds.len()).unwrap();
        put_words(&mut part, end + 120, &[count, 0x8000_0000]);
        for (index, seed) in seeds.iter().enumerate() {
            put_words(&mut part, end + 128 + 20 * index, &[*seed]);
        }
    }
    extra.push(Object {
        id: FAST_PART,
        form: 1,
        flags: 0,
        body: part,
    });
    assemble(group, extra)
}

/// As [`pattern_document`], in the older group form with its later slots. The
/// pattern object has the class `class` and stores its parameters 8 bytes
/// earlier (§8.1).
pub(crate) fn older_pattern_document(spec: &PatternSpec<'_>, class: &str) -> Vec<u8> {
    let mut group = vec![0_u8; 343 - 8];
    put_words(&mut group, 107, &[FAST_PART]);
    put_words(&mut group, 339, &[spec.seed]);
    let mut extra = pattern_profile_objects(spec);
    for object in &mut extra {
        if object.id == PATTERN_2D_OBJECT {
            // The parameters are the last 50 bytes; their first 8 are unstated.
            let start = object.body.len() - 50;
            object.body.drain(start..start + 8);
            object.body.extend_from_slice(&[0; 8]);
        }
    }
    extra.push(Object {
        id: FAST_PART,
        form: 1,
        flags: 0,
        body: part_body_with_profile("JMFastPatternFunction", 68, PATTERN_SET + 1),
    });
    let mut classes = PATTERN_CLASSES;
    classes[usize::from(PATTERN_2D_FORM)] = class;
    assemble_with_classes(group, extra, &[SEED, GROUP], &classes)
}

/// The words of a counted object list: the header and one 20-byte entry for
/// each identifier.
fn list_words(ids: &[u32]) -> Vec<u32> {
    let mut words = vec![0x8000_0010, u32::try_from(ids.len()).unwrap(), 0x8000_0000];
    for id in ids {
        words.extend_from_slice(&[*id, 0, 0, 0, 0]);
    }
    words
}

/// A group that stores `function` in its own object. The group starts with one
/// counted label. Each slot is an offset after the function name and the words
/// at it.
fn function_group_body(function: &str, slots: &[(usize, &[u32])]) -> Vec<u8> {
    let mut group = vec![0_u8; 265 - 8];
    // A counted label: the count of labels, the byte count and the text.
    put_words(&mut group, 92, &[1, 8]);
    group[100 - 8..108 - 8].copy_from_slice(b"(aBcD01\0");
    group.extend_from_slice(&u32::try_from(function.len() + 1).unwrap().to_le_bytes());
    group.extend_from_slice(function.as_bytes());
    group.push(0);
    let end = group.len() + 8;
    group.resize(group.len() + 400, 0);
    for (after, words) in slots {
        put_words(&mut group, end + after, words);
    }
    group
}

/// A document with a smart-pattern group over the features `seeds`, with the
/// occurrence counts `grid`. Object 13 is a listed feature as well as object
/// 10.
pub(crate) fn smart_pattern_document(
    spec: &PatternSpec<'_>,
    seeds: &[u32],
    grid: [u32; 2],
) -> Vec<u8> {
    let group = listing_group_body(&GroupLists {
        function: "JMSmartPatternFunction",
        grid,
        count: u32::try_from(seeds.len()).unwrap(),
        seeds,
        results: &[],
        operand: PATTERN_SET + 1,
        picks_at: 116,
        picks: seeds,
    });
    assemble_listed(
        group,
        pattern_profile_objects(spec),
        &[SEED, SECOND_SEED, GROUP],
    )
}

/// The user-defined pattern group of [`user_group`].
pub(crate) const USER_GROUP: u32 = 14;

/// A user-defined pattern group whose members are `members`.
fn user_group(members: &[u32]) -> Object {
    Object {
        id: USER_GROUP,
        form: 2,
        flags: 0,
        body: function_group_body(
            "JMUserDefinedPatternFunction",
            &[(32, list_words(members).as_slice())],
        ),
    }
}

/// A document with a mirror of `seeds` and the user-defined pattern group
/// [`USER_GROUP`] of `members`. The navigator lists both groups and the
/// features 10 and 13.
pub(crate) fn mirror_of_user_pattern_document(seeds: &[u32], members: &[u32]) -> Vec<u8> {
    assemble_listed(
        mirror_body(seeds, &[], PLANE, 0),
        vec![
            user_group(members),
            plane_object([0.02, 0.0, 0.0], [1.0, 0.0, 0.0]),
        ],
        &[SEED, SECOND_SEED, USER_GROUP, GROUP],
    )
}

/// A document with a fast mirror whose group stores no seed at offset 337. The
/// mirror part lists one user-defined pattern group, whose members are
/// `members`.
pub(crate) fn listed_fast_mirror_document(members: &[u32]) -> Vec<u8> {
    let mut group = vec![0_u8; 277 - 8];
    put_words(&mut group, 125, &[FAST_PART]);
    let mut part = part_body_with_profile("JMFastMirrorFunction", 68, PLANE);
    let end = part_body("JMFastMirrorFunction").len() + 8;
    part.resize(part.len() + 100, 0);
    put_words(&mut part, end + 88, &list_words(&[USER_GROUP]));
    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    assemble_listed(
        group,
        vec![
            Object {
                id: FAST_PART,
                form: 1,
                flags: 0,
                body: part,
            },
            user_group(members),
            Object {
                id: PLANE,
                form: 0,
                flags: 0,
                body: plane,
            },
        ],
        &[SEED, SECOND_SEED, GROUP],
    )
}

/// A mirror group.
pub(crate) struct MirrorSpec<'a> {
    /// The seed count the group stores.
    pub(crate) count: u32,
    /// The stored seed identifiers. Object 13 is a listed
    /// feature as well as object 10.
    pub(crate) seeds: &'a [u32],
    /// The point and normal of the plane object, in metres, or `None` for a
    /// group that names no plane.
    pub(crate) plane: Option<([f64; 3], [f64; 3])>,
}

/// A document with a mirror group over the seed feature.
pub(crate) fn mirror_document(spec: &MirrorSpec<'_>) -> Vec<u8> {
    let listed: &[u32] = if spec.seeds.contains(&SECOND_SEED) {
        &[SEED, SECOND_SEED, GROUP]
    } else {
        &[SEED, GROUP]
    };
    mirror_document_listing(spec, listed)
}

/// As [`mirror_document`], with a navigator that lists `listed`.
pub(crate) fn mirror_document_listing(spec: &MirrorSpec<'_>, listed: &[u32]) -> Vec<u8> {
    let group = listing_group_body(&GroupLists {
        function: "JMMirrorCopyFunction",
        grid: [2, 1],
        count: spec.count,
        seeds: spec.seeds,
        results: &[],
        operand: spec.plane.map_or(0, |_| PLANE),
        picks_at: 88,
        picks: spec.seeds,
    });
    let extra = spec
        .plane
        .map(|(point, normal)| plane_object(point, normal))
        .into_iter()
        .collect();
    assemble_listed(group, extra, listed)
}

pub(crate) fn fast_mirror_document(seed: u32, part_form: u16, plane_form: u16) -> Vec<u8> {
    let mut group = group_body();
    put_words(&mut group, 106, &[FAST_PART]);
    put_words(&mut group, 337, &[seed]);
    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    assemble(
        group,
        vec![
            Object {
                id: FAST_PART,
                form: part_form,
                flags: 0,
                body: part_body_with_profile("JMFastMirrorFunction", 68, PLANE),
            },
            Object {
                id: PLANE,
                form: plane_form,
                flags: 0,
                body: plane,
            },
        ],
    )
}

/// The mirror of [`mirror_of_mirror_document`] that names feature copies.
pub(crate) const SECOND_MIRROR: u32 = 14;
/// The first of the feature copies of [`mirror_of_mirror_document`]. The
/// copy of seed `k` is this identifier plus `k`.
pub(crate) const FIRST_COPY: u32 = 30;
/// The copy list of the first mirror of [`mirror_of_mirror_document`].
const COPY_LIST: u32 = 15;

/// A document with two mirror groups. Object 11 mirrors `first_seeds` and
/// names a copy list of class form `list_form` that names one unlisted part
/// for each seed. Object 14 mirrors `second_seeds`. The navigator lists
/// `listed`.
pub(crate) fn mirror_of_mirror_document(
    first_seeds: &[u32],
    second_seeds: &[u32],
    list_form: u16,
    listed: &[u32],
) -> Vec<u8> {
    let copies = (FIRST_COPY..).take(first_seeds.len()).collect::<Vec<_>>();
    let mut list = vec![0_u8; 164 + 37 * copies.len() - 8];
    for (index, &copy) in copies.iter().enumerate() {
        put_words(&mut list, 58 + 22 * copies.len() + 15 * index, &[copy]);
    }
    let mut extra = vec![
        Object {
            id: SECOND_MIRROR,
            form: 2,
            flags: 0,
            body: mirror_body(second_seeds, &[], PLANE, 0),
        },
        Object {
            id: COPY_LIST,
            form: list_form,
            flags: 0,
            body: list,
        },
        plane_object([0.02, 0.0, 0.0], [1.0, 0.0, 0.0]),
    ];
    extra.extend(copies.into_iter().map(|id| Object {
        id,
        form: 1,
        flags: 0,
        body: part_body("JMCutoutFunction"),
    }));
    assemble_listed(
        mirror_body(first_seeds, first_seeds, PLANE, COPY_LIST),
        extra,
        listed,
    )
}

/// The two groups that a [`CopiedSeedSpec`] document lists before its mirror.
pub(crate) const SOURCES: [u32; 2] = [14, 17];
/// The result groups of [`SOURCES`], one for each added occurrence.
const SOURCE_RESULTS: [[u32; 2]; 2] = [[40, 41], [42, 43]];
/// The unlisted parts that the result groups of [`SOURCES`] can name.
pub(crate) const COPIES: [u32; 2] = [15, 16];

/// A mirror group whose seeds can name the unlisted parts [`COPIES`].
pub(crate) struct CopiedSeedSpec<'a> {
    pub(crate) seeds: &'a [u32],
    pub(crate) picks: &'a [u32],
    /// The parts that each result group of each source names. A source adds
    /// one occurrence for each result group, at most two, and has as many
    /// seeds as its first result group has parts.
    pub(crate) results: [&'a [&'a [u32]]; 2],
    /// The function of the source groups.
    pub(crate) source_function: &'a str,
    /// The function of the parts [`COPIES`].
    pub(crate) copy_function: &'a str,
}

/// A document that lists the features 10 and 13, the groups [`SOURCES`] and
/// the mirror group 11 that `spec` states.
pub(crate) fn copied_seed_document(spec: &CopiedSeedSpec<'_>) -> Vec<u8> {
    let mut extra = vec![plane_object([0.02, 0.0, 0.0], [1.0, 0.0, 0.0])];
    extra.extend(COPIES.map(|id| Object {
        id,
        form: 1,
        flags: 0,
        body: part_body(spec.copy_function),
    }));
    for ((source, ids), results) in SOURCES.into_iter().zip(SOURCE_RESULTS).zip(spec.results) {
        let seeds = &[SEED, SECOND_SEED][..results[0].len()];
        extra.push(Object {
            id: source,
            form: 2,
            flags: 0,
            body: listing_group_body(&GroupLists {
                function: spec.source_function,
                grid: [u32::try_from(results.len()).unwrap() + 1, 1],
                count: u32::try_from(seeds.len()).unwrap(),
                seeds,
                results: &ids[..results.len()],
                operand: PLANE,
                picks_at: 88,
                picks: seeds,
            }),
        });
        for (id, parts) in ids.into_iter().zip(results) {
            let mut body = vec![0_u8; 120 - 8];
            for (index, part) in parts.iter().enumerate() {
                put_words(&mut body, 80 + 15 * index, &[*part]);
            }
            extra.push(Object {
                id,
                form: 2,
                flags: 0,
                body,
            });
        }
    }
    assemble_listed(
        mirror_body(spec.seeds, spec.picks, PLANE, 0),
        extra,
        &[SEED, SECOND_SEED, SOURCES[0], SOURCES[1], GROUP],
    )
}
