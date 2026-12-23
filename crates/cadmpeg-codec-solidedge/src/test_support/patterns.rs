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
    let [first, second] = spec.counts;
    let total = first * second;
    object.resize(after + 78 + 12 * usize::try_from(total).unwrap(), 0);
    object[after + 74..after + 78].copy_from_slice(&total.to_le_bytes());
    for k in 0..total {
        let at = after + 78 + 12 * usize::try_from(k).unwrap();
        for (offset, index) in [(0, k / second), (2, k % second)] {
            let index = u16::try_from(index).unwrap();
            object[at + offset..at + offset + 2].copy_from_slice(&index.to_le_bytes());
        }
    }
    object[after + 14..after + 18].copy_from_slice(&spec.kind.to_le_bytes());
    object[after + 26..after + 30].copy_from_slice(&spec.counts[0].to_le_bytes());
    object[after + 30..after + 34].copy_from_slice(&spec.counts[1].to_le_bytes());
    object[after + 34..after + 42].copy_from_slice(&spec.steps[0].to_le_bytes());
    object[after + 42..after + 50].copy_from_slice(&spec.steps[1].to_le_bytes());
    object.split_off(8)
}

/// Set both suppression words of the table entries `entries` in the body of a
/// pattern object whose parameters start at the object offset `base`.
fn suppress(body: &mut [u8], base: usize, entries: &[usize]) {
    for entry in entries {
        put_words(body, base + 78 + 12 * entry + 4, &[1, 1]);
    }
}

/// A smart-pattern group over `seeds` whose occurrence records give `made` for
/// the grid of `spec`, and whose pattern object has the table entries
/// `suppressed`. `made` is the flag of each record.
pub(crate) fn recorded_smart_pattern_document(
    spec: &PatternSpec<'_>,
    seeds: &[u32],
    made: &[u32],
    suppressed: &[usize],
) -> Vec<u8> {
    let mut extra = pattern_profile_objects(spec);
    for object in &mut extra {
        if object.id == FIRST_MEMBER {
            let at = parameters_start(&object.body) + 8;
            suppress(&mut object.body, at, suppressed);
        }
    }
    let listed = [SEED, SECOND_SEED, GROUP];
    assemble_listed(recorded_group(spec, seeds, made, &[]), extra, &listed)
}

/// The offset after the parameter GUID in the body of a pattern object.
fn parameters_start(body: &[u8]) -> usize {
    body.windows(PATTERN_GUID.len())
        .rposition(|window| window == PATTERN_GUID)
        .unwrap()
        + PATTERN_GUID.len()
}

/// The body of a smart-pattern group over `seeds` with the occurrence flags
/// `made`. A result list of `results` follows the records unless it is empty.
fn recorded_group(spec: &PatternSpec<'_>, seeds: &[u32], made: &[u32], results: &[u32]) -> Vec<u8> {
    let [first, second] = spec.counts;
    let mut records = vec![0_u8; 48 - 8];
    put_words(&mut records, 40, &spec.counts);
    for (k, &flag) in (0..first * second).zip(made) {
        let label = format!("OccR{}C{}\0", k / second, k % second);
        for word in [flag, 1, u32::try_from(label.len()).unwrap()] {
            records.extend_from_slice(&word.to_le_bytes());
        }
        records.extend_from_slice(label.as_bytes());
    }
    if !results.is_empty() {
        let list = records.len() + 8;
        records.resize(records.len() + 10 + 13 * results.len(), 0);
        put_words(
            &mut records,
            list + 5,
            &[u32::try_from(results.len()).unwrap()],
        );
        for (index, &id) in results.iter().enumerate() {
            put_words(&mut records, list + 10 + 13 * index, &[id]);
        }
    }
    let words = list_words(seeds);
    // The name follows the records; its object offset is not fixed.
    let start = records.len().max(100);
    records.resize(start, 0);
    push_name(&mut records, "JMSmartPatternFunction");
    // The end of the name as an object offset.
    let end = records.len() + 8;
    records.resize(end + 116 + 4 * words.len() - 8, 0);
    put_words(&mut records, end + 68, &[PATTERN_SET + 1]);
    put_words(&mut records, end + 116, &words);
    records
}

/// The smart-pattern group of [`chained_smart_pattern`].
pub(crate) const CHAINED_GROUP: u32 = GROUP;

/// A smart pattern in a predecessor chain (§4.2).
pub(crate) struct ChainedPattern<'a> {
    /// Each part of the chain and the part before it.
    pub(crate) chain: &'a [(u32, u32)],
    /// The part before the first created part, as the group states it.
    pub(crate) previous: u32,
    pub(crate) seeds: &'a [u32],
    /// The flag of each occurrence record.
    pub(crate) made: &'a [u32],
    /// The suppressed entries of the older occurrence table.
    pub(crate) suppressed: &'a [usize],
    /// The result list of the group.
    pub(crate) results: &'a [u32],
    /// Each result group and the parts that it lists.
    pub(crate) holders: &'a [(u32, &'a [u32])],
}

/// The objects of a document with older class names and no navigator, whose
/// smart pattern is `group` with the layout of `spec`.
pub(crate) fn chained_smart_pattern(
    spec: &PatternSpec<'_>,
    group: &ChainedPattern<'_>,
) -> Vec<Object> {
    let mut body = recorded_group(spec, group.seeds, group.made, group.results);
    let name = b"JMSmartPatternFunction\0";
    let end = body
        .windows(name.len())
        .position(|window| window == name)
        .unwrap()
        + name.len()
        + 8;
    put_words(&mut body, end + 40, &[group.previous]);
    let mut objects = vec![Object {
        id: GROUP,
        form: 2,
        flags: 0,
        body,
    }];
    for &(id, previous) in group.chain {
        let mut body = part_body("JMCutoutFunction");
        let slot = body.len() + 40;
        body.resize(slot + 4, 0);
        put_words(&mut body, slot + 8, &[previous]);
        objects.push(Object {
            id,
            form: 1,
            flags: 0,
            body,
        });
    }
    for &(id, parts) in group.holders {
        let mut body = vec![0; 90 + 13 * parts.len()];
        put_words(&mut body, 93, &[u32::try_from(parts.len()).unwrap()]);
        for (index, &part) in parts.iter().enumerate() {
            put_words(&mut body, 98 + 13 * index, &[part]);
        }
        objects.push(Object {
            id,
            form: 2,
            flags: 0,
            body,
        });
    }
    let mut profile = pattern_profile_objects(spec);
    for object in &mut profile {
        if object.id == PATTERN_2D_OBJECT {
            older_parameters(&mut object.body, spec.counts, group.suppressed);
        }
    }
    objects.append(&mut profile);
    objects
}

/// The class names of [`chained_smart_pattern`], by form.
pub(crate) fn chained_pattern_classes() -> Vec<&'static str> {
    let mut classes = super::legacy::classes(&PATTERN_CLASSES);
    classes[usize::from(PATTERN_2D_FORM)] = "Rectangular Pattern Object";
    classes
}

/// Change the parameters in the body of a pattern object to the older form: each
/// field stands 8 bytes earlier, and the occurrence table has 8-byte entries
/// (§8.1). The entries `suppressed` state a suppressed occurrence.
fn older_parameters(body: &mut Vec<u8>, counts: [u32; 2], suppressed: &[usize]) {
    let start = parameters_start(body);
    // The first 8 bytes of the parameters are unstated.
    body.drain(start..start + 8);
    body.truncate(start + 54);
    // The two words before the entries have no known meaning.
    for word in [1_u32, 1] {
        body.extend_from_slice(&word.to_le_bytes());
    }
    for (entry, k) in (0..counts[0] * counts[1]).enumerate() {
        for index in [k / counts[1], k % counts[1]] {
            body.extend_from_slice(&u16::try_from(index).unwrap().to_le_bytes());
        }
        body.extend_from_slice(&u32::from(suppressed.contains(&entry)).to_le_bytes());
    }
}

fn group_body() -> Vec<u8> {
    vec![0_u8; GROUP_LEN - 8]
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
    let mut group = group_body();
    put_words(&mut group, 106, &[FAST_PART]);
    put_words(&mut group, 337, &[spec.seed]);
    let mut extra = pattern_profile_objects(spec);
    extra.push(Object {
        id: FAST_PART,
        form: 1,
        flags: 0,
        body: part_body_with_profile("JMFastPatternFunction", 68, PATTERN_SET + 1),
    });
    assemble(group, extra)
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

/// A document with a smart-pattern group over the features `seeds`. Object 13
/// is a listed feature as well as object 10.
pub(crate) fn smart_pattern_document(spec: &PatternSpec<'_>, seeds: &[u32]) -> Vec<u8> {
    let group = function_group_body(
        "JMSmartPatternFunction",
        &[
            (68, [PATTERN_SET + 1].as_slice()),
            (116, list_words(seeds).as_slice()),
        ],
    );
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
    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    assemble_listed(
        mirror_body(seeds, 0),
        vec![
            user_group(members),
            Object {
                id: PLANE,
                form: 0,
                flags: 0,
                body: plane,
            },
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

/// As [`pattern_document`], in the older group form with its later slots. The
/// pattern object has the class `class` and the older parameters (§8.1), whose
/// entries `suppressed` state a suppressed occurrence.
pub(crate) fn older_pattern_document(
    spec: &PatternSpec<'_>,
    class: &str,
    suppressed: &[usize],
) -> Vec<u8> {
    let mut group = vec![0_u8; 343 - 8];
    put_words(&mut group, 107, &[FAST_PART]);
    put_words(&mut group, 339, &[spec.seed]);
    let mut extra = pattern_profile_objects(spec);
    for object in &mut extra {
        if object.id == PATTERN_2D_OBJECT {
            older_parameters(&mut object.body, spec.counts, suppressed);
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

/// A mirror group.
pub(crate) struct MirrorSpec<'a> {
    /// The seed count the group stores.
    pub(crate) count: u32,
    /// The seed identifiers stored from offset 96. Object 13 is a listed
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
    let mut group = group_body();
    put_words(&mut group, 92, &[spec.count]);
    put_words(&mut group, 96, spec.seeds);
    let mut extra = Vec::new();
    if let Some((point, normal)) = spec.plane {
        let at = 325 + 4 * usize::try_from(spec.count).unwrap();
        put_words(&mut group, at, &[PLANE]);
        let mut body = vec![0_u8; 61 - 8];
        put_reals(&mut body, 13, &point);
        put_reals(&mut body, 37, &normal);
        extra.push(Object {
            id: PLANE,
            form: 0,
            flags: 0,
            body,
        });
    }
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

/// The body of a mirror group with `seeds` about [`PLANE`], which names the
/// copy list `copies`. Zero names no list.
fn mirror_body(seeds: &[u32], copies: u32) -> Vec<u8> {
    let mut group = group_body();
    let shift = 4 * seeds.len();
    put_words(&mut group, 92, &[u32::try_from(seeds.len()).unwrap()]);
    put_words(&mut group, 96, seeds);
    put_words(&mut group, 106 + shift, &[copies]);
    put_words(&mut group, 325 + shift, &[PLANE]);
    group
}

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
    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    let mut extra = vec![
        Object {
            id: SECOND_MIRROR,
            form: 2,
            flags: 0,
            body: mirror_body(second_seeds, 0),
        },
        Object {
            id: COPY_LIST,
            form: list_form,
            flags: 0,
            body: list,
        },
        Object {
            id: PLANE,
            form: 0,
            flags: 0,
            body: plane,
        },
    ];
    extra.extend(copies.into_iter().map(|id| Object {
        id,
        form: 1,
        flags: 0,
        body: part_body("JMCutoutFunction"),
    }));
    assemble_listed(mirror_body(first_seeds, COPY_LIST), extra, listed)
}

/// The pattern group of [`mirrored_pattern_document`].
pub(crate) const FAST_GROUP: u32 = 14;

/// A document with a fast pattern, group [`FAST_GROUP`], whose part lists
/// `pattern_seeds`, or with a `smart` pattern in that group, and a mirror of `mirror_seeds` about the plane x = 20 mm.
/// The fast-pattern part is object 12. `suppressed` are the table entries of the
/// pattern object that state a suppressed occurrence. The navigator lists the features
/// 10 and 13, the pattern group and the mirror group 11.
pub(crate) fn mirrored_pattern_document(
    spec: &PatternSpec<'_>,
    pattern_seeds: &[u32],
    mirror_seeds: &[u32],
    suppressed: &[usize],
    smart: bool,
) -> Vec<u8> {
    let mut group = group_body();
    put_words(&mut group, 106, &[FAST_PART]);
    put_words(&mut group, 337, &[spec.seed]);
    let mut part = part_body_with_profile("JMFastPatternFunction", 68, PATTERN_SET + 1);
    let name = b"JMFastPatternFunction\0";
    let end = part
        .windows(name.len())
        .position(|window| window == name)
        .unwrap()
        + name.len()
        + 8;
    let words = list_words(pattern_seeds);
    part.resize(part.len().max(end + 116 + 4 * words.len() - 8), 0);
    put_words(&mut part, end + 116, &words);
    if smart {
        group = function_group_body(
            "JMSmartPatternFunction",
            &[(68, [PATTERN_SET + 1].as_slice()), (116, words.as_slice())],
        );
    }
    let mut extra = pattern_profile_objects(spec);
    for object in &mut extra {
        if object.id == FIRST_MEMBER {
            // The 8 frame bytes precede the body.
            let at = object
                .body
                .windows(PATTERN_GUID.len())
                .rposition(|window| window == PATTERN_GUID)
                .unwrap()
                + PATTERN_GUID.len()
                + 8;
            suppress(&mut object.body, at, suppressed);
        }
    }
    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    extra.extend([
        Object {
            id: FAST_PART,
            form: 1,
            flags: 0,
            body: part,
        },
        Object {
            id: FAST_GROUP,
            form: 2,
            flags: 0,
            body: group,
        },
        Object {
            id: PLANE,
            form: 0,
            flags: 0,
            body: plane,
        },
    ]);
    assemble_listed(
        mirror_body(mirror_seeds, 0),
        extra,
        &[SEED, SECOND_SEED, FAST_GROUP, GROUP],
    )
}

/// The first listed group that a [`copied_seed_document`] states. The second
/// is the next one that the slice gives.
pub(crate) const SOURCES: [u32; 2] = [14, 17];
/// The first copy-list object of each source. Occurrence `k` adds `k`.
const SOURCE_LISTS: [u32; 2] = [60, 80];

/// A smart-pattern group whose copies a mirror can name.
pub(crate) struct CopySource<'a> {
    /// The occurrence counts.
    pub(crate) grid: [u32; 2],
    /// The seed count that the group stores.
    pub(crate) seeds: u32,
    /// The unlisted parts that each copy list names.
    pub(crate) copies: &'a [&'a [u32]],
}

/// A mirror whose seeds can name feature copies.
pub(crate) struct CopiedSeedSpec<'a> {
    /// The seed identifiers of the mirror, object 11.
    pub(crate) seeds: &'a [u32],
    /// The features that the mirror lists as picked.
    pub(crate) picks: &'a [u32],
    /// The groups [`SOURCES`], at most two.
    pub(crate) sources: &'a [CopySource<'a>],
    /// The function of the copied parts.
    pub(crate) copy_function: &'a str,
}

/// The class identifier of a copy list, in stored byte order.
const COPY_LIST_CLASS: [u8; 16] = [
    0x60, 0x96, 0xdd, 0x92, 0xb4, 0x37, 0xce, 0x11, 0xab, 0x4f, 0x08, 0x00, 0x36, 0x01, 0xc6, 0xeb,
];

/// The body of the group that `source` states, whose copy lists are the
/// objects from `first_list`.
fn source_body(source: &CopySource<'_>, first_list: u32) -> Vec<u8> {
    let lists = (first_list..).take(source.copies.len()).collect::<Vec<_>>();
    let grid = source.grid;
    // Each occurrence record of 20 bytes after the second moves the lists.
    let shift = 20 * (usize::try_from(grid[0] * grid[1]).unwrap() - 2);
    let seeds = usize::try_from(source.seeds).unwrap();
    let first = 106 + 4 * seeds + shift;
    let mut group = vec![0_u8; first + 13 * lists.len() - 8];
    put_words(&mut group, 40, &grid);
    for k in 0..grid[0] * grid[1] {
        let at = 48 + 20 * usize::try_from(k).unwrap();
        put_words(&mut group, at, &[u32::from(k != 0), 1, 8]);
        let label = format!("OccR{}C{}\0", k / grid[1], k % grid[1]);
        group[at + 4..at + 12].copy_from_slice(label.as_bytes());
    }
    put_words(&mut group, 92 + shift, &[source.seeds]);
    put_words(
        &mut group,
        first - 5,
        &[u32::try_from(lists.len()).unwrap()],
    );
    for (index, &list) in lists.iter().enumerate() {
        put_words(&mut group, first + 13 * index, &[list]);
    }
    push_name(&mut group, "JMSmartPatternFunction");
    group
}

/// Append the counted function name `function`.
fn push_name(group: &mut Vec<u8>, function: &str) {
    group.extend_from_slice(&u32::try_from(function.len() + 1).unwrap().to_le_bytes());
    group.extend_from_slice(function.as_bytes());
    group.push(0);
}

/// A document that lists the features 10 and 13, the groups [`SOURCES`] that
/// `spec` states and the mirror group 11.
pub(crate) fn copied_seed_document(spec: &CopiedSeedSpec<'_>) -> Vec<u8> {
    let shift = 4 * spec.seeds.len();
    // The function name ends 68 bytes before the plane identifier.
    let end = 325 + shift - 68;
    let name = b"JMMirrorCopyFunction\0";
    let picks = list_words(spec.picks);
    let mut mirror = vec![0_u8; end + 88 + 4 * picks.len() - 8];
    put_words(&mut mirror, 92, &[u32::try_from(spec.seeds.len()).unwrap()]);
    put_words(&mut mirror, 96, spec.seeds);
    put_words(&mut mirror, 325 + shift, &[PLANE]);
    put_words(
        &mut mirror,
        end - name.len() - 4,
        &[u32::try_from(name.len()).unwrap()],
    );
    mirror[end - name.len() - 8..end - 8].copy_from_slice(name);
    put_words(&mut mirror, end + 88, &picks);

    let mut plane = vec![0; 61 - 8];
    put_reals(&mut plane, 13, &[0.02, 0.0, 0.0]);
    put_reals(&mut plane, 37, &[1.0, 0.0, 0.0]);
    let mut extra = vec![Object {
        id: PLANE,
        form: 0,
        flags: 0,
        body: plane,
    }];
    let mut parts = std::collections::BTreeSet::new();
    for ((source, id), first_list) in spec.sources.iter().zip(SOURCES).zip(SOURCE_LISTS) {
        extra.push(Object {
            id,
            form: 2,
            flags: 0,
            body: source_body(source, first_list),
        });
        for (list, copies) in (first_list..).zip(source.copies) {
            let mut body = vec![0_u8; 80 + 15 * copies.len() - 8];
            for (index, &part) in copies.iter().enumerate() {
                put_words(&mut body, 80 + 15 * index, &[part]);
                parts.insert(part);
            }
            body.extend_from_slice(&COPY_LIST_CLASS);
            body.extend_from_slice(&[0; 4]);
            extra.push(Object {
                id: list,
                form: 2,
                flags: 0,
                body,
            });
        }
    }
    parts.extend(spec.seeds.iter().filter(|&&id| id >= FIRST_COPY));
    extra.extend(parts.into_iter().map(|id| Object {
        id,
        form: 1,
        flags: 0,
        body: part_body(spec.copy_function),
    }));
    let mut listed = vec![SEED, SECOND_SEED];
    listed.extend(SOURCES.into_iter().take(spec.sources.len()));
    listed.push(GROUP);
    assemble_listed(mirror, extra, &listed)
}
