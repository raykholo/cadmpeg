// SPDX-License-Identifier: Apache-2.0
//! Synthetic extent and profile-run documents (`docs/formats/solidedge.md` §6.1).

use super::{
    feature_with_groups, feature_with_streams, legacy, part_body_with_profile, profile_2d_body,
    profile_group, put_reals, put_words, Member2d, Object, ProfileFrame,
};

/// The class names of [`extent_document`], by form.
pub(crate) const EXTENT_CLASSES: [&str; 20] = [
    "ReferencePlaneObject",
    "CLSID_JMPart",
    "CLSID_JMGroup",
    "CLSID_JMPartOwner",
    "FeatureNavigatorObject",
    "CLSID_JProfileSet",
    "CLSID_JProfile",
    "CLSID_JProfile2d",
    "CLSID_JLine2d",
    "CLSID_JCircle2d",
    "CLSID_JArc2d",
    "CLSID_JKeyPoint2d",
    "CLSID_JConstraint2d",
    "CLSID_JPatternProfile",
    "Double Value Object",
    "CLSID_JDim",
    "CLSID_JMRefAxis",
    "CLSID_JMKeyPointExtent",
    "CLSID_JMTopologyProxy",
    "CLSID_JExtRefObject",
];

/// An object a feature's parameter slot names.
#[derive(Clone, Copy)]
pub(crate) enum Slot {
    /// A key-point extent that names a vertex proxy with a model point in metres.
    KeyPoint([f64; 3]),
    /// An external reference with an optional stored vertex point.
    ExternalKeyPoint(Option<[f64; 3]>),
    /// The slot holds `0`.
    Empty,
    /// A `Double Value Object` with this value.
    Double(f64),
    /// A `CLSID_JDim` with this value, in the layout with `p` = 148.
    Dim(f64),
    /// A `CLSID_JDim` with this value, in the layout with `p` = 144.
    DimCompact(f64),
    DimPrefix {
        target_offset: usize,
        value: f64,
    },
    /// A `CLSID_JDim` of `length` bytes with its target at `target` and the
    /// repeated target at `repeat`.
    DimLegacy {
        length: usize,
        target: usize,
        repeat: usize,
        value: f64,
    },
    /// A `CLSID_JDim` whose repeated target differs from its target.
    DimBroken(f64),
    /// A `CLSID_JMRefAxis` through `point` along `direction`.
    Axis {
        point: [f64; 3],
        direction: [f64; 3],
    },
}

/// The four parameter slots of a feature (§6.1).
#[derive(Clone, Copy)]
pub(crate) struct Slots {
    pub(crate) kind: Slot,
    pub(crate) side: Slot,
    /// The depth or the axis.
    pub(crate) third: Slot,
    pub(crate) angle: Slot,
}

/// The first identifier of the slot objects of [`extent_document`].
pub(super) const SLOT_OBJECT: u32 = 400;
/// The profile set of [`extent_document`].
pub(crate) const EXTENT_SET: u32 = 100;

/// The bytes after the frame of a `CLSID_JDim` with `p`, the target and its
/// repeat, and the value (§7.1).
fn dim_body(p: usize, target: u32, repeat: u32, value: f64) -> Vec<u8> {
    let mut body = vec![0_u8; p + 62 - 8];
    put_words(&mut body, p - 4, &[1, target]);
    put_words(&mut body, p + 50, &[repeat]);
    put_reals(&mut body, p + 54, &[value]);
    body
}

pub(super) fn slot_object(id: u32, slot: Slot) -> Option<Object> {
    let (form, body) = match slot {
        Slot::KeyPoint(_) | Slot::ExternalKeyPoint(_) => {
            let mut body = vec![0_u8; 360 - 8];
            put_words(&mut body, 200, &[id + 1000]);
            (17, body)
        }
        Slot::Empty => return None,
        Slot::Double(value) => (14, value.to_le_bytes().to_vec()),
        Slot::Dim(value) => (15, dim_body(148, 7, 7, value)),
        Slot::DimCompact(value) => (15, dim_body(144, 7, 7, value)),
        Slot::DimPrefix {
            target_offset,
            value,
        } => (15, dim_body(target_offset, 7, 7, value)),
        Slot::DimLegacy {
            length,
            target,
            repeat,
            value,
        } => {
            let mut body = vec![0_u8; length - 8];
            put_words(&mut body, target - 4, &[1, 7]);
            put_words(&mut body, repeat, &[7]);
            put_reals(&mut body, repeat + 4, &[value]);
            (15, body)
        }
        Slot::DimBroken(value) => (15, dim_body(148, 7, 8, value)),
        Slot::Axis { point, direction } => {
            let mut body = vec![0_u8; 61 - 8];
            body[12 - 8] = 3;
            put_reals(&mut body, 13, &point);
            put_reals(&mut body, 37, &direction);
            (16, body)
        }
    };
    Some(Object {
        id,
        form,
        flags: 0,
        body,
    })
}

/// [`extent_document`] of an extent between two planes, each a point in
/// metres and a normal.
pub(crate) fn limit_plane_document(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    planes: [([f64; 3], [f64; 3]); 2],
) -> Vec<u8> {
    limit_extent_document(function, frame, members, planes, EndLimits::PLANE, 1)
}

/// The side and the end operands of [`limit_extent_document`]. `face` holds the
/// end-face topology proxy object, frame included.
#[derive(Clone, Copy)]
pub(crate) struct EndLimits<'a> {
    /// The side value, or `None` for an empty side slot.
    pub(crate) side: Option<f64>,
    pub(crate) plane: bool,
    pub(crate) face: Option<&'a [u8]>,
}

/// A topology proxy object of `entity_kind`, frame included. It states the body
/// identifier `key`, the geometry record count `count`, and the concatenated
/// `records`, each a geometry class identifier and its record (§7.6).
pub(crate) fn topology_proxy(entity_kind: u8, key: u32, count: u32, records: &[u8]) -> Vec<u8> {
    let mut bytes = vec![0_u8; 34];
    bytes[16] = 0xc8;
    bytes[17] = entity_kind;
    bytes[21..25].copy_from_slice(&key.to_le_bytes());
    bytes.extend(count.to_le_bytes());
    bytes.extend([0_u8; 5]);
    bytes.extend(records);
    bytes
}

/// A planar (`14`) or cylindrical (`23`) face record with its geometry class
/// identifier. Its point is `origin` in metres, its axis is +Z and its radius
/// vector is `radius` along +X.
pub(crate) fn face_record(kind: u8, origin: [f64; 3], radius: f64) -> Vec<u8> {
    let class: [u8; 6] = if kind == 14 {
        [0x76, 0xe3, 0xfe, 0x7c, 0x16, 0x3a]
    } else {
        [0xbe, 0xda, 0xbe, 0x91, 0x16, 0x3a]
    };
    let mut bytes = class.to_vec();
    bytes.extend([0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02]);
    bytes.push(kind);
    for value in origin
        .into_iter()
        .chain([0.0, 0.0, 1.0])
        .chain([radius, 0.0, 0.0])
    {
        bytes.extend(value.to_le_bytes());
    }
    bytes
}

impl EndLimits<'_> {
    pub(crate) const PLANE: Self = Self {
        side: Some(2.0),
        plane: true,
        face: None,
    };
}

pub(crate) fn limit_extent_document(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    planes: [([f64; 3], [f64; 3]); 2],
    limits: EndLimits<'_>,
    count: usize,
) -> Vec<u8> {
    let mut body = part_body_with_profile(function, 72, EXTENT_SET + 1);
    let base = body.len() - 72 - 4;
    let end = base + 20 * (count - 1);
    body.resize(end + 304, 0);
    let mut extra = Vec::new();
    for index in 0..count {
        let set = EXTENT_SET + u32::try_from(index).unwrap() * 1000;
        let at = base + 72 + 20 * index;
        body[at..at + 4].copy_from_slice(&(set + 1).to_le_bytes());
        extra.extend(profile_group(set, frame, 1, set + 100, members));
    }
    let mut classes = EXTENT_CLASSES.to_vec();
    number_profile_classes(&mut extra, &mut classes);
    for (after, id, value) in [
        (100, SLOT_OBJECT, Some(15.0)),
        (128, SLOT_OBJECT + 3, limits.side),
    ] {
        let Some(value) = value else { continue };
        body[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
        extra.extend(slot_object(id, Slot::Double(value)));
    }
    for (id, after, (point, normal)) in [
        (SLOT_OBJECT + 1, 268, planes[0]),
        (SLOT_OBJECT + 2, 296, planes[1]),
    ] {
        if after == 296 && !limits.plane {
            continue;
        }
        body[end + after..end + after + 4].copy_from_slice(&id.to_le_bytes());
        let mut plane = vec![0_u8; 61 - 8];
        put_reals(&mut plane, 13, &point);
        put_reals(&mut plane, 37, &normal);
        extra.push(Object {
            id,
            form: 0,
            flags: 0,
            body: plane,
        });
    }
    if let Some(face) = limits.face {
        let id = SLOT_OBJECT + 4;
        body[end + 240..end + 244].copy_from_slice(&id.to_le_bytes());
        extra.push(Object {
            id,
            form: 18,
            flags: 0,
            body: face.get(8..).unwrap_or_default().to_vec(),
        });
    }
    feature_with_groups(body, extra, &classes)
}

/// A document with one feature of `function` whose profile is a group of
/// `members` on `frame` and whose slots hold `slots`. The feature is object
/// 10.
pub(crate) fn extent_document(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    slots: Slots,
) -> Vec<u8> {
    extent_document_with_streams(function, frame, members, slots, &[])
}

/// [`extent_document`] with the streams `streams` beside the cluster.
pub(crate) fn extent_document_with_streams(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    slots: Slots,
    streams: &[(&str, Vec<u8>)],
) -> Vec<u8> {
    extent_document_with_profile_side(function, frame, 200, members, slots, Slot::Empty, streams)
}

/// Adds to `classes` the classes that a profile group numbers by another class
/// list than [`EXTENT_CLASSES`], and renumbers their `objects`.
pub(super) fn number_profile_classes(objects: &mut [Object], classes: &mut Vec<&str>) {
    for (code, class) in [
        (14, "CLSID_JBspCurve2d"),
        (17, "CLSID_JHole2d"),
        (18, "Elliptical Arc Object"),
    ] {
        let index = classes.len();
        let mut used = false;
        for object in objects.iter_mut().filter(|object| object.form == code) {
            object.form = index.try_into().unwrap();
            used = true;
        }
        if used {
            classes.push(class);
        }
    }
}

/// How [`extent_document_in_form`] stores its profile and its classes.
struct ExtentForm<'a> {
    first_member: u32,
    profile_side: Slot,
    classes: &'a [&'a str],
    profile: legacy::ProfileForm,
}

pub(crate) fn extent_document_with_profile_side(
    function: &str,
    frame: &ProfileFrame,
    first_member: u32,
    members: &[Member2d],
    slots: Slots,
    profile_side: Slot,
    streams: &[(&str, Vec<u8>)],
) -> Vec<u8> {
    let form = ExtentForm {
        first_member,
        profile_side,
        classes: &EXTENT_CLASSES,
        profile: legacy::ProfileForm::Current,
    };
    extent_document_in_form(function, frame, members, slots, streams, &form)
}

pub(super) fn extent_document_with_classes(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    slots: Slots,
    streams: &[(&str, Vec<u8>)],
    classes: &[&str],
    profile: legacy::ProfileForm,
) -> Vec<u8> {
    let form = ExtentForm {
        first_member: 200,
        profile_side: Slot::Empty,
        classes,
        profile,
    };
    extent_document_in_form(function, frame, members, slots, streams, &form)
}

fn extent_document_in_form(
    function: &str,
    frame: &ProfileFrame,
    members: &[Member2d],
    slots: Slots,
    streams: &[(&str, Vec<u8>)],
    form: &ExtentForm<'_>,
) -> Vec<u8> {
    let mut body = part_body_with_profile(function, 72, EXTENT_SET + 1);
    let end = body.len() - 72 - 4;
    body.resize(end + 216 + 4, 0);
    let mut classes = form.classes.to_vec();
    let mut extra = profile_group(EXTENT_SET, frame, 1, form.first_member, members);
    number_profile_classes(&mut extra, &mut classes);
    if !matches!(form.profile, legacy::ProfileForm::Current) {
        let profile = extra
            .iter_mut()
            .find(|object| object.id == EXTENT_SET + 1)
            .unwrap();
        profile.body = legacy::profile_body(frame, EXTENT_SET + 2, 1);
        if matches!(form.profile, legacy::ProfileForm::WrongMarkers) {
            put_words(&mut profile.body, 300, &[0]);
        }
        if matches!(form.profile, legacy::ProfileForm::Both) {
            put_words(&mut profile.body, 127, &[EXTENT_SET + 2]);
            put_words(&mut profile.body, 148, &[EXTENT_SET + 3]);
            extra.push(Object {
                id: EXTENT_SET + 3,
                form: 7,
                flags: 0,
                body: profile_2d_body(&[]),
            });
        }
    }
    let table = [
        (100, slots.kind),
        (128, slots.side),
        (184, slots.third),
        (212, slots.angle),
        (156, form.profile_side),
    ];
    for (index, (after, slot)) in table.into_iter().enumerate() {
        let id = SLOT_OBJECT + u32::try_from(index).unwrap();
        if let Some(object) = slot_object(id, slot) {
            let at = end + after;
            body[at..at + 4].copy_from_slice(&id.to_le_bytes());
            extra.push(object);
            if matches!(slot, Slot::KeyPoint(_) | Slot::ExternalKeyPoint(_)) {
                let point = match slot {
                    Slot::KeyPoint(point) | Slot::ExternalKeyPoint(Some(point)) => Some(point),
                    _ => None,
                };
                let mut proxy = vec![0_u8; 16];
                if let Some(point) = point {
                    proxy.extend_from_slice(&[0x72, 0xc7, 0xd4, 0x1d, 0x15, 0x3a]);
                    proxy
                        .extend_from_slice(&[0xce, 0x11, 0x9a, 0x5e, 0x08, 0, 0x36, 0x9b, 0x41, 2]);
                    for value in point {
                        proxy.extend_from_slice(&value.to_le_bytes());
                    }
                }
                extra.push(Object {
                    id: id + 1000,
                    form: if matches!(slot, Slot::ExternalKeyPoint(_)) {
                        19
                    } else {
                        18
                    },
                    flags: 0,
                    body: proxy,
                });
            }
        }
    }
    feature_with_streams(body, extra, &classes, streams)
}

/// A feature of `count` profiles. Profile `broken` has a frame without a
/// normal, which does not read.
pub(crate) fn multi_profile_extent_document(
    function: &str,
    count: usize,
    duplicate: bool,
    broken: Option<usize>,
    profile_side: Slot,
    depth: Slot,
) -> Vec<u8> {
    let circle = |x| Member2d::Circle([x, 0.0, 0.001]);
    multi_profile_document_of(
        function,
        count,
        duplicate,
        broken,
        [profile_side, depth],
        circle,
    )
}

/// The document of [`multi_profile_extent_document`] with the slots
/// `[profile side, depth]`, where profile `n` holds `member` at `n` centimetres.
pub(crate) fn multi_profile_document_of(
    function: &str,
    count: usize,
    duplicate: bool,
    broken: Option<usize>,
    [profile_side, depth]: [Slot; 2],
    member: fn(f64) -> Member2d,
) -> Vec<u8> {
    let profiles = (0..count)
        .map(|index| {
            let frame = ProfileFrame {
                origin: [0.0, 0.0, 0.0],
                normal: if broken == Some(index) {
                    [0.0; 3]
                } else {
                    [0.0, 0.0, 1.0]
                },
                x_axis: [1.0, 0.0, 0.0],
            };
            let at = f64::from(u32::try_from(index).unwrap()) * 0.01;
            (frame, vec![member(at)])
        })
        .collect::<Vec<_>>();
    profile_run_document(function, &profiles, duplicate, profile_side, depth)
}

/// The profile object of the profile at `index` of [`profile_run_document`].
pub(crate) fn run_profile(index: usize) -> u32 {
    101 + u32::try_from(index).unwrap() * 1000
}

/// A finite feature with the given profiles, each a frame and its members.
/// With `duplicate`, the last entry names the first profile again.
pub(crate) fn profile_run_document(
    function: &str,
    profiles: &[(ProfileFrame, Vec<Member2d>)],
    duplicate: bool,
    profile_side: Slot,
    depth: Slot,
) -> Vec<u8> {
    let count = profiles.len();
    let mut body = part_body_with_profile(function, 72, run_profile(0));
    let end = body.len() - 72 - 4;
    let shift = 20 * (count - 1);
    body.resize(end + shift + 216 + 4, 0);
    let mut extra = Vec::new();
    for (index, (frame, members)) in profiles.iter().enumerate() {
        let set = run_profile(index) - 1;
        let profile = if duplicate && index == count - 1 {
            run_profile(0)
        } else {
            set + 1
        };
        let at = end + 72 + 20 * index;
        body[at..at + 4].copy_from_slice(&profile.to_le_bytes());
        extra.extend(profile_group(set, frame, 1, set + 100, members));
    }
    for (index, (after, slot)) in [
        (100, Slot::Double(13.0)),
        (128, Slot::Double(2.0)),
        (156, profile_side),
        (184, depth),
    ]
    .into_iter()
    .enumerate()
    {
        let id = SLOT_OBJECT + u32::try_from(index).unwrap();
        if let Some(object) = slot_object(id, slot) {
            let at = end + after + shift;
            body[at..at + 4].copy_from_slice(&id.to_le_bytes());
            extra.push(object);
        }
    }
    feature_with_groups(body, extra, &EXTENT_CLASSES)
}

/// A feature of `count` readable profiles whose profile-side slot stores
/// `profile_side`.
pub(crate) fn multi_profile_extent_with_side(
    function: &str,
    count: usize,
    duplicate: bool,
    depth: Slot,
    profile_side: Slot,
) -> Vec<u8> {
    multi_profile_extent_document(function, count, duplicate, None, profile_side, depth)
}
