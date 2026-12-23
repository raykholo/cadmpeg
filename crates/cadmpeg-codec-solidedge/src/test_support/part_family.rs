// SPDX-License-Identifier: Apache-2.0
//! Parts that hold a family of parts (§4.4).

use super::{
    extent_objects, feature_with_streams, legacy, ExtentForm, Member2d, Object, ProfileFrame, Slot,
    Slots, EXTENT_CLASSES,
};

/// The extrusion of the document.
pub(crate) const FEATURE: u32 = 10;
/// The `CLSID_JDim` that the depth slot of the extrusion names.
pub(crate) const DEPTH: u32 = 402;
/// A `Double Value Object` that no feature names.
pub(crate) const FREE: u32 = 450;
/// The value of [`FREE`] in the document.
pub(crate) const FREE_VALUE: f64 = 0.004;

const OPENING_GUID: [u8; 16] = [
    0xC0, 0x63, 0x7E, 0x2E, 0xC2, 0xB3, 0xCE, 0x11, 0xBC, 0x4D, 0x08, 0x00, 0x36, 0x4E, 0x0C, 0x02,
];
const CLOSING_GUID: [u8; 16] = [
    0xFD, 0x51, 0xAC, 0xC5, 0x3F, 0x63, 0xA9, 0x45, 0x8E, 0x78, 0x86, 0x77, 0xF8, 0x28, 0xA0, 0xFB,
];

/// One member of the family.
#[derive(Clone, Copy)]
pub(crate) struct Member<'a> {
    pub(crate) object: u32,
    pub(crate) name: &'a str,
    pub(crate) suppressed: &'a [u32],
    pub(crate) values: &'a [(u32, f64)],
}

fn words(bytes: &mut Vec<u8>, values: &[u32]) {
    for value in values {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
}

fn length(count: usize) -> u32 {
    u32::try_from(count).unwrap()
}

fn units(name: &str) -> Vec<u8> {
    name.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// A text led by its count of code units.
fn counted(bytes: &mut Vec<u8>, name: &str) {
    let text = units(name);
    words(bytes, &[length(text.len() / 2)]);
    bytes.extend_from_slice(&text);
}

/// The `FamilyMembers` stream of `members`.
pub(crate) fn member_list(members: &[Member<'_>]) -> Vec<u8> {
    let mut bytes = Vec::new();
    words(&mut bytes, &[1, length(members.len())]);
    for member in members {
        let name = units(member.name);
        words(&mut bytes, &[1, 4, member.object, length(name.len())]);
        bytes.extend_from_slice(&name);
        words(&mut bytes, &[2]);
    }
    bytes
}

/// The bytes after the frame of a member object.
pub(crate) fn member_body(member: &Member<'_>) -> Vec<u8> {
    let mut body = Vec::new();
    words(&mut body, &[0x0001_0001, length(member.suppressed.len())]);
    for &feature in member.suppressed {
        let document = units("part");
        words(&mut body, &[3, length(document.len())]);
        body.extend_from_slice(&document);
        words(&mut body, &[12]);
        body.extend_from_slice(b"DesignModel\0");
        words(&mut body, &[11]);
        body.extend_from_slice(&[4, 2, 1]);
        words(&mut body, &[7, feature]);
    }
    words(&mut body, &[0, 1]);
    body.extend_from_slice(&OPENING_GUID);
    words(&mut body, &[0, 1]);
    body.extend_from_slice(&[0x11; 14]);
    counted(&mut body, "1/1/2000");
    counted(&mut body, "10:00");
    body.extend_from_slice(&[0x22; 38]);
    words(&mut body, &[length(member.values.len())]);
    for (object, value) in member.values {
        words(&mut body, &[1, *object]);
        body.extend_from_slice(&value.to_le_bytes());
    }
    words(&mut body, &[0, 1]);
    body.extend_from_slice(&CLOSING_GUID);
    body.extend_from_slice(&[0x33; 24]);
    body
}

/// A part with one square extrusion of `depth` metres, the variable
/// [`FREE`], the objects of `members` and the member list `list`.
pub(crate) fn document(depth: f64, members: &[Member<'_>], list: Vec<u8>) -> Vec<u8> {
    let frame = ProfileFrame {
        origin: [0.0, 0.0, 0.0],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    };
    let square = [
        Member2d::Line([0.0, 0.0, 0.01, 0.0]),
        Member2d::Line([0.01, 0.0, 0.01, 0.01]),
        Member2d::Line([0.01, 0.01, 0.0, 0.01]),
        Member2d::Line([0.0, 0.01, 0.0, 0.0]),
    ];
    let slots = Slots {
        kind: Slot::Double(13.0),
        side: Slot::Double(2.0),
        third: Slot::Dim(depth),
        angle: Slot::Empty,
    };
    let form = ExtentForm {
        first_member: 200,
        profile_side: Slot::Empty,
        classes: &EXTENT_CLASSES,
        profile: legacy::ProfileForm::Current,
    };
    let (body, mut extra, mut classes) =
        extent_objects("JMProtrusionFunction", &frame, &square, slots, &form);
    let member_form = u16::try_from(classes.len()).unwrap();
    classes.extend(["CLSID_JMFamilyOfPartsMember", "Name Manager object"]);
    extra.push(Object {
        id: FREE,
        form: 14,
        flags: 0,
        body: FREE_VALUE.to_le_bytes().to_vec(),
    });
    let mut names = 2_u32.to_le_bytes().to_vec();
    for (id, name) in [(DEPTH, "FiniteDepth"), (FREE, "Free")] {
        words(&mut names, &[id]);
        counted(&mut names, name);
        words(&mut names, &[2, 1]);
    }
    extra.push(Object {
        id: 451,
        form: member_form + 1,
        flags: 0,
        body: names,
    });
    extra.extend(members.iter().map(|member| Object {
        id: member.object,
        form: member_form,
        flags: 0,
        body: member_body(member),
    }));
    feature_with_streams(body, extra, &classes, &[("FamilyMembers", list)])
}
