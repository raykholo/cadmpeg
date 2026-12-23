// SPDX-License-Identifier: Apache-2.0
//! Synthetic assemblies with a multi-part feature (`docs/formats/solidedge.md`
//! §9.19).

use super::assembly::assembly_document_with_objects;
use super::{
    cluster_and_map, part_body_state, profile_2d_body, profile_body, put_reals, put_words,
    type_table, words_bytes, Object, OccurrenceSpec, ProfileFrame, SiteSpec,
};

/// The multi-part feature object.
pub(crate) const FEATURE: u32 = 100;
/// The profile object of the assembly.
pub(crate) const PROFILE: u32 = 102;
/// The feature object of the embedded document.
pub(crate) const EMBEDDED_FEATURE: u32 = 70;
const ENGINE: u32 = 101;
const FIRST_LINE: u32 = 104;
const FIRST_VALUE: u32 = 110;
const OTHER_VALUE: u32 = 120;
const EMBEDDED_PROFILE: u32 = 71;
const EMBEDDED_VALUE: u32 = 80;
const EMBEDDED_DEPTH: u32 = 90;
const FIRST_PART: u32 = 95;
/// The site of the referenced part and the site of the embedded document.
const PART_SITE: u32 = 10;
const EMBEDDED_SITE: u32 = 40;

/// The classes of the objects of a multi-part feature.
const CLASSES: [&str; 6] = [
    "CLSID_JAsmMultiPartFeature",
    "CLSID_JReferenceEngine",
    "CLSID_JProfile",
    "CLSID_JProfile2d",
    "CLSID_JLine2d",
    "CLSID_JDoubleValue",
];
const EMBEDDED_CLASSES: [&str; 4] = [
    "CLSID_JMWeldFeature",
    "CLSID_JProfile",
    "CLSID_JDoubleValue",
    "CLSID_JMPart",
];

/// An assembly of the occurrences 20 and 21 with one multi-part feature.
pub(crate) struct MultiPartSpec {
    pub(crate) function: &'static str,
    /// The extent kind, the side and the profile side of the operand pairs.
    pub(crate) values: [Option<f64>; 3],
    /// The same values in the slots of the embedded feature.
    pub(crate) slots: [Option<f64>; 3],
    /// The depth of the embedded feature, in metres.
    pub(crate) depth: Option<f64>,
    /// The key of one more operand pair.
    pub(crate) other_key: Option<u32>,
    /// The state word of each part that the embedded feature creates.
    pub(crate) parts: Vec<u32>,
    /// The function name of these parts.
    pub(crate) part_function: &'static str,
    /// The occurrence objects that the items name.
    pub(crate) occurrences: Vec<u32>,
    /// The origin of the profile of the embedded document, in metres.
    pub(crate) embedded_origin: [f64; 3],
    /// Whether the site storage holds the embedded document.
    pub(crate) embedded: bool,
    /// The number of bytes of the feature object to keep.
    pub(crate) keep: Option<usize>,
}

impl Default for MultiPartSpec {
    fn default() -> Self {
        let through_both = [Some(16.0), Some(6.0), Some(1.0)];
        Self {
            function: "JMWeldExtrudedCutoutFunction",
            values: through_both,
            slots: through_both,
            depth: None,
            other_key: None,
            parts: Vec::new(),
            part_function: "JMCutoutFunction",
            occurrences: vec![20, 21],
            embedded_origin: [0.0; 3],
            embedded: true,
            keep: None,
        }
    }
}

fn frame(origin: [f64; 3]) -> ProfileFrame {
    ProfileFrame {
        origin,
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    }
}

fn counted(bytes: &[u8]) -> Vec<u8> {
    let mut out = words_bytes(&[u32::try_from(bytes.len()).unwrap()]);
    out.extend_from_slice(bytes);
    out
}

fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// The bytes after the frame of a multi-part feature named `Cut 1`.
pub(crate) fn multi_part_body(occurrences: &[u32], pairs: &[(u32, u32)]) -> Vec<u8> {
    let count = u32::try_from(occurrences.len()).unwrap() + 1;
    let mut body = words_bytes(&[0, count, ENGINE, 0, 4]);
    body.extend(counted(&utf16("JAsmEmbeddedOccurrencesManager")));
    body.extend(counted(&words_bytes(&[ENGINE])));
    body.extend(counted(&words_bytes(&[60])));
    body.extend(counted(&words_bytes(&[257, EMBEDDED_FEATURE])));
    for &id in occurrences {
        body.extend(words_bytes(&[id, 0, 2]));
        body.extend(counted(&utf16("References")));
        body.extend(counted(&words_bytes(&[id])));
    }
    body.extend(words_bytes(&[u32::try_from(pairs.len()).unwrap()]));
    for &(key, object) in pairs {
        body.extend(words_bytes(&[key, object]));
    }
    body.extend(words_bytes(&[5]));
    body.extend(utf16("Cut 1"));
    body.extend([0; 12]);
    body
}

/// The bytes at the end of an embedded feature that creates `parts`.
pub(crate) fn part_list(parts: &[u32]) -> Vec<u8> {
    let mut list = words_bytes(&[1, u32::try_from(parts.len()).unwrap()]);
    list.extend(words_bytes(parts));
    list.extend([0; 16]);
    list
}

/// The bytes after the frame of the embedded feature.
fn embedded_body(spec: &MultiPartSpec) -> Vec<u8> {
    let mut body = vec![0; 160];
    let mut name = spec.function.as_bytes().to_vec();
    name.push(0);
    body.extend(counted(&name));
    let end = body.len() + 8;
    body.resize(body.len() + 304, 0);
    put_words(&mut body, end + 72, &[EMBEDDED_PROFILE]);
    for (id, (after, slot)) in (EMBEDDED_VALUE..).zip([100, 128, 156].iter().zip(spec.slots)) {
        if slot.is_some() {
            put_words(&mut body, end + after, &[id]);
        }
    }
    if spec.depth.is_some() {
        put_words(&mut body, end + 184, &[EMBEDDED_DEPTH]);
    }
    let parts: Vec<u32> = (FIRST_PART..).zip(&spec.parts).map(|(id, _)| id).collect();
    body.extend(part_list(&parts));
    body
}

fn object(id: u32, form: usize, body: Vec<u8>) -> Object {
    Object {
        id,
        form: u16::try_from(form).unwrap(),
        flags: 0,
        body,
    }
}

fn values(first: u32, form: usize, values: [Option<f64>; 3]) -> impl Iterator<Item = Object> {
    (first..)
        .zip(values)
        .filter_map(move |(id, value)| Some(object(id, form, value?.to_le_bytes().to_vec())))
}

/// The assembly that `spec` describes. Its profile is one line along the x
/// axis of the frame.
pub(crate) fn multi_part_document(spec: &MultiPartSpec) -> Vec<u8> {
    let mut pairs: Vec<(u32, u32)> = [4, 5, 17]
        .into_iter()
        .zip(FIRST_VALUE..)
        .zip(spec.values)
        .filter(|(_, value)| value.is_some())
        .map(|(pair, _)| pair)
        .collect();
    pairs.push((2, PROFILE));
    pairs.extend(spec.other_key.map(|key| (key, OTHER_VALUE)));
    let mut feature = multi_part_body(&spec.occurrences, &pairs);
    if let Some(keep) = spec.keep {
        feature.truncate(keep);
    }
    let mut line = vec![0; 42 - 8];
    put_reals(&mut line, 10, &[0.0, 0.0, 0.1, 0.0]);
    let members = PROFILE + 1;
    // The form of an object here is the place of its class in `CLASSES`.
    let mut objects = vec![
        object(FEATURE, 0, feature),
        object(ENGINE, 1, words_bytes(&[EMBEDDED_SITE, 0])),
        object(PROFILE, 2, profile_body(&frame([0.0; 3]), members, 0)),
        object(members, 3, profile_2d_body(&[FIRST_LINE])),
        object(FIRST_LINE, 4, line),
        object(OTHER_VALUE, 5, 0.25_f64.to_le_bytes().to_vec()),
    ];
    objects.extend(values(FIRST_VALUE, 5, spec.values));

    let mut inner = vec![
        object(EMBEDDED_FEATURE, 0, embedded_body(spec)),
        object(
            EMBEDDED_PROFILE,
            1,
            profile_body(&frame(spec.embedded_origin), 0, 0),
        ),
    ];
    inner.extend(values(EMBEDDED_VALUE, 2, spec.slots));
    inner.extend(
        spec.depth
            .map(|depth| object(EMBEDDED_DEPTH, 2, depth.to_le_bytes().to_vec())),
    );
    inner.extend(
        (FIRST_PART..)
            .zip(&spec.parts)
            .map(|(id, state)| object(id, 3, part_body_state(spec.part_function, *state))),
    );
    let (cluster, map) = cluster_and_map(&inner);
    let streams = [
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", type_table(&EMBEDDED_CLASSES, &[])),
    ];
    let streams = streams
        .into_iter()
        .filter(|_| spec.embedded)
        .map(|(name, bytes)| (format!("JSite{EMBEDDED_SITE}/{name}"), bytes))
        .collect();
    let site = |id, links| SiteSpec {
        id,
        links,
        long: [None; 2],
    };
    assembly_document_with_objects(
        &[20, 21].map(|id| OccurrenceSpec::at_identity(id, PART_SITE)),
        &[
            site(PART_SITE, Some(["C:\\x\\a.par", "a.par"])),
            site(EMBEDDED_SITE, None),
        ],
        &CLASSES,
        objects,
        streams,
    )
}
