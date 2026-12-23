// SPDX-License-Identifier: Apache-2.0
//! Synthetic assemblies with a multi-part feature (`docs/formats/solidedge.md`
//! §9.19).

use super::assembly::assembly_document_with_objects;
use super::{words_bytes, Object, OccurrenceSpec, SiteSpec};

/// The multi-part feature object.
pub(crate) const FEATURE: u32 = 100;
/// The feature object of the embedded document.
pub(crate) const EMBEDDED_FEATURE: u32 = 70;
const ENGINE: u32 = 101;
/// The site of the referenced part and the site of the embedded document.
const PART_SITE: u32 = 10;
const EMBEDDED_SITE: u32 = 40;

/// The operand pairs of the feature.
pub(crate) const PAIRS: [(u32, u32); 4] = [(4, 110), (5, 111), (17, 112), (2, 102)];

/// The classes of the objects of a multi-part feature.
const CLASSES: [&str; 2] = ["CLSID_JAsmMultiPartFeature", "CLSID_JReferenceEngine"];

/// An assembly of the occurrences 20 and 21 with one multi-part feature.
pub(crate) struct MultiPartSpec {
    /// The occurrence objects that the items name.
    pub(crate) occurrences: Vec<u32>,
    /// The number of bytes of the feature object to keep.
    pub(crate) keep: Option<usize>,
}

impl Default for MultiPartSpec {
    fn default() -> Self {
        Self {
            occurrences: vec![20, 21],
            keep: None,
        }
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

/// The assembly that `spec` describes.
pub(crate) fn multi_part_document(spec: &MultiPartSpec) -> Vec<u8> {
    let mut feature = multi_part_body(&spec.occurrences, &PAIRS);
    if let Some(keep) = spec.keep {
        feature.truncate(keep);
    }
    // The form of an object here is the place of its class in `CLASSES`.
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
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
        vec![
            object(FEATURE, 0, feature),
            object(ENGINE, 1, words_bytes(&[EMBEDDED_SITE, 0])),
        ],
    )
}
