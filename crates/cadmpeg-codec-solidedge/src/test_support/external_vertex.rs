// SPDX-License-Identifier: Apache-2.0
//! The site object and the stored names of an external vertex reference
//! (§6.2).

use super::Object;

/// The names that an external vertex reference stores, and the parts of the
/// layout that a test can break.
#[derive(Clone, Copy)]
pub(crate) struct ExternalNames {
    /// The text of the site object, with everything after its path.
    pub(crate) assembly: &'static str,
    /// The path of the document that holds the vertex.
    pub(crate) document: &'static str,
    /// The occurrence names of that document and of the part.
    pub(crate) occurrences: [&'static str; 2],
    /// The word before each occurrence name.
    pub(crate) present: [u32; 2],
    /// The bytes after the last name.
    pub(crate) rest: &'static [u8],
    /// The form of the site object.
    pub(crate) site_form: u16,
}

/// The form of a `CLSID_JReverseSite` in [`super::EXTENT_CLASSES`].
pub(crate) const REVERSE_SITE_FORM: u16 = 20;

fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

fn counted(text: &str) -> Vec<u8> {
    let units = u32::try_from(text.encode_utf16().count()).unwrap();
    let mut bytes = units.to_le_bytes().to_vec();
    bytes.extend(utf16(text));
    bytes
}

impl ExternalNames {
    /// The bytes that follow the point record of the reference.
    pub(crate) fn after_point(&self) -> Vec<u8> {
        let mut bytes = vec![0_u8; 12];
        bytes[4..8].copy_from_slice(&0x1234_u32.to_le_bytes());
        bytes.extend(counted(self.document));
        for (present, name) in self.present.into_iter().zip(self.occurrences) {
            bytes.extend(present.to_le_bytes());
            bytes.extend(counted(name));
        }
        bytes.extend(self.rest);
        bytes
    }

    /// The site object with identifier `id`.
    pub(crate) fn site(&self, id: u32) -> Object {
        let mut body = vec![0_u8; 12 - 8];
        body.extend(utf16(self.assembly));
        Object {
            id,
            form: self.site_form,
            flags: 0,
            body,
        }
    }
}
