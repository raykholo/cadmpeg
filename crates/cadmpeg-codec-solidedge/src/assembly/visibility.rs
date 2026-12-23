// SPDX-License-Identifier: Apache-2.0
//! The display states and the styles of `IOT/Default`
//! (`docs/formats/solidedge.md` §9.12).
//!
//! The stream is a form word and one root node. The members of the root node
//! are records of the document's occurrences; the members of a nested node are
//! objects of the referenced document and state none of them.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;

use super::HIDDEN_FLAG;
use crate::layout::{
    visibility_header, visibility_placement, visibility_property, visibility_record,
};

/// The form whose nodes store no property table and whose records store no
/// reserved word.
const FORM_SHORT: u32 = 1;
/// The form whose nodes store a property table.
const FORM_PROPERTIES: u32 = 2;
/// The flag of a node; a record without it is an entry.
const NODE_FLAG: u32 = 0x8000_0000;
/// The flag of an entry whose first word after the head is its style word.
const STYLE_FLAG: u32 = 0x1;
/// The flag of an entry with one more style word, whose use is not known.
const SECOND_STYLE_FLAG: u32 = 0x0008_0000;
/// The flag of an entry with a placement block after its head and words.
const PLACEMENT_FLAG: u32 = 0x8000;
/// The two words that open a placement block of one placement.
const PLACEMENT_HEAD: [u32; 2] = [1, 1];

/// What the stream states about the occurrences of the document.
#[derive(Debug, Default, PartialEq, Eq)]
pub(super) struct Visibility {
    pub(super) hidden: BTreeSet<u32>,
    /// The style words of the occurrences that have a style of their own.
    pub(super) styles: BTreeMap<u32, u32>,
    /// The number of occurrences with a second style word.
    pub(super) second_styles: usize,
    /// The number of style words of the objects of referenced documents.
    pub(super) nested_styles: usize,
    /// The form word, where it is not [`FORM_PROPERTIES`].
    pub(super) assumed_form: Option<u32>,
}

struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
    short: bool,
}

impl Reader<'_> {
    fn word(&mut self) -> Option<u32> {
        let word = View::u32_le_at(self.bytes, self.at)?;
        self.at = self.at.checked_add(4)?;
        Some(word)
    }

    /// The flags and the object of the record at the cursor.
    fn head(&mut self) -> Option<(u32, u32)> {
        let flags = self.word()?;
        if !self.short {
            self.at = self
                .at
                .checked_add(visibility_record::OCCURRENCE - visibility_record::RESERVED)?;
        }
        Some((flags, self.word()?))
    }

    /// The style word and the second style word that `flags` adds after the
    /// head of an entry. The cursor moves to the end of the entry.
    fn entry_data(&mut self, flags: u32) -> Option<[Option<u32>; 2]> {
        let mut styles = [None; 2];
        for (style, flag) in styles.iter_mut().zip([STYLE_FLAG, SECOND_STYLE_FLAG]) {
            if flags & flag != 0 {
                *style = Some(self.word()?);
            }
        }
        if flags & PLACEMENT_FLAG != 0 {
            let start = self.at;
            if [self.word()?, self.word()?] != PLACEMENT_HEAD {
                return None;
            }
            self.at = start.checked_add(visibility_placement::LEN)?;
            self.bytes.get(start..self.at)?;
        }
        Some(styles)
    }

    /// The member count of the node whose head ends at the cursor. The
    /// property table before it states no visibility.
    fn members(&mut self) -> Option<u32> {
        if !self.short {
            let properties = usize::try_from(self.word()?).ok()?;
            self.at = properties
                .checked_mul(visibility_property::LEN)?
                .checked_add(self.at)?;
        }
        self.word()
    }
}

/// Read the members of the node whose head ends at the cursor. `found`
/// collects what they state; only a member of the root node is an occurrence
/// of this document. `None` where the node does not fit in the stream.
fn node(
    ctx: &DecodeContext<'_>,
    reader: &mut Reader<'_>,
    root: bool,
    found: &mut Visibility,
) -> Result<Option<()>, CodecError> {
    let _depth = ctx.enter_nested("Solid Edge occurrence visibility nesting")?;
    let Some(count) = reader.members() else {
        return Ok(None);
    };
    for _ in 0..count {
        let Some((flags, object)) = reader.head() else {
            return Ok(None);
        };
        if root && flags & HIDDEN_FLAG != 0 {
            found.hidden.insert(object);
        }
        if flags & NODE_FLAG != 0 {
            if node(ctx, reader, false, found)?.is_none() {
                return Ok(None);
            }
            continue;
        }
        let Some([style, second]) = reader.entry_data(flags) else {
            return Ok(None);
        };
        let style = style.filter(|word| *word != 0);
        let second = second.filter(|word| *word != 0);
        if root {
            if let Some(word) = style {
                found.styles.entry(object).or_insert(word);
            }
            found.second_styles += usize::from(second.is_some());
        } else {
            found.nested_styles += usize::from(style.or(second).is_some());
        }
    }
    Ok(Some(()))
}

/// The visibility and the styles that `bytes` states, or `None` where the root
/// node does not fit in the stream. Bytes after the root node are not read.
pub(super) fn read(
    ctx: &DecodeContext<'_>,
    bytes: &[u8],
) -> Result<Option<Visibility>, CodecError> {
    let Some(form) = View::u32_le_at(bytes, visibility_header::FORM) else {
        return Ok(None);
    };
    let mut reader = Reader {
        bytes,
        at: visibility_header::LEN,
        short: form == FORM_SHORT,
    };
    if reader
        .head()
        .is_none_or(|(flags, _)| flags & NODE_FLAG == 0)
    {
        return Ok(None);
    }
    let mut found = Visibility {
        assumed_form: (form != FORM_PROPERTIES).then_some(form),
        ..Visibility::default()
    };
    Ok(node(ctx, &mut reader, true, &mut found)?.map(|()| found))
}
