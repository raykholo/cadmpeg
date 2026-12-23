// SPDX-License-Identifier: Apache-2.0
//! Style words of the occurrences (`docs/formats/solidedge.md` §9.2, §9.12).

use std::collections::BTreeMap;

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;

use super::{visibility, VISIBILITY_STREAM};
use crate::container::DocStreams;
use crate::embedded::Objects;
use crate::layout::assembly_reference;

/// The class of an occurrence object that stores a style word.
const STYLED_CLASS: &str = "JAsmReference";

/// The styles that an assembly states for its occurrences.
#[derive(Debug, Default)]
pub(crate) struct OccurrenceStyles {
    /// The style word of each occurrence object with a style of its own.
    pub(crate) words: BTreeMap<u32, u32>,
    /// The number of occurrences with a second style word.
    pub(crate) second: usize,
    /// The number of styles of objects of referenced documents.
    pub(crate) nested: usize,
    /// The form of the display states, where its style words are read by
    /// analogy.
    pub(crate) assumed_form: Option<u32>,
    /// Whether the document stores display states that do not read.
    pub(crate) unread: bool,
}

/// The styles of the occurrences of `member`, whose objects are `objects`. The
/// word of the display states comes before the word of the occurrence object.
pub(crate) fn read<'a>(
    ctx: &DecodeContext<'a>,
    member: &DocStreams<'_, 'a>,
    objects: &Objects<'_>,
) -> Result<OccurrenceStyles, CodecError> {
    let mut styles = OccurrenceStyles::default();
    if let Some(entry) = member.stream(VISIBILITY_STREAM) {
        let stated = match member.open(ctx, entry) {
            Ok(view) => visibility::read(ctx, view.window())?,
            Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
            Err(_) => None,
        };
        match stated {
            Some(stated) => {
                styles.words = stated.styles;
                styles.second = stated.second_styles;
                styles.nested = stated.nested_styles;
                styles.assumed_form = stated.assumed_form;
            }
            None => styles.unread = true,
        }
    }
    for (object, bytes) in objects.all(STYLED_CLASS) {
        if let Some(word) =
            View::u32_le_at(bytes, assembly_reference::STYLE).filter(|word| *word != 0)
        {
            styles.words.entry(object).or_insert(word);
        }
    }
    Ok(styles)
}
