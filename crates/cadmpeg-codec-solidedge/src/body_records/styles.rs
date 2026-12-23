// SPDX-License-Identifier: Apache-2.0
//! Style words of the bodies (`docs/formats/solidedge.md` §12.3).

use cadmpeg_core::decode::View;

use super::{record_at, table_end, END, LONG_FORM, OWNER_CLASS};
use crate::layout::{
    part_owner_body_count as record_count, part_owner_body_record as record,
    part_owner_body_tail as tail, part_owner_body_zeros as zeros,
};
use crate::psm::{Cluster, TypeTable};

/// The style word of one body record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct BodyStyle {
    /// The body identifier.
    pub(crate) body: u32,
    /// The style word: `0` when the body has no style of its own.
    pub(crate) style: u32,
}

/// The style words of every part owner whose body records read. `None` when
/// no part owner has such records.
pub(crate) fn body_styles(cluster: &Cluster<'_>, types: &TypeTable) -> Option<Vec<BodyStyle>> {
    let sets: Vec<_> = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
        .filter_map(|object| records(object.bytes))
        .collect();
    (!sets.is_empty()).then(|| sets.concat())
}

/// The style words of the counted records of one owner object. `None` unless
/// the records end at [`END`].
fn records(bytes: &[u8]) -> Option<Vec<BodyStyle>> {
    let count_at = table_end(bytes)?.checked_add(record_count::RECORD_COUNT)?;
    let count = usize::try_from(View::u32_le_at(bytes, count_at)?).ok()?;
    let mut at = count_at.checked_add(4)?;
    if count == 0 || count > bytes.len().checked_sub(at)? / (record::LEN + tail::LEN) {
        return None;
    }
    let mut styles = Vec::new();
    for _ in 0..count {
        let (style, next) = style_at(bytes, at)?;
        styles.push(style);
        at = next;
    }
    (View::u32_le_at(bytes, at)? == END).then_some(styles)
}

/// The style word of the record at `at`, and the offset after the record.
fn style_at(bytes: &[u8], at: usize) -> Option<(BodyStyle, usize)> {
    let (_, next) = record_at(bytes, at)?;
    let word = |offset: usize| View::u32_le_at(bytes, offset);
    let skip = if word(at.checked_add(record::FORM)?)? & LONG_FORM == 0 {
        0
    } else {
        zeros::LEN
    };
    let start = at.checked_add(record::LEN)?.checked_add(skip)?;
    let style = BodyStyle {
        body: word(start.checked_add(tail::BODY_ID)?)?,
        style: word(start.checked_add(tail::STYLE)?)?,
    };
    Some((style, next))
}

#[cfg(test)]
mod tests;
