// SPDX-License-Identifier: Apache-2.0
//! Style words of the bodies and of the part owner
//! (`docs/formats/solidedge.md` §12.3, §12.4).

use cadmpeg_core::decode::View;

use super::{feature_list, older, record_at, table_end, END, LONG_FORM, NAMED, OWNER_CLASS};
use crate::layout::{
    part_owner_body_count as record_count, part_owner_body_record as record,
    part_owner_body_tail as tail, part_owner_body_zeros as zeros,
    part_owner_copied_body_record as copied, part_owner_copied_body_tail as copied_tail,
    part_owner_older_body_record as older_record, part_owner_short_body_header as short,
    part_owner_style as owner_style,
};
use crate::psm::{Cluster, TypeTable};

/// The style word of one body record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct BodyStyle {
    /// The body identifier. An older record states none.
    pub(crate) body: Option<u32>,
    /// The style word: `0` when the body has the base style.
    pub(crate) style: u32,
}

/// The style words of every part owner whose body records read. `None` when
/// no part owner has such records.
pub(crate) fn body_styles(cluster: &Cluster<'_>, types: &TypeTable) -> Option<Vec<BodyStyle>> {
    let older_form = types.has_legacy_feature_storage();
    let sets: Vec<_> = owners(cluster, types)
        .filter_map(|bytes| {
            records(bytes).or_else(|| older_form.then(|| older_records(bytes)).flatten())
        })
        .collect();
    (!sets.is_empty()).then(|| sets.concat())
}

/// The style word that each part owner states for itself.
pub(crate) fn owner_styles(cluster: &Cluster<'_>, types: &TypeTable) -> Vec<u32> {
    owners(cluster, types)
        .filter_map(|bytes| {
            let mut starts = bytes
                .windows(owner_style::LEN)
                .filter(|window| window.starts_with(&owner_style::GUID_VALUE));
            let field = starts.next()?;
            if starts.next().is_some()
                || View::u32_le_at(field, owner_style::ZERO) != Some(owner_style::ZERO_VALUE)
            {
                return None;
            }
            View::u32_le_at(field, owner_style::STYLE)
        })
        .collect()
}

fn owners<'a>(
    cluster: &'a Cluster<'a>,
    types: &'a TypeTable,
) -> impl Iterator<Item = &'a [u8]> + 'a {
    cluster
        .objects()
        .filter(move |object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
        .map(|object| object.bytes)
}

/// The style words of the counted records of one owner object. `None` unless
/// the records end at [`END`].
fn records(bytes: &[u8]) -> Option<Vec<BodyStyle>> {
    let count_at = table_end(bytes)?.checked_add(record_count::RECORD_COUNT)?;
    let count = usize::try_from(View::u32_le_at(bytes, count_at)?).ok()?;
    let mut at = count_at.checked_add(4)?;
    if count == 0 || count > bytes.len().checked_sub(at)? / (short::LEN + tail::LEN) {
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
    let word = |offset: usize| View::u32_le_at(bytes, offset);
    let style = |start: usize, body: usize, style: usize| {
        Some(BodyStyle {
            body: Some(word(start.checked_add(body)?)?),
            style: word(start.checked_add(style)?)?,
        })
    };
    let start = |form: usize, len: usize| {
        let skip = if word(at.checked_add(form)?)? & LONG_FORM == 0 {
            0
        } else {
            zeros::LEN
        };
        at.checked_add(len)?.checked_add(skip)
    };
    match *bytes.get(at.checked_add(record::MARKER)?)? {
        record::MARKER_VALUE => {
            let (_, next) = record_at(bytes, at)?;
            let start = start(record::FORM, record::LEN)?;
            Some((style(start, tail::BODY_ID, tail::STYLE)?, next))
        }
        short::MARKER_VALUE => {
            let start = at.checked_add(short::LEN)?;
            if bytes.get(start.checked_add(tail::ONE)?) != Some(&tail::ONE_VALUE) {
                return None;
            }
            let (_, next) = feature_list(bytes, start.checked_add(tail::FEATURE_COUNT)?)?;
            Some((style(start, tail::BODY_ID, tail::STYLE)?, next))
        }
        copied::MARKER_VALUE => {
            if word(at.checked_add(copied::FORM)?)? & NAMED != 0 {
                return None;
            }
            let start = start(copied::FORM, copied::LEN)?;
            if bytes.get(start.checked_add(copied_tail::TWO)?) != Some(&copied_tail::TWO_VALUE) {
                return None;
            }
            // A counted text, the features, a counted function name, then one word.
            let next = counted_end(bytes, start.checked_add(copied_tail::TEXT_COUNT)?)?;
            let (_, next) = feature_list(bytes, next)?;
            let next = counted_end(bytes, next)?.checked_add(4)?;
            Some((
                style(start, copied_tail::BODY_ID, copied_tail::STYLE)?,
                next,
            ))
        }
        _ => None,
    }
}

/// The offset after the counted bytes at `at`.
fn counted_end(bytes: &[u8], at: usize) -> Option<usize> {
    let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    at.checked_add(4)?.checked_add(count)
}

/// The style words of the design body records of one older owner object.
fn older_records(bytes: &[u8]) -> Option<Vec<BodyStyle>> {
    older::design_record_offsets(bytes)?
        .into_iter()
        .map(|at| {
            Some(BodyStyle {
                body: None,
                style: View::u32_le_at(bytes, at.checked_add(older_record::STYLE)?)?,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests;
