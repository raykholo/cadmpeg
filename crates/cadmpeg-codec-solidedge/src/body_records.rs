// SPDX-License-Identifier: Apache-2.0
//! Body records of `CLSID_JMPartOwner` (`docs/formats/solidedge.md` §12.3).

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;

use crate::layout::{
    part_owner_bodies as owner, part_owner_body_count as record_count,
    part_owner_body_entry as entry, part_owner_body_record as record, part_owner_body_tail as tail,
    part_owner_body_zeros as zeros,
};
use crate::psm::{Cluster, TypeTable};

pub(crate) mod older;

/// The object class that holds the body records.
const OWNER_CLASS: &str = "CLSID_JMPartOwner";
/// The record kind of a design body.
const KIND_DESIGN: u8 = 1;
/// The record marker of a body without a text after the feature list.
const PLAIN_MARKER: u8 = 0x84;
/// The record marker of a body with a counted text after the feature list. A
/// part copy made each design body with this marker.
const COPY_MARKER: u8 = 0x9c;
/// The creator form that states a feature object identifier.
const CREATOR_OBJECT: u8 = 1;
/// The creator form that states a counted text.
const CREATOR_TEXT: u8 = 2;
/// The record-form bit that selects the eight zero bytes after the form.
const LONG_FORM: u32 = 0x8000_0000;
/// The record-form bit that states a body name and ordinal.
const NAMED: u32 = 1;
/// The value that follows the last record.
const END: u32 = 15;
/// The entries that one byte of the block before the entry table covers.
const ENTRIES_PER_BLOCK_BYTE: usize = 8;

/// The feature objects of one design body record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DesignBody {
    /// The feature object that created the body. `None` where the record names
    /// the creator by text.
    pub(crate) creator: Option<u32>,
    /// The feature objects that the record lists.
    pub(crate) features: BTreeSet<u32>,
}

/// A design body that a part copy made.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CopiedBody {
    /// The body identifier (§12.1).
    pub(crate) body: u32,
    /// The part copy feature object that made the body.
    pub(crate) copy: u32,
    /// The feature objects that the record lists.
    pub(crate) features: BTreeSet<u32>,
}

/// The design body records of one owner object, in stored order.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct BodyRecords {
    pub(crate) design: Vec<DesignBody>,
    /// The design bodies of part copies. Each one is also in `design`.
    pub(crate) copied: Vec<CopiedBody>,
}

/// The design body records of a document. `None` where no record set reads, or
/// where more than one does.
pub(crate) fn body_records(cluster: &Cluster<'_>, types: &TypeTable) -> Option<BodyRecords> {
    let older_form = types.has_legacy_feature_storage();
    let mut sets = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
        .filter_map(|object| {
            records(object.bytes).or_else(|| {
                let design = older_form.then(|| older::records(object.bytes)).flatten()?;
                Some(BodyRecords {
                    design,
                    ..BodyRecords::default()
                })
            })
        });
    let found = sets.next()?;
    sets.next().is_none().then_some(found)
}

/// The offset after the entry table of an owner object. The table starts one
/// byte later for each further eight entries.
fn table_end(bytes: &[u8]) -> Option<usize> {
    let entries = usize::try_from(View::u32_le_at(bytes, owner::ENTRY_COUNT)?).ok()?;
    entries
        .checked_mul(entry::LEN)?
        .checked_add(owner::LEN)?
        .checked_add(
            entries
                .checked_sub(1)
                .map_or(0, |rest| rest / ENTRIES_PER_BLOCK_BYTE),
        )
}

/// The feature object identifiers of the counted list at `at`, and the offset
/// after the list.
fn feature_list(bytes: &[u8], at: usize) -> Option<(BTreeSet<u32>, usize)> {
    let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let list = at.checked_add(4)?;
    if count > bytes.len().checked_sub(list)? / 4 {
        return None;
    }
    let features = (0..count)
        .map(|index| View::u32_le_at(bytes, list + index * 4))
        .collect::<Option<_>>()?;
    Some((features, list.checked_add(count.checked_mul(4)?)?))
}

/// The design body records of one owner object. The record count follows the
/// entry table. `None` unless the counted records end at [`END`].
fn records(bytes: &[u8]) -> Option<BodyRecords> {
    let count_at = table_end(bytes)?.checked_add(record_count::RECORD_COUNT)?;
    let count = usize::try_from(View::u32_le_at(bytes, count_at)?).ok()?;
    let mut at = count_at.checked_add(4)?;
    if count == 0 || count > bytes.len().checked_sub(at)? / (record::LEN + tail::LEN) {
        return None;
    }
    let mut bodies = BodyRecords::default();
    for _ in 0..count {
        at = record_at(bytes, at, &mut bodies)?;
    }
    (View::u32_le_at(bytes, at)? == END).then_some(bodies)
}

/// The counted text at `at`, and the offset after the text.
fn counted_text(bytes: &[u8], at: usize) -> Option<(&[u8], usize)> {
    let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let start = at.checked_add(4)?;
    let end = start.checked_add(count)?;
    Some((bytes.get(start..end)?, end))
}

/// The feature object of the creator text of a part-copy body: the object
/// identifier, `+`, and a number of the body.
fn text_creator(text: &[u8]) -> Option<u32> {
    let (object, number) = std::str::from_utf8(text).ok()?.split_once('+')?;
    number.parse::<u32>().ok()?;
    object.parse().ok()
}

/// Add the design body of the record at `at` to `bodies`, if it is one, and
/// return the offset after the record.
fn record_at(bytes: &[u8], at: usize, bodies: &mut BodyRecords) -> Option<usize> {
    let head = bytes.get(at..at.checked_add(record::LEN)?)?;
    let copied = match *head.get(record::MARKER)? {
        PLAIN_MARKER => false,
        COPY_MARKER => true,
        _ => return None,
    };
    let form = View::u32_le_at(head, record::FORM)?;
    let skip = if form & LONG_FORM == 0 { 0 } else { zeros::LEN };
    let start = at.checked_add(record::LEN)?.checked_add(skip)?;
    let named = start.checked_add(tail::LEN)?;
    let fixed = bytes.get(start..named)?;
    let (creator, text, list) = match *fixed.get(tail::CREATOR_FORM)? {
        CREATOR_OBJECT => (
            Some(View::u32_le_at(bytes, named)?),
            None,
            named.checked_add(4)?,
        ),
        CREATOR_TEXT => {
            let (text, next) = counted_text(bytes, named)?;
            (None, Some(text), next)
        }
        _ => return None,
    };
    let (features, mut end) = feature_list(bytes, list)?;
    if copied {
        end = counted_text(bytes, end)?.1;
    }
    let value = usize::try_from(View::u32_le_at(bytes, end)?).ok()?;
    let mut next = end.checked_add(4)?;
    if form & NAMED != 0 {
        // The name, then the body ordinal.
        next = next.checked_add(value.checked_mul(2)?)?.checked_add(4)?;
    }
    if head.get(record::KIND) != Some(&KIND_DESIGN) {
        return Some(next);
    }
    let text = text.filter(|_| copied).and_then(text_creator);
    let creator = creator.or(text.filter(|object| features.contains(object)));
    if let Some(copy) = creator.filter(|_| copied) {
        bodies.copied.push(CopiedBody {
            body: View::u32_le_at(fixed, tail::BODY_ID)?,
            copy,
            features: features.clone(),
        });
    }
    bodies.design.push(DesignBody { creator, features });
    Some(next)
}

#[cfg(test)]
mod tests;
