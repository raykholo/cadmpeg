// SPDX-License-Identifier: Apache-2.0
//! The objects and the link rows of a section, from the numbers in its header
//! (`siemens_nx.md` §3.4).

#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use std::ops::RangeInclusive;

use cadmpeg_core::decode::{index_from_u32, View};

use super::model_objects::{read_state_object_id, ExtLink, OmSectionSpan, OBJECT_BASE};
use super::number_token::read_short;
use crate::layout::{
    om_section_prefix as prefix, om_section_words as words, om_section_words_before_10 as old_words,
};

const WORD: usize = 4;
/// The first byte of a link row.
const ROW: u8 = 0x05;

/// A section whose objects all have an object ID.
#[derive(Debug)]
pub(crate) struct FramedSection<'a> {
    span: OmSectionSpan<'a>,
    /// The first byte of each object, and the byte after it.
    objects: Vec<(usize, usize)>,
    rows: Vec<ExtLink>,
}

impl<'a> FramedSection<'a> {
    pub(crate) fn parse(span: OmSectionSpan<'a>) -> Option<Self> {
        let section = span.bytes;
        let header = header(section)?;
        let body = section.get(..header.row_table)?;
        let every_id = header.records..=header.records;
        let objects = object_spans(body, &header, &every_id)?;
        let rows = read_rows(section, header.row_table, header.rows)?;
        Some(Self {
            span,
            objects,
            rows,
        })
    }

    pub(super) fn object(&self, index: usize) -> Option<(&'a [u8], u64)> {
        let &(start, end) = self.objects.get(index)?;
        let source_offset = super::checked_relocate(self.span.file_offset, start)?;
        Some((self.span.bytes.get(start..end)?, source_offset))
    }

    /// The object that a link row names.
    pub(super) fn row(&self, place: usize) -> Option<ExtLink> {
        self.rows.get(place).copied()
    }
}

/// The bytes of the objects of a section. Some can be without an object ID.
#[derive(Debug)]
pub(super) struct SectionObjects<'a> {
    section: &'a [u8],
    spans: Vec<(usize, usize)>,
}

impl<'a> SectionObjects<'a> {
    pub(super) fn parse(section: &'a [u8]) -> Option<Self> {
        let header = header(section)?;
        let body = section.get(..header.row_table)?;
        let spans = object_spans(body, &header, &(0..=header.records))?;
        Some(Self { section, spans })
    }

    /// The object that holds the byte at `offset` of the section.
    pub(super) fn containing(&self, offset: usize) -> Option<&'a [u8]> {
        let next = self.spans.partition_point(|(start, _)| *start <= offset);
        let &(start, end) = self.spans.get(next.checked_sub(1)?)?;
        (offset < end).then_some(())?;
        self.section.get(start..end)
    }
}

/// The numbers in the header of a section.
struct Header {
    records: usize,
    classes: usize,
    rows: usize,
    /// The places of the row table and of the declarations.
    row_table: usize,
    declarations: usize,
}

fn header(section: &[u8]) -> Option<Header> {
    let mut at = prefix::PLATFORM_LENGTH;
    for _ in 0..2 {
        let length = index_from_u32(View::u32_le_at(section, at)?);
        at = at.checked_add(WORD)?.checked_add(length)?;
    }
    // The versions 7, 8, and 9 have no word 7.
    let (len, row_table) = match View::u32_be_at(section, prefix::FRAME_VERSION)? {
        7..=9 => (old_words::LEN, old_words::ROW_TABLE_PLACE),
        _ => (words::LEN, words::ROW_TABLE_PLACE),
    };
    let declarations = at.checked_add(len)?;
    let stated = section.get(at..declarations)?;
    let word = |offset| View::u32_le_at(stated, offset).map(index_from_u32);
    Some(Header {
        records: word(words::RECORD_COUNT)?,
        classes: word(words::CLASS_COUNT)?,
        rows: word(words::ROW_COUNT)?,
        row_table: OBJECT_BASE.checked_add(word(row_table)?)?,
        declarations,
    })
}

/// The link rows of a section.
pub(super) fn link_rows(section: &[u8]) -> Option<Vec<ExtLink>> {
    let header = header(section)?;
    read_rows(section, header.row_table, header.rows)
}

/// The number of link rows that the header of a section states, if a row starts
/// at the place that it states for them.
pub(super) fn stated_rows(section: &[u8]) -> Option<usize> {
    let header = header(section)?;
    (*section.get(header.row_table)? == ROW).then_some(())?;
    Some(header.rows).filter(|count| *count > 0)
}

/// The span of each object in `body`, which ends at the row table. The places
/// of the classes and of the objects stand behind the declarations, in front of
/// the object count and the object IDs. The data of the first class follows
/// the IDs, whose number is one of `ids`.
fn object_spans(
    body: &[u8],
    header: &Header,
    ids: &RangeInclusive<usize>,
) -> Option<Vec<(usize, usize)>> {
    let &Header {
        records,
        classes,
        declarations,
        ..
    } = header;
    (records > 0 && classes > 0).then_some(())?;
    let places_len = records.checked_add(classes)?.checked_mul(WORD)?;
    let last = body.len().checked_sub(places_len.checked_add(WORD)?)?;
    let place_at = |at| {
        let place = index_from_u32(View::u32_le_at(body, at)?);
        place.checked_add(OBJECT_BASE)
    };
    let start = (declarations..=last).find(|&start| {
        let first_data = || {
            let at = start.checked_add(places_len)?;
            let count = index_from_u32(View::u32_le_at(body, at)?);
            ids.contains(&count).then_some(())?;
            count.checked_add(1)?.checked_mul(WORD)?.checked_add(at)
        };
        place_at(start).is_some_and(|place| first_data() == Some(place))
    })?;
    let places = (start..start.checked_add(places_len)?)
        .step_by(WORD)
        .map(place_at)
        .collect::<Option<Vec<_>>>()?;
    let (class_data, objects) = places.split_at_checked(classes)?;
    // The data of a class can stand between two objects.
    let mut ends = class_data
        .iter()
        .filter(|place| **place != OBJECT_BASE)
        .chain(objects)
        .copied()
        .chain([body.len()])
        .collect::<Vec<_>>();
    ends.sort_unstable();
    objects.is_sorted_by(|a, b| a < b).then_some(())?;
    objects
        .iter()
        .map(|&start| {
            let next = ends.partition_point(|end| *end <= start);
            Some((start, *ends.get(next)?))
        })
        .collect()
}

fn read_rows(section: &[u8], row_table: usize, count: usize) -> Option<Vec<ExtLink>> {
    const ROW_END: u8 = 0x4e;
    let mut at = row_table;
    let byte = |at: &mut usize| {
        let byte = *section.get(*at)?;
        *at = at.checked_add(1)?;
        Some(byte)
    };
    let mut rows = Vec::new();
    for _ in 0..count {
        (byte(&mut at)? == ROW).then_some(())?;
        let section_kind = byte(&mut at)?;
        let object_id = read_state_object_id(section, &mut at)?;
        read_short(section, &mut at)?;
        read_short(section, &mut at)?;
        (byte(&mut at)? == ROW_END).then_some(())?;
        rows.push(ExtLink {
            section_kind,
            object_id,
        });
    }
    Some(rows)
}

#[cfg(test)]
mod tests;
