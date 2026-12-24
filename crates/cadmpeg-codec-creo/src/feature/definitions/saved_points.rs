// SPDX-License-Identifier: Apache-2.0

//! The saved point table of a positional section without an `order_table`, and
//! the saved line rows that follow it.

use super::{
    find_bytes, saved_repeat, saved_section_scalar, segment_int, FeatureSavedEntity,
    FeatureSavedLine, FeatureSavedPoint, FeatureSavedSection, SAVED_LINE_GEN_INFO,
};
use crate::{psb, scalar};

#[cfg(test)]
mod tests;

const POINT_LABEL: &[u8] = b"\xe0\x00entity(point)\0";
/// The type, the `gen_info` record and its two fields in a point row.
const POINT_ROW_HEAD: &[u8] = b"\x01\xe2\x01\x00";
/// The `flip` value of a point row.
const POINT_ROW_FLIP: &[u8] = b"\x01";
/// The null `ref_id` and `feat_id` that end a point row.
const POINT_ROW_CLOSE: &[u8] = b"\xf6\xf6";
/// The wrapped line type, the `gen_info` record and its value in a line row.
const LINE_ROW_HEAD: &[u8] = &[0xc0, 0x80, 0x02, 0xe2, SAVED_LINE_GEN_INFO];

/// The saved entities of one point table.
pub(super) struct SavedPointTable {
    /// The class that the positional point rows reference.
    pub(super) class: u32,
    /// Points, then lines, in stored order.
    entities: Vec<FeatureSavedEntity>,
}

/// Reads the one saved point table in `start..end`.
///
/// A labelled `entity(point)` record opens the table and names its class. A
/// table without the record opens with `class`, the class of the last labelled
/// record.
pub(super) fn saved_point_table(
    payload: &[u8],
    (start, end): (usize, usize),
    class: Option<u32>,
    cache: &scalar::ScalarCache,
) -> Option<SavedPointTable> {
    let region = payload.get(..end)?;
    let (first, class, mut cursor) = if let Some(label) = find_bytes(region, POINT_LABEL, start, end)
    {
        let body = label.checked_add(POINT_LABEL.len())?;
        if find_bytes(region, POINT_LABEL, body, end).is_some() {
            return None;
        }
        labelled_point(region, label, cache)?
    } else {
        let class = class?;
        let (first, close) = point_row(region, table_open(region, start, class)?, cache)?;
        let rows = expect(region, class_reference(region, close, class)?, b"\xe3")?;
        (first, class, rows)
    };
    let mut entities = vec![FeatureSavedEntity::Point(first)];
    loop {
        let (point, close) = point_row(region, cursor, cache)?;
        entities.push(FeatureSavedEntity::Point(point));
        match expect(region, close, b"\xe3") {
            Some(next) => cursor = next,
            None => {
                cursor = close;
                break;
            }
        }
    }
    let (successor, _) = any_class_reference(region, cursor)?;
    entities.extend(
        line_rows(region, cursor, successor, cache)
            .unwrap_or_default()
            .into_iter()
            .map(FeatureSavedEntity::Line),
    );
    Some(SavedPointTable { class, entities })
}

/// `section` with the entities of `table`.
pub(super) fn with_saved_points(
    section: Option<FeatureSavedSection>,
    table: Option<SavedPointTable>,
) -> Option<FeatureSavedSection> {
    let Some(table) = table else {
        return section;
    };
    let mut entities = table.entities;
    let stored = section.map(|section| {
        entities.extend(section.entities);
        section.offset
    });
    entities.as_mut_slice().sort_by_key(super::saved_entity_offset);
    let first = entities.first().map(super::saved_entity_offset)?;
    Some(FeatureSavedSection {
        entities,
        offset: stored.map_or(first, |offset| offset.min(first)),
    })
}

/// The offset past `bytes`, when they are at `cursor`.
fn expect(region: &[u8], cursor: usize, bytes: &[u8]) -> Option<usize> {
    region.get(cursor..)?.starts_with(bytes).then_some(())?;
    cursor.checked_add(bytes.len())
}

fn any_class_reference(region: &[u8], cursor: usize) -> Option<(u32, usize)> {
    psb::reference_id(region, expect(region, cursor, &[psb::token::ENTITY_REF])?).ok()
}

fn class_reference(region: &[u8], cursor: usize, class: u32) -> Option<usize> {
    let (stored, next) = any_class_reference(region, cursor)?;
    (stored == class).then_some(next)
}

/// The offset of the first row after the one `e3 f7 <class> e3` in the section.
fn table_open(region: &[u8], start: usize, class: u32) -> Option<usize> {
    let mut opens = (start..region.len()).filter_map(|offset| {
        let reference = expect(region, offset, b"\xe3")?;
        expect(region, class_reference(region, reference, class)?, b"\xe3")
    });
    let open = opens.next()?;
    opens.next().is_none().then_some(open)
}

/// Reads `N` coordinates, all of which must have a value.
fn coordinates<const N: usize>(
    region: &[u8],
    mut cursor: usize,
    cache: &scalar::ScalarCache,
) -> Option<([Option<f64>; N], usize)> {
    let mut values = [None; N];
    let mut filled = 0_usize;
    while filled < N {
        let (value, copies, next) =
            if let Some((value, copies, width)) = saved_repeat(region, cursor, values.get(..filled)?)
            {
                (value, copies, cursor.checked_add(width)?)
            } else if expect(region, cursor, b"\x18\xf6").is_some() {
                (Some(0.0), 1, cursor.checked_add(1)?)
            } else {
                let (value, next) = saved_section_scalar(region, cursor, region.len(), cache);
                (value, 1, next)
            };
        let value = value.filter(|value| value.is_finite())?;
        if next <= cursor || next > region.len() {
            return None;
        }
        let slots = filled.checked_add(copies)?;
        values.get_mut(filled..slots)?.fill(Some(value));
        filled = slots;
        cursor = next;
    }
    Some((values, cursor))
}

/// Reads the labelled record at `label` through its `f1 f7 <class> e3` close.
fn labelled_point(
    region: &[u8],
    label: usize,
    cache: &scalar::ScalarCache,
) -> Option<(FeatureSavedPoint, u32, usize)> {
    let body = label.checked_add(POINT_LABEL.len())?;
    let (entity_id, cursor) = segment_int(region, expect(region, body, b"\xe3\xe0\x01id\0")?);
    let cursor = expect(region, cursor, b"\xe0\x01type\0\x01\xe0\x00gen_info\0\xe2")?;
    let (_, cursor) = any_class_reference(region, cursor)?;
    let cursor = expect(region, cursor, b"\x01\x00\xe0\x01flip\0\x01\xe0\x02pnt\0\xf8\x03")?;
    let (position, cursor) = coordinates::<3>(region, cursor, cache)?;
    let close = expect(region, cursor, b"\xe0\x01ref_id\0\xf6\xe0\x01feat_id\0\xf6")?;
    let (class, next) = any_class_reference(region, expect(region, close, b"\xf1")?)?;
    let point = FeatureSavedPoint {
        entity_id: entity_id?,
        position,
        body: region.get(body..close)?.to_vec(),
        offset: label,
    };
    Some((point, class, expect(region, next, b"\xe3")?))
}

/// Reads the point row at `row` and the offset past its last null.
fn point_row(
    region: &[u8],
    row: usize,
    cache: &scalar::ScalarCache,
) -> Option<(FeatureSavedPoint, usize)> {
    let (entity_id, cursor) = segment_int(region, row);
    let cursor = expect(region, cursor, POINT_ROW_HEAD)?;
    let cursor = any_class_reference(region, cursor).map_or(cursor, |(_, next)| next);
    let cursor = expect(region, cursor, POINT_ROW_FLIP)?;
    let (position, cursor) = coordinates::<3>(region, cursor, cache)?;
    let close = expect(region, cursor, POINT_ROW_CLOSE)?;
    let point = FeatureSavedPoint {
        entity_id: entity_id?,
        position,
        body: region.get(row..close)?.to_vec(),
        offset: row,
    };
    Some((point, close))
}

/// Reads the line rows that `f7 <class> e3` opens at `open`. The first row
/// closes with `f1 f7 <class> e3`, and a class reference follows the last row.
fn line_rows(
    region: &[u8],
    open: usize,
    class: u32,
    cache: &scalar::ScalarCache,
) -> Option<Vec<FeatureSavedLine>> {
    let row = expect(region, class_reference(region, open, class)?, b"\xe3")?;
    let (first, close) = line_row(region, row, cache)?;
    let mut cursor = class_reference(region, expect(region, close, b"\xf1")?, class)?;
    let mut lines = vec![first];
    while let Some(row) = expect(region, cursor, b"\xe3") {
        let (line, close) = line_row(region, row, cache)?;
        lines.push(line);
        cursor = close;
    }
    any_class_reference(region, cursor)?;
    Some(lines)
}

/// Reads the line row at `row` and the offset past its last coordinate.
fn line_row(
    region: &[u8],
    row: usize,
    cache: &scalar::ScalarCache,
) -> Option<(FeatureSavedLine, usize)> {
    let (entity_id, cursor) = segment_int(region, row);
    let cursor = expect(region, cursor, LINE_ROW_HEAD)?;
    let ([x1, y1, z1, x2, y2, z2], close) = coordinates::<6>(region, cursor, cache)?;
    let line = FeatureSavedLine {
        entity_id: entity_id?,
        references: Vec::new(),
        attributes: Vec::new(),
        endpoints: [[x1, y1, z1], [x2, y2, z2]],
        body: region.get(row..close)?.to_vec(),
        offset: row,
    };
    Some((line, close))
}
