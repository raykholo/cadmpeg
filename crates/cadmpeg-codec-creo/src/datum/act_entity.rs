// SPDX-License-Identifier: Apache-2.0
//! Datum points and the spline curve through points stored in `ActEntity`, and
//! the copy of such a spline that a sweep definition stores for its chain.

use cadmpeg_core::bytes::find_from as find;

use crate::psb;
use crate::surface::fillet::read_scalars;

const POINT_LABEL: &[u8] = b"\xe0\x00entity_ptr(point)\x00";
const POINT_CLASS_LABEL: &[u8] = b"\xe0\x00entity(point)\x00";
const CURVE_LABEL: &[u8] = b"\xe0\x00entity_ptr(compcrv)\x00";
const SPLINE_LABEL: &[u8] = b"\xe0\x00entity(spline)\x00";
const COMPONENT_REFS_LABEL: &[u8] = b"\xe0\x00comprefs\x00";
/// Opens the curve chain that a feature definition stores.
const CHAIN_LABEL: &[u8] = b"data(subft_crvedge_chn)\x00";

const POINT_TYPE: u32 = 1;
const SPLINE_TYPE: u32 = 12;
const END_TANGENT_CONDITION: u32 = 0;
// resource-cap: MAX_ROW_TAIL = 1
const MAX_ROW_TAIL: usize = 32;
// resource-cap: MAX_DATUM_RECORDS = 2
const MAX_DATUM_RECORDS: usize = 4096;

/// What one `ActEntity` table states.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Stored<T> {
    /// The section holds no record of this class.
    Absent,
    /// A record of this class is present and its layout is not read.
    Unread,
    /// Every byte of the record matched the layout.
    Read(T),
}

/// One stored datum point.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct DatumPointRecord {
    /// Entity identifier of the point.
    pub(crate) id: u32,
    /// Identifier of the feature the record names as its owner.
    pub(crate) feature_id: u32,
    /// Model-space position in the model length unit.
    pub(crate) position: [f64; 3],
}

/// One stored interpolation spline of a composite datum curve.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct DatumSplineRecord {
    /// Entity identifier of the spline.
    pub(crate) id: u32,
    /// Offset of the spline record in the section.
    pub(crate) offset: usize,
    /// Interpolated points in the model length unit.
    pub(crate) points: Vec<[f64; 3]>,
    /// Derivatives at the two ends with respect to the parameter.
    pub(crate) end_tangents: [[f64; 3]; 2],
    /// One strictly increasing parameter for each point.
    pub(crate) parameters: Vec<f64>,
}

struct Cursor<'a> {
    body: &'a [u8],
    at: usize,
}

impl<'a> Cursor<'a> {
    fn after_label(body: &'a [u8], from: usize, label: &[u8]) -> Option<Self> {
        let at = find(body, label, from)?.checked_add(label.len())?;
        Some(Self { body, at })
    }

    fn peek(&self) -> Option<u8> {
        self.body.get(self.at).copied()
    }

    fn expect(&mut self, bytes: &[u8]) -> Option<()> {
        let end = self.at.checked_add(bytes.len())?;
        (self.body.get(self.at..end)? == bytes).then_some(())?;
        self.at = end;
        Some(())
    }

    fn compact(&mut self) -> Option<u32> {
        let (value, end) = psb::complete_compact_int(self.body, self.at)?;
        self.at = end;
        Some(value)
    }

    fn scalars(&mut self, count: usize) -> Option<Vec<f64>> {
        let (values, end) = read_scalars(self.body, self.at, count)?;
        self.at = end;
        Some(values)
    }

    fn triple(&mut self) -> Option<[f64; 3]> {
        self.scalars(3)?.try_into().ok()
    }

    /// The NUL-terminated name and the display bytes up to their `e2 10` end.
    fn name_and_tail(&mut self) -> Option<&'a [u8]> {
        let name_end = find(self.body, b"\0", self.at)?;
        let start = name_end.checked_add(1)?;
        let close = find(self.body, b"\xe2\x10", start)?;
        let end = close.checked_add(2)?;
        (end.checked_sub(start)? <= MAX_ROW_TAIL).then_some(())?;
        self.at = end;
        self.body.get(start..end)
    }
}

/// Read the datum point table of an `ActEntity` payload.
///
/// The table is one named record, one class label, and positional rows. A row
/// that does not match the layout leaves the whole table unread.
pub(crate) fn datum_points(body: &[u8]) -> Stored<Vec<DatumPointRecord>> {
    let Some(first) = find(body, POINT_LABEL, 0) else {
        return Stored::Absent;
    };
    if find(body, POINT_LABEL, first + 1).is_some() {
        return Stored::Unread;
    }
    point_table(body, first).map_or(Stored::Unread, Stored::Read)
}

fn point_table(body: &[u8], from: usize) -> Option<Vec<DatumPointRecord>> {
    let mut cursor = Cursor::after_label(body, from, POINT_LABEL)?;
    cursor.expect(b"\xe3\xe0\x01id\0")?;
    let id = cursor.compact()?;
    cursor.expect(b"\xe0\x01type\0")?;
    (cursor.compact()? == POINT_TYPE).then_some(())?;
    cursor.expect(b"\xe0\x00gen_info\0\xe2\xf7")?;
    cursor.compact()?;
    cursor.expect(b"\x02\xe0\x01flip\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x02pnt\0\xf8\x03")?;
    let position = cursor.triple()?;
    cursor.expect(b"\xe0\x01ref_id\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x01feat_id\0")?;
    let feature_id = cursor.compact()?;
    cursor.expect(b"\xf1\xf7")?;
    cursor.compact()?;
    cursor.expect(b"\xe3\x21")?;
    let tail = cursor.name_and_tail()?;
    let mut points = vec![DatumPointRecord {
        id,
        feature_id,
        position,
    }];
    if cursor.peek() == Some(0xf2) {
        return Some(points);
    }
    cursor.expect(POINT_CLASS_LABEL)?;
    cursor.expect(b"\xf1\xe3\xf7")?;
    cursor.compact()?;
    loop {
        (points.len() < MAX_DATUM_RECORDS).then_some(())?;
        let id = cursor.compact()?;
        (cursor.compact()? == POINT_TYPE).then_some(())?;
        cursor.expect(b"\xe2\x02")?;
        cursor.compact()?;
        let position = cursor.triple()?;
        cursor.compact()?;
        let feature_id = cursor.compact()?;
        cursor.expect(b"\xe3\x21")?;
        (cursor.name_and_tail()? == tail).then_some(())?;
        points.push(DatumPointRecord {
            id,
            feature_id,
            position,
        });
        match cursor.peek()? {
            0xf2 => return Some(points),
            0xe3 => cursor.expect(b"\xe3")?,
            _ => return None,
        }
    }
}

/// Read the spline of the composite datum curve of an `ActEntity` payload.
///
/// Only a composite with one component, stored as the named `entity(spline)`
/// record, is read.
pub(crate) fn datum_curve(body: &[u8]) -> Stored<DatumSplineRecord> {
    let Some(first) = find(body, CURVE_LABEL, 0) else {
        return Stored::Absent;
    };
    if find(body, CURVE_LABEL, first + 1).is_some() {
        return Stored::Unread;
    }
    spline_record(body, first).map_or(Stored::Unread, Stored::Read)
}

fn spline_record(body: &[u8], from: usize) -> Option<DatumSplineRecord> {
    let mut refs = Cursor::after_label(body, from, COMPONENT_REFS_LABEL)?;
    refs.expect(b"\xf8\x01\xf7")?;
    refs.compact()?;
    refs.expect(b"\xfb\xe2\xe0\x01component_ptr\0")?;
    let component = refs.compact()?;

    let offset = find(body, SPLINE_LABEL, refs.at)?;
    let mut cursor = Cursor::after_label(body, offset, SPLINE_LABEL)?;
    cursor.expect(b"\xf1\xe3\xe0\x01id\0")?;
    let id = cursor.compact()?;
    (id == component).then_some(())?;
    cursor.expect(b"\xe0\x01type\0")?;
    (cursor.compact()? == SPLINE_TYPE).then_some(())?;
    cursor.expect(b"\xe0\x00gen_info\0\xe2\xf7")?;
    cursor.compact()?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x01flip\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x01tan_cond\0")?;
    (cursor.compact()? == END_TANGENT_CONDITION).then_some(())?;
    cursor.spline_values(id, offset)
}

/// Whether `body` holds the stored trajectory chain of a sweep. The definition
/// that holds it describes the path, not a section.
pub(crate) fn states_trajectory_chain(body: &[u8]) -> bool {
    cadmpeg_core::bytes::find_iter(body, CHAIN_LABEL)
        .next()
        .is_some()
}

/// Read the spline copy of the curve chain that a feature definition stores.
///
/// Only one chain whose backup is one `entity(spline)` record is read.
pub(crate) fn chain_spline(body: &[u8]) -> Stored<DatumSplineRecord> {
    let Some(first) = find(body, CHAIN_LABEL, 0) else {
        return Stored::Absent;
    };
    if find(body, CHAIN_LABEL, first + 1).is_some() {
        return Stored::Unread;
    }
    chain_record(body, first).map_or(Stored::Unread, Stored::Read)
}

fn chain_record(body: &[u8], offset: usize) -> Option<DatumSplineRecord> {
    let mut cursor = Cursor::after_label(body, offset, CHAIN_LABEL)?;
    cursor.expect(b"\xe3\xe0\x01chain_idx\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x00backup_ents(spline)\0\xe3\xe0\x01id\0")?;
    let id = cursor.compact()?;
    cursor.expect(b"\xe0\x01type\0")?;
    (cursor.compact()? == SPLINE_TYPE).then_some(())?;
    cursor.expect(b"\xe0\x00gen_info\0\xe2\xe0\x01flip\0")?;
    if cursor.peek() == Some(0xf1) {
        cursor.expect(b"\xf1")?;
    }
    cursor.compact()?;
    cursor.expect(b"\xe0\x01tan_cond\0")?;
    (cursor.compact()? == END_TANGENT_CONDITION).then_some(())?;
    let spline = cursor.spline_values(id, offset)?;
    cursor.expect(b"\xe0\x01attributes\0")?;
    Some(spline)
}

impl Cursor<'_> {
    /// The points, end derivatives and parameters that close a spline record.
    fn spline_values(&mut self, id: u32, offset: usize) -> Option<DatumSplineRecord> {
        self.expect(b"\xe0\x02i_pnts\0\xf9")?;
        let count = usize::try_from(self.compact()?).ok()?;
        (2..=MAX_DATUM_RECORDS).contains(&count).then_some(())?;
        self.expect(b"\x03")?;
        let coordinates = self.scalars(count.checked_mul(3)?)?;
        let points = coordinates
            .chunks_exact(3)
            .map(|chunk| <[f64; 3]>::try_from(chunk).ok())
            .collect::<Option<Vec<_>>>()?;
        self.expect(b"\xe0\x02end_tangts\0\xf9\x02\x03")?;
        let end_tangents = [self.triple()?, self.triple()?];
        self.expect(b"\xe0\x02params\0\xf8")?;
        (usize::try_from(self.compact()?).ok()? == count).then_some(())?;
        let parameters = self.scalars(count)?;
        parameters
            .windows(2)
            .all(|pair| matches!(pair, [low, high] if low < high))
            .then_some(())?;
        Some(DatumSplineRecord {
            id,
            offset,
            points,
            end_tangents,
            parameters,
        })
    }
}

#[cfg(test)]
pub(crate) mod tests;
