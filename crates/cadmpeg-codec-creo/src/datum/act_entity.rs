// SPDX-License-Identifier: Apache-2.0
//! Datum points, coordinate systems and the spline curve through points stored in
//! `ActEntity`, and the copy of such a spline that a sweep definition stores for its chain.

use cadmpeg_core::bytes::find_from as find;
use cadmpeg_ir::units::FiniteVector;

use crate::psb;
use crate::surface::fillet::{read_angle, read_scalars};

pub(crate) mod composite;

const POINT_LABEL: &[u8] = b"\xe0\x00entity_ptr(point)\x00";
const POINT_CLASS_LABEL: &[u8] = b"\xe0\x00entity(point)\x00";
const CURVE_LABEL: &[u8] = b"\xe0\x00entity_ptr(compcrv)\x00";
const SPLINE_LABEL: &[u8] = b"\xe0\x00entity(spline)\x00";
const COMPONENT_REFS_LABEL: &[u8] = b"\xe0\x00comprefs\x00";
const COORDINATE_SYSTEM_LABEL: &[u8] = b"\xe0\x00entity_ptr(coord_sys)\x00";
const COORDINATE_SYSTEM_CLASS_LABEL: &[u8] = b"\xe0\x00entity(coord_sys)\x00";
/// Follows the local system of a coordinate-system record.
const LENGTH_LABEL: &[u8] = b"\xe0\x02length\x00";
/// Opens the curve chain that a feature definition stores.
const CHAIN_LABEL: &[u8] = b"data(subft_crvedge_chn)\x00";

const POINT_TYPE: u32 = 1;
const SPLINE_TYPE: u32 = 12;
const COORDINATE_SYSTEM_TYPE: u32 = 18;
const END_TANGENT_CONDITION: u32 = 0;
// resource-cap: MAX_ROW_TAIL = 1
const MAX_ROW_TAIL: usize = 32;
// Twelve scalars of nine bytes and the array head.
// resource-cap: MAX_LOCAL_SYSTEM_BYTES = 1
const MAX_LOCAL_SYSTEM_BYTES: usize = 111;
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
    /// Offset of the point record in the section.
    pub(crate) offset: usize,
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

/// One stored coordinate system.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct CoordinateSystemRecord<'a> {
    /// Identifier of the feature the record names as its owner.
    pub(crate) feature_id: u32,
    /// Bytes of the displayed name.
    pub(crate) name: Option<&'a [u8]>,
    /// The four stored `local_sys` triples. `None` when the array does not hold
    /// exactly twelve scalars.
    pub(crate) local_system: Option<FiniteVector<12>>,
}

/// The coordinate systems of one `ActEntity` payload.
#[derive(Debug, Clone, Default, PartialEq)]
pub(crate) struct CoordinateSystemRecords<'a> {
    /// The records that name their feature, in stored order.
    pub(crate) records: Vec<CoordinateSystemRecord<'a>>,
    /// Whether the payload holds a coordinate-system record that names no
    /// feature by the read layout.
    pub(crate) unread: bool,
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

    /// One angle of an arc record.
    fn angle(&mut self) -> Option<f64> {
        let (value, end) = read_angle(self.body, self.at)?;
        self.at = end;
        Some(value)
    }

    /// Pass one named integer field that states a number or null.
    fn skip_integer(&mut self, label: &[u8]) -> Option<()> {
        self.expect(label)?;
        if self.peek() == Some(0xf1) {
            self.expect(b"\xf1")?;
        }
        self.skip_nullable()
    }

    /// Pass one integer that states a number or null.
    fn skip_nullable(&mut self) -> Option<()> {
        if self.peek() == Some(0xf6) {
            return self.expect(b"\xf6");
        }
        self.compact().map(drop)
    }

    /// Pass one `f7` class reference, when one stands here.
    fn skip_class(&mut self) -> Option<()> {
        if self.peek() == Some(psb::token::ENTITY_REF) {
            self.expect(&[psb::token::ENTITY_REF])?;
            self.compact()?;
        }
        Some(())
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
    cursor.skip_integer(b"\xe0\x01ref_id\0")?;
    cursor.expect(b"\xe0\x01feat_id\0")?;
    let feature_id = cursor.compact()?;
    cursor.expect(b"\xf1\xf7")?;
    cursor.compact()?;
    cursor.expect(b"\xe3\x21")?;
    let tail = cursor.name_and_tail()?;
    let mut points = vec![DatumPointRecord {
        id,
        offset: from,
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
        let offset = cursor.at;
        let id = cursor.compact()?;
        (cursor.compact()? == POINT_TYPE).then_some(())?;
        cursor.expect(b"\xe2\x02")?;
        cursor.compact()?;
        let position = cursor.triple()?;
        cursor.skip_nullable()?;
        let feature_id = cursor.compact()?;
        cursor.expect(b"\xe3\x21")?;
        repeats_display(tail, cursor.name_and_tail()?).then_some(())?;
        points.iter().all(|point| point.id != id).then_some(())?;
        points.push(DatumPointRecord {
            id,
            offset,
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

/// Whether a positional row has the display bytes of the named record. The named
/// record can hold one `f7` class reference that the rows omit.
fn repeats_display(named: &[u8], row: &[u8]) -> bool {
    let Some(class) = named.iter().zip(row).position(|(named, row)| named != row) else {
        return named == row;
    };
    named.get(class) == Some(&psb::token::ENTITY_REF)
        && psb::complete_compact_int(named, class + 1)
            .is_some_and(|(_, end)| named.get(end..) == row.get(class..))
}

/// Read the named coordinate-system records of an `ActEntity` payload.
pub(crate) fn coordinate_systems(body: &[u8]) -> CoordinateSystemRecords<'_> {
    let mut read = CoordinateSystemRecords {
        records: Vec::new(),
        unread: find(body, COORDINATE_SYSTEM_CLASS_LABEL, 0).is_some(),
    };
    for offset in cadmpeg_core::bytes::find_iter(body, COORDINATE_SYSTEM_LABEL) {
        match coordinate_system_record(body, offset) {
            Some(record) if read.records.len() < MAX_DATUM_RECORDS => read.records.push(record),
            _ => read.unread = true,
        }
    }
    read
}

fn coordinate_system_record(body: &[u8], offset: usize) -> Option<CoordinateSystemRecord<'_>> {
    let mut cursor = Cursor::after_label(body, offset, COORDINATE_SYSTEM_LABEL)?;
    cursor.expect(b"\xe3\xe0\x01id\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x01type\0")?;
    (cursor.compact()? == COORDINATE_SYSTEM_TYPE).then_some(())?;
    cursor.expect(b"\xe0\x00gen_info\0\xe2")?;
    cursor.skip_integer(b"\xe0\x01color\0")?;
    cursor.skip_integer(b"\xe0\x01sys_type\0")?;
    cursor.skip_integer(b"\xe0\x01ref_csys_type\0")?;
    cursor.expect(b"\xe0\x02radius\0")?;
    cursor.scalars(1)?;
    cursor.expect(b"\xe0\x02local_sys\0")?;
    let length = find(body, LENGTH_LABEL, cursor.at)?;
    (length.checked_sub(cursor.at)? <= MAX_LOCAL_SYSTEM_BYTES).then_some(())?;
    let local_system = cursor.local_system(length);
    cursor.at = length;
    cursor.expect(LENGTH_LABEL)?;
    cursor.scalars(1)?;
    cursor.skip_integer(b"\xe0\x01disp_flags\0")?;
    cursor.expect(b"\xe0\x01feat_id\0")?;
    let feature_id = cursor.compact()?;
    Some(CoordinateSystemRecord {
        feature_id,
        name: cursor.entity_text(),
        local_system,
    })
}

/// Read the spline of the composite datum curve of an `ActEntity` payload.
///
/// Only a composite with one component, stored as the named `entity(spline)`
/// record, is read. [`composite`] reads the composites of lines and arcs.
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

impl<'a> Cursor<'a> {
    /// The twelve scalars of the `f9 04 03` array that ends at `end`.
    fn local_system(&mut self, end: usize) -> Option<FiniteVector<12>> {
        self.expect(b"\xf9\x04\x03")?;
        let values = self.scalars(12)?.try_into().ok()?;
        (self.at == end).then_some(())?;
        FiniteVector::new(values)
    }

    /// The nonempty value of the text entity that follows an entity record.
    fn entity_text(&mut self) -> Option<&'a [u8]> {
        self.expect(b"\xe0\x00entity(text)\0\xf1\xe3")?;
        self.skip_integer(b"\xe0\x01text_type\0")?;
        self.expect(b"\xe0\x0atext_value\0")?;
        let end = find(self.body, b"\0", self.at)?;
        self.body.get(self.at..end).filter(|text| !text.is_empty())
    }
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
