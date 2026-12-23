// SPDX-License-Identifier: Apache-2.0
//! The contours a round or chamfer changes on the faces it touches.
//!
//! An `AllFeatur` row can hold a `contours` array with one record per face:
//! the face identifier, the `removed` contours, and the `inserted` contours.
//! The labelled prototype of a stream names the class of each array. Later
//! rows omit the labels.

use std::collections::BTreeMap;

use cadmpeg_core::bytes::{find_from, find_iter};
use cadmpeg_core::decode::bounded_len;

use crate::psb;

use super::rows::FeatureRow;
use super::schema::SchemaClass;

/// The contours one feature removes from a face and inserts in it, each as its
/// stored edge identifiers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FaceContours {
    /// Owning feature identifier.
    pub(crate) feature_id: u32,
    /// The changed face.
    pub(crate) surface_id: u32,
    /// The contours before the feature.
    pub(crate) removed: Vec<Vec<u32>>,
    /// The contours after the feature.
    pub(crate) inserted: Vec<Vec<u32>>,
}

const ROWS_OPEN: &[u8] = b"\xfb\xe2";

/// Longest run between the first edge of a contour and the structure after it:
/// two compact integers, four scalars of eight bytes, and a separator.
const ENVELOPE_LIMIT: usize = 40;

/// The offset after the `f7 <reference>` at `offset`.
pub(super) fn reference_end(body: &[u8], offset: usize) -> Option<usize> {
    (body.get(offset) == Some(&psb::token::ENTITY_REF)).then_some(())?;
    psb::reference_id(body, offset + 1).ok().map(|(_, end)| end)
}

/// The count and the `f7 <class>` bytes of an `f8 <count> f7 <class> fb e2`
/// header, and the offset after it.
pub(super) fn array_header(body: &[u8], offset: usize) -> Option<(u32, &[u8], usize)> {
    (body.get(offset) == Some(&psb::token::ARRAY_OPEN)).then_some(())?;
    let (count, class_start) = psb::complete_compact_int(body, offset + 1)?;
    let class_end = reference_end(body, class_start)?;
    body.get(class_end..)?.starts_with(ROWS_OPEN).then_some((
        count,
        body.get(class_start..class_end)?,
        class_end + ROWS_OPEN.len(),
    ))
}

/// The `f7 <class>` bytes of the three arrays of a stream.
struct Classes {
    contours: Vec<u8>,
    removed: Vec<u8>,
    inserted: Vec<u8>,
}

impl Classes {
    /// The classes that the labelled prototype in `body` states.
    fn labelled(body: &[u8]) -> Option<Self> {
        let class = |label: &[u8]| {
            find_iter(body, label).find_map(|at| {
                let mut array = at + label.len();
                if matches!(body.get(array), Some(0xf1..=0xf3)) {
                    array += 1;
                }
                array_header(body, array).map(|(_, class, _)| class.to_vec())
            })
        };
        Some(Self {
            contours: class(b"\xe0\x00contours\0")?,
            removed: class(b"\xe0\x00removed\0")?,
            inserted: class(b"\xe0\x00inserted\0")?,
        })
    }
}

/// A read position in a row, with the edge count of the last contour. A
/// contour that omits its count has that one.
#[derive(Clone, Copy)]
struct Reader<'a> {
    body: &'a [u8],
    cursor: usize,
    extent: Option<u32>,
}

impl Reader<'_> {
    fn id(&mut self) -> Option<u32> {
        let (id, next) = psb::reference_id(self.body, self.cursor).ok()?;
        self.cursor = next;
        Some(id)
    }

    fn take(&mut self, bytes: &[u8]) -> Option<()> {
        self.body
            .get(self.cursor..)?
            .starts_with(bytes)
            .then_some(())?;
        self.cursor += bytes.len();
        Some(())
    }

    fn reference(&mut self) -> Option<()> {
        self.cursor = reference_end(self.body, self.cursor)?;
        Some(())
    }

    /// The edges of a contour and its `first_edge_id`, which is one of them.
    fn edges(&mut self) -> Option<Vec<u32>> {
        if self.body.get(self.cursor) == Some(&psb::token::ARRAY_OPEN) {
            let (count, next) = psb::complete_compact_int(self.body, self.cursor + 1)?;
            self.extent = Some(count);
            self.cursor = next;
        }
        let count = self.extent?;
        bounded_len(
            u64::from(count),
            1,
            self.body.len().checked_sub(self.cursor)?,
        )?;
        let mut edges = Vec::new();
        for _ in 0..count {
            edges.push(self.id()?);
        }
        let first = self.id()?;
        edges.contains(&first).then_some(edges)
    }

    /// Reads `next` at its first complete place behind a contour's envelope.
    fn after_envelope<T>(&mut self, next: impl Fn(&mut Self) -> Option<T>) -> Option<T> {
        (0..=ENVELOPE_LIMIT).find_map(|skipped| {
            let mut attempt = *self;
            attempt.cursor = attempt.cursor.checked_add(skipped)?;
            let value = next(&mut attempt)?;
            *self = attempt;
            Some(value)
        })
    }

    fn contours(&mut self, class: &[u8]) -> Option<Vec<Vec<u32>>> {
        let (count, stated, next) = array_header(self.body, self.cursor)?;
        (stated == class && count > 0).then_some(())?;
        self.cursor = next;
        self.reference()?;
        let mut contours = vec![self.edges()?];
        for _ in 1..count {
            contours.push(self.after_envelope(|reader| {
                reader.take(b"\xe2")?;
                reader.edges()
            })?);
        }
        Some(contours)
    }

    fn face(&mut self, classes: &Classes, feature_id: u32) -> Option<FaceContours> {
        let surface_id = self.id()?;
        (self.id()? == surface_id).then_some(())?;
        // The class can stand before the array to name the field.
        if self.body.get(self.cursor) == Some(&psb::token::ENTITY_REF) {
            self.take(&classes.removed)?;
        }
        let removed = self.contours(&classes.removed)?;
        let inserted = self.after_envelope(|reader| {
            reader.take(b"\xf2")?;
            reader.take(&classes.inserted)?;
            reader.contours(&classes.inserted)
        })?;
        Some(FaceContours {
            feature_id,
            surface_id,
            removed,
            inserted,
        })
    }

    /// The `count` faces of the array whose rows start at the cursor.
    fn faces(
        &mut self,
        classes: &Classes,
        count: u32,
        feature_id: u32,
    ) -> Option<Vec<FaceContours>> {
        self.reference()?;
        let mut faces = vec![self.face(classes, feature_id)?];
        for _ in 1..count {
            faces.push(self.after_envelope(|reader| {
                reader.take(b"\xf3")?;
                reader.take(&classes.contours)?;
                reader.take(b"\xe2")?;
                reader.face(classes, feature_id)
            })?);
        }
        Some(faces)
    }
}

/// The count of each unlabelled `contours` array in `body`, and the offset of
/// its rows.
fn arrays(body: &[u8], class: &[u8]) -> Vec<(u32, usize)> {
    let mut found = Vec::new();
    let mut from = 0;
    while let Some(at) = find_from(body, class, from) {
        from = at + class.len();
        // The count before the class takes one or two bytes.
        found.extend([2, 3].into_iter().find_map(|width| {
            let (count, stated, rows) = array_header(body, at.checked_sub(width)?)?;
            (stated == class && rows == from + ROWS_OPEN.len()).then_some((count, rows))
        }));
    }
    found
}

/// The contour changes of every round and chamfer row whose `contours` array
/// reads completely.
///
/// `rows` holds all rows of the `AllFeatur` streams, listed or not. The
/// labelled prototype comes before the rows that replay it.
pub(crate) fn face_contours<'a>(
    rows: impl IntoIterator<Item = &'a FeatureRow>,
) -> Vec<FaceContours> {
    let mut rows = rows.into_iter().collect::<Vec<_>>();
    rows.sort_by_key(|row| row.offset);
    let mut streams = BTreeMap::<usize, (Classes, Option<u32>)>::new();
    let mut result = Vec::new();
    for row in rows {
        let body: &[u8] = &row.body;
        let Some((classes, extent)) = streams.get_mut(&row.stream_offset) else {
            if let Some(classes) = Classes::labelled(body) {
                streams.insert(row.stream_offset, (classes, None));
            }
            continue;
        };
        let found = arrays(body, &classes.contours);
        if found.is_empty() {
            continue;
        }
        let blend = matches!(
            row.root_schema_class,
            Some(SchemaClass::Round | SchemaClass::Chamfer)
        );
        let read = match found.as_slice() {
            &[(count, cursor)] if blend && count > 0 => {
                let mut reader = Reader {
                    body,
                    cursor,
                    extent: *extent,
                };
                reader
                    .faces(classes, count, row.feature_id)
                    .map(|faces| (faces, reader.extent))
            }
            _ => None,
        };
        // An array that does not read leaves the next inherited count unknown.
        *extent = read.as_ref().and_then(|(_, last)| *last);
        result.extend(read.into_iter().flat_map(|(faces, _)| faces));
    }
    result
}

#[cfg(test)]
mod tests;
