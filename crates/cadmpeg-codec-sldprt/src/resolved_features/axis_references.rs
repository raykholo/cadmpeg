// SPDX-License-Identifier: Apache-2.0
//! What the axis reference of a circular pattern or a revolution names
//! (`docs/formats/sldprt.md` §2.3).

use std::collections::{HashMap, HashSet};

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::construction::AxisValue;

use super::axes::{line_blocks, temporary_axes};
use super::is_class_token;
use super::patterns::has_unit_component_prefix;
use super::scalars::{FeatureObjectNames, FeatureObjectStarts};
use crate::classification::{classify, native_object_class, FeatureClass, NativeClassKind};
use crate::layout::identity_reference_header as header;
use crate::layout::reference_axis_component_cell as datum_cell;
use crate::layout::revolution_line_reference_source_cell as source_cell;
use crate::layout::temporary_axis_reference_nine_scalar as temporary_axis;
use crate::records::{Feature, FeatureHistory, FeatureInputLane};

#[cfg(test)]
mod tests;

/// A handle word.
const HANDLE: [u8; 4] = [0xc7, 0xcf, 0xff, 0xff];

const FACE_REFERENCE: &str = "moFaceRef_c";
const EDGE_REFERENCE: &str = "moEdgeRef_c";
const FACE_COMPONENT: &str = "moCompFace_c";
const EDGE_COMPONENT: &str = "moCompEdge_c";

/// The bytes from a source cell to the handle words after it.
const SOURCE_CELL_REACH: usize = 48;

/// The most bytes between the marker of a face or edge vector and the handle
/// words after it.
// resource-cap: VECTOR_REACH = 400
const VECTOR_REACH: usize = 400;

/// The most bytes between the class declaration of a component and the
/// marker of the vector it holds.
// resource-cap: COMPONENT_REACH = 200
const COMPONENT_REACH: usize = 200;

/// The most entries of a face or edge vector.
// resource-cap: MAX_VECTOR_ENTRIES = 64
const MAX_VECTOR_ENTRIES: u32 = 64;

/// What an axis reference names.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum AxisTarget {
    /// The line at position `line` among the line records of the sketch whose
    /// source id is `source`.
    SketchLine { source: u32, line: u16 },
    /// The reference axis whose source id is `source`.
    Datum { source: u32 },
    /// The face or the edge whose vector has its marker at `marker`.
    Vector { marker: u64 },
    /// A reference whose component has none of these forms.
    Unread,
}

impl AxisTarget {
    /// The class of what the reference names.
    pub(crate) fn class(&self) -> &'static str {
        match self {
            Self::SketchLine { .. } => "sketch line",
            Self::Datum { .. } => "reference axis",
            Self::Vector { .. } => "face or edge",
            Self::Unread => "unread",
        }
    }
}

/// The axis reference of one record in one lane.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct AxisReference {
    pub(crate) lane: String,
    /// The offset of the first handle word of the reference.
    pub(crate) offset: u64,
    /// The axis that the reference stores.
    pub(crate) axis: AxisValue,
    pub(crate) target: AxisTarget,
}

/// The source ids that an axis reference can name.
struct Sources {
    sketches: HashSet<u32>,
    axes: HashSet<u32>,
}

impl Sources {
    fn of(histories: &[FeatureHistory]) -> Self {
        let of = |class: FeatureClass| {
            histories
                .iter()
                .flat_map(|history| &history.features)
                .filter(|record| classify(record) == Some(class))
                .filter_map(Feature::source_value)
                .collect()
        };
        Self {
            sketches: of(FeatureClass::Sketch),
            axes: of(FeatureClass::ReferenceAxis),
        }
    }
}

/// The axis references of the circular patterns and the revolutions of
/// `histories` in `lanes`, by record id. `part_version` selects the
/// line-block form (`line_blocks`).
pub(crate) fn axis_references(
    histories: &[FeatureHistory],
    lanes: &[FeatureInputLane],
    part_version: Option<u32>,
) -> HashMap<String, Vec<AxisReference>> {
    let sources = Sources::of(histories);
    let mut references = HashMap::<String, Vec<AxisReference>>::new();
    for lane in lanes {
        let names = FeatureObjectNames::new(&lane.names);
        let starts = FeatureObjectStarts::new(histories, &names);
        for record in histories.iter().flat_map(|history| &history.features) {
            let kind = native_object_class(record.input_class.as_deref().unwrap_or_default());
            if !matches!(
                kind,
                NativeClassKind::CircularPattern
                    | NativeClassKind::Revolution
                    | NativeClassKind::SurfaceRevolution
            ) {
                continue;
            }
            let Some(name) = names.of(record) else {
                continue;
            };
            let Ok(start) = usize::try_from(name.offset) else {
                continue;
            };
            let end = starts.end(name.offset, lane.native_payload.len());
            let found = references_in(lane, start, end, part_version, &sources);
            if !found.is_empty() {
                references
                    .entry(record.id.clone())
                    .or_default()
                    .extend(found);
            }
        }
    }
    references
}

fn references_in(
    lane: &FeatureInputLane,
    start: usize,
    end: usize,
    part_version: Option<u32>,
    sources: &Sources,
) -> Vec<AxisReference> {
    let payload = &lane.native_payload;
    let blocks = line_blocks(payload, start, end, part_version)
        .into_iter()
        .filter(|block| block.terminated || block.flagged)
        .map(|block| {
            let axis = AxisValue {
                origin: block.line.origin,
                direction: block.line.direction,
            };
            (block.start, axis)
        });
    let temporary = temporary_axes(payload, start, end).into_iter().filter_map(
        |(declaration, (origin, direction))| {
            let handles = declaration.checked_add(temporary_axis::HANDLES)?;
            Some((handles, AxisValue { origin, direction }))
        },
    );
    blocks
        .chain(temporary)
        .filter_map(|(handles, axis)| {
            Some(AxisReference {
                lane: lane.id.clone(),
                offset: u64::try_from(handles).ok()?,
                axis,
                target: target(payload, start, handles, sources),
            })
        })
        .collect()
}

/// What the component before the handle words at `handles` names, in the
/// object that starts at `start`.
fn target(payload: &[u8], start: usize, handles: usize, sources: &Sources) -> AxisTarget {
    let line = sketch_line(payload, start, handles, &sources.sketches);
    let datum = datum(payload, start, handles, &sources.axes);
    match (line, datum) {
        (Some(target), None) | (None, Some(target)) => target,
        (None, None) => vector(payload, start, handles).unwrap_or(AxisTarget::Unread),
        (Some(_), Some(_)) => AxisTarget::Unread,
    }
}

/// The offset `reach` bytes before `handles`, where a cell can start in the
/// object at `start` after the unit component that opens every component.
fn cell_at(payload: &[u8], start: usize, handles: usize, reach: usize) -> Option<usize> {
    let cell = handles.checked_sub(reach).filter(|cell| *cell >= start)?;
    has_unit_component_prefix(payload.get(start..cell)?).then_some(cell)
}

fn sketch_line(
    payload: &[u8],
    start: usize,
    handles: usize,
    sketches: &HashSet<u32>,
) -> Option<AxisTarget> {
    let cell = cell_at(payload, start, handles, SOURCE_CELL_REACH)?;
    let source = View::u32_le_at(payload, cell + source_cell::SOURCE)?;
    let marker = cell + source_cell::MARKER;
    (sketches.contains(&source)
        && View::u32_le_at(payload, cell + source_cell::IDENTITY)? != 0
        && is_class_token(View::u16_le_at(payload, cell + source_cell::TOKEN)?)
        && payload.get(marker..marker + source_cell::MARKER_VALUE.len())?
            == source_cell::MARKER_VALUE)
        .then_some(AxisTarget::SketchLine {
            source,
            line: View::u16_le_at(payload, cell + source_cell::LINE)?,
        })
}

fn datum(payload: &[u8], start: usize, handles: usize, axes: &HashSet<u32>) -> Option<AxisTarget> {
    let cell = cell_at(payload, start, handles, datum_cell::LEN)?;
    let source = View::u32_le_at(payload, cell + datum_cell::SOURCE)?;
    let words = cell + datum_cell::WORDS;
    (axes.contains(&source)
        && View::u32_le_at(payload, cell + datum_cell::STAMP)? != 0
        && payload.get(words..words + datum_cell::WORDS_VALUE.len())? == datum_cell::WORDS_VALUE)
        .then_some(AxisTarget::Datum { source })
}

/// The last face or edge vector before `handles`, where no other handle word
/// lies between them.
fn vector(payload: &[u8], start: usize, handles: usize) -> Option<AxisTarget> {
    let from = handles
        .checked_sub(VECTOR_REACH)
        .map_or(start, |from| from.max(start));
    let marker = from + memchr::memmem::rfind(payload.get(from..handles)?, &header::MARKER_VALUE)?;
    let head = marker
        .checked_sub(header::MARKER)
        .filter(|head| *head >= start)?;
    let between = payload.get(marker + header::MARKER_VALUE.len()..handles)?;
    (memchr::memmem::find(between, &HANDLE).is_none()
        && payload.get(head..head + 8)? == [1, 0, 0, 0, 0, 0, 0, 0]
        && (1..=MAX_VECTOR_ENTRIES).contains(&View::u32_le_at(payload, head + header::HOP_COUNT)?))
    .then_some(AxisTarget::Vector {
        marker: u64::try_from(marker).ok()?,
    })
}

/// The markers of the vectors that the axis references of `lane` name and
/// that belong to a face. `known` holds the class of each tag that the archive
/// walk read, by its map index.
pub(crate) fn axis_face_markers(
    lane: &FeatureInputLane,
    histories: &[FeatureHistory],
    known: Option<&HashMap<u16, String>>,
) -> Vec<u64> {
    let mut markers = axis_references(histories, std::slice::from_ref(lane), None)
        .into_values()
        .flatten()
        .filter_map(|reference| match reference.target {
            AxisTarget::Vector { marker } => Some(marker),
            _ => None,
        })
        .filter(|&marker| is_face(lane, marker, known))
        .collect::<Vec<_>>();
    markers.sort_unstable();
    markers.dedup();
    markers
}

/// Whether the vector whose marker is at `marker` belongs to an
/// `moFaceRef_c` object: its class declaration, the class that the walk gives
/// its tag, the declaration of the component that holds it, or the class of
/// the operands of the lane that open with its tag says so.
fn is_face(lane: &FeatureInputLane, marker: u64, known: Option<&HashMap<u16, String>>) -> bool {
    let payload = &lane.native_payload;
    let head = |marker: u64| usize::try_from(marker).ok()?.checked_sub(header::MARKER);
    let Some(at) = head(marker) else {
        return false;
    };
    for (class, face) in [(FACE_REFERENCE, true), (EDGE_REFERENCE, false)] {
        let declared = at
            .checked_sub(class.len())
            .is_some_and(|from| payload.get(from..at) == Some(class.as_bytes()));
        if declared {
            return face;
        }
    }
    let tag_before =
        |at: usize| View::u16_le_at(payload, at.checked_sub(2)?).filter(|&tag| is_class_token(tag));
    let Some(tag) = tag_before(at) else {
        return false;
    };
    if let Some(class) = known.and_then(|known| known.get(&(tag & 0x7fff))) {
        return class == FACE_REFERENCE;
    }
    let component = lane
        .classes
        .iter()
        .filter(|class| {
            usize::try_from(class.offset).is_ok_and(|offset| {
                offset < at
                    && at - offset <= COMPONENT_REACH
                    && payload.get(offset..at).is_some_and(|bytes| {
                        memchr::memmem::find(bytes, &header::MARKER_VALUE).is_none()
                    })
            })
        })
        .filter(|class| matches!(class.name.as_str(), FACE_COMPONENT | EDGE_COMPONENT))
        .max_by_key(|class| class.offset);
    if let Some(component) = component {
        return component.name == FACE_COMPONENT;
    }
    let opens = |offset: u64| head(offset).and_then(tag_before) == Some(tag);
    lane.surface_selections
        .iter()
        .any(|face| opens(face.offset))
        && !lane.edge_selections.iter().any(|edge| opens(edge.offset))
}
