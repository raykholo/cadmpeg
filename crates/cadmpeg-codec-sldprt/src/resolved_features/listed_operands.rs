// SPDX-License-Identifier: Apache-2.0
//! The operand list of a wrap, a dome, or a thicken (`docs/formats/sldprt.md` §2.3).

use std::collections::{BTreeMap, HashMap};
use std::ops::Range;

use cadmpeg_core::decode::View;

use super::is_class_token;
use super::parameter_classes::DECLARATION_PREFIX;
use crate::classification::FeatureClass;
use crate::layout::{identity_reference_header as header, operand_component as component};
use crate::records::FeatureInputLane;

/// The kind word of the component of a face.
const FACE: u32 = 0x4000;
/// The kind word of the component of a surface body.
const SURFACE_BODY: u32 = 4;
/// The kind word of the component of a surface feature.
const SURFACE_FEATURE: u32 = 0;

/// The zero bytes after the number and the time stamp of a surface feature.
const FEATURE_TAIL: [u8; 12] = [0; 12];

/// One operand that a feature lists.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ListedOperand {
    /// A face, by the offset of the marker of its reference vector.
    Face(u64),
    /// A surface body, by the offset of the marker of the reference vector of one of its faces.
    SurfaceBody(u64),
    /// The body of a surface feature, by the source id of the feature.
    SurfaceFeature(u32),
}

/// The class of an object, as the stream writes it.
#[derive(Clone, Copy)]
enum Opened<'a> {
    Declared(&'a str),
    Tag(u16),
}

struct Block<'a> {
    payload: &'a [u8],
    /// The declarations of the lane, by the offset of each.
    declared: BTreeMap<usize, (&'a str, usize)>,
    /// The offset of each declaration, by the offset at which it ends.
    ended: HashMap<usize, usize>,
    /// The classes of the map indices that the archive walk knows.
    known: Option<&'a HashMap<u16, String>>,
}

/// A component and where its object, or the reference that holds it, starts.
struct Entry {
    start: usize,
    operand: ListedOperand,
}

/// The operands that the feature of `class` lists in `span` of the lane, in stored order. `None`
/// where the block holds a component outside its one list, or a list of another count.
pub(crate) fn listed_operands(
    lane: &FeatureInputLane,
    known: Option<&HashMap<u16, String>>,
    span: Range<usize>,
    class: FeatureClass,
) -> Option<Vec<ListedOperand>> {
    let block = Block::new(lane, known);
    let bytes = block.payload.get(span.clone())?;
    let entries = memchr::memmem::find_iter(bytes, &component::MINUS_ONES_VALUE)
        .filter_map(|at| {
            let frame = (span.start + at).checked_sub(component::MINUS_ONES)?;
            block.entry(frame, class)
        })
        .filter(|entry| entry.start > span.start)
        .collect::<Vec<_>>();
    let count = block.count(entries.first()?.start, class)?;
    (usize::try_from(count).ok()? == entries.len())
        .then(|| entries.into_iter().map(|entry| entry.operand).collect())
}

impl<'a> Block<'a> {
    fn new(lane: &'a FeatureInputLane, known: Option<&'a HashMap<u16, String>>) -> Self {
        let declared = lane
            .classes
            .iter()
            .filter_map(|class| {
                let end = class
                    .offset
                    .checked_add(DECLARATION_PREFIX)?
                    .checked_add(u64::try_from(class.name.len()).ok()?)?;
                Some((
                    usize::try_from(class.offset).ok()?,
                    (class.name.as_str(), usize::try_from(end).ok()?),
                ))
            })
            .collect::<BTreeMap<_, _>>();
        let ended = declared.iter().map(|(&at, &(_, end))| (end, at)).collect();
        Self {
            payload: &lane.native_payload,
            declared,
            ended,
            known,
        }
    }

    fn u32_at(&self, at: usize) -> Option<u32> {
        View::u32_le_at(self.payload, at)
    }

    fn zeros(&self, at: Range<usize>) -> bool {
        self.payload
            .get(at)
            .is_some_and(|bytes| bytes.iter().all(|byte| *byte == 0))
    }

    /// The class of the object whose body starts at `body`, and where the object starts.
    fn before(&self, body: usize) -> Option<(Opened<'a>, usize)> {
        if let Some(&at) = self.ended.get(&body) {
            return Some((Opened::Declared(self.declared.get(&at)?.0), at));
        }
        let at = body.checked_sub(2)?;
        let tag = View::u16_le_at(self.payload, at).filter(|&tag| is_class_token(tag))?;
        Some((Opened::Tag(tag & 0x7fff), at))
    }

    /// Whether `opened` can be of one of `classes`: a tag whose map index the walk does not know
    /// can.
    fn is(&self, opened: Opened<'_>, classes: &[&str]) -> bool {
        match opened {
            Opened::Declared(name) => classes.contains(&name),
            Opened::Tag(tag) => self
                .known
                .and_then(|known| known.get(&tag))
                .is_none_or(|name| classes.contains(&name.as_str())),
        }
    }

    /// Where the object of one of `classes` whose body starts at `body` starts.
    fn start(&self, body: usize, classes: &[&str]) -> Option<usize> {
        let (opened, at) = self.before(body)?;
        self.is(opened, classes).then_some(at)
    }

    /// The operand whose component frame starts at `frame`, where a feature of `class` lists
    /// operands of its kind.
    fn entry(&self, frame: usize, class: FeatureClass) -> Option<Entry> {
        let end = frame.checked_add(component::LEN)?;
        if View::u16_le_at(self.payload, frame + component::VERSION)? != component::VERSION_VALUE
            || !self.zeros(frame + component::ZERO..frame + component::KIND)
            || !self.zeros(frame + component::LEAD_ZEROS..frame + component::MINUS_ONES)
            || !self.zeros(frame + component::TAIL_ZEROS..end)
        {
            return None;
        }
        let component = self.start(frame, &["moUnitComponent_c"])?;
        let kind = self.u32_at(frame + component::KIND)?;
        if matches!(class, FeatureClass::Wrap | FeatureClass::Dome) {
            // One zero byte stands before the face reference.
            if kind != FACE || !self.zeros(end..end + 1) {
                return None;
            }
            return Some(Entry {
                start: self.start(component, &["moCompFace_c"])?,
                operand: ListedOperand::Face(self.marker(end + 1)?),
            });
        }
        let (name, operand) = match kind {
            SURFACE_BODY => (
                "moCompSurfaceBody_c",
                ListedOperand::SurfaceBody(self.marker(end)?),
            ),
            SURFACE_FEATURE => {
                let tail = end.checked_add(8)?;
                if !self.zeros(tail..tail + FEATURE_TAIL.len()) {
                    return None;
                }
                let source = self.u32_at(end).filter(|&source| source != 0)?;
                ("moCompRefSurface_c", ListedOperand::SurfaceFeature(source))
            }
            _ => return None,
        };
        let held = self.start(component, &[name])?;
        Some(Entry {
            start: self.start(held, &["moConstSurfRef_w", "moSingleFaceRef_w"])?,
            operand,
        })
    }

    /// The offset of the marker of the `moFaceRef_c` object at `at`.
    fn marker(&self, at: usize) -> Option<u64> {
        let body = match self.declared.get(&at) {
            Some(&(_, end)) => end,
            None => at.checked_add(2)?,
        };
        self.start(body, &["moFaceRef_c"])?;
        let marker = body.checked_add(header::MARKER)?;
        let bytes = self
            .payload
            .get(marker..marker.checked_add(header::MARKER_VALUE.len())?)?;
        (bytes == header::MARKER_VALUE)
            .then(|| u64::try_from(marker).ok())
            .flatten()
    }

    /// The count of the list whose first entry starts at `first`: a wrap writes a u32 before its
    /// faces, and a dome and a thicken write a `suObList` object.
    fn count(&self, first: usize, class: FeatureClass) -> Option<u32> {
        if class == FeatureClass::Wrap {
            return self.u32_at(first.checked_sub(4)?);
        }
        let count = first.checked_sub(2)?;
        self.start(count, &["suObList"])?;
        View::u16_le_at(self.payload, count).map(u32::from)
    }
}

#[cfg(test)]
mod tests;
