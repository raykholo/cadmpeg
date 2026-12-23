// SPDX-License-Identifier: Apache-2.0
//! The faces that an extrusion takes as its profile, from the
//! `moOrderedFaceArray_c` object after its start object
//! (`docs/formats/sldprt.md`, Extrusion feature objects).

use std::collections::{BTreeMap, HashMap};
use std::ops::Range;

use cadmpeg_core::decode::View;

use super::extrusion_start::object_starts;
use super::hops::{face_id_list, own_words};
use super::is_class_token;
use super::parameter_classes::DECLARATION_PREFIX;
use crate::layout::{
    identity_hop_body as body, identity_reference_header as header,
    ordered_face_component as component, ordered_face_tail as tail,
};
use crate::records::FeatureInputLane;

const ARRAY_CLASS: &str = "moOrderedFaceArray_c";
const REFERENCE_CLASS: &str = "moSingleFaceRef_w";
const COMPONENT_CLASS: &str = "moCompFace_c";
const FACE_CLASS: &str = "moFaceRef_c";
const RECORD_CLASS: &str = "moFR_c";
const DOCUMENT_CLASS: &str = "moExtObject_c";

/// The length of the body of a start object of type `0`.
const PLANE_START_LEN: usize = 24;
/// The one entry count whose layout is established.
const READ_COUNT: u16 = 1;
// resource-cap: MAX_ARRAY_HOPS = 1
const MAX_ARRAY_HOPS: u32 = 64;
const STRING_MARKER: [u8; 3] = [0xff, 0xfe, 0xff];
const DOCUMENT_FORM: u16 = 2;
/// The bytes of a document from its form to its strings.
const DOCUMENT_HEAD_LEN: usize = 7;
const DOCUMENT_STRINGS: usize = 3;
/// The bytes that can lie between a document's strings and its configuration
/// name.
// resource-cap: MAX_DOCUMENT_GAP = N
const MAX_DOCUMENT_GAP: usize = 64;
/// The bytes after a document's configuration name, below `swVersion` 17000
/// and from it.
const DOCUMENT_TAILS: [usize; 2] = [12, 16];
const VECTOR_TRAILER: [u8; 8] = [0; 8];
/// The map indices from the class of a hop to the class `moFR_c` that its
/// first object declares in place, and from `moFR_c` to `moExtObject_c`: a
/// class and its first object take one index each.
const NEXT_CLASS: u16 = 2;

/// A nonempty `moOrderedFaceArray_c`.
#[derive(Debug, PartialEq, Eq)]
pub(crate) struct FaceArray {
    /// The offset of the class declaration.
    pub(crate) offset: usize,
    pub(crate) count: u16,
    /// The `FACE_ID_2001` list of its one face, where every byte of the array
    /// fits the established layout.
    pub(crate) face: Option<Vec<u32>>,
}

/// The offset of the profile pointer of the extrusion in `span`: the object
/// pointer after its one start object, of type `0`.
pub(crate) fn profile_pointer(payload: &[u8], span: Range<usize>, tokens: &[u16]) -> Option<usize> {
    let starts = object_starts(payload, span, tokens);
    let &[(start, 0)] = starts.as_slice() else {
        return None;
    };
    start.checked_add(PLANE_START_LEN)
}

/// Whether the extrusion in `span` holds a start object, and then whether its
/// profile pointer is null.
pub(super) fn null_profile_pointer(
    payload: &[u8],
    span: Range<usize>,
    tokens: &[u16],
) -> Option<bool> {
    if object_starts(payload, span.clone(), tokens).is_empty() {
        return None;
    }
    Some(
        profile_pointer(payload, span, tokens)
            .is_some_and(|pointer| View::u16_le_at(payload, pointer) == Some(0)),
    )
}

/// The face array that `lane` declares at `pointer`. `classes` gives the
/// class of a hop tag by its map index.
pub(crate) fn declared_at(
    lane: &FeatureInputLane,
    pointer: usize,
    classes: &HashMap<u16, String>,
) -> Option<FaceArray> {
    let reader = Reader::new(lane);
    let &(name, end) = reader.declarations.get(&pointer)?;
    if name != ARRAY_CLASS {
        return None;
    }
    let count = reader.u16_at(end)?;
    let face = (count == READ_COUNT)
        .then(|| reader.entry(end.checked_add(2)?, classes))
        .flatten();
    Some(FaceArray {
        offset: pointer,
        count,
        face,
    })
}

struct Reader<'a> {
    payload: &'a [u8],
    /// The class of each declaration of the lane and the offset at which it
    /// ends, by its offset.
    declarations: BTreeMap<usize, (&'a str, usize)>,
}

/// The first hop of a face's vector.
struct Face<'a> {
    class: &'a str,
    /// The class tag of `moFR_c`.
    record: u16,
    /// The offsets at which its document can end.
    documents: Vec<usize>,
}

impl<'a> Reader<'a> {
    fn new(lane: &'a FeatureInputLane) -> Self {
        let declarations = lane
            .classes
            .iter()
            .filter_map(|class| {
                let start = usize::try_from(class.offset).ok()?;
                let prefix = usize::try_from(DECLARATION_PREFIX).ok()?;
                let end = start.checked_add(prefix)?.checked_add(class.name.len())?;
                Some((start, (class.name.as_str(), end)))
            })
            .collect();
        Self {
            payload: &lane.native_payload,
            declarations,
        }
    }

    fn u16_at(&self, at: usize) -> Option<u16> {
        View::u16_le_at(self.payload, at)
    }

    fn u32_at(&self, at: usize) -> Option<u32> {
        View::u32_le_at(self.payload, at)
    }

    fn zeros(&self, at: usize, len: usize) -> bool {
        at.checked_add(len)
            .and_then(|end| self.payload.get(at..end))
            .is_some_and(|bytes| bytes.iter().all(|&byte| byte == 0))
    }

    /// The offset of the body of the object of `class` at `at`. A class tag
    /// does not name its class, which its place then states.
    fn object(&self, at: usize, class: &str) -> Option<usize> {
        match self.declarations.get(&at) {
            Some(&(name, end)) => (name == class).then_some(end),
            None => {
                is_class_token(self.u16_at(at)?).then_some(())?;
                at.checked_add(2)
            }
        }
    }

    /// The face of the entry at `at`, where the entry fits its layout.
    fn entry(&self, at: usize, classes: &HashMap<u16, String>) -> Option<Vec<u32>> {
        let at = self.object(at, REFERENCE_CLASS)?;
        let at = self.object(at, COMPONENT_CLASS)?;
        let start = self.object(self.component(at)?, FACE_CLASS)?;
        if self.u32_at(start.checked_add(header::FORM)?)? != header::FORM_VALUE
            || self.u32_at(start.checked_add(header::ZERO_WORD)?)? != header::ZERO_WORD_VALUE
            || self.u16_at(start.checked_add(header::ZERO_TAIL)?)? != header::ZERO_TAIL_VALUE
        {
            return None;
        }
        let marker = start.checked_add(header::MARKER)?;
        if self
            .payload
            .get(marker..)?
            .get(..header::MARKER_VALUE.len())?
            != header::MARKER_VALUE.as_slice()
        {
            return None;
        }
        let count = self
            .u32_at(start.checked_add(header::HOP_COUNT)?)
            .filter(|count| (1..=MAX_ARRAY_HOPS).contains(count))?;
        let first = self.first(start.checked_add(header::LEN)?, classes)?;
        let mut faces = first.documents.iter().filter_map(|&document| {
            let own = document.checked_add(body::LEN - body::PRODUCER)?;
            let end = own.checked_add(own_words(first.class)?.checked_mul(4)?)?;
            self.closes(end, count, first.record).then_some(())?;
            face_id_list(
                first.class,
                self.u32_at(document)?,
                self.u32_at(document.checked_add(body::TIMESTAMP - body::PRODUCER)?)?,
                self.payload.get(own..end)?,
            )
        });
        let face = faces.next()?;
        faces.next().is_none().then_some(face)
    }

    /// Where the component record at `at` ends.
    fn component(&self, at: usize) -> Option<usize> {
        let field = |offset: usize| at.checked_add(offset);
        let owner = self.u32_at(field(component::OWNER)?)?;
        let unset = field(component::UNSET)?;
        (is_class_token(self.u16_at(field(component::CLASS)?)?)
            && owner == self.u32_at(field(component::OWNER_COPY)?)?
            && self.zeros(
                field(component::ZEROS)?,
                component::UNSET - component::ZEROS,
            )
            && self
                .payload
                .get(unset..field(component::TRAILING_ZEROS)?)?
                .iter()
                .all(|&byte| byte == 0xff)
            && self.zeros(
                field(component::TRAILING_ZEROS)?,
                component::LEN - component::TRAILING_ZEROS,
            ))
        .then_some(())?;
        field(component::LEN)
    }

    fn first<'c>(&self, at: usize, classes: &'c HashMap<u16, String>) -> Option<Face<'c>>
    where
        'a: 'c,
    {
        let (tag, start) = match self.declarations.get(&at) {
            Some(&(_, end)) => (None, end),
            None => {
                let tag = self.u16_at(at).filter(|&tag| is_class_token(tag))?;
                (Some(tag), at.checked_add(2)?)
            }
        };
        if self.u16_at(start.checked_add(body::ZERO)?)? != body::ZERO_VALUE {
            return None;
        }
        let record = self
            .u16_at(start.checked_add(body::RECORD_TAG)?)
            .filter(|&tag| is_class_token(tag))?;
        let anchor = self.anchor();
        let class = match (tag, self.declarations.get(&at)) {
            (_, Some(&(name, _))) => name,
            (Some(tag), None) if tag.checked_add(NEXT_CLASS) == Some(record) => anchor?,
            (Some(tag), None) => classes.get(&(tag & 0x7fff))?.as_str(),
            (None, None) => return None,
        };
        let pointer = start.checked_add(body::DOCUMENT)?;
        let documents = match self.u16_at(pointer)? {
            0 => return None,
            word if word & 0x8000 == 0 => vec![pointer.checked_add(2)?],
            word => {
                (anchor.is_some() && record.checked_add(NEXT_CLASS) == Some(word)).then_some(())?;
                self.document(pointer.checked_add(2)?)?
            }
        };
        Some(Face {
            class,
            record,
            documents,
        })
    }

    /// The hop class whose first object declares `moFR_c` in place, whose
    /// first object declares `moExtObject_c` in place. The first word of the
    /// hop object is null or a back-reference, neither of which takes a map
    /// index, so the three classes take the indices *i*, *i* + 2 and *i* + 4
    /// (`sldprt.md` §2.2).
    fn anchor(&self) -> Option<&'a str> {
        let mut anchors = self.declarations.values().filter_map(|&(class, end)| {
            let &(record, record_end) = self.declarations.get(&end.checked_add(2)?)?;
            let &(document, _) = self.declarations.get(&record_end)?;
            (self.u16_at(end)? & 0x8000 == 0
                && record == RECORD_CLASS
                && document == DOCUMENT_CLASS
                && own_words(class).is_some())
            .then_some(class)
        });
        let anchor = anchors.next()?;
        anchors.next().is_none().then_some(anchor)
    }

    /// The offsets at which the document whose body is at `at` can end.
    fn document(&self, at: usize) -> Option<Vec<usize>> {
        let reference = |at: usize| {
            self.u16_at(at)
                .is_some_and(|word| word != 0 && word < 0x8000)
        };
        let form = at.checked_add(4)?;
        if !reference(at) || !reference(at.checked_add(2)?) || self.u16_at(form)? != DOCUMENT_FORM {
            return None;
        }
        let mut end = form.checked_add(DOCUMENT_HEAD_LEN)?;
        for string in 0..DOCUMENT_STRINGS {
            match self.string(end) {
                Some(next) => end = next,
                None if string == 0 => return None,
                None => break,
            }
        }
        let limit = end
            .checked_add(MAX_DOCUMENT_GAP + STRING_MARKER.len())?
            .min(self.payload.len());
        let gap = memchr::memmem::find(self.payload.get(end..limit)?, &STRING_MARKER)?;
        let configuration = self.string(end.checked_add(gap)?)?;
        DOCUMENT_TAILS
            .iter()
            .map(|&len| configuration.checked_add(len))
            .collect()
    }

    /// Where the Unicode string at `at`, of fewer than 255 units, ends.
    fn string(&self, at: usize) -> Option<usize> {
        let text = at.checked_add(STRING_MARKER.len())?;
        (self.payload.get(at..text)? == STRING_MARKER.as_slice()).then_some(())?;
        let units = *self.payload.get(text).filter(|&&units| units != u8::MAX)?;
        text.checked_add(1)?
            .checked_add(usize::from(units).checked_mul(2)?)
    }

    /// Whether the rest of a vector of `count` hops, whose first ends at `at`,
    /// and the tail of its entry stand at `at`.
    fn closes(&self, at: usize, count: u32, record: u16) -> bool {
        let mut at = at;
        for _ in 1..count {
            let Some(end) = self.neighbour(at, record) else {
                return false;
            };
            at = end;
        }
        self.tail(at).is_some()
    }

    /// Where the hop at `at`, of a face beside the first, ends: a null entry,
    /// or an object of one own word.
    fn neighbour(&self, at: usize, record: u16) -> Option<usize> {
        let tag = self.u16_at(at)?;
        if tag == 0 {
            return at.checked_add(2);
        }
        let start = at.checked_add(2)?;
        let document = self.u16_at(start.checked_add(body::DOCUMENT)?)?;
        (is_class_token(tag)
            && self.u16_at(start.checked_add(body::ZERO)?)? == body::ZERO_VALUE
            && self.u16_at(start.checked_add(body::RECORD_TAG)?)? == record
            && document != 0
            && document < 0x8000)
            .then_some(())?;
        start.checked_add(body::LEN)?.checked_add(4)
    }

    fn tail(&self, at: usize) -> Option<()> {
        let version = at.checked_add(VECTOR_TRAILER.len())?;
        let start = version.checked_add(4)?;
        let field = |offset: usize| start.checked_add(offset);
        let word = |offset: usize| self.u32_at(field(offset)?);
        (self.zeros(at, VECTOR_TRAILER.len())
            && self.zeros(field(tail::LEADING_ZEROS)?, tail::IDENTIFIER)
            && word(tail::FIRST_ZERO)? == tail::FIRST_ZERO_VALUE
            && word(tail::UNSET)? == tail::UNSET_VALUE
            && word(tail::SECOND_ZERO)? == tail::SECOND_ZERO_VALUE
            && [0, 4, 8]
                .into_iter()
                .all(|index| word(tail::RUN + index) == Some((-12_345_i32).cast_unsigned()))
            && word(tail::THIRD_ZERO)? == tail::THIRD_ZERO_VALUE
            && word(tail::VERSION)? == self.u32_at(version)?
            && self.zeros(field(tail::MIDDLE_ZEROS)?, tail::BOX - tail::MIDDLE_ZEROS)
            && word(tail::FOURTH_ZERO)? == tail::FOURTH_ZERO_VALUE
            && word(tail::ONE)? == tail::ONE_VALUE
            && word(tail::LAST_ZERO)? == tail::LAST_ZERO_VALUE)
            .then_some(())
    }
}

#[cfg(test)]
mod tests;
