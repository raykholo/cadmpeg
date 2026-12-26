// SPDX-License-Identifier: Apache-2.0
//! The cut bodies or faces and the tools of a split (`moSplit_c`), a surface
//! cut (`moSurfCut_c`) and a projected split line (`moPLine_c`)
//! (sldprt.md, "Split operands").
//!
//! The reader works on the object's own interval, so it also reads an object
//! behind the point where the archive walk stops.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use cadmpeg_core::decode::View;

use super::component_paths::{component_source, same_component_path_semantics};
use super::is_class_token;
use super::scalars::FeatureObjects;
use super::selections::{component_vector_path_at, COMPACT_EDGE_VECTOR_MARKER};
use crate::layout::mfc_new_class_header as class_header;
use crate::layout::scale_body_reference as reference;
use crate::layout::split_face_tail as face_tail;
use crate::layout::split_plane_tail as plane_tail;
use crate::records::{
    FeatureHistory, FeatureInputClass, FeatureInputComponentPathEntry, FeatureInputLane,
};

#[cfg(test)]
mod tests;

const PROJECTION_CLASS: &str = "moPLineProject_c";

/// The classes of the pointer to a tool.
const TOOL_CLASSES: [&str; 2] = ["moPlaneRef_w", "moSingleFaceRef_w"];

/// The first flag byte of a reference to a face of a body.
const FACE_FLAG: u8 = 0x40;

/// The split-line pointer (u16) and the u32 before the face count of a
/// projection.
const PROJECTION_HEAD: usize = std::mem::size_of::<u16>() + std::mem::size_of::<u32>();

/// The features whose operands this module reads.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Form {
    /// Counted target bodies, then counted tools, then the pieces.
    Split,
    /// Counted target bodies, then at most one plane or face as the tool.
    SurfaceCut,
    /// The counted faces of the one projection object.
    SplitLine,
}

impl Form {
    fn of(class: Option<&str>) -> Option<(Self, &'static str)> {
        Some(match class? {
            "moSplit_c" => (Self::Split, "moSplit_c"),
            "moSurfCut_c" => (Self::SurfaceCut, "moSurfCut_c"),
            "moPLine_c" => (Self::SplitLine, "moPLine_c"),
            _ => return None,
        })
    }
}

/// One cut body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct SplitBody {
    /// The byte offset of the body object in its lane.
    pub(crate) offset: usize,
    /// The `ATOM_ID_2001` identifier of the body in the input state.
    pub(crate) label: u32,
}

/// A face of an input body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct SplitFace {
    /// The byte offset of the marker of the face's component vector.
    pub(crate) marker: u64,
    /// The face, then the faces beside it.
    pub(crate) components: Vec<FeatureInputComponentPathEntry>,
}

impl SplitFace {
    /// The feature number and the local identifier of the face.
    fn identity(&self) -> Option<(u32, u32)> {
        let face = self.components.first()?;
        Some((component_source(face)?, face.local_id?))
    }

    /// The feature number of the face's producer.
    pub(crate) fn producer(&self) -> Option<u32> {
        component_source(self.components.first()?)
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum SplitOperandTool {
    /// The reference plane of this feature number.
    Plane(u32),
    Face(SplitFace),
}

/// The operands of one feature.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct SplitOperands {
    /// The identifier of the lane that holds the object.
    pub(crate) lane: String,
    pub(crate) bodies: Vec<SplitBody>,
    /// The cut faces of a split line.
    pub(crate) faces: Vec<SplitFace>,
    /// Empty where a surface cut names neither a plane nor a face.
    pub(crate) tools: Vec<SplitOperandTool>,
}

impl SplitOperands {
    fn states(&self, other: &Self) -> bool {
        let labels = |read: &Self| {
            read.bodies
                .iter()
                .map(|body| body.label)
                .collect::<Vec<_>>()
        };
        let faces = |one: &[SplitFace], other: &[SplitFace]| {
            one.len() == other.len()
                && one.iter().zip(other).all(|(one, other)| {
                    same_component_path_semantics(&one.components, &other.components)
                })
        };
        let tools = self.tools.len() == other.tools.len()
            && self
                .tools
                .iter()
                .zip(&other.tools)
                .all(|(one, other)| match (one, other) {
                    (SplitOperandTool::Plane(one), SplitOperandTool::Plane(other)) => one == other,
                    (SplitOperandTool::Face(one), SplitOperandTool::Face(other)) => {
                        same_component_path_semantics(&one.components, &other.components)
                    }
                    _ => false,
                });
        labels(self) == labels(other) && faces(&self.faces, &other.faces) && tools
    }

    /// Every face that the operands name.
    pub(crate) fn all_faces(&self) -> impl Iterator<Item = &SplitFace> {
        let tools = self.tools.iter().filter_map(|tool| match tool {
            SplitOperandTool::Face(face) => Some(face),
            SplitOperandTool::Plane(_) => None,
        });
        self.faces.iter().chain(tools)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum OperandGap {
    ConflictingLanes,
    MissingTool,
    MissingBody,
    DuplicateBody,
    MultipleCutTools,
    UnknownTool,
    MultipleProjections,
    MissingFaceVector,
    CountMismatch,
    UnknownToolClass,
}

impl std::fmt::Display for OperandGap {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(match self {
            Self::ConflictingLanes => "another lane states other operands",
            Self::MissingTool => "no tool follows the cut bodies",
            Self::MissingBody => "the first reference names no body",
            Self::DuplicateBody => "two entries name one body",
            Self::MultipleCutTools => "a surface cut names two tools",
            Self::UnknownTool => "a tool is neither a reference plane nor a face of a cut body",
            Self::MultipleProjections => "a split line has two projections",
            Self::MissingFaceVector => "a face reference has no component vector",
            Self::CountMismatch => "an operand count differs from the references that follow it",
            Self::UnknownToolClass => "the tool pointer has no unique declared class",
        })
    }
}

/// Why an object that holds operand references states no operands.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Refusal {
    pub(crate) offset: usize,
    pub(crate) reason: OperandGap,
}

/// An unread operand list and the object that holds it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Unread {
    pub(crate) class: &'static str,
    pub(crate) lane: String,
    pub(crate) refusal: Refusal,
}

/// The splits of a part by history record.
#[derive(Debug, Default)]
pub(crate) struct SplitRoster {
    pub(crate) operands: HashMap<String, SplitOperands>,
    pub(crate) unread: BTreeMap<String, Unread>,
}

impl SplitRoster {
    /// The operands of each split where every lane that holds its operand
    /// references states the same ones.
    pub(crate) fn read(histories: &[FeatureHistory], lanes: &[FeatureInputLane]) -> Self {
        let forms = histories
            .iter()
            .flat_map(|history| &history.features)
            .filter_map(|feature| {
                Some((
                    feature.id.as_str(),
                    Form::of(feature.input_class.as_deref())?,
                ))
            })
            .collect::<BTreeMap<_, _>>();
        let mut roster = Self::default();
        if forms.is_empty() {
            return roster;
        }
        for lane in lanes {
            let objects = FeatureObjects::new(histories, lane);
            for (&id, &(form, class)) in &forms {
                let mut records = histories.iter().flat_map(|history| &history.features);
                let Some(record) = records.find(|record| record.id == id) else {
                    continue;
                };
                let Some(std::ops::Range { start, end }) = objects.span(record) else {
                    continue;
                };
                let object = Object {
                    payload: &lane.native_payload,
                    classes: &lane.classes,
                    start,
                    end: end.min(lane.native_payload.len()),
                };
                let refusal = match object.operands(form) {
                    None => continue,
                    Some(Err(refusal)) => refusal,
                    Some(Ok(mut operands)) => {
                        operands.lane.clone_from(&lane.id);
                        match roster.operands.get(id) {
                            Some(first) if !first.states(&operands) => Refusal {
                                offset: start,
                                reason: OperandGap::ConflictingLanes,
                            },
                            Some(_) => continue,
                            None => {
                                roster.operands.insert(id.to_owned(), operands);
                                continue;
                            }
                        }
                    }
                };
                roster.unread.entry(id.to_owned()).or_insert(Unread {
                    class,
                    lane: lane.id.clone(),
                    refusal,
                });
            }
        }
        let Self { operands, unread } = &mut roster;
        operands.retain(|id, _| !unread.contains_key(id));
        roster
    }
}

/// The marker of each face that the splits of `lane` name as an operand.
pub(crate) fn face_markers(histories: &[FeatureHistory], lane: &FeatureInputLane) -> Vec<u64> {
    let roster = SplitRoster::read(histories, std::slice::from_ref(lane));
    let markers = roster
        .operands
        .values()
        .flat_map(SplitOperands::all_faces)
        .map(|face| face.marker)
        .collect::<BTreeSet<_>>();
    markers.into_iter().collect()
}

/// The object pointer that opens a wrapped reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Pointer<'a> {
    offset: usize,
    /// The class, where the pointer declares it.
    declared: Option<&'a str>,
}

/// The fixed head of a typed component reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Reference<'a> {
    offset: usize,
    pointer: Option<Pointer<'a>>,
    tags: (u16, u16),
    flag: u8,
    label: u32,
}

impl Reference<'_> {
    fn is_body(&self) -> bool {
        self.pointer.is_none() && self.flag == 0 && !matches!(self.label, 0 | u32::MAX)
    }

    /// Whether `other` is a further entry of the unwrapped list that this
    /// reference opens.
    fn lists(&self, other: &Self) -> bool {
        other.pointer.is_none() && other.tags == self.tags && other.flag == self.flag
    }
}

struct Object<'a> {
    payload: &'a [u8],
    classes: &'a [FeatureInputClass],
    start: usize,
    end: usize,
}

impl<'a> Object<'a> {
    /// `None` where the object holds no operand reference.
    fn operands(&self, form: Form) -> Option<Result<SplitOperands, Refusal>> {
        match form {
            Form::SplitLine => self.projection(),
            Form::Split | Form::SurfaceCut => {
                let references = self.references(self.start);
                let first = references.first().filter(|first| first.pointer.is_none())?;
                Some(self.cut(form, *first, &references))
            }
        }
    }

    fn cut(
        &self,
        form: Form,
        first: Reference<'a>,
        references: &[Reference<'a>],
    ) -> Result<SplitOperands, Refusal> {
        if !first.is_body() {
            return Err(refuse(first.offset, OperandGap::MissingBody));
        }
        let listed = references
            .iter()
            .take_while(|other| first.lists(other))
            .copied()
            .collect::<Vec<_>>();
        self.counted(first.offset, listed.len())?;
        if listed.iter().any(|reference| !reference.is_body()) {
            return Err(refuse(first.offset, OperandGap::MissingBody));
        }
        let bodies = listed
            .iter()
            .map(|body| SplitBody {
                offset: body.offset,
                label: body.label,
            })
            .collect::<Vec<_>>();
        let labels = bodies
            .iter()
            .map(|body| body.label)
            .collect::<BTreeSet<_>>();
        if labels.len() != bodies.len() {
            return Err(refuse(first.offset, OperandGap::DuplicateBody));
        }
        let wrapped = references
            .iter()
            .skip(listed.len())
            .filter_map(|tool| Some((tool.pointer?, tool)));
        let tools = match form {
            Form::Split => {
                // The pieces are pointers to the cut bodies.
                let tools = wrapped
                    .take_while(|(_, tool)| tool.tags.0 != first.tags.0)
                    .collect::<Vec<_>>();
                let (pointer, _) = tools
                    .first()
                    .ok_or_else(|| refuse(first.offset, OperandGap::MissingTool))?;
                self.counted(pointer.offset, tools.len())?;
                tools
            }
            Form::SurfaceCut | Form::SplitLine => {
                let tools = wrapped.collect::<Vec<_>>();
                if let [_, (pointer, _), ..] = tools.as_slice() {
                    return Err(refuse(pointer.offset, OperandGap::MultipleCutTools));
                }
                tools
            }
        };
        let tools = tools
            .into_iter()
            .map(|(pointer, tool)| {
                if pointer.declared.is_none() {
                    return Err(refuse(pointer.offset, OperandGap::UnknownToolClass));
                }
                self.tool(pointer, tool, &labels)
                    .ok_or_else(|| refuse(tool.offset, OperandGap::UnknownTool))
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(SplitOperands {
            bodies,
            tools,
            ..SplitOperands::default()
        })
    }

    fn projection(&self) -> Option<Result<SplitOperands, Refusal>> {
        let mut projections = self.classes.iter().filter_map(|class| {
            let offset = usize::try_from(class.offset).ok()?;
            (class.name == PROJECTION_CLASS && (self.start..self.end).contains(&offset))
                .then_some(offset)
        });
        let offset = projections.next()?;
        if projections.next().is_some() {
            return Some(Err(refuse(offset, OperandGap::MultipleProjections)));
        }
        let first_at =
            offset + class_header::LEN + PROJECTION_CLASS.len() + PROJECTION_HEAD + COUNT;
        let references = self.references(first_at);
        let first = references
            .first()
            .filter(|first| first.offset == first_at && first.flag == FACE_FLAG)?;
        let listed = references
            .iter()
            .take_while(|other| first.lists(other))
            .collect::<Vec<_>>();
        let faces = self.counted(first_at, listed.len()).and_then(|()| {
            listed
                .into_iter()
                .map(|face| {
                    self.face(face)
                        .ok_or_else(|| refuse(face.offset, OperandGap::MissingFaceVector))
                })
                .collect::<Result<Vec<_>, _>>()
        });
        Some(faces.map(|faces| SplitOperands {
            faces,
            ..SplitOperands::default()
        }))
    }

    /// Checks the u16 count that ends at `list`.
    fn counted(&self, list: usize, entries: usize) -> Result<(), Refusal> {
        let stated = list
            .checked_sub(COUNT)
            .and_then(|at| View::u16_le_at(self.payload, at));
        if entries != 0 && stated.map(usize::from) == Some(entries) {
            Ok(())
        } else {
            Err(refuse(list, OperandGap::CountMismatch))
        }
    }

    fn tool(
        &self,
        pointer: Pointer<'_>,
        tool: &Reference<'_>,
        bodies: &BTreeSet<u32>,
    ) -> Option<SplitOperandTool> {
        if pointer
            .declared
            .is_some_and(|class| !TOOL_CLASSES.contains(&class))
        {
            return None;
        }
        match (pointer.declared?, tool.flag, tool.label) {
            ("moPlaneRef_w", 0, 0) => {
                let tail = self.tail(tool, plane_tail::LEN)?;
                let word =
                    |at| View::u32_le_at(tail, at).filter(|word| !matches!(*word, 0 | u32::MAX));
                word(plane_tail::STAMP)?;
                (tail.get(plane_tail::ZEROS..plane_tail::FEATURE)? == plane_tail::ZEROS_VALUE)
                    .then_some(SplitOperandTool::Plane(word(plane_tail::FEATURE)?))
            }
            ("moSingleFaceRef_w", FACE_FLAG, label) if bodies.contains(&label) => {
                self.face(tool).map(SplitOperandTool::Face)
            }
            _ => None,
        }
    }

    fn face(&self, face: &Reference<'_>) -> Option<SplitFace> {
        let tail = self.tail(face, face_tail::LEN)?;
        let fits = tail.get(face_tail::ZEROS..face_tail::VECTOR_TAG)? == face_tail::ZEROS_VALUE
            && View::u16_le_at(tail, face_tail::VECTOR_TAG).is_some_and(is_class_token)
            && View::u32_le_at(tail, face_tail::ONE)? == face_tail::ONE_VALUE
            && View::u32_le_at(tail, face_tail::ZERO)? == face_tail::ZERO_VALUE
            && tail.get(face_tail::MARKER..)? == COMPACT_EDGE_VECTOR_MARKER;
        if !fits {
            return None;
        }
        let marker = face.offset + reference::LEN + face_tail::MARKER;
        let face = SplitFace {
            marker: u64::try_from(marker).ok()?,
            components: component_vector_path_at(self.payload.get(..self.end)?, marker)?,
        };
        face.identity().is_some().then_some(face)
    }

    fn tail(&self, head: &Reference<'_>, length: usize) -> Option<&'a [u8]> {
        let start = head.offset + reference::LEN;
        self.payload.get(..self.end)?.get(start..start + length)
    }

    /// The references of the object from `from`, in stream order.
    fn references(&self, from: usize) -> Vec<Reference<'a>> {
        let mut references = Vec::new();
        let mut at = from;
        while at + reference::LEN <= self.end {
            if let Some(found) = self.reference_at(at) {
                references.push(found);
                at += reference::LEN;
            } else {
                at += 1;
            }
        }
        references
    }

    fn reference_at(&self, at: usize) -> Option<Reference<'a>> {
        let bytes = self.payload.get(at..at.checked_add(reference::LEN)?)?;
        let field = |from: usize, value: &[u8]| {
            bytes
                .get(from..)
                .is_some_and(|bytes| bytes.starts_with(value))
        };
        let tag = |at| View::u16_le_at(bytes, at).filter(|tag| is_class_token(*tag));
        let tags = (tag(reference::BODY_TAG)?, tag(reference::CHILD_TAG)?);
        let flag = *bytes.get(reference::FLAGS)?;
        if !field(reference::FORM, &reference::FORM_VALUE.to_le_bytes())
            || !matches!(flag, 0 | FACE_FLAG)
            || !field(reference::FLAGS + 1, &[0; 2])
            || !field(reference::ZEROS, &reference::ZEROS_VALUE)
            || !field(reference::SENTINEL, &reference::SENTINEL_VALUE)
        {
            return None;
        }
        Some(Reference {
            offset: at,
            pointer: self.pointer(at),
            tags,
            flag,
            label: View::u32_le_at(bytes, reference::IDENTITY)?,
        })
    }

    /// The pointer that ends at the reference at `at`: a class declaration or
    /// a class tag.
    fn pointer(&self, at: usize) -> Option<Pointer<'a>> {
        let mut declarations = self.classes.iter().filter_map(|class| {
            let offset = usize::try_from(class.offset).ok()?;
            (offset >= self.start && offset + class_header::LEN + class.name.len() == at).then_some(
                Pointer {
                    offset,
                    declared: Some(class.name.as_str()),
                },
            )
        });
        if let Some(first) = declarations.next() {
            return Some(if declarations.next().is_none() {
                first
            } else {
                Pointer {
                    declared: None,
                    ..first
                }
            });
        }
        let offset = at.checked_sub(TAG).filter(|offset| *offset >= self.start)?;
        View::u16_le_at(self.payload, offset)
            .filter(|tag| is_class_token(*tag))
            .map(|_| Pointer {
                offset,
                declared: None,
            })
    }
}

/// The length of the u16 count before a list.
const COUNT: usize = 2;

/// The length of a class tag.
const TAG: usize = 2;

fn refuse(offset: usize, reason: OperandGap) -> Refusal {
    Refusal { offset, reason }
}
