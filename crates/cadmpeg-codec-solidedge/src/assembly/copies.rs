// SPDX-License-Identifier: Apache-2.0
//! The operands of assembly copy definitions (`docs/formats/solidedge.md`
//! §9.16), stated as component mirrors of the assembly's design.
//!
//! A definition names the mirror plane and lists its items. Each item names a
//! seed occurrence and the occurrence that the copy creates. The seeds are
//! occurrences of the assembly, or of another document that the assembly
//! links. The orientation of a result comes from the stored placements of the
//! seed and the result. A copy creates occurrences and changes no body.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{Construction, PlaneValue};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::assembly::{
    MirrorComponents, MirrorOrientation, MirrorResult, MirrorReversal,
};
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::selection::{
    Anchor, Members, OccurrencePath, PathStep, PickContext, PickTarget, Picked, Picks, Selection,
    StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::occurrence_id;
use crate::extents::MM_PER_M;
use crate::layout::{
    assembly_copy_header as header, assembly_copy_item as item, assembly_copy_links as links,
    assembly_copy_value as value, assembly_plane_header, assembly_plane_tail as plane_tail,
};
use crate::psm::{Cluster, TypeTable};

/// The classes of an assembly reference plane.
const PLANE_CLASSES: [&str; 2] = ["JAsmRefPlane", "CLSID_JAsmRefPlane"];
/// The class that links a copy definition to the document of its seeds.
const REFERENCE_CLASS: &str = "CLSID_JAssemblyCopyReference";
/// The form word of a definition whose seeds are in a linked document.
const FORM_LINKED: u32 = 2;
/// The form word of a definition whose seeds are in the assembly.
const FORM_LOCAL: u32 = 3;
/// The orientation name of a result whose stored placement has no typed form.
const STORED_PLACEMENT: &str = "stored placement";

/// Largest deviation of a plane's axes from an orthonormal pair.
const EPS_PLANE_FRAME: f64 = 1e-6;
/// Largest deviation of a result direction from the mirrored direction.
const EPS_DIRECTION: f64 = 1e-6;
/// Largest part in millimetres of a result translation that the plane and the
/// reversed axis cannot produce.
const EPS_ACROSS: f64 = 1e-4;

/// One item of a copy definition.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Item {
    seed: u32,
    result: u32,
}

/// What a copy definition states.
#[derive(Debug)]
pub(crate) enum Reading {
    /// A component mirror, and the operands of it that do not read.
    Mirror(Box<MirrorComponents>, Vec<String>),
    /// A component mirror whose operands do not read, and the reason.
    Untyped(String),
    /// A definition of a form that is not known, and the reason.
    Unknown(String),
}

/// The occurrences that the document states, and those that a feature creates.
pub(crate) struct Stated<'a> {
    occurrences: BTreeMap<&'a OccurrenceId, &'a Occurrence>,
    created: BTreeSet<OccurrenceId>,
}

/// The occurrence object that the reference value at `at` of `entry` names.
fn referenced(entry: &[u8], at: usize) -> Option<u32> {
    let bytes = entry.get(at..at.checked_add(value::LEN)?)?;
    let word = |offset| View::u32_le_at(bytes, offset);
    let text_end = value::TEXT.checked_add(value::TEXT_VALUE.len())?;
    (word(value::TAG)? == value::TAG_VALUE
        && word(value::TEXT_BYTES)? == value::TEXT_BYTES_VALUE
        && bytes.get(value::TEXT..text_end)? == value::TEXT_VALUE
        && word(value::KIND)? == value::KIND_VALUE)
        .then(|| word(value::OCCURRENCE))?
}

/// The items of the definition whose name ends at `end`. `None` where an item
/// has another form or names two results.
fn items(bytes: &[u8], end: usize) -> Option<Vec<Item>> {
    let count = View::u32_le_at(bytes, end.checked_add(links::ITEM_COUNT)?)?;
    let mut at = end.checked_add(links::LEN)?;
    let mut found = Vec::new();
    for _ in 0..count {
        let next = at.checked_add(item::LEN)?;
        let entry = bytes.get(at..next)?;
        let result = View::u32_le_at(entry, item::RESULT)?;
        if referenced(entry, item::RESULT_VALUE)? != result {
            return None;
        }
        found.push(Item {
            seed: referenced(entry, item::SEED_VALUE)?,
            result,
        });
        at = next;
    }
    (!found.is_empty()).then_some(found)
}

/// The plane of an assembly reference plane object.
fn plane(bytes: &[u8]) -> Option<PlaneValue> {
    let units = usize::try_from(View::u32_le_at(bytes, assembly_plane_header::NAME_UNITS)?).ok()?;
    let end = assembly_plane_header::LEN.checked_add(units.checked_mul(2)?)?;
    let vector = |offset: usize| {
        View::finite_f64s_le_at::<3>(bytes, end.checked_add(offset)?).map(Vector3::from)
    };
    let point = vector(plane_tail::POINT)?;
    let normal = vector(plane_tail::NORMAL)?;
    let x_axis = vector(plane_tail::X_AXIS)?;
    let unit = |v: Vector3| (v.norm() - 1.0).abs() <= EPS_PLANE_FRAME;
    if !unit(normal) || !unit(x_axis) || normal.dot(x_axis).abs() > EPS_PLANE_FRAME {
        return None;
    }
    Some(PlaneValue {
        origin: FinitePoint3::new(Point3::new(
            point.x * MM_PER_M,
            point.y * MM_PER_M,
            point.z * MM_PER_M,
        ))?,
        normal: UnitVector3::normalized(normal)?,
        x_axis: UnitVector3::normalized(x_axis)?,
    })
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a.iter().zip(b).map(|(a, b)| a * b).sum()
}

/// The axis of the seed's own frame that `result` reverses, when `result` is
/// `seed` reflected in `plane` and then reversed along that axis. The point of
/// the reversal is not stated: it moves the result only along the reversed
/// axis, or in any direction when all three axes are reversed.
fn reversal(plane: &PlaneValue, seed: Transform, result: Transform) -> Option<MirrorReversal> {
    let normal: [f64; 3] = Vector3::from(plane.normal).into();
    let origin: [f64; 3] = plane.origin.get().into();
    let (seed, result) = (seed.affine_rows(), result.affine_rows());
    let column = |rows: &[[f64; 4]; 3], index: usize| rows.map(|row| row[index]);
    let reflect = |v: [f64; 3]| {
        let along = 2.0 * dot(normal, v);
        [0, 1, 2].map(|i| v[i] - along * normal[i])
    };
    let mut signs = [1.0; 3];
    for (axis, sign) in signs.iter_mut().enumerate() {
        let mirrored = reflect(column(&seed, axis));
        let stored = column(&result, axis);
        if dot(mirrored, stored) < 0.0 {
            *sign = -1.0;
        }
        if (0..3).any(|i| (stored[i] - *sign * mirrored[i]).abs() > EPS_DIRECTION) {
            return None;
        }
    }
    let (axis, reversed) = match signs.map(|sign| sign < 0.0) {
        [true, true, true] => return Some(MirrorReversal::All),
        [true, false, false] => (0, MirrorReversal::X),
        [false, true, false] => (1, MirrorReversal::Y),
        [false, false, true] => (2, MirrorReversal::Z),
        _ => return None,
    };
    let from_plane = [0, 1, 2].map(|i| column(&seed, 3)[i] - origin[i]);
    let reflected = reflect(from_plane);
    let moved = [0, 1, 2].map(|i| column(&result, 3)[i] - origin[i] - reflected[i]);
    let direction = column(&result, axis);
    let along = dot(moved, direction);
    let across = [0, 1, 2].map(|i| moved[i] - along * direction[i]);
    (dot(across, across).sqrt() <= EPS_ACROSS).then_some(reversed)
}

/// The component pick of a seed that `step` names.
fn seed_pick(step: StepRef) -> Picked {
    Picked {
        target: PickTarget::Component,
        context: Some(PickContext::Occurrence(OccurrencePath(vec![PathStep {
            occurrence: step,
            configuration: None,
        }]))),
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

impl<'a> Stated<'a> {
    pub(crate) fn of(ir: &'a CadIr) -> Self {
        Self {
            occurrences: ir
                .model
                .occurrences
                .iter()
                .map(|occurrence| (&occurrence.id, occurrence))
                .collect(),
            created: ir
                .design
                .features
                .iter()
                .filter_map(|feature| match &feature.definition.operation {
                    FeatureOperation::ComponentPattern(pattern) => Some(&pattern.instances),
                    _ => None,
                })
                .flatten()
                .flat_map(|instance| instance.occurrences.iter().cloned())
                .collect(),
        }
    }

    /// The orientation of `result` as the mirror of the assembly's occurrence
    /// `seed`, or why the placements do not give one. A result of another
    /// document has the opposite hand, which states no orientation.
    fn orientation(
        &self,
        plane: &PlaneValue,
        seed: &OccurrenceId,
        result: &OccurrenceId,
    ) -> Result<Option<MirrorOrientation>, &'static str> {
        let seed = self
            .occurrences
            .get(seed)
            .ok_or("its seed is not a stated occurrence")?;
        let result = self
            .occurrences
            .get(result)
            .ok_or("it is not a stated occurrence")?;
        if seed.prototype != result.prototype {
            return Ok(None);
        }
        seed.transform
            .zip(result.transform)
            .and_then(|(seed, result)| reversal(plane, seed, result))
            .map(|reversed| {
                Some(MirrorOrientation::SeedAxes {
                    reversed,
                    about: None,
                })
            })
            .ok_or(
                "its placement is not the reflected placement of its seed with one or three \
                 axes reversed",
            )
    }

    /// Read the copy definition `bytes`.
    pub(crate) fn read(
        &mut self,
        cluster: &Cluster<'_>,
        types: &TypeTable,
        bytes: &[u8],
    ) -> Reading {
        let of_class = |object: u32, classes: &[&str]| {
            cluster.object(object).filter(|found| {
                types
                    .class_name(found.form, found.flags)
                    .is_some_and(|name| classes.contains(&name))
            })
        };
        let units = View::u32_le_at(bytes, header::NAME_UNITS);
        let Some(end) = units
            .and_then(|units| usize::try_from(units).ok())
            .and_then(|units| header::LEN.checked_add(units.checked_mul(2)?))
        else {
            return Reading::Unknown("its name does not read".to_owned());
        };
        let word = |offset: usize| View::u32_le_at(bytes, end.checked_add(offset)?);
        let (Some(form), Some(reference), Some(plane_object)) = (
            word(links::FORM),
            word(links::REFERENCE),
            word(links::PLANE),
        ) else {
            return Reading::Unknown("its links do not read".to_owned());
        };
        let linked = match form {
            FORM_LINKED if of_class(reference, &[REFERENCE_CLASS]).is_some() => true,
            FORM_LOCAL if reference == 0 => false,
            _ => {
                return Reading::Unknown(format!(
                    "its form word {form} and its reference link are not a known form"
                ))
            }
        };
        let Some(plane_object) = of_class(plane_object, &PLANE_CLASSES) else {
            return Reading::Unknown("it names no assembly reference plane".to_owned());
        };
        let Some(plane) = plane(plane_object.bytes) else {
            return Reading::Untyped("its mirror plane does not read".to_owned());
        };
        let Some(items) = items(bytes, end) else {
            return Reading::Untyped("its list of seeds and results does not read".to_owned());
        };
        let Some(stored) = NonBlankString::new(STORED_PLACEMENT.to_owned()) else {
            return Reading::Untyped("its orientation name is blank".to_owned());
        };
        let mut unread = Vec::new();
        if linked {
            unread.push(
                "its seeds are occurrences of the linked document; their placements, and the \
                 orientation of each result, are not read"
                    .to_owned(),
            );
        }
        let mut picks = Vec::new();
        let mut results = Vec::new();
        let mut seeds = BTreeSet::new();
        for Item { seed, result } in items {
            let occurrence = occurrence_id(result);
            let omitted = if !self.occurrences.contains_key(&occurrence) {
                Some("it is not a stated occurrence")
            } else if !seeds.insert(seed) {
                Some("an earlier item has the same seed")
            } else if !self.created.insert(occurrence.clone()) {
                Some("another item or feature creates it")
            } else {
                None
            };
            if let Some(reason) = omitted {
                unread.push(format!("the result {result:#x} is left out: {reason}"));
                continue;
            }
            let local = occurrence_id(seed);
            let orientation = if linked {
                Some(MirrorOrientation::Native(stored.clone()))
            } else {
                match self.orientation(&plane, &local, &occurrence) {
                    Ok(orientation) => orientation,
                    Err(reason) => {
                        unread.push(format!(
                            "the result {result:#x} has no typed orientation: {reason}"
                        ));
                        Some(MirrorOrientation::Native(stored.clone()))
                    }
                }
            };
            let step = if !linked && self.occurrences.contains_key(&local) {
                StepRef::Occurrence(local)
            } else {
                StepRef::Native(NativeName {
                    codec: cadmpeg_ir::codec_id!("solidedge"),
                    value: NativeNameValue::Integers(vec![i64::from(seed)]),
                })
            };
            picks.push(seed_pick(step));
            results.push(MirrorResult {
                occurrence,
                orientation,
            });
        }
        if results.is_empty() {
            return Reading::Untyped(unread.join("; "));
        }
        let Ok(picks) = Members::new(picks) else {
            return Reading::Untyped("its seeds are not distinct".to_owned());
        };
        Reading::Mirror(
            Box::new(MirrorComponents {
                seeds: Selection {
                    at: Anchor::Current,
                    picks: Picks::Named(picks),
                    native: None,
                },
                plane: Construction::new(Vec::new(), Some(plane)),
                results,
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
            }),
            unread,
        )
    }
}

#[cfg(test)]
mod tests;
