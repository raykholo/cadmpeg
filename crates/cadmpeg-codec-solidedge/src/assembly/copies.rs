// SPDX-License-Identifier: Apache-2.0
//! The operands of assembly copy definitions (`docs/formats/solidedge.md`
//! §9.16), stated as component mirrors of the assembly's design.
//!
//! A definition names the mirror plane, the seeds that it excludes and its
//! items. Each item names a seed occurrence and the occurrence that the copy
//! creates. The seeds are occurrences of the assembly, or of another document
//! that the assembly links. The external reference of an item states whether
//! the part is mirrored or rotated, the part plane and the placement of the
//! seed; the placement that they give is compared with the stored placement of
//! the result. A copy creates occurrences and changes no body.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{Construction, PlaneValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::assembly::{
    MirrorComponents, MirrorOrientation, MirrorPivot, MirrorResult, MirrorReversal,
};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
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

use super::{occurrence_id, placement};
use crate::extents::MM_PER_M;
use crate::layout::{
    assembly_copy_external as external, assembly_copy_header as header, assembly_copy_item as item,
    assembly_copy_links as links, assembly_copy_value as value, assembly_plane_header,
    assembly_plane_tail as plane_tail,
};
use crate::psm::{Cluster, TypeTable};

/// The classes of an assembly reference plane.
const PLANE_CLASSES: [&str; 2] = ["JAsmRefPlane", "CLSID_JAsmRefPlane"];
/// The class that links a copy definition to the document of its seeds.
const REFERENCE_CLASS: &str = "CLSID_JAssemblyCopyReference";
/// The class that states how the copy makes the result of an item.
const EXTERNAL_CLASS: &str = "CLSID_JExtRefObject";
/// The flag of an external reference whose part is rotated, not mirrored.
const FLAG_ROTATED: u32 = 0x4;
/// The native option that lists the excluded seeds.
const EXCLUDED_SEEDS: &str = "excluded-seed-objects";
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
/// Largest distance in millimetres of a stored result position from the
/// position that the definition gives, and of a part plane from the part
/// origin that it contains.
const EPS_POSITION: f64 = 1e-4;

/// One item of a copy definition.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Item {
    seed: u32,
    result: u32,
    external: u32,
}

/// The seeds that a definition excludes, and its items.
#[derive(Debug)]
struct Taken {
    excluded: Vec<u32>,
    items: Vec<Item>,
}

/// How a copy makes the result of an item.
#[derive(Debug)]
struct Making {
    /// Whether the result keeps the document of its seed.
    rotated: bool,
    /// The placement of the seed in the assembly that holds it.
    seed: Transform,
    /// A point on the part plane, in millimetres of the part document.
    point: [f64; 3],
    /// The unit normal of the part plane.
    normal: [f64; 3],
}

/// The orientation of a result.
struct Oriented {
    orientation: Option<MirrorOrientation>,
    /// Whether the placements gave it, because the external reference of the
    /// item does not read.
    inferred: bool,
}

/// What a copy definition states.
#[derive(Debug)]
pub(crate) enum Reading {
    /// A component mirror.
    Mirror {
        mirror: Box<MirrorComponents>,
        /// The operands that do not read.
        unread: Vec<String>,
        /// Whether the placements alone gave the orientation of a result.
        inferred: bool,
    },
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

/// The excluded seeds and the items of the definition whose name ends at `end`.
/// `None` where one has another form, an item names two results, or the
/// definition has no item.
fn taken(bytes: &[u8], end: usize) -> Option<Taken> {
    let excluded_count = View::u32_le_at(bytes, end.checked_add(links::EXCLUDED_COUNT)?)?;
    let mut at = end.checked_add(links::LEN)?;
    let mut excluded = Vec::new();
    for _ in 0..excluded_count {
        excluded.push(referenced(bytes, at)?);
        at = at.checked_add(value::LEN)?;
    }
    let count = View::u32_le_at(bytes, at)?;
    at = at.checked_add(4)?;
    let mut items = Vec::new();
    for _ in 0..count {
        let next = at.checked_add(item::LEN)?;
        let entry = bytes.get(at..next)?;
        let result = View::u32_le_at(entry, item::RESULT)?;
        if referenced(entry, item::RESULT_VALUE)? != result {
            return None;
        }
        items.push(Item {
            seed: referenced(entry, item::SEED_VALUE)?,
            result,
            external: View::u32_le_at(entry, item::EXTERNAL)?,
        });
        at = next;
    }
    (!items.is_empty()).then_some(Taken { excluded, items })
}

/// How the external reference object `bytes` makes the result of its item.
fn making(bytes: &[u8]) -> Option<Making> {
    let flags = View::u32_le_at(bytes, external::FLAGS)?;
    let point = View::finite_f64s_le_at::<3>(bytes, external::PART_PLANE_POINT)?;
    let normal = View::finite_f64s_le_at::<3>(bytes, external::PART_PLANE_NORMAL)?;
    if (dot(normal, normal).sqrt() - 1.0).abs() > EPS_PLANE_FRAME {
        return None;
    }
    let seed = placement(
        bytes,
        external::ROTATION,
        external::TRANSLATION,
        external::UNIT,
    )
    .ok()?;
    Some(Making {
        rotated: flags & FLAG_ROTATED != 0,
        seed,
        point: point.map(|value| value * MM_PER_M),
        normal,
    })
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

/// `v` reflected in the plane through the origin with the unit normal `normal`.
fn reflect(normal: [f64; 3], v: [f64; 3]) -> [f64; 3] {
    let along = 2.0 * dot(normal, v);
    [0, 1, 2].map(|i| v[i] - along * normal[i])
}

fn column(rows: &[[f64; 4]; 3], index: usize) -> [f64; 3] {
    rows.map(|row| row[index])
}

impl Making {
    /// Whether `result` places a point of the result document as a reflection
    /// in the part plane, the placement `seed` and a reflection in `plane` do.
    fn gives(&self, plane: &PlaneValue, seed: Transform, result: Transform) -> bool {
        let across: [f64; 3] = Vector3::from(plane.normal).into();
        let origin: [f64; 3] = plane.origin.get().into();
        let (seed, result) = (seed.affine_rows(), result.affine_rows());
        let turned = |v: [f64; 3]| seed.map(|row| dot([row[0], row[1], row[2]], v));
        let near = |a: [f64; 3], b: [f64; 3], limit: f64| {
            a.iter().zip(b).all(|(a, b)| (a - b).abs() <= limit)
        };
        let axes = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]];
        let agree = axes.into_iter().enumerate().all(|(index, axis)| {
            let direction = reflect(across, turned(reflect(self.normal, axis)));
            near(direction, column(&result, index), EPS_DIRECTION)
        });
        // The image of the part origin in the part plane.
        let offset = 2.0 * dot(self.normal, self.point);
        let image = turned(self.normal.map(|value| value * offset));
        let from_plane = [0, 1, 2].map(|i| image[i] + column(&seed, 3)[i] - origin[i]);
        let reflected = reflect(across, from_plane);
        let position = [0, 1, 2].map(|i| reflected[i] + origin[i]);
        agree && near(position, column(&result, 3), EPS_POSITION)
    }

    /// The part axis that is normal to the part plane.
    fn reversed(&self) -> Option<MirrorReversal> {
        [MirrorReversal::X, MirrorReversal::Y, MirrorReversal::Z]
            .into_iter()
            .zip(self.normal)
            .find(|(_, component)| (component.abs() - 1.0).abs() <= EPS_DIRECTION)
            .map(|(axis, _)| axis)
    }

    /// The point of the reversal, where the IR has a name for it.
    fn about(&self) -> Option<MirrorPivot> {
        (dot(self.normal, self.point).abs() <= EPS_POSITION).then_some(MirrorPivot::Origin)
    }
}

/// The axis of the seed's own frame that `result` reverses, when `result` is
/// `seed` reflected in `plane` and then reversed along that axis. The point of
/// the reversal is not stated: it moves the result only along the reversed
/// axis, or in any direction when all three axes are reversed.
fn reversal(plane: &PlaneValue, seed: Transform, result: Transform) -> Option<MirrorReversal> {
    let normal: [f64; 3] = Vector3::from(plane.normal).into();
    let origin: [f64; 3] = plane.origin.get().into();
    let (seed, result) = (seed.affine_rows(), result.affine_rows());
    let mut signs = [1.0; 3];
    for (axis, sign) in signs.iter_mut().enumerate() {
        let mirrored = reflect(normal, column(&seed, axis));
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
    let reflected = reflect(normal, from_plane);
    let moved = [0, 1, 2].map(|i| column(&result, 3)[i] - origin[i] - reflected[i]);
    let direction = column(&result, axis);
    let along = dot(moved, direction);
    let across = [0, 1, 2].map(|i| moved[i] - along * direction[i]);
    (dot(across, across).sqrt() <= EPS_POSITION).then_some(reversed)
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

    /// The orientation of `result` as a copy of the occurrence `seed` of the
    /// assembly, or of a seed in a linked document, or why it has none.
    /// `making` is what the external reference of the item states.
    fn orientation(
        &self,
        plane: &PlaneValue,
        seed: Option<&OccurrenceId>,
        result: &OccurrenceId,
        making: Option<&Making>,
    ) -> Result<Oriented, &'static str> {
        let seed = seed.and_then(|seed| self.occurrences.get(seed));
        let result = self
            .occurrences
            .get(result)
            .ok_or("it is not a stated occurrence")?;
        let same_document = seed.map(|seed| seed.prototype == result.prototype);
        let Some(making) = making else {
            let seed = seed.ok_or("its external reference does not read")?;
            if same_document == Some(false) {
                return Ok(Oriented {
                    orientation: None,
                    inferred: true,
                });
            }
            return seed
                .transform
                .zip(result.transform)
                .and_then(|(seed, result)| reversal(plane, seed, result))
                .map(|reversed| Oriented {
                    orientation: Some(MirrorOrientation::SeedAxes {
                        reversed,
                        about: None,
                    }),
                    inferred: true,
                })
                .ok_or(
                    "its external reference does not read, and its placement is not the \
                     reflected placement of its seed with one or three axes reversed",
                );
        };
        let stored = result.transform.ok_or("its placement does not read")?;
        let from = seed.and_then(|seed| seed.transform).unwrap_or(making.seed);
        if !making.gives(plane, from, stored) {
            return Err("its stored placement is not the placement that the definition gives");
        }
        if same_document.is_some_and(|same| same != making.rotated) {
            return Err("its mode does not agree with its document");
        }
        let orientation = if making.rotated {
            Some(MirrorOrientation::SeedAxes {
                reversed: making
                    .reversed()
                    .ok_or("its part plane is not normal to a part axis")?,
                about: making.about(),
            })
        } else {
            None
        };
        Ok(Oriented {
            orientation,
            inferred: false,
        })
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
        let Some(Taken { excluded, items }) = taken(bytes, end) else {
            return Reading::Untyped("its list of seeds and results does not read".to_owned());
        };
        let Some(stored) = NonBlankString::new(STORED_PLACEMENT.to_owned()) else {
            return Reading::Untyped("its orientation name is blank".to_owned());
        };
        let mut unread = Vec::new();
        if linked {
            unread.push(
                "its seeds are occurrences of the linked document and keep their native \
                 identifiers"
                    .to_owned(),
            );
        }
        let mut picks = Vec::new();
        let mut results = Vec::new();
        let mut seeds = BTreeSet::new();
        let mut inferred = false;
        for Item {
            seed,
            result,
            external,
        } in items
        {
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
            let making =
                of_class(external, &[EXTERNAL_CLASS]).and_then(|object| making(object.bytes));
            let oriented = self.orientation(
                &plane,
                (!linked).then_some(&local),
                &occurrence,
                making.as_ref(),
            );
            let orientation = match oriented {
                Ok(oriented) => {
                    inferred |= oriented.inferred;
                    if let (false, Some(MirrorOrientation::SeedAxes { about: None, .. })) =
                        (oriented.inferred, &oriented.orientation)
                    {
                        unread.push(format!(
                            "the result {result:#x} has a part plane away from the part origin; \
                             the point of its reversal is not stated"
                        ));
                    }
                    oriented.orientation
                }
                Err(reason) => {
                    unread.push(format!(
                        "the result {result:#x} keeps its stored placement and has no typed \
                         orientation: {reason}"
                    ));
                    Some(MirrorOrientation::Native(stored.clone()))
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
        let mut native_options = NativeOptions::new();
        if !excluded.is_empty() {
            if let Some(key) = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), EXCLUDED_SEEDS) {
                let seeds = excluded
                    .into_iter()
                    .map(|seed| NativeOption::Integer(Dimension::Literal(i64::from(seed))))
                    .collect();
                native_options.insert(key, NativeOption::List(seeds));
            }
        }
        Reading::Mirror {
            mirror: Box::new(MirrorComponents {
                seeds: Selection {
                    at: Anchor::Current,
                    picks: Picks::Named(picks),
                    native: None,
                },
                plane: Construction::new(Vec::new(), Some(plane)),
                results,
                native_options,
                source_settings: NativeOptions::new(),
            }),
            unread,
            inferred,
        }
    }
}

#[cfg(test)]
mod tests;
