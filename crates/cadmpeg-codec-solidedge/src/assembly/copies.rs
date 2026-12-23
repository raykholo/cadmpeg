// SPDX-License-Identifier: Apache-2.0
//! Assembly copy definitions (`docs/formats/solidedge.md` §9.16), stated as a
//! mirror of components.
//!
//! A `CLSID_JAssemblyCopyFeature` object names its mirror plane and lists one
//! row for each mirrored occurrence. A row names the seed, the result
//! occurrence and an external reference that stores the placement of the seed.
//! The seeds are occurrences of the assembly itself, or of the assembly that
//! the copy reference names. The definition changes no body.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{kinds, Construction, PlaneValue};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::assembly::{
    MirrorComponents, MirrorOrientation, MirrorResult, MirrorReversal,
};
use cadmpeg_ir::design::selection::{
    Anchor, DefinitionRef, Members, OccurrencePath, PathStep, PickContext, PickTarget, Picked,
    Picks, Selection, StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use super::{occurrence_id, placement, reals, site_definition, REFERENCE_CLASSES, SITE_CLASSES};
use crate::construction;
use crate::extents::MM_PER_M;
use crate::layout::{
    assembly_copy_header as header, assembly_copy_links as links,
    assembly_copy_placement as closing, assembly_copy_reference, assembly_copy_row as row,
    assembly_reference_plane as frame, external_reference,
};
use crate::psm::{Cluster, Object, TypeTable};

/// The classes of an assembly reference plane.
const PLANE_CLASSES: [&str; 2] = ["CLSID_JAsmRefPlane", "JAsmRefPlane"];
/// The class of the object that names the source assembly.
const COPY_REFERENCE_CLASSES: [&str; 2] =
    ["CLSID_JAssemblyCopyReference", "JAssemblyCopyReference"];
/// The class of the object that stores the placement of a seed.
const EXTERNAL_CLASSES: [&str; 2] = ["CLSID_JExtRefObject", "JExtRefObject"];

/// The form of an external reference whose result is another document.
const FORM_OPPOSITE_HAND: u32 = 1;
/// The forms of an external reference whose result is the document of the seed.
const FORMS_COPY: [u32; 2] = [5, 7];

/// Largest deviation of a linear entry from an axis reversal.
const EPS_REVERSAL: f64 = 1e-4;
/// Largest translation across the reversed axis, in millimetres.
const EPS_ACROSS_MM: f64 = 1e-2;
/// Largest deviation of a plane axis from a unit vector.
const EPS_PLANE_UNIT: f64 = 1e-6;
/// Largest deviation of the closing placement from the identity.
const EPS_CLOSING: f64 = 1e-9;

/// A mirror that an assembly copy definition states.
pub(crate) struct Mirror {
    pub(crate) operation: MirrorComponents,
    /// The site object of the assembly that owns the seeds, where it is not
    /// this assembly.
    pub(crate) source_site: Option<u32>,
    /// The coordinate system object that the definition names.
    pub(crate) coordinate_system: Option<u32>,
    /// Why the orientation of a result is not read, for each such result.
    pub(crate) unread: Vec<String>,
}

fn word(object: &Object<'_>, at: usize, what: &str) -> Result<u32, String> {
    View::u32_le_at(object.bytes, at)
        .ok_or_else(|| format!("the object is too short for the {what}"))
}

/// The object `id` where its class is one of `classes`.
fn of_class<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    id: u32,
    classes: &[&str],
    what: &str,
) -> Result<Object<'a>, String> {
    cluster
        .object(id)
        .filter(|object| {
            types
                .class_name(object.form, object.flags)
                .is_some_and(|name| classes.contains(&name))
        })
        .ok_or_else(|| format!("the {what} {id:#x} does not resolve"))
}

/// The offset after the counted name of an object (§9.16).
fn name_end(object: &Object<'_>) -> Result<usize, String> {
    usize::try_from(word(object, header::NAME_UNITS, "name length")?)
        .ok()
        .and_then(|units| units.checked_mul(2))
        .and_then(|bytes| header::LEN.checked_add(bytes))
        .ok_or_else(|| "the name length overflows".to_owned())
}

fn offset(base: usize, field: usize) -> Result<usize, String> {
    base.checked_add(field)
        .ok_or_else(|| "an offset overflows".to_owned())
}

/// The plane of an assembly reference plane, in millimetres.
fn plane(object: &Object<'_>) -> Result<PlaneValue, String> {
    let end = name_end(object)?;
    let vector = |field: usize| -> Result<Vector3, String> {
        let [x, y, z] = reals::<3>(object.bytes, offset(end, field)?)
            .ok_or_else(|| "the mirror plane holds a value that is not finite".to_owned())?;
        Ok(Vector3::new(x, y, z))
    };
    let unit = |vector: Vector3| {
        ((vector.norm() - 1.0).abs() <= EPS_PLANE_UNIT)
            .then(|| UnitVector3::normalized(vector))
            .flatten()
            .ok_or_else(|| "a mirror plane axis is not a unit vector".to_owned())
    };
    let point = vector(frame::POINT)?;
    let normal = vector(frame::NORMAL)?;
    let x_axis = vector(frame::X_AXIS)?;
    if normal.dot(x_axis).abs() > EPS_PLANE_UNIT {
        return Err("the mirror plane axes are not perpendicular".to_owned());
    }
    Ok(PlaneValue {
        origin: FinitePoint3::new(Point3::new(
            point.x * MM_PER_M,
            point.y * MM_PER_M,
            point.z * MM_PER_M,
        ))
        .ok_or_else(|| "the mirror plane point is not finite".to_owned())?,
        normal: unit(normal)?,
        x_axis: unit(x_axis)?,
    })
}

/// The reflection across `plane`.
fn reflection(plane: &PlaneValue) -> Option<Transform> {
    let normal = Vector3::from(plane.normal);
    let n = [normal.x, normal.y, normal.z];
    let origin = plane.origin.get();
    let distance = origin.x * n[0] + origin.y * n[1] + origin.z * n[2];
    Transform::affine(std::array::from_fn(|i| {
        std::array::from_fn(|j| {
            if j == 3 {
                2.0 * distance * n[i]
            } else {
                f64::from(u8::from(i == j)) - 2.0 * n[i] * n[j]
            }
        })
    }))
}

/// The seed axis that `result` reverses against the reflection of `seed`.
/// `None` where the result is not the reflected seed with one axis, or all
/// three, reversed.
fn reversal(seed: Transform, reflection: Transform, result: Transform) -> Option<MirrorReversal> {
    let local = seed
        .try_inverse_affine()
        .ok()?
        .compose(reflection)
        .ok()?
        .compose(result)
        .ok()?
        .affine_rows();
    [
        (MirrorReversal::X, [-1.0, 1.0, 1.0]),
        (MirrorReversal::Y, [1.0, -1.0, 1.0]),
        (MirrorReversal::Z, [1.0, 1.0, -1.0]),
        (MirrorReversal::All, [-1.0, -1.0, -1.0]),
    ]
    .into_iter()
    .find(|(_, signs)| {
        local.iter().enumerate().all(|(i, line)| {
            let linear = (0..3).all(|j| {
                let want = if i == j { signs[i] } else { 0.0 };
                (line[j] - want).abs() <= EPS_REVERSAL
            });
            linear && (signs[i] < 0.0 || line[3].abs() <= EPS_ACROSS_MM)
        })
    })
    .map(|(axis, _)| axis)
}

/// Whether the 32 bytes at `at` are the head of a row part (§9.16).
fn is_head(bytes: &[u8], at: usize) -> bool {
    let field = |offset: usize| View::u32_le_at(bytes, at.checked_add(offset)?);
    let name = at
        .checked_add(row::NAME)
        .and_then(|start| bytes.get(start..start.checked_add(row::NAME_VALUE.len())?));
    field(row::KIND) == Some(row::KIND_VALUE)
        && field(row::NAME_LENGTH) == Some(row::NAME_LENGTH_VALUE)
        && name == Some(&row::NAME_VALUE[..])
        && field(row::VALUE_LENGTH) == Some(row::VALUE_LENGTH_VALUE)
}

/// One row: the seed, the result and the external reference.
struct Row {
    seed: u32,
    result: u32,
    external: u32,
}

/// The rows of the definition `object` whose name ends at `end`. The rows and
/// one closing placement, the identity, follow the row count.
fn rows(object: &Object<'_>, end: usize) -> Result<Vec<Row>, String> {
    let count = usize::try_from(word(object, offset(end, links::COUNT)?, "row count")?)
        .map_err(|_| "the row count is too large".to_owned())?;
    let mut at = offset(end, links::LEN)?;
    let room = object
        .bytes
        .len()
        .checked_sub(at)
        .map_or(0, |rest| rest / row::LEN);
    if count == 0 || count > room {
        return Err(format!("the row count {count} does not fit the object"));
    }
    let mut rows = Vec::new();
    for _ in 0..count {
        if !is_head(object.bytes, at) || !is_head(object.bytes, offset(at, row::SECOND_HEAD)?) {
            return Err("a row head does not read".to_owned());
        }
        let field = |field: usize, what: &str| word(object, offset(at, field)?, what);
        let result = field(row::RESULT, "result")?;
        if field(row::RESULT_REPEAT, "repeated result")? != result {
            return Err("a row names two results".to_owned());
        }
        rows.push(Row {
            seed: field(row::SEED, "seed")?,
            result,
            external: field(row::EXTERNAL, "external reference")?,
        });
        at = offset(at, row::LEN)?;
    }
    let stored = placement(
        object.bytes,
        offset(at, closing::ROTATION)?,
        offset(at, closing::TRANSLATION)?,
        offset(at, closing::UNIT)?,
    )?;
    let identity = Transform::identity().affine_rows();
    let same = stored
        .affine_rows()
        .iter()
        .flatten()
        .zip(identity.iter().flatten())
        .all(|(stored, want)| (stored - want).abs() <= EPS_CLOSING);
    if !same {
        return Err("the closing placement is not the identity".to_owned());
    }
    Ok(rows)
}

/// The site object of the assembly that the copy reference `id` names.
fn source_site(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Result<u32, String> {
    let reference = of_class(
        cluster,
        types,
        id,
        &COPY_REFERENCE_CLASSES,
        "copy reference",
    )?;
    let site = word(&reference, assembly_copy_reference::SITE, "source site")?;
    of_class(cluster, types, site, &SITE_CLASSES, "source site").map(|site| site.id)
}

/// The pick of the seed occurrence `seed`: of this assembly, or of the
/// assembly of the site `source`.
fn seed_pick(seed: u32, source: Option<u32>) -> Picked {
    let path = |occurrence| {
        OccurrencePath(vec![PathStep {
            occurrence,
            configuration: None,
        }])
    };
    let context = match source {
        None => PickContext::Occurrence(path(StepRef::Occurrence(occurrence_id(seed)))),
        Some(site) => PickContext::InContext {
            assembly: DefinitionRef {
                definition: site_definition(site),
                configuration: None,
            },
            own: None,
            target: Some(path(StepRef::Native(NativeName {
                codec: cadmpeg_ir::codec_id!("solidedge"),
                value: NativeNameValue::Integers(vec![i64::from(seed)]),
            }))),
        },
    };
    Picked {
        target: PickTarget::Component,
        context: Some(context),
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

/// The orientation of a result (§9.16), or `Err` where it does not read.
/// `same_document` states whether the seed and the result have one prototype,
/// where the document states both.
fn orientation(
    external: &Object<'_>,
    reflection: Transform,
    result: Option<Transform>,
    same_document: Option<bool>,
) -> Result<Option<MirrorOrientation>, String> {
    let form = word(external, external_reference::FORM, "reference form")?;
    if form == FORM_OPPOSITE_HAND && same_document != Some(true) {
        return Ok(None);
    }
    if !FORMS_COPY.contains(&form) || same_document == Some(false) {
        return Err(format!(
            "the reference form {form} does not fit the documents"
        ));
    }
    let seed = placement(
        external.bytes,
        external_reference::ROTATION,
        external_reference::TRANSLATION,
        external_reference::UNIT,
    )?;
    let reversed = result
        .and_then(|result| reversal(seed, reflection, result))
        .ok_or_else(|| "the result is not the reflected seed with an axis reversed".to_owned())?;
    Ok(Some(MirrorOrientation::SeedAxes {
        reversed,
        about: None,
    }))
}

/// The occurrences that a component pattern or mirror creates.
pub(crate) fn created(operation: &FeatureOperation) -> Vec<&OccurrenceId> {
    match operation {
        FeatureOperation::ComponentPattern(pattern) => pattern
            .instances
            .iter()
            .flat_map(|instance| &instance.occurrences)
            .collect(),
        FeatureOperation::MirrorComponents(mirror) => mirror
            .results
            .iter()
            .map(|result| &result.occurrence)
            .collect(),
        _ => Vec::new(),
    }
}

/// The mirror that the assembly copy definition `object` states. The
/// occurrences of the assembly are in `ir`. Another feature creates each of the
/// `earlier` occurrences.
pub(crate) fn mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    ir: &CadIr,
    earlier: &BTreeSet<OccurrenceId>,
) -> Result<Mirror, String> {
    let end = name_end(object)?;
    let plane_object = word(object, offset(end, links::PLANE)?, "mirror plane")?;
    let plane = plane(&of_class(
        cluster,
        types,
        plane_object,
        &PLANE_CLASSES,
        "mirror plane",
    )?)?;
    let reflection =
        reflection(&plane).ok_or_else(|| "the mirror plane has no reflection".to_owned())?;
    let source_site = match word(object, offset(end, links::REFERENCE)?, "copy reference")? {
        0 => None,
        id => Some(source_site(cluster, types, id)?),
    };
    let coordinate_system = Some(word(
        object,
        offset(end, links::COORDINATE_SYSTEM)?,
        "coordinate system",
    )?)
    .filter(|&id| id != 0);
    let stated: BTreeMap<&OccurrenceId, _> = ir
        .model
        .occurrences
        .iter()
        .map(|occurrence| (&occurrence.id, occurrence))
        .collect();
    let mut own = BTreeSet::new();
    let mut seeds = Vec::new();
    let mut results = Vec::new();
    let mut unread = Vec::new();
    for entry in rows(object, end)? {
        for (id, what) in [(entry.result, "result")]
            .into_iter()
            .chain(source_site.is_none().then_some((entry.seed, "seed")))
        {
            of_class(cluster, types, id, &REFERENCE_CLASSES, what)?;
        }
        let external = of_class(
            cluster,
            types,
            entry.external,
            &EXTERNAL_CLASSES,
            "external reference",
        )?;
        let occurrence = occurrence_id(entry.result);
        let result = stated
            .get(&occurrence)
            .ok_or_else(|| format!("the result {:#x} is not a stated occurrence", entry.result))?;
        if earlier.contains(&occurrence) || !own.insert(occurrence.clone()) {
            return Err(format!(
                "another row or feature creates the result {:#x}",
                entry.result
            ));
        }
        let same_document = match source_site {
            Some(_) => None,
            None => {
                let seed = stated.get(&occurrence_id(entry.seed)).ok_or_else(|| {
                    format!("the seed {:#x} is not a stated occurrence", entry.seed)
                })?;
                Some(seed.prototype == result.prototype)
            }
        };
        let orientation = match orientation(&external, reflection, result.transform, same_document)
        {
            Ok(orientation) => orientation,
            Err(reason) => {
                unread.push(format!("result {:#x}: {reason}", entry.result));
                NonBlankString::new("unread").map(MirrorOrientation::Native)
            }
        };
        seeds.push(seed_pick(entry.seed, source_site));
        results.push(MirrorResult {
            occurrence,
            orientation,
        });
    }
    Ok(Mirror {
        operation: MirrorComponents {
            seeds: Selection {
                at: Anchor::Input,
                picks: Picks::Named(
                    Members::new(seeds).map_err(|_| "two rows name one seed".to_owned())?,
                ),
                native: None,
            },
            plane: Construction::<kinds::Plane> {
                resolved: Some(plane),
                ..construction::empty()
            },
            results,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
        },
        source_site,
        coordinate_system,
        unread,
    })
}

#[cfg(test)]
mod tests;
