// SPDX-License-Identifier: Apache-2.0
//! Assembly copies (`docs/formats/solidedge.md` §9.16): the occurrences an
//! assembly copy reads and makes, stated as a component mirror of the
//! assembly's design.
//!
//! A mirror copy pairs each source occurrence with its copy and names a base
//! plane. The sources are occurrences of this document, or of the document
//! that the copy reference names. Each pair has an external reference object:
//! its form states whether the copy is the opposite hand of its source, and
//! it holds the placement of the source at the last update. The reversed axis
//! of a copy is not stored: the decoder derives it from that placement and
//! the copy's placement and charges `assembly.copy-orientation-assumed`. A
//! pair whose placements the plane does not carry into each other keeps a
//! native orientation and charges `assembly.copy-operands-pending`.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::{kinds, Construction, PlaneValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::assembly::{
    MirrorComponents, MirrorOrientation, MirrorResult, MirrorReversal,
};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{
    Anchor, DefinitionRef, Members, OccurrencePath, PathStep, PickContext, PickTarget, Picked,
    Picks, Selection, StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::OccurrenceId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::products::Occurrence;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};

use crate::assembly::{occurrence_id, placement, site_definition, SITE_CLASSES};
use crate::layout::{
    assembly_copy_definition as definition, assembly_copy_header as header,
    assembly_copy_item as item, assembly_copy_links as links, assembly_copy_placement as closing,
    assembly_copy_reference, assembly_ref_plane_frame as plane_frame, external_reference,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};

/// The kind word of a mirror copy of occurrences of the same document.
const KIND_MIRROR: u32 = 3;
/// The kind word of a copy of the occurrences of another document.
const KIND_DOCUMENT: u32 = 2;
/// The reference form of a pair whose copy is the opposite hand of its source.
const FORM_OPPOSITE_HAND: u32 = 1;
/// The reference forms of a pair whose copy is the document of its source.
const FORMS_SAME_DOCUMENT: [u32; 2] = [5, 7];
/// The class of the object that names the document of the sources.
const COPY_REFERENCE_CLASSES: [&str; 2] =
    ["CLSID_JAssemblyCopyReference", "JAssemblyCopyReference"];
/// The class of the external reference object of a pair.
const EXTERNAL_CLASSES: [&str; 2] = ["CLSID_JExtRefObject", "JExtRefObject"];
/// The class of a base plane of an assembly.
const PLANE_CLASS: &str = "CLSID_JAsmRefPlane";
/// The same class under its name without a prefix.
const PLANE_CLASS_SHORT: &str = "JAsmRefPlane";
/// The text of the reference collection an item names, twice.
const ITEM_TEXT: &str = "References";
/// The native orientation of a copy that its plane does not carry.
const STORED_PLACEMENT: &str = "stored-placement";

/// Largest deviation of a direction cosine from the expected one.
const EPS_DIRECTION: f64 = 1e-6;
/// Largest deviation of a translation from the carried one, in millimetres.
const EPS_POSITION_MM: f64 = 1e-6;
/// Largest distance of a base plane from the assembly origin, in metres.
const EPS_ORIGIN_M: f64 = 1e-9;
/// Largest deviation of an entry of the definition's placement from identity.
const EPS_IDENTITY: f64 = 1e-9;

type Matrix = [[f64; 3]; 3];

/// One item of the list: a source occurrence object, its copy and the
/// external reference object of the pair.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Pair {
    source: u32,
    copy: u32,
    external: u32,
}

/// The kind word and the pairs of an assembly copy.
struct Definition {
    kind: u32,
    reference: u32,
    plane: u32,
    system: u32,
    pairs: Vec<Pair>,
}

/// A mirror copy, with the losses of its pairs.
pub(super) struct Read {
    pub(super) mirror: MirrorComponents,
    pub(super) losses: Vec<LossNote>,
    /// The site object of the document of the sources, where it is not this one.
    pub(super) source_site: Option<u32>,
}

fn word(bytes: &[u8], base: usize, offset: usize) -> Option<u32> {
    View::u32_le_at(bytes, base.checked_add(offset)?)
}

fn reals<const N: usize>(bytes: &[u8], at: usize) -> Option<[f64; N]> {
    let mut values = [0.0; N];
    for (index, value) in values.iter_mut().enumerate() {
        let offset = index.checked_mul(8)?.checked_add(at)?;
        *value = View::f64_le_at(bytes, offset).filter(|real| real.is_finite())?;
    }
    Some(values)
}

/// The offset after the counted UTF-16LE name of a copy or a base plane.
fn name_end(bytes: &[u8]) -> Option<usize> {
    let units = usize::try_from(View::u32_le_at(bytes, header::NAME_UNITS)?).ok()?;
    let end = header::LEN.checked_add(units.checked_mul(2)?)?;
    (end <= bytes.len()).then_some(end)
}

/// Whether the text at `at` is [`ITEM_TEXT`].
fn is_item_text(bytes: &[u8], at: usize) -> bool {
    let units = ITEM_TEXT.encode_utf16().flat_map(u16::to_le_bytes);
    bytes.get(at..).is_some_and(|rest| {
        rest.len() >= 2 * ITEM_TEXT.len()
            && units.eq(rest.iter().copied().take(2 * ITEM_TEXT.len()))
    })
}

/// The pair of the item at `at`, where its constant fields and its repeated
/// copy identifier read.
fn pair(bytes: &[u8], at: usize) -> Option<Pair> {
    let constant = [
        (item::SOURCE_KIND, item::SOURCE_KIND_VALUE),
        (item::SOURCE_TEXT_BYTES, item::SOURCE_TEXT_BYTES_VALUE),
        (item::SOURCE_BYTES, item::SOURCE_BYTES_VALUE),
        (item::COPY_KIND, item::COPY_KIND_VALUE),
        (item::COPY_TEXT_BYTES, item::COPY_TEXT_BYTES_VALUE),
        (item::COPY_BYTES, item::COPY_BYTES_VALUE),
    ]
    .iter()
    .all(|&(offset, value)| word(bytes, at, offset) == Some(value));
    let texts = is_item_text(bytes, at.checked_add(item::SOURCE_TEXT)?)
        && is_item_text(bytes, at.checked_add(item::COPY_TEXT)?);
    let copy = word(bytes, at, item::COPY)?;
    if !constant || !texts || word(bytes, at, item::COPY_REPEAT)? != copy {
        return None;
    }
    Some(Pair {
        source: word(bytes, at, item::SOURCE)?,
        copy,
        external: word(bytes, at, item::EXTERNAL)?,
    })
}

/// Whether the placement at `at` is the identity.
fn is_identity(bytes: &[u8], at: usize) -> Option<bool> {
    let rotation: [f64; 9] = reals(bytes, at.checked_add(closing::ROTATION)?)?;
    let translation: [f64; 3] = reals(bytes, at.checked_add(closing::TRANSLATION)?)?;
    let [unit] = reals::<1>(bytes, at.checked_add(closing::UNIT)?)?;
    let diagonal = |index: usize| if index.is_multiple_of(4) { 1.0 } else { 0.0 };
    Some(
        rotation
            .iter()
            .enumerate()
            .all(|(index, value)| (value - diagonal(index)).abs() <= EPS_IDENTITY)
            && translation.iter().all(|value| value.abs() <= EPS_IDENTITY)
            && (unit - 1.0).abs() <= EPS_IDENTITY,
    )
}

/// The definition an assembly copy object stores.
fn read(bytes: &[u8]) -> Result<Definition, &'static str> {
    const SHORT: &str = "the object is too short for its definition";
    let base = name_end(bytes).ok_or(SHORT)?;
    let kind = word(bytes, base, definition::KIND).ok_or(SHORT)?;
    let reference = word(bytes, base, links::REFERENCE).ok_or(SHORT)?;
    let plane = word(bytes, base, links::PLANE).ok_or(SHORT)?;
    let system = word(bytes, base, definition::COORDINATE_SYSTEM).ok_or(SHORT)?;
    let count = word(bytes, base, definition::COUNT)
        .and_then(|count| usize::try_from(count).ok())
        .ok_or(SHORT)?;
    let first = base.checked_add(definition::LEN).ok_or(SHORT)?;
    let after = count
        .checked_mul(item::LEN)
        .and_then(|len| first.checked_add(len))
        .ok_or(SHORT)?;
    if after.checked_add(closing::LEN) != Some(bytes.len()) {
        return Err("the pair list does not end at the placement of the object");
    }
    if is_identity(bytes, after) != Some(true) {
        return Err("the placement of the definition is not the identity");
    }
    let pairs = (first..after)
        .step_by(item::LEN)
        .map(|at| pair(bytes, at))
        .collect::<Option<Vec<_>>>()
        .ok_or("an item of the pair list does not read")?;
    Ok(Definition {
        kind,
        reference,
        plane,
        system,
        pairs,
    })
}

/// State `value` under `name` in `options`.
fn state(options: &mut NativeOptions, name: &str, value: NativeOption) {
    if let Some(key) = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name) {
        options.insert(key, value);
    }
}

fn integer(value: u32) -> NativeOption {
    NativeOption::Integer(Dimension::Literal(i64::from(value)))
}

/// State the coordinate system object of `definition`, where it names one.
fn state_system(options: &mut NativeOptions, definition: &Definition) {
    if definition.system != 0 {
        state(
            options,
            "copy-coordinate-system-object",
            integer(definition.system),
        );
    }
}

/// The source and copy identifiers of a copy that stays native, in item order.
pub(super) fn pair_options(bytes: &[u8]) -> NativeOptions {
    let mut options = NativeOptions::new();
    let Ok(definition) = read(bytes) else {
        return options;
    };
    let list = |select: fn(&Pair) -> u32| {
        NativeOption::List(
            definition
                .pairs
                .iter()
                .map(|pair| integer(select(pair)))
                .collect(),
        )
    };
    for (name, value) in [
        ("copy-source-objects", list(|pair| pair.source)),
        ("copy-result-objects", list(|pair| pair.copy)),
    ] {
        state(&mut options, name, value);
    }
    state_system(&mut options, &definition);
    options
}

/// The base plane `object`, which contains the assembly origin.
fn base_plane(object: &Object<'_>) -> Option<PlaneValue> {
    let base = name_end(object.bytes)?;
    let at = |offset: usize| reals::<3>(object.bytes, base.checked_add(offset)?);
    let vector = |[x, y, z]: [f64; 3]| Vector3::new(x, y, z);
    let origin = at(plane_frame::ORIGIN)?;
    let normal = vector(at(plane_frame::NORMAL)?);
    let x_axis = vector(at(plane_frame::X_AXIS)?);
    let unit = |direction: Vector3| (direction.norm() - 1.0).abs() <= EPS_DIRECTION;
    if origin.iter().any(|value| value.abs() > EPS_ORIGIN_M)
        || !unit(normal)
        || !unit(x_axis)
        || normal.dot(x_axis).abs() > EPS_DIRECTION
    {
        return None;
    }
    Some(PlaneValue {
        origin: FinitePoint3::new(Point3::new(0.0, 0.0, 0.0))?,
        normal: UnitVector3::normalized(normal)?,
        x_axis: UnitVector3::normalized(x_axis)?,
    })
}

/// `m` applied to the column vector `v`.
fn apply(m: &Matrix, v: [f64; 3]) -> [f64; 3] {
    std::array::from_fn(|row| m[row].iter().zip(v).map(|(a, b)| a * b).sum())
}

/// The transpose of `m`.
fn transposed(m: &Matrix) -> Matrix {
    std::array::from_fn(|row| std::array::from_fn(|column| m[column][row]))
}

/// The rotation and the translation of a placement.
fn parts(transform: Transform) -> (Matrix, [f64; 3]) {
    let rows = transform.affine_rows();
    (
        std::array::from_fn(|row| [rows[row][0], rows[row][1], rows[row][2]]),
        std::array::from_fn(|row| rows[row][3]),
    )
}

/// The reversal of the source's own axes under which the reflection of
/// `source` across the plane through the origin with `normal` is `copy`, or
/// `None` where none is. A reversal of one axis can be through any point of
/// that axis; `through_origin` asks for the source's origin. A reversal of the
/// three axes is through the source's origin.
fn reversal(
    normal: UnitVector3,
    source: Transform,
    copy: Transform,
    through_origin: bool,
) -> Option<MirrorReversal> {
    let normal = Vector3::from(normal);
    let n = [normal.x, normal.y, normal.z];
    let mirror: Matrix = std::array::from_fn(|row| {
        std::array::from_fn(|column| {
            let unit = if row == column { 1.0 } else { 0.0 };
            unit - 2.0 * n[row] * n[column]
        })
    });
    let (source_axes, source_at) = parts(source);
    let (copy_axes, copy_at) = parts(copy);
    // Express the copy in the source's axes, before the reflection.
    let to_source = |v: [f64; 3]| apply(&transposed(&source_axes), apply(&mirror, v));
    let mut reversed = [false; 3];
    for (axis, column) in transposed(&copy_axes).into_iter().enumerate() {
        let local = to_source(column);
        let sign = local[axis].signum();
        let agrees = local.iter().enumerate().all(|(row, value)| {
            let want = if row == axis { sign } else { 0.0 };
            (value - want).abs() <= EPS_DIRECTION
        });
        if !agrees {
            return None;
        }
        reversed[axis] = sign < 0.0;
    }
    let carried = apply(&mirror, source_at);
    let offset = to_source(std::array::from_fn(|row| copy_at[row] - carried[row]));
    let (reversal, free) = match reversed {
        [true, false, false] => (MirrorReversal::X, Some(0)),
        [false, true, false] => (MirrorReversal::Y, Some(1)),
        [false, false, true] => (MirrorReversal::Z, Some(2)),
        [true, true, true] => (MirrorReversal::All, None),
        _ => return None,
    };
    offset
        .iter()
        .enumerate()
        .all(|(axis, value)| {
            (!through_origin && free == Some(axis)) || value.abs() <= EPS_POSITION_MM
        })
        .then_some(reversal)
}

/// The occurrences the features of the design make.
pub(super) fn made(ir: &CadIr) -> BTreeSet<OccurrenceId> {
    let mut made = BTreeSet::new();
    for feature in &ir.design.features {
        match &feature.definition.operation {
            FeatureOperation::ComponentPattern(pattern) => made.extend(
                pattern
                    .instances
                    .iter()
                    .flat_map(|instance| instance.occurrences.iter().cloned()),
            ),
            FeatureOperation::MirrorComponents(mirror) => made.extend(
                mirror
                    .results
                    .iter()
                    .map(|result| result.occurrence.clone()),
            ),
            _ => {}
        }
    }
    made
}

fn component_pick(source: &Occurrence) -> Picked {
    Picked {
        target: PickTarget::Component,
        context: Some(PickContext::Occurrence(OccurrencePath(vec![PathStep {
            occurrence: StepRef::Occurrence(source.id.clone()),
            configuration: None,
        }]))),
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

/// The object `id` where its class is one of `classes`.
fn of_class<'a>(
    cluster: &Cluster<'a>,
    types: &TypeTable,
    id: u32,
    classes: &[&str],
) -> Option<Object<'a>> {
    cluster.object(id).filter(|object| {
        types
            .class_name(object.form, object.flags)
            .is_some_and(|name| classes.contains(&name))
    })
}

/// The site object of the document that the copy reference `id` names.
fn source_site(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<u32> {
    let reference = of_class(cluster, types, id, &COPY_REFERENCE_CLASSES)?;
    let site = word(reference.bytes, 0, assembly_copy_reference::SITE)?;
    of_class(cluster, types, site, &SITE_CLASSES).map(|site| site.id)
}

/// The pick of the source object `source` of the document of the site `site`.
fn foreign_pick(source: u32, site: u32) -> Picked {
    Picked {
        target: PickTarget::Component,
        context: Some(PickContext::InContext {
            assembly: DefinitionRef {
                definition: site_definition(site),
                configuration: None,
            },
            own: None,
            target: Some(OccurrencePath(vec![PathStep {
                occurrence: StepRef::Native(NativeName {
                    codec: cadmpeg_ir::codec_id!("solidedge"),
                    value: NativeNameValue::Integers(vec![i64::from(source)]),
                }),
                configuration: None,
            }])),
        }),
        native: None,
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    }
}

/// Whether two placements agree.
fn same_placement(a: Transform, b: Transform) -> bool {
    a.affine_rows().iter().zip(b.affine_rows()).all(|(a, b)| {
        a.iter().zip(b).enumerate().all(|(column, (a, b))| {
            let limit = if column == 3 {
                EPS_POSITION_MM
            } else {
                EPS_DIRECTION
            };
            (a - b).abs() <= limit
        })
    })
}

/// The component mirror the assembly copy object `bytes` states, or why it
/// stays native. `made` holds the occurrences that features make; a stated
/// mirror adds its copies.
pub(super) fn mirror(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    bytes: &[u8],
    ir: &CadIr,
    made: &mut BTreeSet<OccurrenceId>,
) -> Result<Read, &'static str> {
    let definition = read(bytes)?;
    let source_site = match (definition.kind, definition.reference) {
        (KIND_MIRROR, 0) => None,
        (KIND_DOCUMENT, reference) if reference != 0 => Some(
            source_site(cluster, types, reference)
                .ok_or("the document of its sources does not resolve")?,
        ),
        (KIND_MIRROR | KIND_DOCUMENT, _) => {
            return Err("its copy reference does not fit its kind word");
        }
        _ => return Err("its kind word is not known"),
    };
    if definition.pairs.is_empty() {
        return Err("it lists no occurrence");
    }
    let plane = cluster
        .object(definition.plane)
        .filter(|object| {
            types
                .class_name(object.form, object.flags)
                .is_some_and(|name| [PLANE_CLASS, PLANE_CLASS_SHORT].contains(&name))
        })
        .and_then(|object| base_plane(&object))
        .ok_or("its mirror plane does not read as a base plane")?;
    let occurrences: BTreeMap<_, _> = ir
        .model
        .occurrences
        .iter()
        .map(|occurrence| (&occurrence.id, occurrence))
        .collect();
    let sources: BTreeSet<_> = definition.pairs.iter().map(|pair| pair.source).collect();
    let mut copies = BTreeSet::new();
    let mut picks = Vec::new();
    let mut results = Vec::new();
    let mut losses = Vec::new();
    let mut oriented = 0_usize;
    let mut opposed = 0_usize;
    let mut carried = false;
    let mut stale = 0_usize;
    for &Pair {
        source,
        copy,
        external,
    } in &definition.pairs
    {
        const UNSTATED: &str = "an occurrence of the pair list is not stated";
        let result = *occurrences.get(&occurrence_id(copy)).ok_or(UNSTATED)?;
        // Source identifiers of another document are not ones of this document.
        let seed = match source_site {
            Some(_) => None,
            None => Some(*occurrences.get(&occurrence_id(source)).ok_or(UNSTATED)?),
        };
        if (seed.is_some() && sources.contains(&copy))
            || made.contains(&result.id)
            || !copies.insert(result.id.clone())
        {
            return Err("a copy of the pair list is a source or belongs to another feature");
        }
        let external = of_class(cluster, types, external, &EXTERNAL_CLASSES)
            .ok_or("an external reference of the pair list does not resolve")?;
        let form = word(external.bytes, 0, external_reference::FORM)
            .ok_or("an external reference of the pair list does not read")?;
        let stored = placement(
            external.bytes,
            external_reference::ROTATION,
            external_reference::TRANSLATION,
            external_reference::UNIT,
        )
        .ok();
        let opposite = form == FORM_OPPOSITE_HAND;
        let fits = (opposite || FORMS_SAME_DOCUMENT.contains(&form))
            && seed.is_none_or(|seed| opposite == (seed.prototype != result.prototype));
        let reversed = stored
            .zip(result.transform)
            .filter(|_| fits)
            .and_then(|(stored, copy)| reversal(plane.normal, stored, copy, opposite));
        carried |= reversed.is_some();
        let moved = seed
            .and_then(|seed| seed.transform)
            .zip(stored)
            .is_some_and(|(seed, stored)| !same_placement(seed, stored));
        if reversed.is_some() && moved {
            stale += 1;
        }
        let orientation = match reversed {
            Some(_) if opposite => {
                opposed += 1;
                None
            }
            Some(reversed) => {
                oriented += 1;
                Some(MirrorOrientation::SeedAxes {
                    reversed,
                    about: None,
                })
            }
            None => {
                losses.push(SolidEdgeLossCode::AssemblyCopyOperandsPending.note(format!(
                    "the reference form {form} and the mirror plane do not carry source object \
                     {source:#x} into its copy {copy:#x}; the copy keeps its stored placement and \
                     its orientation is native"
                )));
                Some(MirrorOrientation::Native(
                    NonBlankString::new(STORED_PLACEMENT.to_owned())
                        .ok_or("the native orientation is blank")?,
                ))
            }
        };
        picks.push(match (seed, source_site) {
            (Some(seed), _) => component_pick(seed),
            (None, Some(site)) => foreign_pick(source, site),
            (None, None) => return Err(UNSTATED),
        });
        results.push(MirrorResult {
            occurrence: result.id.clone(),
            orientation,
        });
    }
    if !carried {
        return Err("its mirror plane carries no source occurrence into its copy");
    }
    if oriented > 0 {
        losses.push(
            SolidEdgeLossCode::AssemblyCopyOrientationAssumed.note(format!(
            "the reversed axis of {oriented} mirrored occurrence(s) is derived from the stored \
             placements; the point of the reversal is not stated"
        )),
        );
    }
    if opposed > 0 {
        losses.push(
            SolidEdgeLossCode::AssemblyCopyOrientationAssumed.note(format!(
            "{opposed} mirrored occurrence(s) of another document are read as the opposite hand \
             of their sources; the geometry of that document is not compared"
        )),
        );
    }
    if stale > 0 {
        losses.push(SolidEdgeLossCode::AssemblyCopyOperandsPending.note(format!(
            "{stale} source occurrence(s) moved after the last update of the copy; each copy \
             keeps its stored placement"
        )));
    }
    let mut native_options = NativeOptions::new();
    state_system(&mut native_options, &definition);
    let picks = Members::new(picks).map_err(|_| "it lists a source occurrence twice")?;
    made.append(&mut copies);
    Ok(Read {
        mirror: MirrorComponents {
            seeds: Selection {
                at: Anchor::Current,
                picks: Picks::Named(picks),
                native: None,
            },
            plane: Construction::<kinds::Plane> {
                resolved: Some(plane),
                ..crate::construction::empty()
            },
            results,
            native_options,
            source_settings: NativeOptions::new(),
        },
        losses,
        source_site,
    })
}

#[cfg(test)]
mod tests;
