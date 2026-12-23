// SPDX-License-Identifier: Apache-2.0
//! Part-copy features (`docs/formats/solidedge.md` §6.6), projected as stored
//! bodies that link to an external document.

use std::collections::BTreeMap;

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, Rollback};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, Link, StoredOrigin};
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::{
    Anchor, DefinitionRef, Members, PickTarget, Picked, Picks, Selection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition, Storage};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, PositiveReal};
use cadmpeg_ir::transform::Transform;

use super::{feature_id, function_span, Kind, Listed};
use crate::body_records::BodyRecords;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};

/// The function name of a part copy.
pub(crate) const FUNCTION: &str = "JMPartCopyFunction";
/// The native option of a part copy that names the saved bodies it made.
const RESULT_BODY: &str = "result_body";

/// The content of the mirror slot of a part copy.
enum Mirror {
    /// The slot is 0.
    Absent,
    /// A plane, by its unit normal and its distance from the origin along the
    /// normal in millimetres.
    Plane { normal: [f64; 3], distance: f64 },
}

impl Mirror {
    /// Read the object that the slot value `id` names; `None` when it is not
    /// a readable plane.
    fn read(cluster: &Cluster<'_>, types: &TypeTable, id: u32) -> Option<Self> {
        if id == 0 {
            return Some(Self::Absent);
        }
        let object = cluster.object(id)?;
        if types.class_name(object.form, object.flags) != Some("ReferencePlaneObject") {
            return None;
        }
        let plane = crate::reference_planes::plane(&object).ok()?.resolved?;
        let normal = Vector3::from(plane.normal);
        let origin = plane.origin.get();
        Some(Self::Plane {
            normal: [normal.x, normal.y, normal.z],
            distance: normal.dot(Vector3::new(origin.x, origin.y, origin.z)),
        })
    }

    /// The map from the source to the copy. The order of the scale and the
    /// reflection is not read, so a plane off the origin gives a map only at
    /// scale 1, where the order has no effect.
    fn placement(&self, scale: PositiveReal) -> Option<Transform> {
        match *self {
            Self::Absent => Some(Transform::identity()),
            Self::Plane { normal, distance } => {
                if distance != 0.0 && scale.get() != 1.0 {
                    return None;
                }
                Transform::affine(std::array::from_fn(|row| {
                    std::array::from_fn(|column| match normal.get(column) {
                        Some(value) => {
                            f64::from(u8::from(row == column)) - 2.0 * normal[row] * value
                        }
                        None => 2.0 * distance * normal[row] + 0.0,
                    })
                }))
            }
        }
    }
}

pub(super) fn project(
    ctx: &DecodeContext<'_>,
    snapshot: &crate::container::DocStreams<'_, '_>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let feature_indices = ir
        .design
        .features
        .iter()
        .enumerate()
        .map(|(i, row)| (row.id.clone(), i))
        .collect::<std::collections::BTreeMap<_, _>>();
    for entry in listed {
        if entry.kind != Kind::Function(Some(FUNCTION.to_owned())) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = function_span(&object) else {
            continue;
        };
        let reference = |offset: usize| {
            let id = View::u32_le_at(object.bytes, end.checked_add(offset)?)?;
            cluster.object(id)
        };
        let Some(source) = reference(crate::layout::part_copy::SOURCE) else {
            continue;
        };
        if types.class_name(source.form, source.flags) != Some("CLSID_JMPartReference") {
            continue;
        }
        let Some(feature) = feature_indices
            .get(&feature_id(entry.object))
            .and_then(|&i| ir.design.features.get_mut(i))
        else {
            continue;
        };
        let mut native_options = BTreeMap::new();
        let mut scales = Vec::new();
        let site = View::u32_le_at(source.bytes, crate::layout::part_reference::SITE)
            .and_then(|id| cluster.object(id))
            .filter(|o| {
                types
                    .class_name(o.form, o.flags)
                    .is_some_and(|name| crate::assembly::SITE_CLASSES.contains(&name))
            });
        let path = site
            .and_then(|o| snapshot.stream(&crate::assembly::site_stream(o.id)))
            .and_then(|entry| snapshot.open(ctx, entry).ok())
            .and_then(|view| crate::assembly::link_path(view.window()));
        let document = if let (Some(site), Some(path)) = (site, path) {
            let definition = crate::assembly::site_definition(site.id);
            if !ir
                .model
                .product_definitions
                .iter()
                .any(|d| d.id == definition)
            {
                ctx.charge_entities(1, "project Solid Edge referenced document")?;
                ir.model.product_definitions.push(ProductDefinition::new(
                    definition.clone(),
                    Storage::External(ExternalDocument {
                        path: Some(path),
                        ..ExternalDocument::default()
                    }),
                ));
            }
            Some(DefinitionRef {
                definition,
                configuration: None,
            })
        } else {
            None
        };
        let mut unread = vec!["source selection", "associativity", "link health"];
        if document.is_none() {
            unread.push("external document");
        }
        for (offset, name) in [
            (crate::layout::part_copy::DOUBLE_1, "copy_scale_x"),
            (crate::layout::part_copy::DOUBLE_2, "copy_scale_y"),
            (crate::layout::part_copy::DOUBLE_3, "copy_scale_z"),
            (crate::layout::part_copy::DOUBLE_4, "copy_double_4"),
        ] {
            let value = reference(offset)
                .filter(|o| types.class_name(o.form, o.flags) == Some("Double Value Object"))
                .and_then(|o| View::f64_le_at(o.bytes, crate::layout::double_value::VALUE))
                .and_then(FiniteReal::new);
            if value.is_none() {
                unread.push(name);
            }
            if let (Some(key), Some(value)) = (
                CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), name),
                value,
            ) {
                if offset != crate::layout::part_copy::DOUBLE_4 {
                    scales.push(value);
                }
                native_options.insert(key, NativeOption::Real(Dimension::Literal(value)));
            }
        }
        let scale = if scales.len() == 3 && scales[0] == scales[1] && scales[1] == scales[2] {
            PositiveReal::new(scales[0].get())
        } else {
            None
        };
        let mirror = end
            .checked_add(crate::layout::part_copy::MIRROR_PLANE)
            .and_then(|at| View::u32_le_at(object.bytes, at))
            .and_then(|id| Mirror::read(cluster, types, id));
        let transform = scale.and_then(|scale| mirror.as_ref()?.placement(scale));
        let placement = match (&mirror, transform.is_some()) {
            (_, false) => {
                unread.push("placement");
                "the placement stays unread"
            }
            (Some(Mirror::Plane { .. }), true) => {
                "the copy is assumed to be the source reflected about the plane in the mirror slot, with no other placement"
            }
            (_, true) => {
                "the mirror slot is empty, and the copy is assumed to keep the source coordinates"
            }
        };
        feature.definition.operation = FeatureOperation::Stored {
            bodies: None,
            tessellations: Vec::new(),
            origin: StoredOrigin::Linked(Box::new(Link {
                source: None,
                document,
                transform,
                scale,
                associative: None,
                state: None,
                native_ref: None,
            })),
            native_options,
            source_settings: BTreeMap::new(),
        };
        feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
        losses.push(SolidEdgeLossCode::FeaturePartCopyAssumed.note(format!("part copy is read as a linked stored body; the first three double slots are assumed to be x, y and z scale factors; equal positive factors state uniform scale; {placement}")));
        losses.push(
            SolidEdgeLossCode::FeaturePartCopyUnread
                .note(format!("part-copy operands unread: {}; a consumer that takes the body from the linked document must assume that the copy takes the design body of that document in its present state", unread.join(", "))),
        );
    }
    for entry in listed {
        if entry.kind != Kind::Function(Some(FUNCTION.to_owned())) {
            continue;
        }
        if let Some(feature) = feature_indices
            .get(&feature_id(entry.object))
            .and_then(|&i| ir.design.features.get_mut(i))
            .filter(|f| matches!(f.definition.operation, FeatureOperation::Native { .. }))
        {
            feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
            losses.push(SolidEdgeLossCode::FeatureKindUnknown.note("part-copy first source slot does not name a readable CLSID_JMPartReference; the operation stays native"));
        }
    }
    Ok(())
}

/// The pick of the saved body with the identifier `body` (§12.1).
fn body_pick(body: u32, keys: &BTreeMap<u32, BodyId>) -> Picked {
    Picked {
        target: PickTarget::Native { within: None },
        context: None,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("solidedge"),
            value: NativeNameValue::Integers(vec![i64::from(body)]),
        }),
        domain: None,
        witness: None,
        resolved: keys.get(&body).map(|id| vec![EntityRef::Body(id.clone())]),
        resolution: None,
    }
}

/// State the saved bodies whose records name an unsuppressed part copy as
/// their creator, in a document that is built to its end. `keys` maps the body
/// identifiers to the saved bodies. A body that no later feature changed is the
/// result of the copy. The [`RESULT_BODY`] option names another one: it holds
/// the final state and not the result.
pub(crate) fn state_recorded_bodies(
    listed: &[Listed],
    records: &BodyRecords,
    keys: &BTreeMap<u32, BodyId>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (index, entry) in listed.iter().enumerate() {
        if entry.suppressed != Some(false)
            || !matches!(&entry.kind, Kind::Function(Some(name)) if name == FUNCTION)
        {
            continue;
        }
        let made: Vec<_> = records
            .copied
            .iter()
            .filter(|record| record.copy == entry.object)
            .collect();
        let picks: Vec<_> = made
            .iter()
            .map(|record| body_pick(record.body, keys))
            .collect();
        if picks.is_empty() {
            continue;
        }
        let Some(FeatureOperation::Stored {
            bodies,
            native_options,
            ..
        }) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
            .map(|feature| &mut feature.definition.operation)
        else {
            continue;
        };
        let results: Vec<BodyId> = picks
            .iter()
            .filter_map(|pick| match pick.resolved.as_deref() {
                Some([EntityRef::Body(id)]) => Some(id.clone()),
                _ => None,
            })
            .collect();
        let unchanged = made.iter().all(|record| {
            crate::body_targets::copy_is_unchanged(listed, index, record, &records.design)
        });
        if unchanged && results.len() == picks.len() {
            *bodies = Some(results);
            losses.push(SolidEdgeLossCode::FeaturePartCopyAssumed.note(format!(
                "feature object {:#x}: the result is each saved body whose record names the part \
                 copy as its creator; the reader assumes that the number before the plus sign in \
                 the creator text is the object of the part copy, and that a body record lists \
                 each later feature that changed its body",
                entry.object
            )));
            continue;
        }
        let reason = if results.len() == picks.len() {
            "a later feature changes it, or the records do not prove that none does"
        } else {
            "a body identifier names no saved body"
        };
        let (Some(name), Ok(members)) = (
            CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), RESULT_BODY),
            Members::new(picks),
        ) else {
            continue;
        };
        native_options.insert(
            name,
            NativeOption::Selection(Selection {
                at: Anchor::Current,
                picks: Picks::Named(members),
                native: None,
            }),
        );
        losses.push(SolidEdgeLossCode::FeaturePartCopyUnread.note(format!(
            "feature object {:#x}: the {RESULT_BODY} option names the saved body of the part copy \
             in its final state; {reason}, so the body records do not state the result of the copy",
            entry.object
        )));
    }
}

/// State the result body of an unsuppressed part copy that is the only feature
/// that can change a body, when the document has one design body and the
/// timeline is built to its end. A result that is already stated is kept.
pub(crate) fn resolve_bodies(designed: &[BodyId], ir: &mut CadIr, losses: &mut Vec<LossNote>) {
    let root = ir
        .model
        .product_definitions
        .iter()
        .find(|definition| definition.is_root());
    let sole_body = match root.map(|definition| definition.bodies.as_slice()) {
        Some([body]) if designed.contains(body) => Some(body.clone()),
        _ => None,
    };
    let built = ir.design.containers.iter().all(|container| {
        !matches!(container, Container::Ordered { rollback, .. } if *rollback != Some(Rollback::End))
    });
    let mut changing = ir
        .design
        .features
        .iter()
        .enumerate()
        .filter(|(_, feature)| {
            feature.suppressed != Some(Dimension::Literal(true))
                && !feature.definition.operation.cannot_change_state()
        });
    let sole_feature = match (changing.next(), changing.next()) {
        (Some((position, _)), None) => Some(position),
        _ => None,
    };
    for (position, feature) in ir.design.features.iter_mut().enumerate() {
        let active = feature.suppressed == Some(Dimension::Literal(false));
        if let FeatureOperation::Stored {
            bodies,
            origin: StoredOrigin::Linked(link),
            ..
        } = &mut feature.definition.operation
        {
            if bodies.is_some() {
                continue;
            }
            let result = match &sole_body {
                _ if !built => Err("a feature is rolled back"),
                _ if !active => Err("the copy is suppressed or its state is unread"),
                None => Err("the document does not store one design body"),
                Some(_) if sole_feature != Some(position) => Err(if link.document.is_some() {
                    "another feature can change the body, and the document stores the body in its final state only; the linked external document is the source of the copied body"
                } else {
                    "another feature can change the body, and the document stores the body in its final state only"
                }),
                Some(body) => Ok(vec![body.clone()]),
            };
            *bodies = match result {
                Ok(result) => Some(result),
                Err(reason) => {
                    losses.push(
                        SolidEdgeLossCode::FeaturePartCopyUnread
                            .note(format!("part-copy result body is unresolved: {reason}")),
                    );
                    None
                }
            };
        }
    }
}
