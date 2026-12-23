// SPDX-License-Identifier: Apache-2.0
//! Part-copy features (`docs/formats/solidedge.md` §6.6), projected as stored
//! bodies that link to an external document.

use std::collections::BTreeMap;

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::container::{Container, Rollback};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{FeatureOperation, Link, LinkState, StoredOrigin};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::DefinitionRef;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition, Storage};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::transform::Transform;

use super::{feature_id, function_span, Kind, Listed};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};

/// The function of a stored body that keeps no link, the form a part copy
/// takes when its link is broken (§6.6).
pub(super) const BODY_FUNCTION: &str = "JMBodyFeatureAssocFunc";
/// The fourth double of a copy whose plane slot is a mirror plane (§6.6).
const MIRROR_OPTION: f64 = 44.0;
/// The link status of a copy that is up to date (§6.6).
const STATUS_CURRENT: u32 = 0;
/// The link status of a copy whose source changed after the last update
/// (§6.6).
const STATUS_OUT_OF_DATE: u32 = 0x88;

/// The link state of a part copy whose name ends at `end`, or `None` for
/// another layout or status value.
fn link_state(bytes: &[u8], end: usize) -> Option<LinkState> {
    use crate::layout::part_copy::{STATUS, STATUS_CLASS, STATUS_CLASS_VALUE};
    let class = bytes.get(end.checked_add(STATUS_CLASS)?..end.checked_add(STATUS)?)?;
    if class != STATUS_CLASS_VALUE {
        return None;
    }
    match View::u32_le_at(bytes, end.checked_add(STATUS)?)? {
        STATUS_CURRENT => Some(LinkState::Current),
        STATUS_OUT_OF_DATE => Some(LinkState::OutOfDate),
        _ => None,
    }
}

/// The reflection about the plane of a `ReferencePlaneObject`, in
/// millimetres.
fn reflection(plane: &crate::psm::Object<'_>) -> Option<Transform> {
    let value = crate::reference_planes::plane(plane).ok()?.resolved?;
    let normal = value.normal.as_raw();
    let origin = value.origin.as_raw();
    let n = [normal.x, normal.y, normal.z];
    let distance = origin.x * n[0] + origin.y * n[1] + origin.z * n[2];
    let row = |i: usize| {
        let entry = |j: usize| f64::from(u8::from(i == j)) - 2.0 * n[i] * n[j];
        [entry(0), entry(1), entry(2), 2.0 * distance * n[i]]
    };
    Transform::affine([row(0), row(1), row(2)])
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
        if entry.kind != Kind::Function(Some("JMPartCopyFunction".to_owned())) {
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
        let mut option = None;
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
        let mut unread = vec![
            "source selection",
            "source configuration",
            "coordinate-system placement",
            "frozen link",
            "flatten option",
        ];
        let state = link_state(object.bytes, end);
        if state.is_none() {
            unread.push("link state");
        }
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
                if offset == crate::layout::part_copy::DOUBLE_4 {
                    option = Some(value);
                } else {
                    scales.push(value);
                }
                native_options.insert(key, NativeOption::Real(Dimension::Literal(value)));
            }
        }
        let scale = if scales.len() == 3 && scales[0] == scales[1] && scales[1] == scales[2] {
            cadmpeg_ir::scalar::PositiveReal::new(scales[0].get())
        } else {
            None
        };
        let plane_slot = end
            .checked_add(crate::layout::part_copy::MIRROR_PLANE)
            .and_then(|at| View::u32_le_at(object.bytes, at));
        let transform = match plane_slot {
            Some(0) => None,
            Some(id) => {
                let mirror = cluster
                    .object(id)
                    .filter(|o| {
                        types.class_name(o.form, o.flags) == Some(crate::patterns::PLANE_CLASS)
                    })
                    .filter(|_| option == FiniteReal::new(MIRROR_OPTION))
                    .and_then(|o| reflection(&o));
                unread.push(if mirror.is_some() {
                    "mirror-plane association"
                } else {
                    "mirror plane"
                });
                mirror
            }
            None => {
                unread.push("mirror plane");
                None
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
                associative: Some(true),
                state,
                native_ref: None,
            })),
            native_options,
            source_settings: BTreeMap::new(),
        };
        feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
        losses.push(SolidEdgeLossCode::FeaturePartCopyAssumed.note("part copy is read as a linked stored body that follows its source; the first three double slots are assumed to be x, y and z scale factors; equal positive factors state uniform scale; the scale is assumed to apply before the mirror; the link status 0x88 is assumed to state only a changed source"));
        losses.push(
            SolidEdgeLossCode::FeaturePartCopyUnread
                .note(format!("part-copy operands unread: {}", unread.join(", "))),
        );
    }
    for entry in listed {
        if entry.kind == Kind::Function(Some(BODY_FUNCTION.to_owned())) {
            losses.push(SolidEdgeLossCode::FeaturePartCopyAssumed.note(
                "a body feature is read as a stored body without a link, the form of a part copy whose link is broken",
            ));
            continue;
        }
        if entry.kind != Kind::Function(Some("JMPartCopyFunction".to_owned())) {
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

/// State the result body of an unsuppressed stored body that is the only feature
/// that can change a body, when the document has one design body and the
/// timeline is built to its end. The stored bodies are the part copies and
/// the body features.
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
            origin: StoredOrigin::Linked(_) | StoredOrigin::Base {},
            ..
        } = &mut feature.definition.operation
        {
            *bodies = sole_body
                .clone()
                .filter(|_| built && active && sole_feature == Some(position))
                .map(|body| vec![body]);
            if bodies.is_none() {
                feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
                losses.push(SolidEdgeLossCode::FeaturePartCopyUnread.note(
                    "part-copy result body is unresolved: the copy is not built, another feature can change a body, or the document does not store one design body",
                ));
            }
        }
    }
}
