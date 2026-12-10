// SPDX-License-Identifier: Apache-2.0
use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::evaluation::EvaluationStatus;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{SpatialSketchEntityId, SpatialSketchId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::body::Extract;
use cadmpeg_ir::design::ops::sketch::{
    BoundedCurve, EntityDefinition, SketchEntity, SketchSolve, Spatial, SpatialCurve, SpatialSketch,
};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::{Anchor, Members, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::{analytic::LineCurve, InlineCurve};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::IncreasingParameterInterval;

use crate::features::{construction_function_span, feature_id, Kind, Listed};
use crate::layout::{derived_curve_slots, sketch_3d_slots};
use crate::loss::SolidEdgeLossCode;
use crate::proxy;
use crate::psm::{reference_list, Cluster, Object, TypeTable};

fn derived_curve(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    allowed: &BTreeSet<u32>,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let at = end
        .checked_add(derived_curve_slots::EDGES)
        .ok_or_else(|| "the derived curve list offset overflows".to_owned())?;
    let (ids, _) = reference_list(object.bytes, at)
        .ok_or_else(|| "the derived curve edge list does not read".to_owned())?;
    if ids.is_empty() {
        return Err("the derived curve selects no edges".to_owned());
    }
    let mut picks = Vec::new();
    for id in ids {
        let edge = cluster
            .object(id)
            .filter(|o| types.class_name(o.form, o.flags) == Some("CLSID_JMTopologyProxy"))
            .ok_or_else(|| "a derived curve member is not a topology proxy".to_owned())?;
        let source = proxy::source_feature(edge.bytes, allowed)
            .ok_or_else(|| "a derived edge has no unique preceding source feature".to_owned())?;
        let selection = proxy::edge_selections::<cadmpeg_ir::design::selection::Ordered>(
            edge.bytes,
            Some(source),
        )?;
        let Picks::Named(edges) = selection.picks else {
            return Err("a derived edge is unread".to_owned());
        };
        picks.extend(edges.into_vec());
    }
    Ok(FeatureOperation::Extract(Box::new(Extract {
        source: Selection {
            at: Anchor::Input,
            picks: Picks::Named(
                Members::new(picks).map_err(|_| "the derived curve repeats an edge".to_owned())?,
            ),
            native: None,
        },
        reversed: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

fn spatial_sketch(
    object: &Object<'_>,
    end: usize,
) -> Result<(SpatialSketch, Vec<SketchEntity<Spatial>>), String> {
    let at = end
        .checked_add(sketch_3d_slots::CURVE_CACHE)
        .ok_or_else(|| "the spatial sketch cache offset overflows".to_owned())?;
    let lines = proxy::cached_lines(object.bytes, at)
        .ok_or_else(|| "the spatial sketch straight-curve cache does not read".to_owned())?;
    let id = SpatialSketchId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "spatial-sketch"),
        object.id,
    );
    let mut entities = Vec::new();
    for (index, (line, prefix)) in lines.into_iter().enumerate() {
        let carrier = LineCurve::try_new(
            Point3::new(line.start.x, line.start.y, line.start.z),
            line.direction,
        )
        .map_err(str::to_owned)?;
        let range = IncreasingParameterInterval::new([0.0, line.length])
            .ok_or_else(|| "a spatial line has no finite positive range".to_owned())?;
        let index =
            u32::try_from(index).map_err(|_| "the spatial entity index overflows".to_owned())?;
        let key = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "curve-prefix")
            .ok_or_else(|| "the curve prefix name is invalid".to_owned())?;
        let native_options = BTreeMap::from([(
            key,
            NativeOption::List(
                prefix
                    .into_iter()
                    .map(|byte| NativeOption::Integer(Dimension::Literal(i64::from(byte))))
                    .collect(),
            ),
        )]);
        entities.push(SketchEntity {
            id: SpatialSketchEntityId::compose(
                &cadmpeg_ir::identity_namespace!("solidedge", "model", "spatial-sketch-entity"),
                (u64::from(object.id) << 32) | u64::from(index),
            ),
            sketch: id.clone(),
            definition: EntityDefinition::Free(SpatialCurve::Bounded(BoundedCurve {
                carrier: InlineCurve::Line(carrier),
                range: Some(range),
            })),
            roles: Vec::new(),
            construction: None,
            centerline: None,
            native: None,
            native_options,
            source_settings: BTreeMap::new(),
            native_ref: None,
        });
    }
    Ok((
        SpatialSketch {
            id,
            owner: feature_id(object.id),
            name: None,
            solve: SketchSolve {
                state: None,
                status: EvaluationStatus::Current,
            },
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
            native_ref: None,
        },
        entities,
    ))
}

pub(crate) fn project(
    ctx: &DecodeContext<'_>,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    for entry in listed {
        let Kind::Function(Some(function)) = &entry.kind else {
            continue;
        };
        if !matches!(
            function.as_str(),
            "SEDerivedCurveAssocFunction" | "JMSketch3DFeatureRecompute"
        ) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = construction_function_span(&object) else {
            continue;
        };
        let Some(index) = ir
            .design
            .features
            .iter()
            .position(|feature| feature.id == feature_id(entry.object))
        else {
            continue;
        };
        if function == "JMSketch3DFeatureRecompute" {
            match spatial_sketch(&object, end) {
                Ok((sketch, entities)) => {
                    let count = entities
                        .len()
                        .checked_add(1)
                        .ok_or_else(|| CodecError::malformed("spatial entity count overflows"))?;
                    ctx.charge_entities(
                        cadmpeg_core::decode::u64_from_index(count),
                        "project Solid Edge spatial sketch",
                    )?;
                    ir.design.features[index].definition.operation =
                        FeatureOperation::SpatialSketch(sketch.id.clone());
                    ir.design.spatial_sketches.push(sketch);
                    ir.design.spatial_sketch_entities.extend(entities);
                    losses.push(SolidEdgeLossCode::FeatureConstructionAssumed.note(
                        "the complete saved straight-curve cache supplies the spatial sketch's solved entities",
                    ));
                }
                Err(reason) => {
                    losses.push(SolidEdgeLossCode::FeatureConstructionUnread.note(reason))
                }
            }
            continue;
        }
        let allowed = listed
            .iter()
            .take_while(|previous| previous.object != entry.object)
            .filter(|previous| !matches!(previous.kind, Kind::Folder(_) | Kind::Unreadable))
            .map(|previous| previous.object)
            .collect();
        match derived_curve(cluster, types, &allowed, &object, end) {
            Ok(operation) => {
                ir.design.features[index].definition.operation = operation;
                losses.push(SolidEdgeLossCode::FeatureConstructionAssumed.note(
                    "the derived curve copies the edges selected by its complete proxy list",
                ));
            }
            Err(reason) => losses.push(SolidEdgeLossCode::FeatureConstructionUnread.note(reason)),
        }
    }
    Ok(())
}
