// SPDX-License-Identifier: Apache-2.0
//! The path of a trajectory sweep from the spline that its own definition
//! stores for its curve chain, and the plane of its circular section.
//!
//! The definition does not name the role of the chain, and a copied feature
//! keeps the copy of its source. The path is stated only where every side face
//! of the sweep is a rolling-ball carrier whose centre spline is the stored
//! spline.

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::container::{Container, OrderedKind};
use cadmpeg_ir::design::evaluation::EvaluationStatus;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{
    FeatureId, SketchEntityId, SketchId, SpatialSketchEntityId, SpatialSketchId,
};
use cadmpeg_ir::design::ops::sketch::{
    BoundedCurve, EntityDefinition, PlanarCurve, SketchPlane, SketchSolve, SpatialCurve,
    SpatialSketch,
};
use cadmpeg_ir::design::ops::swept::SweepSection;
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::refs::Member;
use cadmpeg_ir::design::selection::PickTarget;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::nurbs::NurbsCurve;
use cadmpeg_ir::geometry::{InlineCurve, SolvedCurveGeometry};
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{PositiveLength, PositiveReal};
use cadmpeg_ir::units::{FinitePoint2, FinitePoint3, UnitVector3};

use crate::container::ContainerScan;
use crate::datum::act_entity::{chain_spline, DatumSplineRecord, Stored};
use crate::decode::act_entity::datum_curve_feature;
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{Operation, Sweep, SweepPath};
use crate::decode::sketch_ids::{model_sketch_id, sketch_entity_id};
use crate::decode::sweep::nurbs::interpolation_nurbs_curve;
use crate::decode::uniqueness::{exactly_one, is_trajectory_chain};
use crate::feature::definitions::{FeatureDefinition, FeatureSavedEntity};
use crate::feature::entity::{FeatureEntityTable, FeatureEntityTableEntry};
use crate::identity::numbered_identity;
use crate::loss::CreoLossCode;
use crate::surface::fillet::FilletSurfaceCarrier;
use crate::surface::{
    unique_surface_parameter, unique_surface_row, SurfaceKind, SurfaceParameterRecord, SurfaceRow,
};

use super::names::FEATURE;
use super::operations::selections;

/// The generated-table class of a side face of a sweep.
const SIDE_CLASS: u32 = 200;

/// The largest difference between two statements of one value, relative to the
/// length of the parameter interval of the path.
const AGREEMENT: f64 = 1e-9;

/// The stored path of a sweep that its side faces confirm, in the source
/// length unit.
#[derive(Debug, Clone, PartialEq)]
struct Trajectory {
    spline: DatumSplineRecord,
    /// The vector from the path start to the start of one contact curve.
    radial: [f64; 3],
}

/// The one stored chain spline among the definitions of `feature`.
fn stored_chain(definitions: &[FeatureDefinition], feature: u32) -> Option<DatumSplineRecord> {
    let chain = exactly_one(
        definitions
            .iter()
            .filter(|definition| definition.identity.owner_feature_id() == Some(feature))
            .map(|definition| chain_spline(&definition.body))
            .filter(|chain| *chain != Stored::Absent),
    )?;
    match chain {
        Stored::Read(spline) => Some(spline),
        Stored::Absent | Stored::Unread => None,
    }
}

/// The carriers of all side faces of `feature`. A side face without a decoded
/// rolling-ball carrier leaves none.
fn side_carriers<'a>(
    tables: &[FeatureEntityTable],
    rows: &[SurfaceRow],
    parameters: &'a [SurfaceParameterRecord],
    feature: u32,
) -> Option<Vec<&'a FilletSurfaceCarrier>> {
    let table = exactly_one(tables.iter().filter(|table| table.feature_id == feature))?;
    let carriers = table
        .entries
        .iter()
        .filter(|entry| entry.class_id() == SIDE_CLASS)
        .map(|entry| {
            let row = unique_surface_row(rows, entry.entity_id)?;
            (row.feature_id == feature && row.kind == SurfaceKind::Fillet).then_some(())?;
            unique_surface_parameter(parameters, row.id)?.positional_fillet_carrier()
        })
        .collect::<Option<Vec<_>>>()?;
    (!carriers.is_empty()).then_some(carriers)
}

fn near(left: [f64; 3], right: [f64; 3], tolerance: f64) -> bool {
    left.into_iter()
        .zip(right)
        .all(|(left, right)| (left - right).abs() <= tolerance)
}

/// Whether the centre spline of `carrier` is `curve`, the curve of `spline`.
/// The centre stations hold every point of the spline at its parameter, lie on
/// the curve, and have its end derivatives, so both splines are one curve.
fn centred_on(
    ctx: &DecodeContext<'_>,
    carrier: &FilletSurfaceCarrier,
    spline: &DatumSplineRecord,
    curve: &SolvedCurveGeometry,
) -> Result<bool, CodecError> {
    let (Some(&first), Some(&last)) = (spline.parameters.first(), spline.parameters.last()) else {
        return Ok(false);
    };
    let tolerance = AGREEMENT * (last - first).max(1.0);
    let stations = || carrier.params.iter().zip(&carrier.ctr_points);
    let ends_agree = carrier
        .params
        .first()
        .zip(carrier.params.last())
        .is_some_and(|(&start, &end)| {
            (start - first).abs() <= tolerance && (end - last).abs() <= tolerance
        });
    let holds_points = spline
        .parameters
        .iter()
        .zip(&spline.points)
        .all(|(&at, &point)| {
            stations().any(|(&station, &centre)| {
                (station - at).abs() <= tolerance && near(centre, point, tolerance)
            })
        });
    let tangents_agree = carrier
        .ctr_end_tangents
        .into_iter()
        .zip(spline.end_tangents)
        .all(|(left, right)| near(left, right, tolerance));
    if !(ends_agree && holds_points && tangents_agree) {
        return Ok(false);
    }
    for (&station, &centre) in stations() {
        let point = cadmpeg_ir::eval::finite_or_refusal(cadmpeg_ir::eval::decode::outer_refusal(
            cadmpeg_ir::eval::decode::curve_point_solved(ctx, curve, station.clamp(first, last)),
        )?)?;
        let Some(point) = point.map(FinitePoint3::get) else {
            return Ok(false);
        };
        if !near([point.x, point.y, point.z], centre, tolerance) {
            return Ok(false);
        }
    }
    Ok(true)
}

/// The path of `feature`, where one definition of it stores one chain spline
/// and every side face of it is centred on that spline.
fn trajectory(
    ctx: &DecodeContext<'_>,
    definitions: &[FeatureDefinition],
    tables: &[FeatureEntityTable],
    rows: &[SurfaceRow],
    parameters: &[SurfaceParameterRecord],
    feature: u32,
) -> Result<Option<Trajectory>, CodecError> {
    let Some(spline) = stored_chain(definitions, feature) else {
        return Ok(None);
    };
    let Some(carriers) = side_carriers(tables, rows, parameters, feature) else {
        return Ok(None);
    };
    let Some(curve) =
        interpolation_nurbs_curve(ctx, &spline.points, &spline.parameters, spline.end_tangents)?
    else {
        return Ok(None);
    };
    let curve = SolvedCurveGeometry::Nurbs(curve);
    for carrier in &carriers {
        if !centred_on(ctx, carrier, &spline, &curve)? {
            return Ok(None);
        }
    }
    let radial = carriers.first().and_then(|carrier| {
        let point = carrier.pnt_points.first()?;
        let centre = carrier.ctr_points.first()?;
        Some(crate::vecmath::sub(*point, *centre))
    });
    Ok(radial.map(|radial| Trajectory { spline, radial }))
}

fn scaled(value: [f64; 3], scale: f64) -> [f64; 3] {
    value.map(|coordinate| coordinate * scale)
}

/// State `curve` as a spatial sketch of its own, before `sweep` in the
/// timeline, and name it as the path of `sweep`.
fn state_path(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    sweep: &FeatureId,
    key: u32,
    curve: NurbsCurve,
) -> Result<bool, CodecError> {
    let key = format!("trajectory:{key}");
    let owner = crate::identity::compose_checked::<FeatureId>(
        &crate::identity::MODEL_SKETCH_FEATURE,
        &key,
    )?;
    let sketch = crate::identity::compose_checked::<SpatialSketchId>(
        &crate::identity::MODEL_SPATIAL_SKETCH,
        &key,
    )?;
    let entity = crate::identity::compose_checked::<SpatialSketchEntityId>(
        &crate::identity::MODEL_SPATIAL_SKETCH_ENTITY,
        &key,
    )?;
    let Some(path) = selections::named(vec![selections::picked(PickTarget::SpatialSketchEntity(
        entity.clone(),
    ))]) else {
        return Ok(false);
    };
    let Some(position) = ir
        .design
        .features
        .iter()
        .position(|feature| feature.id == *sweep)
    else {
        return Ok(false);
    };
    let Some(FeatureOperation::Sweep(operation)) = ir
        .design
        .features
        .get_mut(position)
        .map(|feature| &mut feature.definition.operation)
    else {
        return Ok(false);
    };
    let member = Member::Feature(sweep.clone());
    let Some((members, at)) =
        ir.design
            .containers
            .iter_mut()
            .find_map(|container| match container {
                Container::Ordered {
                    kind: OrderedKind::Timeline,
                    members,
                    ..
                } => {
                    let at = members.iter().position(|item| *item == member)?;
                    Some((members, at))
                }
                _ => None,
            })
    else {
        return Ok(false);
    };
    ctx.charge_entities(3, "project Creo sweep path sketch")?;
    operation.path = path;
    members.insert(at, Member::Feature(owner.clone()));
    ir.design.features.push(super::feature(
        owner.clone(),
        FeatureOperation::SpatialSketch(sketch.clone()),
        None,
    ));
    ir.design.spatial_sketches.push(SpatialSketch {
        id: sketch.clone(),
        owner,
        name: None,
        solve: SketchSolve {
            state: None,
            status: EvaluationStatus::Current,
        },
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
        native_ref: None,
    });
    ir.design
        .spatial_sketch_entities
        .push(cadmpeg_ir::design::ops::sketch::SketchEntity {
            id: entity,
            sketch,
            definition: EntityDefinition::Free(SpatialCurve::Bounded(BoundedCurve {
                carrier: InlineCurve::Nurbs(curve),
                range: None,
            })),
            roles: Vec::new(),
            construction: Some(false),
            centerline: None,
            native: None,
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
            native_ref: None,
        });
    Ok(true)
}

/// The frame of the plane at `start` normal to `tangent` in which `centre`
/// lies at `start`. Its u axis follows `radial`; no record states it.
fn section_frame(
    start: [f64; 3],
    tangent: [f64; 3],
    radial: [f64; 3],
    centre: [f64; 2],
) -> Option<FrameValue> {
    let z_axis = UnitVector3::normalized(Vector3::from(tangent))?;
    let x_axis = UnitVector3::normalized(Vector3::from(radial))?;
    let y_axis = UnitVector3::normalized(Vector3::from(z_axis).cross(Vector3::from(x_axis)))?;
    let (across, up) = (Vector3::from(x_axis), Vector3::from(y_axis));
    let [along_x, along_y] = centre;
    let origin = Point3::new(
        start[0] - along_x * across.x - along_y * up.x,
        start[1] - along_x * across.y - along_y * up.y,
        start[2] - along_x * across.z - along_y * up.z,
    );
    Some(FrameValue {
        origin: FinitePoint3::new(origin)?,
        x_axis,
        y_axis,
        z_axis,
    })
}

/// Place the one unplaced sketch of `sweep` whose profile is one circle of the
/// tube radius, on the plane at the path start.
fn place_section(
    ir: &mut CadIr,
    sweep: &FeatureId,
    start: [f64; 3],
    tangent: [f64; 3],
    radial: [f64; 3],
) -> bool {
    let radius = Vector3::from(radial).norm();
    let circle = |sketch: &cadmpeg_ir::design::ops::sketch::Sketch| {
        let mut curves = ir
            .design
            .sketch_entities
            .iter()
            .filter(|entity| entity.sketch == sketch.id && entity.construction != Some(true))
            .filter_map(|entity| match &entity.definition {
                EntityDefinition::Free(PlanarCurve::Point(_)) => None,
                definition => Some(definition),
            });
        match (curves.next(), curves.next()) {
            (
                Some(EntityDefinition::Free(PlanarCurve::Circle {
                    center,
                    radius: stored,
                })),
                None,
            ) if (stored.get() - radius).abs() <= AGREEMENT * radius.max(1.0) => {
                let centre = center.get();
                Some([centre.u, centre.v])
            }
            _ => None,
        }
    };
    let found = exactly_one(ir.design.sketches.iter().filter_map(|sketch| {
        let unplaced = matches!(
            &sketch.plane,
            SketchPlane::Placed(placement) if placement.resolved.is_none()
        );
        (unplaced && sketch.owner == *sweep)
            .then(|| circle(sketch))
            .flatten()
            .map(|centre| (sketch.id.clone(), centre))
    }));
    let Some((id, centre)) = found else {
        return false;
    };
    let Some(frame) = section_frame(start, tangent, radial, centre) else {
        return false;
    };
    let Some(section) = selections::named(vec![selections::picked(PickTarget::Sketch(id.clone()))])
    else {
        return false;
    };
    let Some(FeatureOperation::Sweep(operation)) = ir
        .design
        .features
        .iter_mut()
        .find(|feature| feature.id == *sweep)
        .map(|feature| &mut feature.definition.operation)
    else {
        return false;
    };
    let Some(sketch) = ir.design.sketches.iter_mut().find(|sketch| sketch.id == id) else {
        return false;
    };
    super::sweep_planes::resolve(sketch, frame);
    sketch.origin = None;
    // A circle with no stored profile chain is not named by the operation yet.
    operation.section = SweepSection::Profile(section);
    true
}

/// The circle segment of a sweep's section that a saved circle gives its
/// geometry, in the source length unit.
#[derive(Debug, Clone, Copy, PartialEq)]
struct SectionCircle<'a> {
    section: &'a FeatureDefinition,
    segment: u32,
    center: [f64; 2],
    radius: f64,
}

/// The one circle segment and the one saved circle of the section of `feature`,
/// where no order table joins them and the saved circle has the radius of the
/// swept faces, `radius`. The side faces that name a section entity must name
/// that segment.
fn section_circle<'a>(
    definitions: &'a [FeatureDefinition],
    tables: &[FeatureEntityTable],
    feature: u32,
    radius: f64,
) -> Option<SectionCircle<'a>> {
    let section = exactly_one(definitions.iter().filter(|definition| {
        definition.identity.owner_feature_id() == Some(feature) && !is_trajectory_chain(definition)
    }))?;
    section.order_table.is_none().then_some(())?;
    let segment = exactly_one(section.segments.as_ref()?.rows.circles())?;
    let saved = exactly_one(section.saved_section.as_ref()?.entities.iter().filter_map(
        |entity| match entity {
            FeatureSavedEntity::Circle(circle) => Some(circle),
            _ => None,
        },
    ))?;
    let ([Some(u), Some(v), _], Some(stored)) = (saved.center, saved.radius) else {
        return None;
    };
    ((stored - radius).abs() <= AGREEMENT * radius.max(1.0)).then_some(())?;
    let table = exactly_one(tables.iter().filter(|table| table.feature_id == feature))?;
    let mut sources = table
        .entries
        .iter()
        .filter(|entry| entry.class_id() == SIDE_CLASS)
        .filter_map(FeatureEntityTableEntry::source_entity_id)
        .peekable();
    sources.peek()?;
    sources
        .all(|source| source == segment.external_id)
        .then_some(SectionCircle {
            section,
            segment: segment.external_id,
            center: [u, v],
            radius: stored,
        })
}

/// State the unsolved sketch entity `entity` as the circle of `center` and
/// `radius`, where the unplaced sketch of `sweep` draws no other profile curve.
fn state_circle(
    ir: &mut CadIr,
    sweep: &FeatureId,
    sketch: &SketchId,
    entity: &SketchEntityId,
    center: [f64; 2],
    radius: f64,
) -> bool {
    let (Some(center), Some(radius)) = (
        FinitePoint2::new(Point2::new(center[0], center[1])),
        PositiveLength::new(radius),
    ) else {
        return false;
    };
    let owned = ir
        .design
        .sketches
        .iter()
        .any(|candidate| candidate.id == *sketch && candidate.owner == *sweep);
    let alone = !ir.design.sketch_entities.iter().any(|other| {
        other.sketch == *sketch
            && other.id != *entity
            && other.construction != Some(true)
            && !matches!(
                other.definition,
                EntityDefinition::Free(PlanarCurve::Point(_))
            )
    });
    if !owned || !alone {
        return false;
    }
    let Some(entity) = ir
        .design
        .sketch_entities
        .iter_mut()
        .find(|candidate| candidate.id == *entity && candidate.sketch == *sketch)
    else {
        return false;
    };
    if matches!(entity.definition, EntityDefinition::Free(_)) {
        return false;
    }
    entity.definition = EntityDefinition::Free(PlanarCurve::Circle { center, radius });
    entity.construction = Some(false);
    true
}

/// State the path of each trajectory sweep that no curve reference gives one,
/// and the plane of its circular section. A sweep whose path is a datum curve
/// keeps that path, and takes the plane where its chain spline is that curve.
pub(super) fn apply(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    length_scale: Option<PositiveReal>,
    ir: &mut CadIr,
    timeline: &[&FeatureRecord],
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let scale = length_scale.map_or(1.0, PositiveReal::get);
    for record in timeline {
        let named_curve = match &record.operation {
            Operation::Sweep(Sweep { path: None, .. }) => None,
            Operation::Sweep(Sweep {
                path: Some(SweepPath::DatumCurve(curve)),
                ..
            }) => Some(curve),
            _ => continue,
        };
        let Some(key) = numbered_identity(record.id.as_str(), FEATURE) else {
            continue;
        };
        let Some(Trajectory { spline, radial }) = trajectory(
            ctx,
            &scan.features.definitions,
            &scan.features.entity_tables,
            &scan.surfaces.rows,
            &scan.surfaces.parameters,
            key,
        )?
        else {
            continue;
        };
        // A copied feature keeps the chain copy of its source.
        if let Some(curve) = named_curve {
            let same = numbered_identity(curve.as_str(), FEATURE)
                .and_then(|feature| datum_curve_feature(scan, feature))
                .is_some_and(|stored| {
                    stored.points == spline.points
                        && stored.parameters == spline.parameters
                        && stored.end_tangents == spline.end_tangents
                });
            if !same {
                continue;
            }
        }
        let points = spline
            .points
            .iter()
            .map(|&point| scaled(point, scale))
            .collect::<Vec<_>>();
        let tangents = spline.end_tangents.map(|tangent| scaled(tangent, scale));
        let Some(curve) = interpolation_nurbs_curve(ctx, &points, &spline.parameters, tangents)?
        else {
            continue;
        };
        if named_curve.is_none() {
            if !state_path(ctx, ir, &record.id, key, curve)? {
                continue;
            }
            losses.push(CreoLossCode::FeatureSweepPathInferred.note(format!(
                "The sweep path is the spline that the sweep definition stores for its curve chain, on which the side faces are centred; the role of the chain is not stored: {}",
                record.id
            )));
        }
        let Some(&start) = points.first() else {
            continue;
        };
        let radius = Vector3::from(radial).norm();
        if let Some(circle) = section_circle(
            &scan.features.definitions,
            &scan.features.entity_tables,
            key,
            radius,
        ) {
            if let Some(sketch) = model_sketch_id(scan, circle.section) {
                if let Some(entity) = sketch_entity_id(&sketch, circle.segment) {
                    let center = circle.center.map(|value| value * scale);
                    if state_circle(
                        ir,
                        &record.id,
                        &sketch,
                        &entity,
                        center,
                        circle.radius * scale,
                    ) {
                        losses.push(CreoLossCode::FeatureSweepSectionFrameInferred.note(format!(
                            "The section circle has no stored join to its saved geometry; it is the one saved circle, which has the radius of the swept faces: {}",
                            record.id
                        )));
                    }
                }
            }
        }
        if place_section(ir, &record.id, start, tangents[0], scaled(radial, scale)) {
            losses.push(CreoLossCode::FeatureSweepSectionFrameInferred.note(format!(
                "The circular sweep section is on the plane normal to the path at its start; its in-plane axes are not stored: {}",
                record.id
            )));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests;
