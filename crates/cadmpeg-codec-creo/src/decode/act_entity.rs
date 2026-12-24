// SPDX-License-Identifier: Apache-2.0
//! Transfer of `ActEntity` datum points, coordinate systems and the datum curve
//! through the points, and the features that state them.

use std::collections::BTreeSet;

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::analytic::{CircleCurve, LineCurve};
use cadmpeg_ir::geometry::{
    CompositeCurveSegment, CompositeCurveSegments, CompositeCurveTransition, Curve, CurveGeometry,
    SolvedCurveGeometry,
};
use cadmpeg_ir::ids::{CurveId, PointId};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::topology::{IncreasingParameterInterval, Point};
use cadmpeg_ir::units::{FinitePoint3, FiniteVector};
use cadmpeg_ir::{AnnotationBuilder, Exactness, SourceObjectAssociation};

use crate::container::ContainerScan;
use crate::datum::act_entity::composite::{
    named_composites, positional_composites, Component, ComponentShape, CompositeCurve,
    CompositeFault, UnreadComposite,
};
use crate::datum::act_entity::{
    coordinate_systems, datum_curve, datum_points, CoordinateSystemRecord, CoordinateSystemRecords,
    DatumPointRecord, DatumSplineRecord, Stored,
};
use crate::feature::operations::CURVE_CHAIN_REFERENCE;
use crate::feature::schema::SchemaClass;
use crate::loss::CreoLossCode;

use super::build::ir_features::compose_feature_id;
use super::feature_history::draft::local_system_frame;
use super::feature_history::outputs::curve_chain_sketch_definition;
use super::native::annotate;
use super::operation::{DatumCurvePoint, Operation};
use super::sketch_transfer::recipe::feature_schema_class;
use super::source_carriers::SourceUnitCarriers;
use super::sweep::nurbs::interpolation_nurbs_curve;
use super::uniqueness::exactly_one;

/// The schema class of a datum point feature row.
const DATUM_POINT_CLASS: u32 = 931;
/// The schema class of a feature row that holds a curve or a sketch.
const CURVE_FEATURE_CLASS: u32 = 949;

/// The `ActEntity` payload and its offset, when the file has exactly one.
fn section<'a>(scan: &'a ContainerScan<'_>) -> Option<(usize, &'a [u8])> {
    let mut sections = scan
        .framing
        .sections
        .iter()
        .filter(|section| section.name() == "ActEntity");
    let section = sections.next()?;
    sections.next().is_none().then_some(())?;
    let bytes = crate::container::section_region(&scan.framing.data, section)?;
    Some((section.offset(), bytes))
}

/// The datum point operation of `feature_id`, when the point table is read and
/// names the feature.
pub(super) fn datum_point_operation(scan: &ContainerScan, feature_id: u32) -> Option<Operation> {
    let (_, bytes) = section(scan)?;
    let Stored::Read(records) = datum_points(bytes) else {
        return None;
    };
    let positions = records
        .iter()
        .filter(|record| record.feature_id == feature_id)
        .map(|record| {
            let [x, y, z] = record.position;
            FinitePoint3::new(cadmpeg_ir::math::Point3::new(x, y, z))
        })
        .collect::<Option<Vec<_>>>()?;
    (!positions.is_empty()).then_some(Operation::DatumPoints(positions))
}

fn coordinate_system_records<'a>(scan: &'a ContainerScan<'_>) -> CoordinateSystemRecords<'a> {
    section(scan)
        .map(|(_, bytes)| coordinate_systems(bytes))
        .unwrap_or_default()
}

/// Whether a coordinate-system record names `feature_id`.
pub(super) fn names_coordinate_system(scan: &ContainerScan, feature_id: u32) -> bool {
    coordinate_system_records(scan)
        .records
        .iter()
        .any(|record| record.feature_id == feature_id)
}

/// The `local_sys` values that the one coordinate-system record of `feature_id`
/// stores. Two records of one feature are unread.
pub(super) fn stored_coordinate_system(
    scan: &ContainerScan,
    feature_id: u32,
) -> Stored<FiniteVector<12>> {
    let read = coordinate_system_records(scan);
    let mut records = read
        .records
        .iter()
        .filter(|record| record.feature_id == feature_id);
    match (records.next(), records.next()) {
        (None, _) => Stored::Absent,
        (Some(record), None) => record.local_system.map_or(Stored::Unread, Stored::Read),
        (Some(_), Some(_)) => Stored::Unread,
    }
}

/// The name that the one coordinate-system record of `feature_id` displays.
pub(super) fn coordinate_system_name<'a>(
    scan: &'a ContainerScan<'_>,
    feature_id: u32,
) -> Option<&'a [u8]> {
    let mut records = coordinate_system_records(scan)
        .records
        .into_iter()
        .filter(|record| record.feature_id == feature_id);
    let record = records.next()?;
    records.next().is_none().then_some(record.name).flatten()
}

/// Whether the axes change when the rows of the stored matrix are read as its
/// columns.
fn depends_on_axis_order(values: [f64; 12]) -> bool {
    let [x, y, z, _] = crate::vecmath::local_system_lanes(values);
    x[1] != y[0] || x[2] != z[0] || y[2] != z[1]
}

/// Report the coordinate systems that state no frame, and those whose axes
/// depend on the assumed order of the stored matrix.
fn report_coordinate_systems(scan: &ContainerScan, losses: &mut Vec<LossNote>) {
    let read = coordinate_system_records(scan);
    if read.unread {
        losses.push(CreoLossCode::DatumRecordUnresolved.note(
            "An ActEntity coordinate-system record does not match the read layout; it states no coordinate system.",
        ));
    }
    let mut reported = std::collections::BTreeSet::new();
    for CoordinateSystemRecord { feature_id, .. } in &read.records {
        if !reported.insert(*feature_id) {
            continue;
        }
        let values = match stored_coordinate_system(scan, *feature_id) {
            Stored::Read(values) if local_system_frame(values.get()).is_some() => values.get(),
            _ => {
                losses.push(CreoLossCode::DatumRecordUnresolved.note(format!(
                    "The ActEntity coordinate system of feature {feature_id} stores no single complete right-handed orthogonal frame; its frame is unread.",
                )));
                continue;
            }
        };
        if depends_on_axis_order(values) {
            losses.push(CreoLossCode::FeatureCoordinateSystemAxesAssumed.note(format!(
                "The rows of the ActEntity local_sys matrix are read as the axes of the coordinate system: feature {feature_id}",
            )));
        }
    }
}

/// The operation that the `ActEntity` records state for a datum point or datum
/// curve feature row.
pub(super) fn stored_datum_operation(
    scan: &ContainerScan,
    feature_id: u32,
    schema_class: Option<SchemaClass>,
) -> Option<Operation> {
    if schema_class == Some(SchemaClass::from(DATUM_POINT_CLASS)) {
        return datum_point_operation(scan, feature_id);
    }
    if schema_class == Some(SchemaClass::from(CURVE_FEATURE_CLASS)) {
        return datum_curve_operation(scan, feature_id);
    }
    None
}

/// The stored spline of a datum curve feature: a curve feature row that is no
/// sketch, and whose entity table alone names the spline.
pub(super) fn datum_curve_feature(
    scan: &ContainerScan,
    feature_id: u32,
) -> Option<DatumSplineRecord> {
    (feature_schema_class(scan, feature_id) == Some(SchemaClass::from(CURVE_FEATURE_CLASS)))
        .then_some(())?;
    curve_chain_sketch_definition(scan, feature_id)
        .is_none()
        .then_some(())?;
    let (_, bytes) = section(scan)?;
    let Stored::Read(spline) = datum_curve(bytes) else {
        return None;
    };
    let table = exactly_one(scan.features.entity_tables.iter().filter(|table| {
        table
            .entries
            .iter()
            .any(|entry| entry.entity_id == spline.id)
    }))?;
    (table.feature_id == feature_id).then_some(spline)
}

/// The datum curve operation of `feature_id`, with the datum point that the
/// feature's reference list names for each point of the spline.
fn datum_curve_operation(scan: &ContainerScan, feature_id: u32) -> Option<Operation> {
    let spline = datum_curve_feature(scan, feature_id)?;
    let datums = named_points(scan, feature_id, &spline.points);
    spline
        .points
        .iter()
        .enumerate()
        .map(|(index, &[x, y, z])| {
            Some(DatumCurvePoint {
                position: FinitePoint3::new(cadmpeg_ir::math::Point3::new(x, y, z))?,
                datum: datums
                    .as_ref()
                    .and_then(|datums| datums.get(index).cloned()),
            })
        })
        .collect::<Option<Vec<_>>>()
        .map(Operation::DatumCurve)
}

/// The datum point of each of `positions`: the members of the one curve chain
/// that `feature_id` refers to, where they are points of the chain's feature at
/// those positions, in order.
fn named_points(
    scan: &ContainerScan,
    feature_id: u32,
    positions: &[[f64; 3]],
) -> Option<Vec<(cadmpeg_ir::design::ids::FeatureId, u32)>> {
    let chain = exactly_one(scan.features.curve_chain_references.iter().filter(|chain| {
        chain.referencing_feature_id == feature_id
            && chain.feature_id != feature_id
            && chain.reference_type == CURVE_CHAIN_REFERENCE
    }))?;
    (chain.member_ids.len() == positions.len()).then_some(())?;
    let (_, bytes) = section(scan)?;
    let Stored::Read(records) = datum_points(bytes) else {
        return None;
    };
    let owned = records
        .iter()
        .filter(|record| record.feature_id == chain.feature_id)
        .collect::<Vec<_>>();
    let feature = compose_feature_id(chain.feature_id).ok()?;
    chain
        .member_ids
        .iter()
        .zip(positions)
        .map(|(&member, position)| {
            let index = owned
                .iter()
                .position(|record| record.id == member && record.position == *position)?;
            Some((feature.clone(), u32::try_from(index).ok()?))
        })
        .collect()
}

/// The association of an entity with its `ActEntity` record.
fn source_object(id: u32) -> Result<SourceObjectAssociation, CodecError> {
    Ok(SourceObjectAssociation {
        geometry_role: None,
        format: cadmpeg_ir::codec_id!("creo"),
        object_id: crate::identity::source_object_id_checked(format_args!("ActEntity:{id}"))?,
        instance_path: Vec::new(),
    })
}

/// The file offset of a record at `offset` in the section at `section_offset`.
fn record_offset(section_offset: usize, offset: usize) -> Result<u64, CodecError> {
    section_offset
        .checked_add(offset)
        .map(cadmpeg_core::decode::u64_from_index)
        .ok_or_else(|| CodecError::NotImplemented("Creo datum record offset overflows".into()))
}

/// Transfer the stored datum curves and the datum points that no datum point
/// feature states, and report the records that are not read.
pub(super) fn transfer_datum_curve(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    losses: &mut Vec<LossNote>,
    source_carriers: &mut SourceUnitCarriers,
) -> Result<(), CodecError> {
    let Some((offset, bytes)) = section(scan) else {
        return Ok(());
    };
    report_coordinate_systems(scan, losses);
    match datum_points(bytes) {
        Stored::Absent => {}
        Stored::Unread => losses.push(CreoLossCode::DatumRecordUnresolved.note(
            "The ActEntity datum point table does not match the read layout; no datum point is stated.",
        )),
        Stored::Read(records) => {
            let unowned = records
                .iter()
                .filter(|record| {
                    feature_schema_class(scan, record.feature_id)
                        != Some(SchemaClass::from(DATUM_POINT_CLASS))
                })
                .collect::<Vec<_>>();
            for record in &unowned {
                transfer_datum_point(ctx, ir, annotations, source_carriers, offset, record)?;
            }
            let features = unowned
                .iter()
                .map(|record| record.feature_id)
                .collect::<BTreeSet<_>>();
            for feature_id in features {
                losses.push(CreoLossCode::FeatureConstructionUnresolved.note(format!(
                    "The ActEntity datum points of feature {feature_id} are stated as points only; the feature has no datum point feature row.",
                )));
            }
        }
    }
    let mut curve_ids = BTreeSet::new();
    let mut composites = match datum_curve(bytes) {
        Stored::Absent => return Ok(()),
        Stored::Unread => named_composites(bytes),
        Stored::Read(spline) => {
            match interpolation_nurbs_curve(
                ctx,
                &spline.points,
                &spline.parameters,
                spline.end_tangents,
            )? {
                Some(nurbs) => {
                    curve_ids.insert(spline.id);
                    admit_datum_curve(
                        ctx,
                        ir,
                        annotations,
                        source_carriers,
                        (spline.id, record_offset(offset, spline.offset)?),
                        "datum_curve_interpolation_spline",
                        (SolvedCurveGeometry::Nurbs(nurbs), None),
                    )?;
                }
                None => losses.push(CreoLossCode::DatumRecordUnresolved.note(
                    "The ActEntity composite datum curve does not match the read layout; no datum curve is stated.",
                )),
            }
            Vec::new()
        }
    };
    composites.extend(positional_composites(bytes));
    for composite in composites {
        let unread = match composite {
            Ok(composite) => transfer_composite(
                ctx,
                ir,
                annotations,
                source_carriers,
                offset,
                &composite,
                &mut curve_ids,
            )?
            .err()
            .map(|fault| UnreadComposite {
                id: Some(composite.id),
                fault,
            }),
            Err(unread) => Some(unread),
        };
        if let Some(UnreadComposite { id, fault }) = unread {
            let name = id.map_or_else(String::new, |id| format!(" {id}"));
            losses.push(CreoLossCode::DatumRecordUnresolved.note(format!(
                "The ActEntity composite datum curve{name} is not stated: {fault}.",
            )));
        }
    }
    Ok(())
}

fn transfer_datum_point(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    source_carriers: &mut SourceUnitCarriers,
    section_offset: usize,
    record: &DatumPointRecord,
) -> Result<(), CodecError> {
    let id =
        crate::identity::compose_checked::<PointId>(&crate::identity::ACTENTITY_POINT, record.id)?;
    let position = FinitePoint3::new(Point3::from(record.position))
        .ok_or_else(|| CodecError::malformed("Creo datum point must be finite"))?;
    annotate(
        annotations,
        &id,
        "ActEntity",
        record_offset(section_offset, record.offset)?,
        "datum_point",
        Exactness::ByteExact,
    )?;
    ctx.charge_entities(1, "admit Creo model points")?;
    source_carriers.admit_point(ir, Point::new(id, position, Some(source_object(record.id)?)))
}

fn admit_datum_curve(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    source_carriers: &mut SourceUnitCarriers,
    (id, offset): (u32, u64),
    tag: &str,
    (geometry, parameter_range): (SolvedCurveGeometry, Option<IncreasingParameterInterval>),
) -> Result<(), CodecError> {
    let curve_id =
        crate::identity::compose_checked::<CurveId>(&crate::identity::ACTENTITY_CURVE, id)?;
    annotate(
        annotations,
        &curve_id,
        "ActEntity",
        offset,
        tag,
        Exactness::Derived,
    )?;
    ctx.charge_entities(1, "admit Creo model curves")?;
    source_carriers.admit_curve(
        ctx,
        ir,
        Curve {
            parameter_range,
            id: curve_id,
            geometry: CurveGeometry::Solved(geometry),
            source_object: Some(source_object(id)?),
        },
    )
}

/// The carrier of a component and the interval between its stored ends.
fn component_carrier(
    component: &Component,
) -> Option<(SolvedCurveGeometry, IncreasingParameterInterval)> {
    let [start, end] = component.ends;
    match component.shape {
        ComponentShape::Line => {
            let (direction, length) =
                crate::vecmath::normalize_with_length(crate::vecmath::sub(end, start))?;
            let line = LineCurve::try_new(Point3::from(start), *direction.as_raw()).ok()?;
            Some((
                SolvedCurveGeometry::Line(line),
                IncreasingParameterInterval::new([0.0, length])?,
            ))
        }
        ComponentShape::Arc {
            center,
            radius,
            axis,
            sweep,
        } => {
            let reference = crate::vecmath::normalize(crate::vecmath::sub(start, center))?;
            let circle = CircleCurve::try_new(
                Point3::from(center),
                Vector3::from(axis),
                Vector3::from(reference),
                radius,
            )
            .ok()?;
            Some((
                SolvedCurveGeometry::Circle(circle),
                IncreasingParameterInterval::new([0.0, sweep])?,
            ))
        }
    }
}

/// State the components of a composite and the closed curve through them. The
/// inner result names what keeps the composite unread.
fn transfer_composite(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    source_carriers: &mut SourceUnitCarriers,
    section_offset: usize,
    composite: &CompositeCurve,
    curve_ids: &mut BTreeSet<u32>,
) -> Result<Result<(), CompositeFault>, CodecError> {
    let ids = composite
        .components
        .iter()
        .map(|component| component.id)
        .chain([composite.id])
        .collect::<BTreeSet<_>>();
    if ids.len() != composite.components.len() + 1 || !ids.is_disjoint(curve_ids) {
        return Ok(Err(CompositeFault::RepeatedId));
    }
    let mut carriers = Vec::with_capacity(composite.components.len());
    for component in &composite.components {
        let Some(carrier) = component_carrier(component) else {
            return Ok(Err(CompositeFault::Component(component.id)));
        };
        carriers.push((component, carrier));
    }
    curve_ids.extend(ids);
    let mut segments = Vec::with_capacity(carriers.len());
    for (component, (geometry, range)) in carriers {
        let tag = match component.shape {
            ComponentShape::Line => "datum_curve_line",
            ComponentShape::Arc { .. } => "datum_curve_arc",
        };
        admit_datum_curve(
            ctx,
            ir,
            annotations,
            source_carriers,
            (component.id, record_offset(section_offset, component.offset)?),
            tag,
            (geometry, Some(range)),
        )?;
        segments.push(CompositeCurveSegment {
            curve: crate::identity::compose_checked::<CurveId>(
                &crate::identity::ACTENTITY_CURVE,
                component.id,
            )?,
            same_sense: component.forward,
            transition: CompositeCurveTransition::Continuous,
        });
    }
    let segments = CompositeCurveSegments::try_from(segments).map_err(CodecError::malformed)?;
    admit_datum_curve(
        ctx,
        ir,
        annotations,
        source_carriers,
        (composite.id, record_offset(section_offset, composite.offset)?),
        "datum_curve_composite",
        (
            SolvedCurveGeometry::Composite {
                segments,
                self_intersect: None,
            },
            None,
        ),
    )?;
    Ok(Ok(()))
}

#[cfg(test)]
pub(super) mod tests {
    use super::{
        datum_curve_feature, datum_point_operation, stored_datum_operation, transfer_datum_curve,
    };
    use crate::datum::act_entity::composite::tests::{named_payload, positional_payload};
    use crate::datum::act_entity::tests::{curve_payload, point_payload};
    use crate::decode::operation::Operation;
    use crate::feature::entity::{
        EntryPayload, FeatureEntityTable, FeatureEntityTableEntry, PlainClass,
    };
    use crate::feature::operations::CurveChainReference;
    use crate::feature::rows::FeatureRow;
    use crate::feature::schema::SchemaClass;
    use cadmpeg_ir::document::CadIr;
    use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
    use cadmpeg_ir::AnnotationBuilder;

    fn scan_of(payload: Vec<u8>) -> crate::container::ContainerScan<'static> {
        let mut scan = crate::test_support::empty_container_scan();
        let section = crate::container::Section::scan(
            "ActEntity".to_string(),
            0,
            payload.len(),
            None,
            &payload,
        )
        .expect("section extent")
        .section;
        scan.framing.sections.push(section);
        scan.framing.data = payload.into();
        scan
    }

    fn transfer(payload: Vec<u8>) -> (CadIr, Vec<cadmpeg_ir::report::loss::LossNote>) {
        transfer_scan(&scan_of(payload))
    }

    fn transfer_scan(
        scan: &crate::container::ContainerScan,
    ) -> (CadIr, Vec<cadmpeg_ir::report::loss::LossNote>) {
        let mut ir = CadIr::empty();
        let mut losses = Vec::new();
        crate::decode::with_service_context(|ctx| {
            transfer_datum_curve(
                ctx,
                scan,
                &mut ir,
                &mut AnnotationBuilder::new(),
                &mut losses,
                &mut crate::decode::source_carriers::SourceUnitCarriers::default(),
            )
        })
        .expect("transfer");
        (ir, losses)
    }

    #[test]
    fn the_stored_datum_curve_transfers_and_points_join_their_feature() {
        let (ir, losses) = transfer([point_payload(), curve_payload()].concat());
        assert_eq!(ir.geometry.curves.len(), 1);
        assert_eq!(ir.geometry.curves[0].id.as_str(), "creo:actentity:curve#12");
        // No feature row states the points of feature 7 as an operation.
        let points = &ir.geometry.points;
        assert_eq!(points.len(), 2);
        assert_eq!(points[1].id.as_str(), "creo:actentity:point#10");
        assert_eq!(points[1].position().get().x, 20.0);
        let [loss] = losses.as_slice() else {
            panic!("one loss: {losses:?}");
        };
        assert_eq!(
            loss.code,
            crate::loss::CreoLossCode::FeatureConstructionUnresolved.kind()
        );
        let scan = scan_of(point_payload());
        assert!(datum_point_operation(&scan, 7).is_some());
        assert!(datum_point_operation(&scan, 8).is_none());
    }

    #[test]
    fn a_datum_point_feature_row_states_its_points() {
        let mut scan = scan_of(point_payload());
        scan.features.rows.push(FeatureRow {
            feature_id: 7,
            root_schema_class: Some(SchemaClass::from(931)),
            stream_offset: 0,
            body: vec![0, 0].try_into().expect("row body"),
            body_offset: 0,
            offset: 0,
        });
        let (ir, losses) = transfer_scan(&scan);
        assert!(ir.geometry.points.is_empty());
        assert!(losses.is_empty());
    }

    #[test]
    fn a_composite_states_its_components_and_the_closed_curve_through_them() {
        let (ir, losses) = transfer([named_payload(), positional_payload()].concat());
        assert!(losses.is_empty(), "{losses:?}");
        let ids = ir
            .geometry
            .curves
            .iter()
            .map(|curve| curve.id.as_str())
            .collect::<Vec<_>>();
        assert_eq!(
            ids,
            [
                "creo:actentity:curve#52",
                "creo:actentity:curve#53",
                "creo:actentity:curve#44",
                "creo:actentity:curve#61",
                "creo:actentity:curve#62",
                "creo:actentity:curve#50",
            ]
        );
        let curve = &ir.geometry.curves[5];
        let CurveGeometry::Solved(SolvedCurveGeometry::Composite { segments, .. }) =
            &curve.geometry
        else {
            panic!("a composite curve");
        };
        let senses = segments
            .iter()
            .map(|segment| (segment.curve.as_str(), segment.same_sense))
            .collect::<Vec<_>>();
        assert_eq!(
            senses,
            [
                ("creo:actentity:curve#61", true),
                ("creo:actentity:curve#62", false),
            ]
        );
        let range = |index: usize| {
            ir.geometry.curves[index]
                .parameter_range
                .map(cadmpeg_ir::topology::IncreasingParameterInterval::endpoints)
        };
        assert_eq!(range(0), Some([0.0, std::f64::consts::PI]));
        assert_eq!(range(3), Some([0.0, 40.0]));
    }

    #[test]
    fn a_repeated_curve_identifier_keeps_the_later_composite_unread() {
        let (ir, losses) =
            transfer([named_payload(), positional_payload(), positional_payload()].concat());
        assert_eq!(ir.geometry.curves.len(), 6);
        let [loss] = losses.as_slice() else {
            panic!("one loss: {losses:?}");
        };
        assert!(loss.message.contains("50"));
    }

    /// Point feature 7 and curve feature 8, whose spline is entity 12 and whose
    /// reference list names points 9 and 10 of feature 7.
    pub(in crate::decode) fn curve_scan() -> crate::container::ContainerScan<'static> {
        let mut scan = scan_of([point_payload(), curve_payload()].concat());
        scan.features.rows.push(FeatureRow {
            feature_id: 8,
            root_schema_class: Some(SchemaClass::from(949)),
            stream_offset: 0,
            body: vec![0, 0].try_into().expect("row body"),
            body_offset: 0,
            offset: 0,
        });
        scan.features.entity_tables.push(FeatureEntityTable::new(
            8,
            81,
            vec![FeatureEntityTableEntry {
                entity_id: 12,
                payload: PlainClass::new(533)
                    .map_or(EntryPayload::Source { entity: None }, |class| {
                        EntryPayload::Plain { class }
                    }),
                prefixed: false,
                offset: 0,
                end_offset: 0,
            }],
            &std::collections::BTreeSet::new(),
            0,
        ));
        scan.features
            .curve_chain_references
            .push(CurveChainReference {
                referencing_feature_id: 8,
                feature_id: 7,
                reference_type: 3,
                name_bytes: b"Points".to_vec(),
                member_ids: vec![9, 10],
                offset: 0,
            });
        scan
    }

    fn picked_points(scan: &crate::container::ContainerScan) -> Vec<Option<u32>> {
        let class = Some(SchemaClass::from(949));
        let Some(Operation::DatumCurve(points)) = stored_datum_operation(scan, 8, class) else {
            panic!("a datum curve");
        };
        points
            .into_iter()
            .map(|point| point.datum.map(|(_, index)| index))
            .collect()
    }

    #[test]
    fn a_curve_feature_takes_the_points_its_reference_list_names() {
        let mut scan = curve_scan();
        assert_eq!(picked_points(&scan), [Some(0), Some(1)]);
        assert!(stored_datum_operation(&scan, 8, Some(SchemaClass::from(931))).is_none());
        assert!(stored_datum_operation(&scan, 7, Some(SchemaClass::from(931))).is_some());
        // Members in another order are at other positions.
        scan.features.curve_chain_references[0].member_ids = vec![10, 9];
        assert_eq!(picked_points(&scan), [None, None]);
        scan.features.curve_chain_references.clear();
        assert_eq!(picked_points(&scan), [None, None]);
    }

    #[test]
    fn a_curve_feature_needs_its_row_and_its_own_entity_table() {
        let mut scan = curve_scan();
        assert!(datum_curve_feature(&scan, 8).is_some());
        assert!(datum_curve_feature(&scan, 7).is_none());
        scan.features.entity_tables.clear();
        assert!(datum_curve_feature(&scan, 8).is_none());
        let mut scan = curve_scan();
        scan.features.rows.clear();
        assert!(datum_curve_feature(&scan, 8).is_none());
    }

    #[test]
    fn unread_datum_records_state_nothing_and_report_the_loss() {
        let mut payload = [point_payload(), curve_payload()].concat();
        payload.truncate(payload.len() - 2);
        let terminator = point_payload().len() - 1;
        payload[terminator] = 0x55;
        let (ir, losses) = transfer(payload);
        assert!(ir.geometry.curves.is_empty());
        assert_eq!(losses.len(), 2);
        for loss in losses {
            assert_eq!(
                loss.code,
                crate::loss::CreoLossCode::DatumRecordUnresolved.kind()
            );
        }
    }
}
