// SPDX-License-Identifier: Apache-2.0
//! Transfer of `ActEntity` datum points, coordinate systems and the datum curve
//! through the points, and the features that state them.

use cadmpeg_core::decode::DecodeContext;
use cadmpeg_core::CodecError;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::{Curve, CurveGeometry, SolvedCurveGeometry};
use cadmpeg_ir::ids::CurveId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::units::{FinitePoint3, FiniteVector};
use cadmpeg_ir::{AnnotationBuilder, Exactness, SourceObjectAssociation};

use crate::container::ContainerScan;
use crate::datum::act_entity::{
    coordinate_systems, datum_curve, datum_points, CoordinateSystemRecord, CoordinateSystemRecords,
    DatumSplineRecord, Stored,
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

/// Transfer the stored datum curve and report the records that are not read.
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
    if datum_points(bytes) == Stored::Unread {
        losses.push(CreoLossCode::DatumRecordUnresolved.note(
            "The ActEntity datum point table does not match the read layout; no datum point is stated.",
        ));
    }
    let spline = match datum_curve(bytes) {
        Stored::Absent => return Ok(()),
        Stored::Unread => None,
        Stored::Read(spline) => {
            interpolation_nurbs_curve(ctx, &spline.points, &spline.parameters, spline.end_tangents)?
                .map(|nurbs| (spline, nurbs))
        }
    };
    let Some((spline, nurbs)) = spline else {
        losses.push(CreoLossCode::DatumRecordUnresolved.note(
            "The ActEntity composite datum curve does not match the read layout; no datum curve is stated.",
        ));
        return Ok(());
    };
    let id =
        crate::identity::compose_checked::<CurveId>(&crate::identity::ACTENTITY_CURVE, spline.id)?;
    let record_offset = offset
        .checked_add(spline.offset)
        .ok_or_else(|| CodecError::NotImplemented("Creo datum curve offset overflows".into()))?;
    annotate(
        annotations,
        &id,
        "ActEntity",
        cadmpeg_core::decode::u64_from_index(record_offset),
        "datum_curve_interpolation_spline",
        Exactness::Derived,
    )?;
    ctx.charge_entities(1, "admit Creo model curves")?;
    source_carriers.admit_curve(
        ctx,
        ir,
        Curve {
            parameter_range: None,
            id,
            geometry: CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(nurbs)),
            source_object: Some(SourceObjectAssociation {
                geometry_role: None,
                format: cadmpeg_ir::codec_id!("creo"),
                object_id: crate::identity::source_object_id_checked(format_args!(
                    "ActEntity:{}",
                    spline.id
                ))?,
                instance_path: Vec::new(),
            }),
        },
    )?;
    Ok(())
}

#[cfg(test)]
pub(super) mod tests {
    use super::{
        datum_curve_feature, datum_point_operation, stored_datum_operation, transfer_datum_curve,
    };
    use crate::datum::act_entity::tests::{curve_payload, point_payload};
    use crate::decode::operation::Operation;
    use crate::feature::entity::{
        EntryPayload, FeatureEntityTable, FeatureEntityTableEntry, PlainClass,
    };
    use crate::feature::operations::CurveChainReference;
    use crate::feature::rows::FeatureRow;
    use crate::feature::schema::SchemaClass;
    use cadmpeg_ir::document::CadIr;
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
        let scan = scan_of(payload);
        let mut ir = CadIr::empty();
        let mut losses = Vec::new();
        crate::decode::with_service_context(|ctx| {
            transfer_datum_curve(
                ctx,
                &scan,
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
        assert!(losses.is_empty());
        let scan = scan_of(point_payload());
        assert!(datum_point_operation(&scan, 7).is_some());
        assert!(datum_point_operation(&scan, 8).is_none());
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
