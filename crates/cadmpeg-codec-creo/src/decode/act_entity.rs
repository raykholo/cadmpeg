// SPDX-License-Identifier: Apache-2.0
//! Transfer of `ActEntity` datum points, coordinate systems and the datum curve
//! through the points.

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
    Stored,
};
use crate::loss::CreoLossCode;

use super::feature_history::draft::local_system_frame;
use super::native::annotate;
use super::operation::Operation;
use super::source_carriers::SourceUnitCarriers;
use super::sweep::nurbs::interpolation_spline_curve;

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
        Stored::Read(spline) => interpolation_spline_curve(
            ctx,
            &spline.points,
            &spline.parameters,
            spline.end_tangents,
        )?
        .map(|nurbs| (spline, nurbs)),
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
mod tests {
    use super::{datum_point_operation, transfer_datum_curve};
    use crate::datum::act_entity::tests::{curve_payload, point_payload};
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
