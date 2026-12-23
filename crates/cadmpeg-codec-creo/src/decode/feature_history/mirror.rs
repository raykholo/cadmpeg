// SPDX-License-Identifier: Apache-2.0
//! Mirrored copies of a feature as a mirror step.

use super::super::uniqueness::exactly_one;
use crate::container::ContainerScan;
use crate::decode::build::ir_features::compose_feature_id;
use crate::decode::operation::{Operation, PlaneFrame};
use crate::feature::groups::{CopyGroupKind, MirrorOperands};
use crate::surface::{PlaneEnvelope, SurfaceKind, SurfaceRow};
use cadmpeg_ir::math::{Point3, Vector3};

/// Distance, in stored units, below which two envelope corners are equal.
const EPS_MIRRORED_CORNER: f64 = 1.0e-6;

/// What the records state about one mirrored copy.
pub(in super::super) struct MirroredCopy {
    pub(in super::super) source_id: u32,
    pub(in super::super) plane_feature_id: u32,
    datum: crate::datum::DatumPlane,
}

/// The mirror that made `feature_id`: its group heads a mirror, its one record
/// names that group, one source and one datum plane, and the faces of the copy
/// are the reflections of the faces of the source.
pub(in super::super) fn mirrored_copy(
    scan: &ContainerScan,
    feature_id: u32,
) -> Option<MirroredCopy> {
    let group = exactly_one(scan.features.copy_groups.iter().filter(|group| {
        group.kind == CopyGroupKind::Mirror && group.copy_ids.contains(&feature_id)
    }))?;
    let copy = exactly_one(
        scan.features
            .copy_records
            .iter()
            .filter(|record| record.feature_id == feature_id),
    )?;
    let MirrorOperands {
        source_id,
        plane_id,
    } = copy.mirror?;
    (copy.header_id == group.header_id && source_id != feature_id).then_some(())?;
    let record = exactly_one(
        scan.planes
            .datums
            .iter()
            .filter(|datum| datum.id == plane_id),
    )?;
    let datum = record.plane();
    reflects(scan, source_id, feature_id, datum).then_some(MirroredCopy {
        source_id,
        plane_feature_id: record.feature_id,
        datum,
    })
}

/// The mirror step of a copy.
pub(in super::super) fn mirror_operation(
    copy: &MirroredCopy,
) -> Result<Option<Operation>, cadmpeg_core::CodecError> {
    let normal = copy.datum.normal();
    let offset = copy.datum.offset();
    let Some(plane) = PlaneFrame::new(
        Point3::new(normal[0] * offset, normal[1] * offset, normal[2] * offset),
        Vector3::from(normal),
        cadmpeg_ir::geometry::derive_reference_direction(Vector3::from(normal)),
    ) else {
        return Ok(None);
    };
    Ok(Some(Operation::MirrorCopy {
        source: compose_feature_id(copy.source_id)?,
        plane_feature: compose_feature_id(copy.plane_feature_id)?,
        plane,
    }))
}

/// The envelope boxes of one face, each as its least and greatest corner.
fn boxes(scan: &ContainerScan, row: &SurfaceRow) -> Vec<[[f64; 3]; 2]> {
    scan.planes
        .envelopes
        .iter()
        .filter(|record| record.surface_id == row.id && record.row_offset == row.offset)
        .filter_map(|record| {
            let (PlaneEnvelope::Standard { corners_3d, .. }
            | PlaneEnvelope::Compact { corners_3d, .. }) = &record.envelope;
            let mut least = [0.0; 3];
            let mut greatest = [0.0; 3];
            for axis in 0..3 {
                let first = (*corners_3d.first()?.get(axis)?)?;
                let second = (*corners_3d.last()?.get(axis)?)?;
                *least.get_mut(axis)? = first.min(second);
                *greatest.get_mut(axis)? = first.max(second);
            }
            Some([least, greatest])
        })
        .collect()
}

/// Whether the reflection of each face of `source` about `datum` has the box of
/// one face of `copy`, one to one. A face that is not a plane is not compared.
fn reflects(scan: &ContainerScan, source: u32, copy: u32, datum: crate::datum::DatumPlane) -> bool {
    let faces = |feature_id| {
        scan.surfaces
            .rows
            .iter()
            .filter(|row| row.feature_id == feature_id)
            .collect::<Vec<_>>()
    };
    let (sources, copies) = (faces(source), faces(copy));
    if sources.is_empty()
        || sources.len() != copies.len()
        || sources
            .iter()
            .chain(&copies)
            .any(|row| row.kind != SurfaceKind::Plane)
    {
        return false;
    }
    let normal = datum.normal();
    let reflect = |[least, greatest]: [[f64; 3]; 2]| {
        let mut image = [least, greatest];
        let [low, high] = &mut image;
        for ((low, high), held) in low.iter_mut().zip(high).zip(normal) {
            if held != 0.0 {
                (*low, *high) = (2.0 * datum.offset() - *high, 2.0 * datum.offset() - *low);
            }
        }
        image
    };
    let equal = |left: [[f64; 3]; 2], right: [[f64; 3]; 2]| {
        left.iter()
            .flatten()
            .zip(right.iter().flatten())
            .all(|(left, right)| (left - right).abs() <= EPS_MIRRORED_CORNER)
    };
    let mut matched = std::collections::BTreeSet::new();
    sources.iter().all(|source| {
        let images = boxes(scan, source)
            .into_iter()
            .map(reflect)
            .collect::<Vec<_>>();
        let found = exactly_one(copies.iter().filter(|copy| {
            boxes(scan, copy)
                .into_iter()
                .any(|target| images.iter().any(|image| equal(*image, target)))
        }));
        found.is_some_and(|copy| matched.insert(copy.id))
    })
}

#[cfg(test)]
mod tests {
    use super::{mirror_operation, mirrored_copy};
    use crate::container::ContainerScan;
    use crate::decode::operation::Operation;
    use crate::feature::groups::{CopyGroup, CopyGroupKind, CopyRecord, MirrorOperands};
    use crate::surface::{
        BoundaryType, PlaneEnvelope, PlaneEnvelopeRecord, SurfaceKind, SurfaceRow,
    };

    /// Feature 7 has a face from `z = -20` to `z = -15`; feature 9 has a face
    /// from `z = low` to `z = low + 5`. The mirror plane is `z = 0`.
    fn scan(low: f64) -> ContainerScan<'static> {
        let mut scan = crate::test_support::empty_container_scan();
        scan.features.copy_groups.push(CopyGroup {
            header_id: 8,
            kind: CopyGroupKind::Mirror,
            copy_ids: std::collections::BTreeSet::from([9]),
        });
        scan.features.copy_records.push(CopyRecord {
            feature_id: 9,
            header_id: 8,
            mirror: Some(MirrorOperands {
                source_id: 7,
                plane_id: 6,
            }),
        });
        scan.planes.datums.push(
            crate::datum::DatumPlaneRecord::new(
                6,
                5,
                crate::datum::DatumPlane::new(crate::axis::Axis::Z, 0.0).expect("plane"),
                0.0,
                [[None, None], [None, None]],
                0,
            )
            .expect("record"),
        );
        for (id, feature_id, bottom) in [(11, 7, -20.0), (12, 9, low)] {
            scan.surfaces.rows.push(SurfaceRow {
                id,
                kind: SurfaceKind::Plane,
                feature_id,
                reversed: false,
                boundary_type: BoundaryType::Code00,
                next_surface: 0,
                offset: 0,
            });
            scan.planes.envelopes.push(PlaneEnvelopeRecord {
                surface_id: id,
                body: Vec::new(),
                envelope: PlaneEnvelope::Standard {
                    bounds_2d: [[None, None], [None, None]],
                    corners_3d: [
                        [Some(-1.0), Some(2.0), Some(bottom)],
                        [Some(1.0), Some(2.0), Some(bottom + 5.0)],
                    ],
                },
                corner_coordinate_equal: [Some(false), Some(true), Some(false)],
                scalar_tokens: Vec::new(),
                row_offset: 0,
                offset: 0,
            });
        }
        scan
    }

    #[test]
    fn a_reflected_copy_is_a_mirror_of_its_source() {
        let copy = mirrored_copy(&scan(15.0), 9).expect("mirror");
        assert_eq!((copy.source_id, copy.plane_feature_id), (7, 5));
        assert!(matches!(
            mirror_operation(&copy).expect("identity"),
            Some(Operation::MirrorCopy { .. })
        ));
    }

    #[test]
    fn a_copy_stays_its_own_step_without_every_mirror_record() {
        // The faces do not reflect onto each other.
        assert!(mirrored_copy(&scan(10.0), 9).is_none());
        let mut pattern = scan(15.0);
        pattern.features.copy_groups[0].kind = CopyGroupKind::Pattern;
        assert!(mirrored_copy(&pattern, 9).is_none());
        let mut unnamed_plane = scan(15.0);
        unnamed_plane.planes.datums.clear();
        assert!(mirrored_copy(&unnamed_plane, 9).is_none());
        let mut no_record = scan(15.0);
        no_record.features.copy_records.clear();
        assert!(mirrored_copy(&no_record, 9).is_none());
        let mut two_records = scan(15.0);
        let record = two_records.features.copy_records[0].clone();
        two_records.features.copy_records.push(record);
        assert!(mirrored_copy(&two_records, 9).is_none());
        let mut other_group = scan(15.0);
        other_group.features.copy_records[0].header_id = 10;
        assert!(mirrored_copy(&other_group, 9).is_none());
        let mut no_operands = scan(15.0);
        no_operands.features.copy_records[0].mirror = None;
        assert!(mirrored_copy(&no_operands, 9).is_none());
        let mut curved = scan(15.0);
        curved.surfaces.rows[1].kind = SurfaceKind::Cylinder;
        assert!(mirrored_copy(&curved, 9).is_none());
    }
}
