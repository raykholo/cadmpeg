// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::feature::rows::{FeatureRow, FeatureRowBody};
use crate::placement::FeatureSectionTransform;
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};
use crate::test_support::{dim_array, DimSlot};
use cadmpeg_ir::geometry::analytic::PlaneSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
use cadmpeg_ir::ids::SurfaceId;
use cadmpeg_ir::math::{Point3, Vector3};

fn scan(form: &[u8], dimensions: &[(u8, u8, &[u8])]) -> ContainerScan<'static> {
    let mut scan = crate::test_support::empty_container_scan();
    let mut body = vec![0xeb, 0x04, 0xe3, 0xf6, 0x83, 0xae, 0xe1];
    body.extend_from_slice(form);
    scan.features.rows.push(FeatureRow {
        feature_id: 7,
        root_schema_class: Some(SchemaClass::Surface),
        stream_offset: 0,
        body: FeatureRowBody::try_from(body).expect("row header"),
        body_offset: 0,
        offset: 0,
    });
    for &(owner, kind, value) in dimensions {
        let mut row = b"\xe3\xe0\x00dtl_named_item\0\xe2\xe0\x00dtl_item\0\xe2\xe0\x0aname\0\xf1\xe1\xe0\x01type\0\xf1\x08\xe0\x01dim_type\0".to_vec();
        row.push(kind);
        row.extend_from_slice(b"\xe0\x01feat_id\0");
        row.push(owner);
        row.extend_from_slice(
            b"\xe0\x01attr_arr\0\xf8\x00\xe0\x00dim_dat_ptr\0\xe3\xe0\x02value\0",
        );
        row.extend_from_slice(value);
        row.extend_from_slice(b"\xe0\x02bck_value\0");
        row.extend_from_slice(value);
        let (bytes, _) = dim_array(b"", &[DimSlot::Prototype(&row)]);
        let decoded = crate::feature::dimensions::dimensions(&bytes);
        assert_eq!(decoded.len(), 1);
        scan.features.dimensions.extend(decoded);
    }
    scan
}

fn operation(scan: &ContainerScan) -> Option<Operation> {
    wall_operation(scan, &CadIr::empty(), &SourceUnitCarriers::default(), 7)
}

/// The side of a wall of thickness 2 whose section has its origin at `x = 3`
/// and its normal along `+x`, with one plane for each `(origin, normal)`.
fn side(planes: &[([f64; 3], [f64; 3])], unplaced: bool) -> Option<NormalSide> {
    let mut scan = scan(&[0x84, 0], &[(7, 9, &[0x48, 0, 0])]);
    scan.features.section_transforms.push(
        FeatureSectionTransform::new(
            942,
            Some(7),
            [3.0, 0.0, 0.0],
            [0.0, 1.0, 0.0],
            [0.0, 0.0, 1.0],
            0,
        )
        .expect("section frame"),
    );
    let mut ir = CadIr::empty();
    for (id, &(origin, normal)) in (1..).zip(planes) {
        scan.surfaces.rows.push(SurfaceRow {
            id,
            kind: SurfaceKind::Plane,
            feature_id: 7,
            reversed: false,
            boundary_type: BoundaryType::Code00,
            next_surface: 0,
            offset: 0,
        });
        let reference = [normal[1], normal[2], normal[0]];
        ir.geometry.surfaces.push(Surface {
            id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("identity grammar"),
            geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(
                PlaneSurface::try_new(
                    Point3::from(origin),
                    Vector3::from(normal),
                    Vector3::from(reference),
                )
                .expect("plane fixture"),
            )),
            source_object: None,
        });
    }
    if unplaced {
        ir.geometry.surfaces.pop();
    }
    let Some(Operation::Wall { side, .. }) =
        wall_operation(&scan, &ir, &SourceUnitCarriers::default(), 7)
    else {
        panic!("flat wall");
    };
    side
}

#[test]
fn flat_wall_side_needs_a_cap_on_the_section_and_one_a_thickness_from_it() {
    let cap = |station: f64| ([station, 9.0, 4.0], [1.0, 0.0, 0.0]);
    let facing_back = |station: f64| ([station, 9.0, 4.0], [-1.0, 0.0, 0.0]);
    let end = ([0.0, 8.0, 0.0], [0.0, 1.0, 0.0]);
    assert_eq!(
        side(&[cap(3.0), cap(5.0), end], false),
        Some(NormalSide::Along)
    );
    assert_eq!(
        side(&[facing_back(3.0), cap(1.0), end], false),
        Some(NormalSide::Against)
    );
    for planes in [
        // One cap only.
        vec![cap(3.0), end],
        vec![cap(5.0), end],
        // Half the thickness on each side.
        vec![cap(2.0), cap(4.0)],
        // Caps on both sides.
        vec![cap(1.0), cap(3.0), cap(5.0)],
        // A parallel plane at another station.
        vec![cap(3.0), cap(5.0), cap(4.0)],
    ] {
        assert_eq!(side(&planes, false), None, "{planes:?}");
    }
    // An unread plane can be a cap.
    assert_eq!(side(&[cap(3.0), cap(5.0), cap(5.0)], true), None);
}

#[test]
fn flat_wall_uses_its_unique_signed_dimension_and_reports_unread_side() {
    let scan = scan(
        &[0x84, 0],
        &[
            (7, 9, &[0x48, 0, 0]),
            (7, 9, &[0x48, 0, 0]),
            (8, 9, &[0x2f, 0x10, 0]),
            (7, 1, &[0x2f, 0x10, 0]),
        ],
    );
    let operation = operation(&scan).expect("flat wall");
    assert!(
        matches!(&operation, Operation::Wall { thickness: Some(value), .. } if value.get() == -2.0)
    );
    assert_eq!(
        crate::loss::CreoLossCode::FeatureWallOperandsUnresolved
            .note("unread wall side")
            .code
            .to_string(),
        "creo/feature.wall-operands-unresolved"
    );
    let scaled = Operation::read(operation, cadmpeg_ir::scalar::PositiveReal::new(25.4))
        .expect("scaled wall");
    assert!(
        matches!(scaled, Operation::Wall { thickness: Some(value), .. } if (value.get() + 50.8).abs() < 1.0e-12)
    );
}

#[test]
fn flat_wall_keeps_missing_conflicting_zero_and_unread_thickness_unread() {
    for dimensions in [
        vec![],
        vec![(7, 9, &[0x48, 0, 0][..]), (7, 9, &[0x2f, 0x10, 0][..])],
        vec![(7, 9, &[0x18][..])],
        vec![(7, 9, &[0x0e][..])],
    ] {
        let scan = scan(&[0x84, 0], &dimensions);
        assert!(matches!(
            operation(&scan),
            Some(Operation::Wall {
                thickness: None,
                ..
            })
        ));
    }
}

#[test]
fn flat_wall_rejects_missing_other_and_conflicting_forms() {
    for form in [vec![], vec![1], vec![0x84]] {
        assert!(operation(&scan(&form, &[])).is_none());
    }
    let mut scan = scan(&[0x84, 0], &[]);
    let mut rival = scan.features.rows[0].clone();
    rival.root_schema_class = Some(SchemaClass::Protrusion);
    scan.features.rows.push(rival);
    assert!(operation(&scan).is_none());
    scan.features.rows.clear();
    assert!(operation(&scan).is_none());
}
