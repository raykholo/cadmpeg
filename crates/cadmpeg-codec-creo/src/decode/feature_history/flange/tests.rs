// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::feature::rows::{FeatureRow, FeatureRowBody};
use crate::feature::schema::SchemaClass;
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};
use crate::test_support::{dim_array, DimSlot};
use cadmpeg_ir::geometry::analytic::CylinderSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
use cadmpeg_ir::ids::SurfaceId;
use cadmpeg_ir::math::{Point3, Vector3};

fn scan(form: &[u8], dimensions: &[(u8, u8, &[u8])]) -> ContainerScan<'static> {
    let mut scan = crate::test_support::empty_container_scan();
    let mut body = vec![0xeb, 0x04, 0xe3, 0xf6, 0x83, 0xb8, 0xe1];
    body.extend_from_slice(form);
    scan.features.rows.push(FeatureRow {
        feature_id: 7,
        root_schema_class: Some(SchemaClass::from(952)),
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

/// A body with one cylinder of feature 7 for each radius.
fn bend(scan: &mut ContainerScan, radii: &[f64]) -> CadIr {
    let mut ir = CadIr::empty();
    for (id, &radius) in (1..).zip(radii) {
        scan.surfaces.rows.push(SurfaceRow {
            id,
            kind: SurfaceKind::Cylinder,
            feature_id: 7,
            reversed: false,
            boundary_type: BoundaryType::Code00,
            next_surface: 0,
            offset: 0,
        });
        ir.geometry.surfaces.push(Surface {
            id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("identity grammar"),
            geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(
                CylinderSurface::try_new(
                    Point3::new(0.0, 0.0, 0.0),
                    Vector3::new(0.0, 0.0, 1.0),
                    Vector3::new(1.0, 0.0, 0.0),
                    radius,
                )
                .expect("cylinder fixture"),
            )),
            source_object: None,
        });
    }
    ir
}

fn operation(scan: &ContainerScan) -> Option<Operation> {
    flange_operation(scan, &CadIr::empty(), &SourceUnitCarriers::default(), 7)
}

#[test]
fn flange_radius_needs_one_dimension_and_the_inner_cylinder() {
    let radius_of = |values: &[f64], radii: &[f64], unplaced: bool| {
        let rows = values
            .iter()
            .map(|&value| (3, Some(0x101), Some(value)))
            .collect::<Vec<_>>();
        let mut scan = dimensioned(&rows);
        let mut ir = bend(&mut scan, radii);
        if unplaced {
            ir.geometry.surfaces.pop();
        }
        let Some(Operation::Flange { radius, .. }) =
            flange_operation(&scan, &ir, &SourceUnitCarriers::default(), 7)
        else {
            panic!("flange");
        };
        radius
    };
    assert_eq!(radius_of(&[1.0], &[1.0, 2.0], false), Some(length(1.0)));
    // The dimension states the outside radius.
    assert_eq!(radius_of(&[2.0], &[1.0, 2.0], false), None);
    // No body, an unplaced cylinder, or a second radius dimension.
    assert_eq!(radius_of(&[1.0], &[], false), None);
    assert_eq!(radius_of(&[1.0], &[1.0, 2.0], true), None);
    assert_eq!(radius_of(&[1.0, 1.0], &[1.0, 2.0], false), None);
}

#[test]
fn flange_angle_assumed_uses_owner_type_and_consensus() {
    let scan = scan(
        &[0],
        &[
            (7, 10, &[0x48, 0, 0]),
            (7, 10, &[0x48, 0, 0]),
            (8, 10, &[0x48, 0, 0]),
            (7, 1, &[0x48, 0, 0]),
        ],
    );
    let operation = operation(&scan).expect("flange");
    assert!(
        matches!(operation, Operation::Flange { angle: Some(value), .. } if (value.get() - (-2.0_f64).to_radians()).abs() < 1.0e-12)
    );
    assert_eq!(
        crate::loss::CreoLossCode::FeatureFlangeAngleAssumed
            .note("type-10 sweep assumption")
            .code
            .to_string(),
        "creo/feature.flange-angle-assumed"
    );
    assert_eq!(
        crate::loss::CreoLossCode::FeatureFlangeOperandsUnresolved
            .note("unread attachment and dimensional roles")
            .code
            .to_string(),
        "creo/feature.flange-operands-unresolved"
    );
}

#[test]
fn flange_keeps_missing_conflicting_and_unread_angles_unread() {
    for dimensions in [
        vec![],
        vec![(7, 10, &[0x48, 0, 0][..]), (7, 10, &[0x2f, 0x10, 0][..])],
        vec![(7, 10, &[0x0d][..])],
    ] {
        assert!(matches!(
            operation(&scan(&[0], &dimensions)),
            Some(Operation::Flange { angle: None, .. })
        ));
    }
}

/// A flange of feature 7 whose dimensions have these types, attribute words,
/// and values.
fn dimensioned(rows: &[(u32, Option<u32>, Option<f64>)]) -> ContainerScan<'static> {
    let mut scan = scan(&[0], &[]);
    scan.features.dimensions = rows
        .iter()
        .map(|&(dim_type, attribute, value)| ModelDimension {
            offset: 0,
            dim_type,
            attribute,
            feature_id: Some(7),
            value,
        })
        .collect();
    scan
}

fn length(value: f64) -> PositiveLength {
    PositiveLength::new(value).expect("length")
}

#[test]
fn flange_height_type_selects_the_sharp_corner_of_the_wall_dimension() {
    let other = (1, Some(0x101), Some(2.0));
    for (dim_type, datum) in [(1, HeightDatum::OuterSharp), (2, HeightDatum::InnerSharp)] {
        let mut scan = dimensioned(&[
            other,
            (dim_type, Some(0x121), Some(20.0)),
            (3, Some(0x101), Some(1.0)),
        ]);
        let ir = bend(&mut scan, &[1.0]);
        let Some(Operation::Flange { height, radius, .. }) =
            flange_operation(&scan, &ir, &SourceUnitCarriers::default(), 7)
        else {
            panic!("flange");
        };
        assert_eq!(height, Some((length(20.0), datum)));
        assert_eq!(radius, Some(length(1.0)));
    }
    assert_eq!(
        crate::loss::CreoLossCode::FeatureFlangeDimensionRolesAssumed
            .note("dimension roles")
            .code
            .to_string(),
        "creo/feature.flange-dimension-roles-assumed"
    );
}

#[test]
fn flange_refuses_unmarked_conflicting_and_unread_dimensions() {
    for rows in [
        vec![(1, Some(0x101), Some(20.0)), (2, None, Some(20.0))],
        vec![(1, Some(0x121), Some(20.0)), (1, Some(0x121), Some(25.0))],
        vec![(1, Some(0x121), Some(20.0)), (2, Some(0x121), Some(20.0))],
        vec![(1, Some(0x121), None), (3, Some(0x101), None)],
        vec![
            (1, Some(0x121), Some(-20.0)),
            (3, Some(0x101), Some(1.0)),
            (3, Some(0x101), Some(2.0)),
        ],
    ] {
        assert!(matches!(
            operation(&dimensioned(&rows)),
            Some(Operation::Flange {
                height: None,
                radius: None,
                ..
            })
        ));
    }
}

#[test]
fn flange_rejects_missing_other_and_conflicting_forms() {
    for form in [vec![], vec![1], vec![0x84]] {
        assert!(operation(&scan(&form, &[])).is_none());
    }
    let mut scan = scan(&[0], &[]);
    let mut rival = scan.features.rows.first().expect("row").clone();
    rival.root_schema_class = Some(SchemaClass::Surface);
    scan.features.rows.push(rival);
    assert!(operation(&scan).is_none());
    scan.features.rows.clear();
    assert!(operation(&scan).is_none());
}
