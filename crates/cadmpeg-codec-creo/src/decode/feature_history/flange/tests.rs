// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::decode::operation::{FlangeCorner, FlangeCornerRelief, FlangeSpan};
use crate::feature::rows::{FeatureRow, FeatureRowBody};
use crate::feature::schema::SchemaClass;
use crate::surface::{BoundaryType, SurfaceKind, SurfaceRow};
use crate::test_support::{dim_array, DimSlot};
use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface};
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

/// Place one surface of `feature` in the model with its row.
fn place(scan: &mut ContainerScan, ir: &mut CadIr, feature: u32, geometry: SolvedSurfaceGeometry) {
    let id = u32::try_from(scan.surfaces.rows.len()).expect("row count") + 1;
    scan.surfaces.rows.push(SurfaceRow {
        id,
        kind: match geometry {
            SolvedSurfaceGeometry::Cylinder(_) => SurfaceKind::Cylinder,
            _ => SurfaceKind::Plane,
        },
        feature_id: feature,
        reversed: false,
        boundary_type: BoundaryType::Code00,
        next_surface: 0,
        offset: 0,
    });
    ir.geometry.surfaces.push(Surface {
        id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("identity grammar"),
        geometry: SurfaceGeometry::Solved(geometry),
        source_object: None,
    });
}

/// A unit direction perpendicular to a coordinate direction.
fn beside(direction: [f64; 3]) -> Vector3 {
    Vector3::new(direction[1], direction[2], direction[0])
}

fn plane(origin: [f64; 3], normal: [f64; 3]) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Plane(
        PlaneSurface::try_new(Point3::from(origin), Vector3::from(normal), beside(normal))
            .expect("plane fixture"),
    )
}

fn cylinder(origin: [f64; 3], axis: [f64; 3], radius: f64) -> SolvedSurfaceGeometry {
    SolvedSurfaceGeometry::Cylinder(
        CylinderSurface::try_new(
            Point3::from(origin),
            Vector3::from(axis),
            beside(axis),
            radius,
        )
        .expect("cylinder fixture"),
    )
}

const X: [f64; 3] = [1.0, 0.0, 0.0];
const Y: [f64; 3] = [0.0, 1.0, 0.0];
const Z: [f64; 3] = [0.0, 0.0, 1.0];
const MINUS_X: [f64; 3] = [-1.0, 0.0, 0.0];

/// Length dimensions of the flange with these values.
fn lengths(values: &[f64]) -> ContainerScan<'static> {
    dimensioned(
        &values
            .iter()
            .map(|&value| (9, Some(0x101), Some(value)))
            .collect::<Vec<_>>(),
    )
}

/// Add the feature row of a flat wall.
fn state_flat_wall(scan: &mut ContainerScan, feature: u32) {
    scan.features.rows.push(FeatureRow {
        feature_id: feature,
        root_schema_class: Some(SchemaClass::Surface),
        stream_offset: 0,
        body: FeatureRowBody::try_from(vec![0xeb, 0x04, 0xe3, 0xf6, 0x83, 0xae, 0xe1, 0x84, 0x00])
            .expect("row header"),
        body_offset: 0,
        offset: 0,
    });
}

/// A flat wall of feature 9 between `y = 0` and `y = 2`, from `x = 0` to
/// `x = 100`, and a flange of feature 7 whose bend of radii 1 and 3 runs along
/// its edge at `z = -57` with one plane normal to `x` at each of `ends`.
fn bent_part(stored: &[f64], ends: &[f64]) -> (ContainerScan<'static>, CadIr) {
    let mut scan = lengths(stored);
    let mut ir = CadIr::empty();
    state_flat_wall(&mut scan, 9);
    for (origin, normal) in [
        ([0.0, 0.0, 0.0], Y),
        ([0.0, 2.0, 0.0], Y),
        ([0.0, 0.0, 0.0], X),
        ([100.0, 0.0, 0.0], MINUS_X),
        ([0.0, 0.0, 0.0], Z),
    ] {
        place(&mut scan, &mut ir, 9, plane(origin, normal));
    }
    for radius in [3.0, 1.0] {
        let bend = cylinder([50.0, 3.0, -57.0], MINUS_X, radius);
        place(&mut scan, &mut ir, 7, bend);
    }
    for station in [-60.0, -58.0] {
        place(&mut scan, &mut ir, 7, plane([0.0, 3.0, station], Z));
    }
    for &end in ends {
        place(&mut scan, &mut ir, 7, plane([end, 3.0, -58.0], MINUS_X));
    }
    (scan, ir)
}

fn span(scan: &ContainerScan, ir: &CadIr) -> Option<FlangeSpan> {
    let Some(Operation::Flange { width, .. }) =
        flange_operation(scan, ir, &SourceUnitCarriers::default(), 7)
    else {
        panic!("flange");
    };
    width
}

fn setbacks(first: f64, second: f64) -> FlangeSpan {
    let length = |value| cadmpeg_ir::scalar::NonNegativeLength::new(value).expect("set-back");
    FlangeSpan::Setbacks {
        first: length(first),
        second: length(second),
        direction: cadmpeg_ir::units::UnitVector3::new(Vector3::from(X)).expect("direction"),
    }
}

#[test]
fn flange_set_backs_go_to_the_ends_that_the_wall_leaves_free() {
    for (stored, ends, expected) in [
        (
            vec![2.0, 4.0, 20.0],
            [20.0, 100.0],
            Some(setbacks(20.0, 0.0)),
        ),
        (vec![2.0, 4.0, 20.0], [0.0, 80.0], Some(setbacks(0.0, 20.0))),
        (vec![10.0, 30.0], [10.0, 70.0], Some(setbacks(10.0, 30.0))),
        (vec![30.0, 10.0], [70.0, 10.0], Some(setbacks(10.0, 30.0))),
        // Two equal set-backs need no choice.
        (vec![15.0, 15.0], [15.0, 85.0], Some(setbacks(15.0, 15.0))),
        (vec![2.0, 4.0], [0.0, 100.0], Some(FlangeSpan::Full)),
    ] {
        let (scan, ir) = bent_part(&stored, &ends);
        assert_eq!(span(&scan, &ir), expected, "{stored:?} {ends:?}");
    }
}

#[test]
fn flange_width_stays_unread_without_one_assignment_of_the_stored_set_backs() {
    for (stored, ends) in [
        // No stored length fits one end.
        (vec![2.0, 4.0], vec![20.0, 100.0]),
        (vec![10.0], vec![10.0, 70.0]),
        // Two stored lengths fit one end.
        (vec![20.0, 20.000_01], vec![20.0, 100.0]),
        // One stored length for two equal ends.
        (vec![15.0], vec![15.0, 85.0]),
        // The wall leaves the edge, has one end, or has a third station.
        (vec![20.0], vec![-20.0, 100.0]),
        (vec![20.0], vec![20.0]),
        (vec![20.0], vec![20.0, 40.0, 100.0]),
    ] {
        let (scan, ir) = bent_part(&stored, &ends);
        assert_eq!(span(&scan, &ir), None, "{stored:?} {ends:?}");
    }
}

#[test]
fn flange_width_needs_every_face_one_bend_and_one_tangent_flat_wall() {
    let part = || bent_part(&[20.0], &[20.0, 100.0]);
    let (scan, ir) = part();
    assert_eq!(span(&scan, &ir), Some(setbacks(20.0, 0.0)));

    // An unread face of the flange, of the flat wall, or of the bend.
    for index in [0, 5, 9] {
        let (scan, mut ir) = part();
        ir.geometry.surfaces.remove(index);
        assert_eq!(span(&scan, &ir), None, "surface {index}");
    }

    // A second bend axis.
    let (mut scan, mut ir) = part();
    let bend = cylinder([97.0, 3.0, 0.0], Z, 1.0);
    place(&mut scan, &mut ir, 7, bend);
    assert_eq!(span(&scan, &ir), None);

    // No flat wall, or two that continue into the bend.
    let (mut scan, ir) = part();
    scan.features.rows.retain(|row| row.feature_id == 7);
    assert_eq!(span(&scan, &ir), None);
    let (mut scan, mut ir) = part();
    state_flat_wall(&mut scan, 11);
    for station in [0.0, 2.0] {
        place(&mut scan, &mut ir, 11, plane([0.0, station, 0.0], Y));
    }
    assert_eq!(span(&scan, &ir), None);

    // Another flat wall that does not touch the bend.
    let (mut scan, mut ir) = part();
    state_flat_wall(&mut scan, 11);
    for station in [40.0, 42.0] {
        place(&mut scan, &mut ir, 11, plane([0.0, station, 0.0], Y));
    }
    assert_eq!(span(&scan, &ir), Some(setbacks(20.0, 0.0)));
}

/// What a corner part holds beside its two bends and walls.
#[derive(Clone, Copy)]
enum Relief {
    None,
    Round(f64),
    Square(f64),
}

/// A flange of feature 7 with walls on two edges that meet at a right angle.
/// The bend axes cross at `(97, 3, -57)`, and each wall ends `end` beyond the
/// crossing along its own axis.
fn corner_part(stored: &[f64], end: f64, relief: Relief) -> (ContainerScan<'static>, CadIr) {
    let mut scan = lengths(stored);
    let mut ir = CadIr::empty();
    for radius in [3.0, 1.0] {
        for bend in [
            cylinder([97.0, 3.0, 0.0], [0.0, 0.0, -1.0], radius),
            cylinder([50.0, 3.0, -57.0], MINUS_X, radius),
        ] {
            place(&mut scan, &mut ir, 7, bend);
        }
    }
    for station in [100.0, 98.0, 97.0 + end, 0.0] {
        place(&mut scan, &mut ir, 7, plane([station, 3.0, -20.0], X));
    }
    for station in [-60.0, -58.0, -57.0 - end, 0.0] {
        place(&mut scan, &mut ir, 7, plane([40.0, 3.0, station], Z));
    }
    match relief {
        Relief::None => {}
        Relief::Round(radius) => {
            let hole = cylinder([97.0, 0.0, -57.0], [0.0, -1.0, 0.0], radius);
            place(&mut scan, &mut ir, 7, hole);
        }
        Relief::Square(half) => {
            place(&mut scan, &mut ir, 7, plane([97.0 - half, 1.0, -56.0], X));
            place(&mut scan, &mut ir, 7, plane([96.0, 1.0, half - 57.0], Z));
        }
    }
    (scan, ir)
}

fn sizes(scan: &ContainerScan, ir: &CadIr) -> Option<FlangeCorner> {
    let Some(Operation::Flange { corner, width, .. }) =
        flange_operation(scan, ir, &SourceUnitCarriers::default(), 7)
    else {
        panic!("flange");
    };
    assert_eq!(width, None);
    corner
}

/// The end of a wall whose corner has this gap, for an inner radius of 1.
fn end_for(gap: f64) -> f64 {
    1.0 - gap / std::f64::consts::SQRT_2
}

#[test]
fn flange_corner_sizes_come_from_the_wall_ends_and_the_relief_faces() {
    let round = |diameter| FlangeCornerRelief::Round {
        diameter: length(diameter),
    };
    let square = |width| FlangeCornerRelief::Square {
        width: length(width),
    };
    for (stored, gap, relief, expected) in [
        (
            vec![8.0, 0.5, 4.0],
            0.5,
            Relief::Round(2.0),
            Some(round(4.0)),
        ),
        (vec![0.8, 5.0], 0.8, Relief::Round(2.5), Some(round(5.0))),
        (vec![4.0, 0.5], 0.5, Relief::Square(2.0), Some(square(4.0))),
        // Without relief faces the stored relief size keeps no role.
        (vec![0.5, 2.0], 0.5, Relief::None, None),
        // One length for each of two equal sizes.
        (vec![0.5, 0.5], 0.5, Relief::Round(0.25), Some(round(0.5))),
    ] {
        let (scan, ir) = corner_part(&stored, end_for(gap), relief);
        assert_eq!(
            sizes(&scan, &ir),
            Some(FlangeCorner {
                gap: length(gap),
                relief: expected,
            }),
            "{stored:?}"
        );
    }
}

#[test]
fn flange_corner_stays_unread_without_one_assignment_of_the_stored_sizes() {
    for (stored, relief) in [
        // No stored length fits the gap, or none fits the relief.
        (vec![0.8, 4.0], Relief::Round(2.0)),
        (vec![0.5, 5.0], Relief::Round(2.0)),
        (vec![0.5, 2.0], Relief::Square(2.0)),
        // Two stored lengths fit one size.
        (vec![0.5, 0.500_01, 4.0], Relief::Round(2.0)),
        (vec![0.5, 4.0, 4.000_01], Relief::Round(2.0)),
        // One stored length for two equal sizes.
        (vec![0.5], Relief::Round(0.25)),
    ] {
        let (scan, ir) = corner_part(&stored, end_for(0.5), relief);
        assert_eq!(sizes(&scan, &ir), None, "{stored:?}");
    }
}

#[test]
fn flange_corner_needs_every_face_and_no_other_relief_shape() {
    let part = |relief| corner_part(&[0.5, 4.0], end_for(0.5), relief);
    // An unread bend cylinder, wall end, or relief face.
    for index in [0, 6, 12] {
        let (scan, mut ir) = part(Relief::Round(2.0));
        ir.geometry.surfaces.remove(index);
        assert_eq!(sizes(&scan, &ir), None, "surface {index}");
    }
    // A wall without its end.
    let (mut scan, mut ir) = part(Relief::None);
    scan.surfaces.rows.remove(6);
    ir.geometry.surfaces.remove(6);
    assert_eq!(sizes(&scan, &ir), None);

    for extra in [
        // A relief plane on one bend only.
        vec![plane([95.0, 1.0, -56.0], X)],
        // Relief planes at two distances.
        vec![plane([95.0, 1.0, -56.0], X), plane([96.0, 1.0, -54.0], Z)],
        // A cylinder beside the crossing, or parallel to a bend.
        vec![cylinder([90.0, 0.0, -57.0], Y, 2.0)],
        vec![cylinder([97.0, 9.0, -57.0], Z, 2.0)],
        // A round and a square relief.
        vec![
            cylinder([97.0, 0.0, -57.0], Y, 2.0),
            plane([95.0, 1.0, -56.0], X),
            plane([96.0, 1.0, -55.0], Z),
        ],
    ] {
        let (mut scan, mut ir) = part(Relief::None);
        assert!(sizes(&scan, &ir).is_some());
        for geometry in extra {
            place(&mut scan, &mut ir, 7, geometry);
        }
        assert_eq!(sizes(&scan, &ir), None);
    }
}

#[test]
fn flange_lengths_are_stated_in_millimetres() {
    let non_negative = |value| cadmpeg_ir::scalar::NonNegativeLength::new(value).expect("length");
    let direction = cadmpeg_ir::units::UnitVector3::new(Vector3::from(X)).expect("direction");
    let stored = Operation::Flange {
        angle: None,
        height: Some((length(1.0), HeightDatum::OuterSharp)),
        radius: Some(length(2.0)),
        width: Some(FlangeSpan::Setbacks {
            first: non_negative(3.0),
            second: non_negative(0.0),
            direction,
        }),
        corner: Some(FlangeCorner {
            gap: length(4.0),
            relief: Some(FlangeCornerRelief::Round {
                diameter: length(5.0),
            }),
        }),
    };
    let scale = cadmpeg_ir::scalar::PositiveReal::new(10.0).expect("scale");
    assert_eq!(
        Operation::read(stored, Some(scale)).expect("scaled flange"),
        Operation::Flange {
            angle: None,
            height: Some((length(10.0), HeightDatum::OuterSharp)),
            radius: Some(length(20.0)),
            width: Some(FlangeSpan::Setbacks {
                first: non_negative(30.0),
                second: non_negative(0.0),
                direction,
            }),
            corner: Some(FlangeCorner {
                gap: length(40.0),
                relief: Some(FlangeCornerRelief::Round {
                    diameter: length(50.0),
                }),
            }),
        }
    );
}
