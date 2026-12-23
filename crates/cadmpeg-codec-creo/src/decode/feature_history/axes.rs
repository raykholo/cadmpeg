// SPDX-License-Identifier: Apache-2.0
//! Revolution axes, section profile refs, and geometry-generator features.

use super::super::sketch::coordinates::resolved_section_points;
use super::super::sketch::intersect::section_point_in_model;
use super::super::uniqueness::{exactly_one, unique_feature_profile_definition, UniqueById};
use crate::container::ContainerScan;
use crate::decode::operation::{Profile, RevolutionAxis};
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::vecmath::dot;
use crate::vecmath::normalize;
use crate::vecmath::unit_length;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::ids::FeatureId as IrFeatureId;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::PositiveAngle;
use std::collections::{BTreeMap, BTreeSet};

const EPS_FULL_TURN: f64 = 1.0e-12;
const EPS_DIRECTION_COMPONENT: f64 = 1.0e-12;
const EPS_AXIS_ALIGNMENT: f64 = 1.0e-10;
const EPS_AXIS_OFFSET: f64 = 1.0e-9;
const EPS_CAP_ANGLE: f64 = 1.0e-9;

pub(in super::super) fn resolved_revolution_axis(
    ctx: &cadmpeg_core::decode::DecodeContext<'_>,
    definition: &crate::feature::definitions::FeatureDefinition,
    transform: &crate::placement::FeatureSectionTransform,
) -> Result<Option<RevolutionAxis>, cadmpeg_core::CodecError> {
    let Some(segments) = definition
        .variables
        .as_ref()
        .and(definition.segments.as_ref())
        .filter(|segments| segments.is_complete())
    else {
        return Ok(None);
    };
    let points = resolved_section_points(ctx, definition)?;
    let mut candidates = segments
        .rows
        .ordinary()
        .filter(|segment| {
            matches!(
                segment.kind,
                crate::feature::definitions::FeatureSegmentKind::Line(_)
            )
        })
        .filter_map(|segment| {
            let start = points.get(&segment.point_ids()[0])?;
            let end = points.get(&segment.point_ids()[1])?;
            if start[0] != 0.0 || end[0] != 0.0 || start == end {
                return None;
            }
            let start = section_point_in_model(transform, *start);
            let end = section_point_in_model(transform, *end);
            let direction = normalize(std::array::from_fn(|axis| end[axis] - start[axis]))?;
            Some(RevolutionAxis {
                origin: cadmpeg_ir::units::FinitePoint3::new(Point3::from(start))?,
                direction: cadmpeg_ir::units::NonzeroVector3::new(Vector3::from(direction))?,
            })
        });
    let Some(axis) = candidates.next() else {
        return Ok(None);
    };
    if candidates.next().is_some() {
        return Ok(None);
    }
    Ok(Some(axis))
}

pub(in super::super) fn full_turn_revolution_carrier_axis(
    scan: &ContainerScan,
    ir: &CadIr,
    source_carriers: &crate::decode::source_carriers::SourceUnitCarriers,
    feature_id: u32,
    angle: Option<PositiveAngle>,
) -> Option<RevolutionAxis> {
    let angle = angle?.get();
    if (angle.abs() - std::f64::consts::TAU).abs() > EPS_FULL_TURN {
        return None;
    }

    let rows = scan
        .surfaces
        .rows
        .iter()
        .filter(|row| row.feature_id == feature_id);
    let mut axes = Vec::new();
    let mut plane_normals = Vec::new();
    let mut sphere_centers = Vec::new();
    let mut saw_row = false;
    for row in rows {
        saw_row = true;
        if crate::surface::unique_surface_row(&scan.surfaces.rows, row.id) != Some(row) {
            return None;
        }
        let mut surfaces = ir.geometry.surfaces.iter().filter(|surface| {
            crate::identity::matches_numbered_identity(
                surface.id.as_str(),
                "creo:visibgeom:surface#",
                row.id,
            )
        });
        let surface = surfaces.next().filter(|_| surfaces.next().is_none())?;
        match source_carriers.surface_geometry(surface) {
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder_surface)) => {
                let origin = cylinder_surface.origin().get();
                axes.push((origin, *cylinder_surface.frame().axis()));
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(cone_surface)) => {
                let origin = cone_surface.origin().get();
                axes.push((origin, *cone_surface.frame().axis()));
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Torus(torus_surface)) => {
                let center = torus_surface.center().get();
                axes.push((center, *torus_surface.frame().axis()));
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane_surface)) => {
                plane_normals.push(*plane_surface.frame().axis());
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Sphere(sphere_surface)) => {
                let center = sphere_surface.center().get();
                sphere_centers.push(center);
            }
            _ => return None,
        }
    }
    if !saw_row {
        return None;
    }
    let [(first_origin, first_direction), rest @ ..] = axes.as_slice() else {
        return None;
    };
    let mut direction = unit_length(*first_direction);
    if direction
        .iter()
        .find(|component| component.abs() > EPS_DIRECTION_COMPONENT)
        .is_some_and(|component| component.is_sign_negative())
    {
        direction = direction.map(|component| -component);
    }
    let first_origin = [first_origin.x, first_origin.y, first_origin.z];
    let axial = dot(first_origin, direction);
    let origin: [f64; 3] = std::array::from_fn(|axis| first_origin[axis] - axial * direction[axis]);
    let scale = first_origin
        .into_iter()
        .chain(
            rest.iter()
                .flat_map(|(origin, _)| [origin.x, origin.y, origin.z]),
        )
        .chain(
            sphere_centers
                .iter()
                .flat_map(|center| [center.x, center.y, center.z]),
        )
        .map(f64::abs)
        .fold(1.0, f64::max);
    for (candidate_origin, candidate_direction) in rest {
        let candidate_direction = unit_length(*candidate_direction);
        if !matches!(
            ((dot(direction, candidate_direction).abs() - 1.0).abs())
                .partial_cmp(&(EPS_AXIS_ALIGNMENT)),
            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)
        ) {
            return None;
        }
        let displacement = [
            candidate_origin.x - origin[0],
            candidate_origin.y - origin[1],
            candidate_origin.z - origin[2],
        ];
        let radial = <[f64; 3]>::from(
            cadmpeg_ir::math::Vector3::from(displacement)
                .cross(cadmpeg_ir::math::Vector3::from(direction)),
        );
        if !matches!(
            (dot(radial, radial).sqrt()).partial_cmp(&(EPS_AXIS_OFFSET * scale)),
            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)
        ) {
            return None;
        }
    }
    for normal in plane_normals {
        let normal = unit_length(normal);
        if !matches!(
            ((dot(direction, normal).abs() - 1.0).abs()).partial_cmp(&(EPS_AXIS_ALIGNMENT)),
            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)
        ) {
            return None;
        }
    }
    for center in sphere_centers {
        let displacement = [
            center.x - origin[0],
            center.y - origin[1],
            center.z - origin[2],
        ];
        let radial = <[f64; 3]>::from(
            cadmpeg_ir::math::Vector3::from(displacement)
                .cross(cadmpeg_ir::math::Vector3::from(direction)),
        );
        if !matches!(
            (dot(radial, radial).sqrt()).partial_cmp(&(EPS_AXIS_OFFSET * scale)),
            Some(std::cmp::Ordering::Less | std::cmp::Ordering::Equal)
        ) {
            return None;
        }
    }
    cadmpeg_ir::units::FinitePoint3::new(Point3::from(origin))
        .zip(cadmpeg_ir::units::NonzeroVector3::new(Vector3::from(
            direction,
        )))
        .map(|(origin, direction)| RevolutionAxis { origin, direction })
}

#[cfg(test)]
mod full_turn_carrier_tests {
    use super::full_turn_revolution_carrier_axis;
    use cadmpeg_ir::document::CadIr;
    use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
    use cadmpeg_ir::ids::SurfaceId;
    use cadmpeg_ir::math::{Point3, Vector3};
    use cadmpeg_ir::scalar::PositiveAngle;

    #[derive(Clone, Copy)]
    enum ExtraCarrier {
        None,
        Plane,
        Sphere,
    }

    fn fixture(
        extra: ExtraCarrier,
    ) -> (
        crate::container::ContainerScan<'static>,
        CadIr,
        PositiveAngle,
    ) {
        let mut scan = crate::test_support::empty_container_scan();
        let mut ir = CadIr::empty();
        let mut add = |id, kind, geometry| {
            scan.surfaces.rows.push(crate::surface::SurfaceRow {
                id,
                kind,
                feature_id: 7,
                reversed: false,
                boundary_type: crate::surface::BoundaryType::Code00,
                next_surface: 0,
                offset: usize::try_from(id).expect("fixture index fits usize"),
            });
            ir.geometry.surfaces.push(Surface {
                id: SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("surface ID"),
                geometry: SurfaceGeometry::Solved(geometry),
                source_object: None,
            });
        };
        add(
            31,
            crate::surface::SurfaceKind::Cylinder,
            SolvedSurfaceGeometry::Cylinder(
                cadmpeg_ir::geometry::analytic::CylinderSurface::try_new(
                    Point3::new(2.0, 0.0, 0.0),
                    Vector3::new(0.0, 0.0, 1.0),
                    Vector3::new(1.0, 0.0, 0.0),
                    1.0,
                )
                .expect("cylinder fixture"),
            ),
        );
        match extra {
            ExtraCarrier::None => {}
            ExtraCarrier::Plane => add(
                32,
                crate::surface::SurfaceKind::Plane,
                SolvedSurfaceGeometry::Plane(
                    cadmpeg_ir::geometry::analytic::PlaneSurface::try_new(
                        Point3::new(0.0, 0.0, 0.0),
                        Vector3::new(0.0, 0.0, 1.0),
                        Vector3::new(1.0, 0.0, 0.0),
                    )
                    .expect("plane fixture"),
                ),
            ),
            ExtraCarrier::Sphere => add(
                32,
                crate::surface::SurfaceKind::TorusOrSphere,
                SolvedSurfaceGeometry::Sphere(
                    cadmpeg_ir::geometry::analytic::SphereSurface::try_new(
                        Point3::new(2.0, 0.0, 0.0),
                        Vector3::new(0.0, 0.0, 1.0),
                        Vector3::new(1.0, 0.0, 0.0),
                        1.0,
                    )
                    .expect("sphere fixture"),
                ),
            ),
        }
        let extent = PositiveAngle::new(std::f64::consts::TAU).expect("full-turn extent");
        (scan, ir, extent)
    }

    fn assert_axis_resolves(extra: ExtraCarrier) {
        let (scan, ir, extent) = fixture(extra);
        let source_carriers = crate::decode::source_carriers::SourceUnitCarriers::default();
        assert!(
            full_turn_revolution_carrier_axis(&scan, &ir, &source_carriers, 7, Some(extent))
                .is_some()
        );
    }

    #[test]
    fn full_turn_carrier_axis_resolves_from_a_cylinder() {
        assert_axis_resolves(ExtraCarrier::None);
    }

    #[test]
    fn full_turn_carrier_axis_resolves_with_a_perpendicular_plane() {
        assert_axis_resolves(ExtraCarrier::Plane);
    }

    #[test]
    fn full_turn_carrier_axis_resolves_with_a_coaxial_sphere() {
        assert_axis_resolves(ExtraCarrier::Sphere);
    }
}

#[cfg(test)]
mod partial_turn_carrier_tests {
    use super::{partial_turn_revolution_axis, same_axis_line};
    use crate::decode::operation::RevolutionAxis;
    use crate::decode::source_carriers::SourceUnitCarriers;
    use cadmpeg_ir::document::CadIr;
    use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface};
    use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
    use cadmpeg_ir::ids::{
        CoedgeId, EdgeId, FaceId, LoopId, PointId, ShellId, SurfaceId, VertexId,
    };
    use cadmpeg_ir::math::{Point3, Vector3};
    use cadmpeg_ir::scalar::PositiveAngle;
    use cadmpeg_ir::topology::{
        Coedge, Edge, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary, LoopRing, Point,
        Sense, Vertex,
    };

    const START_CAP: u32 = 78;
    const END_CAP: u32 = 83;

    struct Fixture {
        scan: crate::container::ContainerScan<'static>,
        ir: CadIr,
    }

    fn plane(origin: [f64; 3], normal: [f64; 3], u_axis: [f64; 3]) -> SolvedSurfaceGeometry {
        SolvedSurfaceGeometry::Plane(
            PlaneSurface::try_new(
                Point3::from(origin),
                Vector3::from(normal),
                Vector3::from(u_axis),
            )
            .expect("plane fixture"),
        )
    }

    fn cylinder(origin: [f64; 3], radius: f64) -> SolvedSurfaceGeometry {
        SolvedSurfaceGeometry::Cylinder(
            CylinderSurface::try_new(
                Point3::from(origin),
                Vector3::new(0.0, 0.0, -1.0),
                Vector3::new(1.0, 0.0, 0.0),
                radius,
            )
            .expect("cylinder fixture"),
        )
    }

    fn position(point: [f64; 3]) -> cadmpeg_ir::units::FinitePoint3 {
        cadmpeg_ir::units::FinitePoint3::new(Point3::from(point)).expect("finite point")
    }

    fn add_face(
        fixture: &mut Fixture,
        id: u32,
        kind: crate::surface::SurfaceKind,
        geometry: SolvedSurfaceGeometry,
        corners: &[[f64; 3]],
    ) {
        fixture.scan.surfaces.rows.push(crate::surface::SurfaceRow {
            id,
            kind,
            feature_id: 7,
            reversed: false,
            boundary_type: crate::surface::BoundaryType::Code00,
            next_surface: 0,
            offset: usize::try_from(id).expect("fixture index fits usize"),
        });
        let surface_id =
            SurfaceId::mint(format!("creo:visibgeom:surface#{id}")).expect("surface ID");
        fixture.ir.geometry.surfaces.push(Surface {
            id: surface_id.clone(),
            geometry: SurfaceGeometry::Solved(geometry),
            source_object: None,
        });
        let face_id = FaceId::mint(format!("creo:visibgeom:face#{id}")).expect("face ID");
        let loop_id = LoopId::mint(format!("creo:visibgeom:loop#{id}")).expect("loop ID");
        let coedge_id =
            |index| CoedgeId::mint(format!("creo:visibgeom:coedge#{id}:{index}")).expect("ID");
        let vertex_id =
            |index| VertexId::mint(format!("creo:visibgeom:vertex#{id}:{index}")).expect("ID");
        for (index, corner) in corners.iter().enumerate() {
            let point_id =
                PointId::mint(format!("creo:visibgeom:point#{id}:{index}")).expect("point ID");
            let edge_id =
                EdgeId::mint(format!("creo:visibgeom:edge#{id}:{index}")).expect("edge ID");
            fixture
                .ir
                .geometry
                .points
                .push(Point::new(point_id.clone(), position(*corner), None));
            fixture.ir.geometry.vertices.push(Vertex {
                id: vertex_id(index),
                point: point_id,
                tolerance: None,
            });
            fixture.ir.geometry.edges.push(Edge {
                id: edge_id.clone(),
                carrier: EdgeCarrier::new(None, None).expect("edge carrier"),
                ends: Some(EdgeEnds::new(
                    vertex_id(index),
                    vertex_id((index + 1) % corners.len()),
                )),
                tolerance: None,
            });
            fixture.ir.geometry.coedges.push(Coedge {
                id: coedge_id(index),
                owner_loop: loop_id.clone(),
                edge: edge_id,
                radial_next: coedge_id(index),
                sense: Sense::Forward,
                pcurves: Vec::new(),
                use_curve: None,
            });
        }
        let loops = if corners.is_empty() {
            Vec::new()
        } else {
            fixture.ir.geometry.loops.push(Loop {
                id: loop_id.clone(),
                face: face_id.clone(),
                boundary: LoopBoundary::Ring(
                    LoopRing::new((0..corners.len()).map(coedge_id).collect(), Vec::new())
                        .expect("ring"),
                ),
            });
            vec![loop_id]
        };
        fixture.ir.geometry.faces.push(Face {
            id: face_id,
            shell: ShellId::mint("creo:visibgeom:shell#1").expect("shell ID"),
            surface: surface_id,
            sense: Sense::Forward,
            loops: FaceLoops::unspecified(loops),
            name: None,
            color: None,
            tolerance: None,
        });
    }

    /// A ring sector about model z: the start cap holds the profile on +x and
    /// the end cap holds it on -y, three quarters of a turn about +z.
    fn fixture() -> Fixture {
        use crate::surface::SurfaceKind;

        let mut fixture = Fixture {
            scan: crate::test_support::empty_container_scan(),
            ir: CadIr::empty(),
        };
        let entry = |entity_id, class_id, source| crate::feature::entity::FeatureEntityTableEntry {
            payload: crate::feature::entity::entry_payload(class_id, source, None, None),
            entity_id,
            prefixed: false,
            offset: 0,
            end_offset: 0,
        };
        fixture
            .scan
            .features
            .entity_tables
            .push(crate::feature::entity::FeatureEntityTable::new(
                7,
                29,
                vec![
                    entry(START_CAP, 204, None),
                    entry(END_CAP, 203, None),
                    entry(90, 200, Some(7)),
                ],
                &std::collections::BTreeSet::new(),
                0,
            ));
        fixture.scan.features.section_transforms.push(
            crate::placement::FeatureSectionTransform::new(
                7,
                Some(7),
                [0.0, 0.0, 0.0],
                [1.0, 0.0, 0.0],
                [0.0, 0.0, -1.0],
                0,
            )
            .expect("section frame"),
        );
        add_face(
            &mut fixture,
            START_CAP,
            SurfaceKind::Plane,
            plane([0.0, 0.0, 2.0], [0.0, 1.0, 0.0], [1.0, 0.0, 0.0]),
            &[[20.0, 0.0, 0.0], [30.0, 0.0, 0.0], [30.0, 0.0, -40.0]],
        );
        add_face(
            &mut fixture,
            END_CAP,
            SurfaceKind::Plane,
            plane([0.0, 0.0, 2.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
            &[[0.0, -20.0, 0.0], [0.0, -30.0, 0.0], [0.0, -30.0, -40.0]],
        );
        add_face(
            &mut fixture,
            88,
            SurfaceKind::Plane,
            plane([0.0, 0.0, 0.0], [0.0, 0.0, -1.0], [1.0, 0.0, 0.0]),
            &[],
        );
        add_face(
            &mut fixture,
            90,
            SurfaceKind::Cylinder,
            cylinder([0.0, 0.0, 2.0], 30.0),
            &[],
        );
        add_face(
            &mut fixture,
            94,
            SurfaceKind::Cylinder,
            cylinder([0.0, 0.0, 2.0], 20.0),
            &[],
        );
        fixture
    }

    fn resolve(fixture: &Fixture, degrees: f64) -> Option<RevolutionAxis> {
        partial_turn_revolution_axis(
            &fixture.scan,
            &fixture.ir,
            &SourceUnitCarriers::default(),
            7,
            PositiveAngle::new(degrees.to_radians()).expect("angle"),
        )
    }

    fn replace_surface(fixture: &mut Fixture, id: u32, geometry: SolvedSurfaceGeometry) {
        let surface = fixture
            .ir
            .geometry
            .surfaces
            .iter_mut()
            .find(|surface| surface.id.as_str() == format!("creo:visibgeom:surface#{id}"))
            .expect("fixture surface");
        surface.geometry = SurfaceGeometry::Solved(geometry);
    }

    #[test]
    fn a_partial_revolve_states_the_angle_beside_the_axis_the_caps_give() {
        let mut fixture = fixture();
        // A `TO_ANGLE` rotational row and its one angular dimension.
        let body = b"\xe3\xf6\x83\x95\xe1\x02\x83\xdf\xf6\xe3\x00\x00\xea\x44\x00\x00";
        fixture
            .scan
            .features
            .rows
            .push(crate::feature::rows::FeatureRow {
                feature_id: 7,
                root_schema_class: Some(crate::feature::schema::SchemaClass::Protrusion),
                stream_offset: 0,
                body: body.to_vec().try_into().expect("revolution row"),
                body_offset: 0,
                offset: 0,
            });
        fixture
            .scan
            .features
            .dimensions
            .push(crate::feature::dimensions::ModelDimension {
                offset: 0,
                dim_type: 21,
                attribute: None,
                feature_id: Some(7),
                value: Some(270.0),
            });

        let operation = crate::decode::with_service_context(|ctx| {
            crate::decode::feature_history::named::revolve_operation(
                ctx,
                &fixture.scan,
                &fixture.ir,
                &SourceUnitCarriers::default(),
                7,
                crate::decode::operation::Effect::Join,
            )
        })
        .expect("revolve");

        let crate::decode::operation::Operation::Revolve(revolve) = &operation else {
            panic!("revolve: {operation:?}");
        };
        assert!(revolve.axis.is_some());
        assert_eq!(revolve.angle, PositiveAngle::new(270.0_f64.to_radians()));
    }

    #[test]
    fn partial_turn_reads_the_line_and_the_sense_from_the_caps() {
        let axis = resolve(&fixture(), 270.0).expect("settled sense");
        assert_eq!(axis.origin.get(), Point3::new(0.0, 0.0, 0.0));
        assert!((axis.direction.get().z - 1.0).abs() < 1.0e-12);
    }

    #[test]
    fn partial_turn_reverses_the_sense_for_the_complementary_angle() {
        let axis = resolve(&fixture(), 90.0).expect("settled sense");
        assert!((axis.direction.get().z + 1.0).abs() < 1.0e-12);
    }

    #[test]
    fn partial_turn_refuses_an_angle_the_caps_do_not_state() {
        assert!(resolve(&fixture(), 120.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_half_turn() {
        let mut fixture = fixture();
        replace_surface(
            &mut fixture,
            END_CAP,
            plane([0.0, 0.0, 2.0], [0.0, 1.0, 0.0], [1.0, 0.0, 0.0]),
        );
        for point in fixture.ir.geometry.points.iter_mut().skip(3) {
            let old = point.position().get();
            point.set_position(position([old.y, 0.0, old.z]));
        }
        assert!(resolve(&fixture, 180.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_two_revolved_lines() {
        let mut fixture = fixture();
        replace_surface(&mut fixture, 94, cylinder([1.0, 0.0, 2.0], 20.0));
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_side_plane_across_the_line() {
        let mut fixture = fixture();
        replace_surface(
            &mut fixture,
            88,
            plane([0.0, 0.0, 0.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        );
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_cap_off_the_line() {
        let mut fixture = fixture();
        replace_surface(
            &mut fixture,
            END_CAP,
            plane([1.0, 0.0, 2.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        );
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_an_identity_that_is_not_unique() {
        let refused = |change: fn(&mut cadmpeg_ir::document::Topology)| {
            let mut fixture = fixture();
            change(&mut fixture.ir.geometry);
            resolve(&fixture, 270.0).is_none()
        };
        assert!(refused(|model| model.faces.push(model.faces[0].clone())));
        assert!(refused(|model| model
            .surfaces
            .push(model.surfaces[0].clone())));
        assert!(refused(|model| model.loops.push(model.loops[0].clone())));
        assert!(refused(|model| model
            .coedges
            .push(model.coedges[0].clone())));
        assert!(refused(|model| model.edges.push(model.edges[0].clone())));
        assert!(refused(|model| model
            .vertices
            .push(model.vertices[0].clone())));
        assert!(refused(|model| model.points.push(model.points[0].clone())));
        assert!(refused(|model| {
            model.points.remove(0);
        }));
    }

    /// Move one visible plane to an `ActDatums` boundary plane whose successor
    /// is the visible end cap.
    fn store_as_active_boundary(fixture: &mut Fixture, id: u32) {
        use crate::surface::{
            InlineType26MinorRadius, LocalSystemClassification, PlaneLocalSystem,
            SurfaceBodyBoundary, SurfaceKind, SurfaceParameterCarrier, SurfaceParameterRecord,
        };

        let position = fixture
            .scan
            .surfaces
            .rows
            .iter()
            .position(|row| row.id == id)
            .expect("plane row");
        let mut row = fixture.scan.surfaces.rows.remove(position);
        row.next_surface = END_CAP;
        let offset = row.offset;
        fixture.scan.planes.datum_boundary_planes.push(
            crate::datum::boundary_planes::BoundaryPlane {
                row,
                parameter: SurfaceParameterRecord {
                    surface_id: id,
                    body: Vec::new(),
                    scalar_tokens: Vec::new(),
                    opaque_spans: Vec::new(),
                    scalar_frames: Vec::new(),
                    carrier: SurfaceParameterCarrier::Unresolved(SurfaceKind::Plane),
                    type26_minor_radius: InlineType26MinorRadius::Absent,
                    boundary: SurfaceBodyBoundary::CompoundClose,
                    offset,
                    body_offset: offset,
                },
                local_system: Some(PlaneLocalSystem {
                    surface_id: id,
                    body: Vec::new(),
                    slots: [1.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 2.0].map(Some),
                    layout: Some(crate::scalar::PlaneSupportFrameLayout::DirectNormalTriples),
                    classification: LocalSystemClassification::Unclassified,
                    row_offset: offset,
                    offset,
                }),
            },
        );
        let surface = fixture
            .ir
            .geometry
            .surfaces
            .iter_mut()
            .find(|surface| surface.id.as_str() == format!("creo:visibgeom:surface#{id}"))
            .expect("plane surface");
        surface.id = SurfaceId::mint(format!("creo:actdatums:surface#{id}")).expect("ID");
        let face = fixture
            .ir
            .geometry
            .faces
            .iter_mut()
            .find(|face| face.id.as_str() == format!("creo:visibgeom:face#{id}"))
            .expect("plane face");
        face.surface = surface.id.clone();
    }

    #[test]
    fn partial_turn_reads_a_start_cap_stored_as_an_active_boundary_plane() {
        let mut fixture = fixture();
        store_as_active_boundary(&mut fixture, START_CAP);
        let axis = resolve(&fixture, 270.0).expect("settled sense");
        assert_eq!(axis.origin.get(), Point3::new(0.0, 0.0, 0.0));
        assert!((axis.direction.get().z - 1.0).abs() < 1.0e-12);
        assert!(resolve(&fixture, 120.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_an_active_boundary_plane_that_is_not_admitted() {
        let refused = |change: fn(&mut Fixture)| {
            let mut fixture = fixture();
            store_as_active_boundary(&mut fixture, START_CAP);
            change(&mut fixture);
            resolve(&fixture, 270.0).is_none()
        };
        // The successor is not a visible row.
        assert!(refused(|fixture| {
            fixture.scan.planes.datum_boundary_planes[0]
                .row
                .next_surface = 999;
        }));
        // Another feature owns the plane.
        assert!(refused(|fixture| {
            fixture.scan.planes.datum_boundary_planes[0].row.feature_id = 8;
        }));
        // The plane has no complete chart.
        assert!(refused(|fixture| {
            fixture.scan.planes.datum_boundary_planes[0].local_system = None;
        }));
        // Two planes carry the identifier.
        assert!(refused(|fixture| {
            let plane = fixture.scan.planes.datum_boundary_planes[0].clone();
            fixture.scan.planes.datum_boundary_planes.push(plane);
        }));
        // A nonvisible row carries the identifier too.
        assert!(refused(|fixture| {
            let row = fixture.scan.planes.datum_boundary_planes[0].row.clone();
            fixture.scan.surfaces.nonvisible_rows.push(row);
        }));
    }

    #[test]
    fn partial_turn_checks_an_active_boundary_plane_that_is_a_side() {
        let with_side = |normal, u_axis| {
            let mut fixture = fixture();
            add_face(
                &mut fixture,
                79,
                crate::surface::SurfaceKind::Plane,
                plane([0.0, 0.0, 0.0], normal, u_axis),
                &[],
            );
            store_as_active_boundary(&mut fixture, 79);
            resolve(&fixture, 270.0)
        };
        assert!(with_side([0.0, 0.0, 1.0], [1.0, 0.0, 0.0]).is_some());
        assert!(with_side([1.0, 0.0, 0.0], [0.0, 1.0, 0.0]).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_missing_cap() {
        let mut fixture = fixture();
        fixture.scan.features.entity_tables[0].entries.remove(1);
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_start_cap_off_the_section_plane() {
        let mut fixture = fixture();
        let entries = &mut fixture.scan.features.entity_tables[0].entries;
        entries[0].entity_id = END_CAP;
        entries[1].entity_id = START_CAP;
        assert!(resolve(&fixture, 90.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_cap_vertices_on_both_sides_of_the_line() {
        let mut fixture = fixture();
        fixture.ir.geometry.points[0].set_position(position([-20.0, 0.0, 0.0]));
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn partial_turn_refuses_a_cap_without_a_boundary() {
        let mut fixture = fixture();
        fixture.ir.geometry.faces[1].loops = FaceLoops::unspecified(Vec::new());
        assert!(resolve(&fixture, 270.0).is_none());
    }

    #[test]
    fn axis_lines_match_in_either_direction_only() {
        let axis = |origin: [f64; 3], direction: [f64; 3]| RevolutionAxis {
            origin: position(origin),
            direction: cadmpeg_ir::units::NonzeroVector3::new(Vector3::from(direction))
                .expect("direction"),
        };
        let line = axis([0.0, 0.0, 0.0], [0.0, 0.0, 1.0]);
        assert!(same_axis_line(
            &line,
            &axis([0.0, 0.0, 5.0], [0.0, 0.0, -2.0])
        ));
        assert!(!same_axis_line(
            &line,
            &axis([1.0, 0.0, 0.0], [0.0, 0.0, 1.0])
        ));
        assert!(!same_axis_line(
            &line,
            &axis([0.0, 0.0, 0.0], [1.0, 0.0, 0.0])
        ));
    }
}

pub(in super::super) fn revolution_axis_for_transfer(
    ctx: &cadmpeg_core::decode::DecodeContext<'_>,
    scan: &ContainerScan,
    ir: &CadIr,
    source_carriers: &crate::decode::source_carriers::SourceUnitCarriers,
    feature_id: u32,
    section: (
        &crate::feature::definitions::FeatureDefinition,
        &crate::placement::FeatureSectionTransform,
    ),
    extent: Option<PositiveAngle>,
) -> Result<Option<RevolutionAxis>, cadmpeg_core::CodecError> {
    let (definition, transform) = section;
    if let Some(axis) = resolved_revolution_axis(ctx, definition, transform)? {
        Ok(Some(axis))
    } else {
        Ok(full_turn_revolution_carrier_axis(
            scan,
            ir,
            source_carriers,
            feature_id,
            extent,
        ))
    }
}

pub(super) fn feature_revolution_axis_for_transfer(
    ctx: &cadmpeg_core::decode::DecodeContext<'_>,
    scan: &ContainerScan,
    ir: &CadIr,
    source_carriers: &crate::decode::source_carriers::SourceUnitCarriers,
    feature_id: u32,
    extent: Option<PositiveAngle>,
) -> Result<Option<RevolutionAxis>, cadmpeg_core::CodecError> {
    let definition = unique_feature_profile_definition(
        &scan.features.definitions,
        &scan.features.section_transforms,
        feature_id,
    );
    let mut transforms = scan
        .features
        .section_transforms
        .iter()
        .filter(|transform| transform.feature_id == Some(feature_id));
    let transform = transforms.next().filter(|_| transforms.next().is_none());
    let axis = match definition.zip(transform) {
        Some((definition, transform)) => revolution_axis_for_transfer(
            ctx,
            scan,
            ir,
            source_carriers,
            feature_id,
            (definition, transform),
            extent,
        )?,
        None => None,
    };
    if let Some(axis) = axis {
        Ok(Some(axis))
    } else {
        Ok(full_turn_revolution_carrier_axis(
            scan,
            ir,
            source_carriers,
            feature_id,
            extent,
        ))
    }
}

/// Whether two revolution axes lie on one line, in either direction.
pub(in super::super) fn same_axis_line(first: &RevolutionAxis, second: &RevolutionAxis) -> bool {
    let first_origin = first.origin.get();
    let second_origin = second.origin.get();
    let direction = first.direction.get();
    let other = second.direction.get();
    let (Some(direction), Some(other)) = (
        normalize([direction.x, direction.y, direction.z]),
        normalize([other.x, other.y, other.z]),
    ) else {
        return false;
    };
    let line = ([first_origin.x, first_origin.y, first_origin.z], direction);
    let scale = coordinate_scale([line.0, [second_origin.x, second_origin.y, second_origin.z]]);
    on_axis_line(
        line,
        [second_origin.x, second_origin.y, second_origin.z],
        other,
        scale,
    )
}

fn coordinate_scale(points: impl IntoIterator<Item = [f64; 3]>) -> f64 {
    points
        .into_iter()
        .flatten()
        .map(f64::abs)
        .fold(1.0, f64::max)
}

fn parallel(first: [f64; 3], second: [f64; 3]) -> bool {
    (dot(first, second).abs() - 1.0).abs() <= EPS_AXIS_ALIGNMENT
}

/// The part of `point - origin` that is perpendicular to the unit `direction`.
fn radial_offset(origin: [f64; 3], direction: [f64; 3], point: [f64; 3]) -> [f64; 3] {
    let offset: [f64; 3] = std::array::from_fn(|axis| point[axis] - origin[axis]);
    let axial = dot(offset, direction);
    std::array::from_fn(|axis| offset[axis] - axial * direction[axis])
}

fn on_axis_line(
    (origin, direction): ([f64; 3], [f64; 3]),
    point: [f64; 3],
    point_direction: [f64; 3],
    scale: f64,
) -> bool {
    let radial = radial_offset(origin, direction, point);
    parallel(direction, point_direction) && dot(radial, radial).sqrt() <= EPS_AXIS_OFFSET * scale
}

/// The items with the wanted identities, read in one pass, or `None` when an
/// identity names no item or several.
fn items_with_ids<'a, T, K: Ord>(
    items: &'a [T],
    id: impl Fn(&'a T) -> &'a K,
    wanted: impl IntoIterator<Item = &'a K>,
) -> Option<BTreeMap<&'a K, &'a T>> {
    let wanted = wanted.into_iter().collect::<BTreeSet<_>>();
    let mut found = BTreeMap::new();
    for item in items {
        if wanted.contains(id(item)) && found.insert(id(item), item).is_some() {
            return None;
        }
    }
    (found.len() == wanted.len()).then_some(found)
}

/// The source-unit positions of every vertex of a face whose boundary is stated
/// in full.
fn face_vertex_positions(
    ir: &CadIr,
    face: &cadmpeg_ir::topology::Face,
    length_scale: f64,
) -> Option<Vec<[f64; 3]>> {
    let geometry = &ir.geometry;
    let loop_ids = face.loops.boundary()?.iter().collect::<Vec<_>>();
    let loops = items_with_ids(&geometry.loops, |entry| &entry.id, loop_ids.iter().copied())?;
    let mut coedge_ids = Vec::<&cadmpeg_ir::ids::CoedgeId>::new();
    for loop_id in loop_ids {
        let boundary = loops.get(loop_id)?;
        if boundary.coedges().is_empty() {
            return None;
        }
        coedge_ids.extend(boundary.coedges());
    }
    let coedges = items_with_ids(
        &geometry.coedges,
        |entry| &entry.id,
        coedge_ids.iter().copied(),
    )?;
    let edges = items_with_ids(
        &geometry.edges,
        |entry| &entry.id,
        coedges.values().map(|coedge| &coedge.edge),
    )?;
    let mut vertex_ids = Vec::<&cadmpeg_ir::ids::VertexId>::new();
    for coedge_id in coedge_ids {
        let ends = edges.get(&coedges.get(coedge_id)?.edge)?.ends.as_ref()?;
        vertex_ids.extend([&ends.start, &ends.end]);
    }
    let vertices = items_with_ids(
        &geometry.vertices,
        |entry| &entry.id,
        vertex_ids.iter().copied(),
    )?;
    let points = items_with_ids(
        &geometry.points,
        |entry| &entry.id,
        vertices.values().map(|vertex| &vertex.point),
    )?;
    let mut positions = Vec::new();
    for vertex_id in vertex_ids {
        let position = points
            .get(&vertices.get(vertex_id)?.point)?
            .position()
            .get();
        positions.push([position.x, position.y, position.z].map(|value| value / length_scale));
    }
    Some(positions)
}

/// The one radial direction from the axis to every off-axis vertex of a cap.
fn cap_half_plane(
    (origin, direction): ([f64; 3], [f64; 3]),
    vertices: &[[f64; 3]],
    scale: f64,
) -> Option<[f64; 3]> {
    let mut half_plane = None;
    for vertex in vertices {
        let radial = radial_offset(origin, direction, *vertex);
        if dot(radial, radial).sqrt() <= EPS_AXIS_OFFSET * scale {
            continue;
        }
        let radial = normalize(radial)?;
        let first = *half_plane.get_or_insert(radial);
        if (dot(first, radial) - 1.0).abs() > EPS_AXIS_ALIGNMENT {
            return None;
        }
    }
    half_plane
}

/// Infer the axis and rotation sense of a one-sided partial revolution from its
/// generated faces.
///
/// Every revolved carrier must share one line. Both end caps must be planes
/// through that line, and the start cap must be the section plane. The positive
/// direction turns the start cap to the end cap through the stored angle. A half
/// turn satisfies both directions and stays unread. An admitted `ActDatums`
/// boundary plane of the feature counts as one of its planes.
pub(in super::super) fn partial_turn_revolution_axis(
    scan: &ContainerScan,
    ir: &CadIr,
    source_carriers: &SourceUnitCarriers,
    feature_id: u32,
    angle: PositiveAngle,
) -> Option<RevolutionAxis> {
    let table = exactly_one(
        scan.features
            .entity_tables
            .iter()
            .filter(|table| table.feature_id == feature_id && table.table_class_id == 29),
    )?;
    let boundary_rows = scan
        .planes
        .datum_boundary_planes
        .iter()
        .filter(|plane| {
            plane.row.feature_id == feature_id
                && plane.admitted(
                    &scan.planes.datum_boundary_planes,
                    &scan.surfaces.rows,
                    &scan.surfaces.nonvisible_rows,
                    &scan.planes.datum_cylinders,
                )
        })
        .map(|plane| &plane.row)
        .collect::<Vec<_>>();
    let rows = || {
        scan.surfaces
            .rows
            .iter()
            .chain(boundary_rows.iter().copied())
    };
    let unique_rows = UniqueById::new(rows(), |row| row.id);
    let cap = |class_id| {
        exactly_one(table.entries.iter().filter(|entry| {
            entry.class_id() == class_id
                && unique_rows
                    .get(entry.entity_id)
                    .is_some_and(|row| row.feature_id == feature_id)
        }))
        .map(|entry| entry.entity_id)
    };
    let (start_id, end_id) = (cap(204)?, cap(203)?);
    let transform = exactly_one(
        scan.features
            .section_transforms
            .iter()
            .filter(|transform| transform.feature_id == Some(feature_id)),
    )?;

    let mut owned = Vec::new();
    for row in rows().filter(|row| row.feature_id == feature_id) {
        owned.push(unique_rows.get(row.id)?.id);
    }
    let owned_ids = owned.iter().copied().collect::<BTreeSet<_>>();
    let mut faces = BTreeMap::new();
    for face in &ir.geometry.faces {
        let Some(id) = crate::identity::numbered_identity(face.id.as_str(), "creo:visibgeom:face#")
            .filter(|id| owned_ids.contains(id))
        else {
            continue;
        };
        if faces.insert(id, face).is_some() {
            return None;
        }
    }
    let surfaces = items_with_ids(
        &ir.geometry.surfaces,
        |surface| &surface.id,
        faces.values().map(|face| &face.surface),
    )?;

    let mut revolved = Vec::new();
    let mut planes = Vec::new();
    let mut caps = [None, None];
    for row_id in owned {
        let face = *faces.get(&row_id)?;
        let surface = *surfaces.get(&face.surface)?;
        let cap_index = [start_id, end_id].iter().position(|id| *id == row_id);
        match source_carriers.surface_geometry(surface) {
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) => {
                let origin = plane.origin().get();
                let origin = [origin.x, origin.y, origin.z];
                let normal = unit_length(*plane.frame().axis());
                match cap_index {
                    Some(index) => caps[index] = Some((origin, normal, face)),
                    None => planes.push(normal),
                }
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) => {
                if cap_index.is_some() {
                    return None;
                }
                let origin = cylinder.origin().get();
                revolved.push((
                    [origin.x, origin.y, origin.z],
                    unit_length(*cylinder.frame().axis()),
                ));
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(cone)) => {
                if cap_index.is_some() {
                    return None;
                }
                let origin = cone.origin().get();
                revolved.push((
                    [origin.x, origin.y, origin.z],
                    unit_length(*cone.frame().axis()),
                ));
            }
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Torus(torus)) => {
                if cap_index.is_some() {
                    return None;
                }
                let center = torus.center().get();
                revolved.push((
                    [center.x, center.y, center.z],
                    unit_length(*torus.frame().axis()),
                ));
            }
            _ => return None,
        }
    }
    let [Some(start), Some(end)] = caps else {
        return None;
    };
    let [(first_origin, direction), rest @ ..] = revolved.as_slice() else {
        return None;
    };
    let direction = *direction;
    let axial = dot(*first_origin, direction);
    let origin: [f64; 3] = std::array::from_fn(|axis| first_origin[axis] - axial * direction[axis]);
    let line = (origin, direction);
    let scale = coordinate_scale(
        revolved
            .iter()
            .map(|(origin, _)| *origin)
            .chain([start.0, end.0]),
    );
    if !rest
        .iter()
        .all(|(origin, axis)| on_axis_line(line, *origin, *axis, scale))
        || !planes.iter().all(|normal| parallel(direction, *normal))
    {
        return None;
    }
    let contains_line = |(plane_origin, normal): ([f64; 3], [f64; 3])| {
        let offset: [f64; 3] = std::array::from_fn(|axis| origin[axis] - plane_origin[axis]);
        dot(direction, normal).abs() <= EPS_AXIS_ALIGNMENT
            && dot(offset, normal).abs() <= EPS_AXIS_OFFSET * scale
    };
    if !contains_line((start.0, start.1)) || !contains_line((end.0, end.1)) {
        return None;
    }
    let section_normal = normalize(transform.normal())?;
    let section_offset: [f64; 3] =
        std::array::from_fn(|axis| transform.origin()[axis] - start.0[axis]);
    if !parallel(section_normal, start.1)
        || dot(section_offset, start.1).abs() > EPS_AXIS_OFFSET * scale
    {
        return None;
    }

    let length_scale = source_carriers
        .length_scale_mm()
        .map_or(1.0, cadmpeg_ir::scalar::PositiveReal::get);
    let half_plane = |face: &cadmpeg_ir::topology::Face| {
        cap_half_plane(line, &face_vertex_positions(ir, face, length_scale)?, scale)
    };
    let (from, to) = (half_plane(start.2)?, half_plane(end.2)?);
    let turn = <[f64; 3]>::from(Vector3::from(from).cross(Vector3::from(to)));
    let turn = dot(turn, direction)
        .atan2(dot(from, to))
        .rem_euclid(std::f64::consts::TAU);
    let forward = (turn - angle.get()).abs() <= EPS_CAP_ANGLE;
    let backward = (std::f64::consts::TAU - turn - angle.get()).abs() <= EPS_CAP_ANGLE;
    let direction = match (forward, backward) {
        (true, false) => direction,
        (false, true) => direction.map(|component| -component),
        _ => return None,
    };
    cadmpeg_ir::units::FinitePoint3::new(Point3::from(origin))
        .zip(cadmpeg_ir::units::NonzeroVector3::new(Vector3::from(
            direction,
        )))
        .map(|(origin, direction)| RevolutionAxis { origin, direction })
}

pub(in super::super) fn section_profile_ref(
    source_carriers: &SourceUnitCarriers,
    native_ref: String,
) -> Profile {
    let native_scope = native_ref.strip_prefix("creo:featdefs:sketch#");
    let Some(section) =
        exactly_one(
            source_carriers
                .sections()
                .iter()
                .filter(|section| match native_scope {
                    Some(scope) => {
                        section.id.as_str().strip_prefix("creo:model:sketch#") == Some(scope)
                    }
                    None => section.id.as_str() == native_ref,
                }),
        )
    else {
        return Profile::Native(native_ref);
    };
    if section.profiles.is_empty() {
        Profile::Native(native_ref)
    } else {
        Profile::Sketch(section.id.clone())
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(in super::super) struct GeometryGeneratorFeature {
    pub(in super::super) feature_id: u32,
    pub(in super::super) offset: usize,
    pub(in super::super) surface_ids: Vec<u32>,
    pub(in super::super) curve_ids: Vec<u32>,
}

pub(in super::super) fn geometry_generator_features(
    scan: &ContainerScan,
) -> Vec<GeometryGeneratorFeature> {
    let mut operation_feature_ids = BTreeSet::new();
    for operation in &scan.features.operations {
        operation_feature_ids.insert(operation.feature_id);
    }
    let mut row_feature_ids = BTreeSet::new();
    for row in &scan.features.rows {
        row_feature_ids.insert(row.feature_id);
    }
    let mut datum_feature_ids = BTreeSet::new();
    for datum in &scan.planes.datums {
        datum_feature_ids.insert(datum.feature_id);
    }
    let mut generators = BTreeMap::<u32, GeometryGeneratorFeature>::new();
    for row in &scan.surfaces.rows {
        if row.feature_id == 0 {
            continue;
        }
        let generator = match generators.entry(row.feature_id) {
            std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::btree_map::Entry::Vacant(entry) => {
                entry.insert(GeometryGeneratorFeature {
                    feature_id: row.feature_id,
                    offset: row.offset,
                    surface_ids: Vec::new(),
                    curve_ids: Vec::new(),
                })
            }
        };
        generator.offset = generator.offset.min(row.offset);
        generator.surface_ids.push(row.id);
    }
    for row in &scan.curves.topology_rows {
        if row.feature_id == 0 {
            continue;
        }
        let generator = match generators.entry(row.feature_id) {
            std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::btree_map::Entry::Vacant(entry) => {
                entry.insert(GeometryGeneratorFeature {
                    feature_id: row.feature_id,
                    offset: row.offset,
                    surface_ids: Vec::new(),
                    curve_ids: Vec::new(),
                })
            }
        };
        generator.offset = generator.offset.min(row.offset);
        generator.curve_ids.push(row.id);
    }
    let mut output = Vec::new();
    for generator in generators.into_values() {
        if operation_feature_ids.contains(&generator.feature_id)
            || row_feature_ids.contains(&generator.feature_id)
            || datum_feature_ids.contains(&generator.feature_id)
        {
            continue;
        }
        output.push(generator);
    }
    output.as_mut_slice().sort_by_key(|left| left.offset);
    output
}

/// Return the feature identities that the scan can emit.
///
/// A generated face or edge can name a row-backed producer later in source
/// order, so derive the complete identity set before building selections.
pub(in super::super) fn model_feature_ids(
    scan: &ContainerScan,
) -> Result<BTreeSet<IrFeatureId>, CodecError> {
    let mut ids = BTreeSet::new();
    let mut numeric_ids = BTreeSet::new();
    for feature_id in scan
        .features
        .operations
        .iter()
        .map(|operation| operation.feature_id)
        .chain(scan.features.rows.iter().map(|row| row.feature_id))
        .chain(scan.planes.datums.iter().map(|datum| datum.feature_id))
        .chain(
            geometry_generator_features(scan)
                .into_iter()
                .map(|generator| generator.feature_id),
        )
    {
        if numeric_ids.contains(&feature_id) {
            continue;
        }
        numeric_ids.insert(feature_id);
        let text = format!("creo:model:feature#{feature_id}");
        let id = IrFeatureId::mint(text)
            .map_err(|_| CodecError::Malformed("constructed Creo feature ID is invalid".into()))?;
        ids.insert(id);
    }
    Ok(ids)
}
