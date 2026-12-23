// SPDX-License-Identifier: Apache-2.0
//! End-to-end Creo decode contracts.

mod blend_steps;
mod extrude_steps;
mod general_tolerance;
mod nist_blends;
mod nist_datums;
mod nist_sections;
mod pmi;
mod rotation_pipelines;

use cadmpeg_test_support::EditableDecodeResult;

use crate::test_support::build_prt;
use crate::test_support::jpeg_payload;
use crate::test_support::push_generated_plane_row;
use crate::test_support::push_generated_topology_row;
use crate::test_support::push_named_analytic_prototype;
use crate::test_support::test_design as design;
use crate::test_support::visibgeom_payload;
use cadmpeg_core::container::ContainerRole;

use std::io::Cursor;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy, InspectOptions};
use cadmpeg_ir::codec::{Codec, Confidence, DecodeOptions};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sketch::SketchRelation;
use cadmpeg_ir::design::ops::swept::ExtrudeDirection;
use cadmpeg_ir::design::options::{Boolean, BooleanOp};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_ir::topology::BodyKind;
use cadmpeg_measure::{MeasureInput, MeasureOptions, Measurer, Selection};

use crate::CreoCodec;

fn decode(bytes: Vec<u8>) -> EditableDecodeResult {
    EditableDecodeResult::from(
        CreoCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("synthesized Creo part should decode"),
    )
}

fn assert_valid(result: &EditableDecodeResult) {
    let validation = cadmpeg_ir::validate_neutral(result.ir()).expect("validate the neutral model");
    assert!(validation.is_ok(), "{validation:#?}");
    assert!(result.ir().native.namespace_any("creo").is_some());
}

/// One decode of the part serves every check of its B-rep.
#[test]
fn nist_ctc_01_brep_agrees_with_its_step_twin() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../corpus/nist-pmi/creo/nist_ctc_01_asme1_rd_cr10030.prt.5");
    let result = decode(std::fs::read(path).expect("read NIST CTC-01 Creo part"));
    let fidelity =
        cadmpeg_ir::validate_neutral_with_source_fidelity(result.ir(), result.source_fidelity())
            .expect("validate the model and fidelity");
    assert!(fidelity.is_ok(), "{fidelity:#?}");
    assert!(result.ir().native.namespace_any("creo").is_some());
    nist_ctc_01_surface_frames_and_boundary_vertex_match_source(&result);
    nist_ctc_01_rounded_hexagon_has_oblique_cylinder_intersection(&result);
    nist_ctc_01_cylinder_intersections_have_surface_curves(&result);
    nist_ctc_01_cone_seams_follow_the_stored_generators(&result);
    nist_ctc_01_top_plane_keeps_its_boundary_and_holes(&result);
    nist_ctc_01_end_face_keeps_its_cut_boundaries(&result);
    nist_ctc_01_planar_face_keeps_both_bores(&result);
    nist_ctc_01_boundary_planes_keep_step_orientation(&result);
    nist_ctc_01_cut_caps_keep_disjoint_boundaries(&result);
    nist_ctc_01_disjoint_planar_regions_keep_their_bores(&result);
    nist_ctc_01_closed_solid_volume_accounts_for_native_blind_cut(&result);
    nist_ctc_01_extrusions_reach_their_cap_planes(result.ir());
    nist_sections::nist_ctc_01_nameless_sections_state_their_frames(result.ir());
    nist_datums::nist_ctc_01_default_coordinate_system_is_a_placed_datum(result.ir());
    nist_blends::nist_ctc_01_blends_name_the_edges_they_round(&result);
    pmi::nist_ctc_01_transfers_geometric_tolerance_types_and_magnitudes(result.ir());
    nist_ctc_01_definition_states_its_general_tolerance(result.ir());
}

/// The binary record: 0.1 for one decimal place to 1e-6 for six, and half a
/// degree from one decimal place on.
fn nist_ctc_01_definition_states_its_general_tolerance(ir: &cadmpeg_ir::CadIr) {
    use cadmpeg_ir::products::{AngularGeneral, LinearGeneral};

    let stated: Vec<_> = ir
        .model
        .product_definitions
        .iter()
        .filter_map(|definition| definition.general_tolerance.as_ref())
        .collect();
    let [general] = stated.as_slice() else {
        panic!("one definition states a general tolerance: {stated:?}");
    };
    let Some(LinearGeneral::ByDecimals(linear)) = &general.linear else {
        panic!("lengths follow the decimals: {general:?}");
    };
    let Some(AngularGeneral::ByDecimals(angular)) = &general.angular else {
        panic!("angles follow the decimals: {general:?}");
    };
    let linear_at = |decimals| 0.1_f64.powi(decimals);
    let angular_at = |_| 0.5_f64.to_radians();
    let rules: [(_, &dyn Fn(i32) -> f64); 2] = [(linear, &linear_at), (angular, &angular_at)];
    for (rule, deviation) in rules {
        assert_eq!(rule.keys().copied().collect::<Vec<_>>(), [1, 2, 3, 4, 5, 6]);
        for (decimals, stated) in rule {
            let expected = deviation(i32::from(*decimals));
            assert!((stated.upper.get() - expected).abs() <= 1e-12);
            assert!((stated.lower.get() + expected).abs() <= 1e-12);
        }
    }
}

fn closed_plane_brep() -> Vec<u8> {
    let mut payload = b"srf_array\0\xf8\x04".to_vec();
    for (surface, reversed, u, v, origin) in [
        (1, true, [0.0, 1.0, 0.0], [0.0, 0.0, 1.0], [0.0, 0.0, 0.0]),
        (2, false, [0.0, 0.0, 1.0], [1.0, 0.0, 0.0], [0.0, 0.0, 0.0]),
        (3, false, [1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 0.0]),
        (
            4,
            false,
            [-2.0, -1.0, 2.0],
            [2.0, -2.0, 1.0],
            [1.0, 0.0, 0.0],
        ),
    ] {
        push_generated_plane_row(&mut payload, surface, reversed, u, v, origin);
    }
    payload.extend_from_slice(b"crv_array\0\xf3\xf8\x06topol_ref_data\0");
    for (curve, faces, next) in [
        (10, [1, 2], [12, 13]),
        (11, [1, 3], [10, 15]),
        (12, [1, 4], [11, 14]),
        (13, [2, 3], [14, 11]),
        (14, [2, 4], [10, 15]),
        (15, [3, 4], [13, 12]),
    ] {
        push_generated_topology_row(&mut payload, curve, faces, next);
    }
    build_prt("integration", &[("VisibGeom", payload)])
}

#[test]
fn psb_pipeline_aligns_detection_inspection_layout_and_section_roles() {
    let bytes = build_prt(
        "integration",
        &[
            ("ND:0:VisibGeom:1", visibgeom_payload(7, 9)),
            ("AllFeatur", b"feature bytes".to_vec()),
            ("THMB_IMG_MAIN", jpeg_payload()),
        ],
    );
    assert_eq!(
        cadmpeg_test_support::detection::confidence(&CreoCodec, &bytes),
        Confidence::High
    );
    let summary = CreoCodec
        .inspect(&mut Cursor::new(bytes), &InspectOptions::default())
        .expect("Creo inspection");
    assert_eq!(summary.format(), "creo");
    assert_eq!(summary.container_kind, "psb");
    assert_eq!(summary.entries.len(), 3);
    assert!(summary.notes.iter().any(|note| note.contains("layout: ND")));
    assert!(summary
        .notes
        .iter()
        .any(|note| note.contains("srf_array=7")));
    assert!(summary
        .entries
        .iter()
        .any(|entry| entry.role == ContainerRole::Thumbnail));
}

#[test]
fn visible_geometry_pipeline_places_a_complete_analytic_prototype() {
    let mut payload = b"srf_array\0\xf8\x01".to_vec();
    payload.extend_from_slice(&[7, 0x24, 4, 0x01, 0, 0]);
    push_named_analytic_prototype(&mut payload, "cylinder", &[("radius", 1.0)]);
    payload.extend_from_slice(b"crv_array\0\xf3\xf8\0");

    let result = decode(build_prt("integration", &[("ND:0:VisibGeom:0", payload)]));
    assert!(result.report().geometry_transferred());
    assert!(result.ir().geometry.surfaces.iter().any(|surface| {
        matches!(surface.geometry, SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder_surface))
        if {
            let radius = cylinder_surface.radius().get();
            radius == 1.0
        })
    }));
    assert_valid(&result);
}

fn nist_ctc_01_surface_frames_and_boundary_vertex_match_source(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let face = geometry
        .faces
        .iter()
        .find(|face| face.id.as_str() == "creo:visibgeom:face#210")
        .expect("cylindrical source face 210");
    assert_eq!(face.surface.as_str(), "creo:visibgeom:surface#210");
    let boundary = geometry
        .loops
        .iter()
        .find(|lp| face.loops.contains(&lp.id))
        .expect("face 210 boundary");
    let coedges = boundary.coedges();
    assert_eq!(
        coedges
            .iter()
            .map(cadmpeg_ir::ids::CoedgeId::as_str)
            .collect::<Vec<_>>(),
        [
            "creo:visibgeom:coedge#211:0",
            "creo:visibgeom:coedge#159:1",
            "creo:visibgeom:coedge#213:1",
            "creo:visibgeom:coedge#107:1",
        ]
    );
    let mut directed_vertices = Vec::new();
    for coedge_id in coedges {
        let coedge = geometry
            .coedges
            .iter()
            .find(|coedge| &coedge.id == coedge_id)
            .expect("boundary coedge");
        let edge = geometry
            .edges
            .iter()
            .find(|edge| edge.id == coedge.edge)
            .expect("boundary edge");
        for vertex in [
            &edge.ends.as_ref().unwrap().start,
            &edge.ends.as_ref().unwrap().end,
        ] {
            assert!(geometry.vertices.iter().any(|item| &item.id == vertex));
        }
        directed_vertices.push(match coedge.sense {
            cadmpeg_ir::topology::Sense::Forward => (
                &edge.ends.as_ref().unwrap().start,
                &edge.ends.as_ref().unwrap().end,
            ),
            cadmpeg_ir::topology::Sense::Reversed => (
                &edge.ends.as_ref().unwrap().end,
                &edge.ends.as_ref().unwrap().start,
            ),
        });
    }
    for index in 0..directed_vertices.len() {
        assert_eq!(
            directed_vertices[index].1,
            directed_vertices[(index + 1) % directed_vertices.len()].0
        );
    }
    let surface = geometry
        .surfaces
        .iter()
        .find(|surface| surface.id == face.surface)
        .expect("face carrier");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) = &surface.geometry
    else {
        panic!("face 210 must use its cylindrical carrier");
    };
    let center: [f64; 3] = cylinder.origin().get().into();
    for (actual, expected) in center.into_iter().zip([-325.0, -175.0, 0.0]) {
        assert!((actual - expected).abs() < 1.0e-9);
    }
    assert!((cylinder.radius().get() - 17.5).abs() < 1.0e-9);
    let surface = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#1043")
        .expect("native cylinder 1043");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) = &surface.geometry
    else {
        panic!("surface 1043 must be a cylinder");
    };
    let origin: [f64; 3] = cylinder.origin().get().into();
    let axis: [f64; 3] = (*cylinder.frame().axis().as_raw()).into();
    let reference: [f64; 3] = (*cylinder.frame().reference().as_raw()).into();
    let radius = cylinder.radius().get();
    for (v, expected) in [
        (245.54, [-225.0, -125.0, -50.0]),
        (295.54, [-225.0, -125.0, 0.0]),
    ] {
        for coordinate in 0..3 {
            let actual = origin[coordinate] + radius * reference[coordinate] + v * axis[coordinate];
            assert!((actual - expected[coordinate]).abs() < 1.0e-9);
        }
    }
    let surface = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#2283")
        .expect("native tilted cylinder 2283");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) = &surface.geometry
    else {
        panic!("surface 2283 must be a cylinder");
    };
    let origin: [f64; 3] = cylinder.origin().get().into();
    let axis: [f64; 3] = (*cylinder.frame().axis().as_raw()).into();
    let axial_parameter = (55.0 - origin[0]) / axis[0];
    let y = origin[1] + axial_parameter * axis[1];
    assert!((y - (-31.754_291_724_387_9)).abs() < 1.0e-4);
    assert!((origin[2] - 5.0).abs() < 1.0e-9);
    assert!((cylinder.radius().get() - 5.0).abs() < 1.0e-9);
    let surface = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#2169")
        .expect("native cone 2169");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cone(cone)) = &surface.geometry else {
        panic!("surface 2169 must be a cone");
    };
    let origin: [f64; 3] = cone.origin().get().into();
    for (actual, expected) in origin
        .into_iter()
        .zip([-30.0, -73.991_393_809_724_5, -25.0])
    {
        assert!((actual - expected).abs() < 1.0e-9);
    }
    for (actual, expected) in <[f64; 3]>::from(*cone.frame().axis().as_raw())
        .into_iter()
        .zip([0.0, -1.0, 0.0])
    {
        assert!((actual - expected).abs() < 1.0e-12);
    }
    let surface = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#2256")
        .expect("native plane 2256");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) = &surface.geometry else {
        panic!("surface 2256 must be a plane");
    };
    let origin: [f64; 3] = plane.origin().get().into();
    let normal: [f64; 3] = (*plane.frame().axis().as_raw()).into();
    let expected_normal = [0.5, -3.0_f64.sqrt() / 2.0, 0.0];
    for (actual, expected) in normal.into_iter().zip(expected_normal) {
        assert!((actual - expected).abs() < 1.0e-9);
    }
    assert!((origin[1] + 100.0 / 3.0_f64.sqrt()).abs() < 1.0e-9);
    assert!(result
        .ir()
        .geometry
        .vertices
        .iter()
        .any(|vertex| vertex.id.as_str() == "creo:visibgeom:vertex#170"));
    let point = result
        .ir()
        .geometry
        .points
        .iter()
        .find(|point| point.id.as_str() == "creo:visibgeom:point#170")
        .expect("native vertex 170 point");
    let position: [f64; 3] = (*point.position()).into();
    for (actual, expected) in position
        .into_iter()
        .zip([50.0, -50.0 / 3.0_f64.sqrt(), 5.0])
    {
        assert!((actual - expected).abs() < 1.0e-9);
    }
    let surface = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#238")
        .expect("native plane 238");
    let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) = &surface.geometry else {
        panic!("surface 238 must be a plane");
    };
    let normal: [f64; 3] = (*plane.frame().axis().as_raw()).into();
    for (actual, expected) in normal.into_iter().zip([-3.0_f64.sqrt() / 2.0, -0.5, 0.0]) {
        assert!((actual - expected).abs() < 1.0e-9);
    }
}

#[test]
fn topology_pipeline_reconstructs_a_closed_plane_intersection_solid() {
    let result = decode(closed_plane_brep());
    assert_eq!(result.ir().geometry.points.len(), 4);
    assert_eq!(result.ir().geometry.vertices.len(), 4);
    assert_eq!(result.ir().geometry.edges.len(), 6);
    assert_eq!(result.ir().geometry.faces.len(), 4);
    assert_eq!(result.ir().geometry.coedges.len(), 12);
    assert_eq!(result.ir().geometry.pcurves.len(), 12);
    assert_eq!(result.ir().geometry.bodies.len(), 1);
    assert_eq!(
        result.ir().geometry.bodies[0].kind,
        cadmpeg_ir::topology::BodyKind::Solid
    );
    assert_valid(&result);
}

#[test]
fn rotation_plane_pipeline_shares_boundary_and_origin_admission() {
    for trailing_scalar in [false, true] {
        let mut payload = b"srf_array\0\xf8\x01".to_vec();
        payload.extend_from_slice(&[7, 0x22, 4, 1, 0, 0]);
        payload.extend_from_slice(&[0x0f; 10]);
        payload.push(0xe3);
        for (index, value) in [0.6_f64, 0.0, 0.8, 0.0, 0.0, 0.0, 0.8, 0.0, -0.6]
            .into_iter()
            .enumerate()
        {
            if value == 0.0 {
                payload.push(if index == 4 { 0x10 } else { 0x18 });
            } else {
                let bytes = value.to_be_bytes();
                payload.push(if value > 0.0 { 0x41 } else { 0x45 });
                payload.extend_from_slice(&bytes[1..if value > 0.0 { 8 } else { 7 }]);
            }
        }
        payload.extend_from_slice(&[0x2d, 0x10, 0, 0, 0, 0, 0, 0]);
        payload.extend_from_slice(&[0x8b, 0, 0, 0, 0, 0, 0]);
        payload.extend_from_slice(&[0x46, 0x20, 0, 0, 0, 0, 0, 0]);
        if trailing_scalar {
            payload.push(0x0f);
        }
        payload.push(0xe3);
        payload.extend_from_slice(b"crv_array\0\xf3\xf8\0");
        let result = decode(build_prt("integration", &[("VisibGeom", payload)]));
        let plane =
            result
                .ir()
                .geometry
                .surfaces
                .iter()
                .find_map(|surface| match &surface.geometry {
                    SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) => Some(plane),
                    _ => None,
                });
        if trailing_scalar {
            assert!(plane.is_none());
            assert!(result.report().losses.iter().any(|loss| {
                loss.code == crate::loss::CreoLossCode::PlaneLocalSystemUnresolved.kind()
            }));
            assert!(result.report().losses.iter().any(|loss| {
                loss.code == crate::loss::CreoLossCode::VisibGeomSurfaceUntransferred.kind()
            }));
        } else {
            assert_eq!(
                plane.expect("placed plane").origin().get(),
                cadmpeg_ir::math::Point3::new(4.0, 2.0, -8.0)
            );
        }
        assert_valid(&result);
    }
}

#[test]
fn plane_carrier_report_excludes_untransferred_rows() {
    let fixture = include_bytes!("../tests/golden/fixtures/axis_aligned_plane.prt");
    for compatible in [true, false] {
        let mut input = fixture.to_vec();
        if !compatible {
            let prefix = [0x0f, 0x0f, 0x0f, 0x0f, 0x43];
            let offset = input
                .windows(prefix.len())
                .position(|bytes| bytes == prefix)
                .expect("literal envelope prefix");
            input[offset + 12] = 0x43;
            input[offset + 13] = 0xf0;
            input[offset + 15] = 0x0f;
        }
        let result = decode(input);
        let transferred = result
            .ir()
            .geometry
            .surfaces
            .iter()
            .filter(|surface| {
                matches!(
                    surface.geometry.solved(),
                    Some(SolvedSurfaceGeometry::Plane(_))
                )
            })
            .count();
        assert_eq!(transferred, usize::from(compatible));
        let losses = &result.report().losses;
        assert_eq!(
            losses
                .iter()
                .any(|loss| loss.code == crate::loss::CreoLossCode::CarrierVisibGeomPlanes.kind()),
            compatible
        );
        assert_eq!(
            losses
                .iter()
                .any(|loss| loss.code == crate::loss::CreoLossCode::PlaneCarrierUnresolved.kind()),
            !compatible
        );
        assert_eq!(result.report().geometry_transferred(), compatible);
        assert_valid(&result);
    }
}

#[test]
fn datum_pipeline_merges_placed_geometry_with_ordered_feature_history() {
    let mut datum = b"srf_array\0\xf8\x01".to_vec();
    datum.extend([4, 0x22, 4, 1, 1, 0]);
    datum.extend([0x0f; 4]);
    for value in [2.0_f64, 0.0, 3.0, -2.0, 0.0, -3.0] {
        if value == 0.0 {
            datum.push(0x0f);
        } else {
            let mut bytes = value.to_be_bytes();
            bytes[0] = if value.is_sign_negative() { 0x2d } else { 0x46 };
            datum.extend(bytes);
        }
    }
    let result = decode(build_prt(
        "integration",
        &[
            ("ActDatums", datum),
            ("MdlStatus", b"Round id 3\0Datum Plane id 4\0".to_vec()),
        ],
    ));
    let datum_feature = design::feature(result.ir(), 4);
    assert!(design::datum_plane(datum_feature).is_some());
    assert!(result.ir().geometry.surfaces.iter().any(|surface| {
        matches!(
            surface.geometry,
            SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(_))
        )
    }));
    assert_valid(&result);
}

#[test]
fn featdefs_pipeline_projects_mixed_sketch_entities_and_native_constraints() {
    let mut payload =
        b"feat_defs_40\0segtab_ptr\0\xf8\x05\xf7\x01\xfb\xe2schema\xf2\xf7\x01\xe2".to_vec();
    payload.extend_from_slice(&[2, 0, 0, 0, 7, 8, 0xf6, 0, 0, 0xf6, 0xf6, 42, 0xe2, 0xe3]);
    payload.extend_from_slice(&[3, 0, 0, 0, 8, 9, 10, 1, 0, 11, 12, 43, 0xe2, 0xe3]);
    payload.extend_from_slice(&[2, 0, 0, 0, 9, 10, 0xf6, 0, 0, 0xf6, 0xf6, 0x80, 0xe3, 0xe2]);
    payload.extend_from_slice(&[0xe3, 0xe2, 0, 0xf6, 0xe2, 0xc0, 0x80]);
    payload.extend_from_slice(&[2, 0, 0, 0, 11, 12, 0xf6, 0, 0, 0xf6, 0xf6, 0, 0xe2]);
    payload.extend_from_slice(&[0xe3, 0xe2, 0, 0xf6, 0xe2]);
    payload.extend_from_slice(&[5, 1, 0, 0xe4, 13, 0xe4, 0xf6, 0, 2, 0xf6, 0xf6, 4, 0xe2]);
    payload.extend_from_slice(b"dimtab_ptr\0");

    let result = decode(build_prt("integration", &[("FeatDefs", payload)]));
    assert_eq!(result.ir().design.sketches.len(), 1);
    for id in ["42", "43", "227", "0", "4"] {
        let id = format!("creo:featdefs:sketch_entity#40:{id}");
        assert!(
            result
                .ir()
                .design
                .sketch_entities
                .iter()
                .any(|entity| entity.id.as_str() == id),
            "{id}"
        );
    }
    assert!(result
        .ir()
        .design
        .sketch_constraints
        .iter()
        .any(|constraint| matches!(constraint.relation, SketchRelation::Native { .. })));
    assert_valid(&result);
}

#[test]
fn featdefs_pipeline_retains_solver_relations_and_resolved_dimension_inputs() {
    let mut payload = b"feat_defs_40\0relat_ptr\0\xf4\x04\xf8\x04\xf7\x6a\xfb\xe2\
        \xe0\x01id\0\xe0\x01used\0\xe0\x01type\0\xf1\xf7\x6a\xe2\
        \x34\x00\x05\x01\xf6\xe4\x00\xe6\x0f\x10\x0f\xe4\x00\x00\x00\xe2\
        \x35\x01\x07\x29\x32\xf6\x00\xe6\x0f\x10\x0f\xe4\x01\x2a\x03\xe2"
        .to_vec();
    payload.extend_from_slice(
        b"skamp_ptr\0\xf3\xf8\x01\xf7\x6b\xfb\xe2\
          \xe0\x01id\0\x05\xe0\x01type\0\x02\xe0\x01flags\0\x03\
          \xe0\x01status\0\x04\xe0\x01items\0\xf8\x01\xf7\x6c\xfb\xe2\
          \xe0\x01ent_id\0\x2a\xe0\x01sense\0\x01\xf1\xf7\x6c\xe2\
          \xf3\xf7\x6b\xe2\
          triples_ptr\0\xf4\x04\xf8\x02\xf7\x6d\xfb\xe2\
          \xe0\x01rel_id\0\x07\xe0\x01eqn_id\0\x08\xe0\x01skamp_id\0\x05\
          \xf1\xf7\x6d\xe2\xf6\x09\x05\xe2",
    );
    let result = decode(build_prt("integration", &[("FeatDefs", payload)]));
    let sketches = &result.ir().native.namespace_any("creo").unwrap().arenas()["sketches"];
    assert_eq!(sketches.len(), 1);
    let fields = sketches[0].fields().unwrap();
    let headers = fields["table_headers"].as_array().unwrap();
    assert!(headers
        .iter()
        .any(|header| header["kind"] == "solver_incidences"));
    assert!(headers
        .iter()
        .any(|header| header["kind"] == "relation_triples"));
    assert_valid(&result);
}

#[test]
fn container_only_pipeline_preserves_geometry_thumbnail_and_design_sections() {
    let mut geometry = visibgeom_payload(1, 0);
    geometry.extend_from_slice(&[7, 0x22, 4, 0x01, 0, 0]);
    let bytes = build_prt(
        "integration",
        &[
            ("VisibGeom", geometry),
            ("FeatDefs", b"feat_defs_40\0".to_vec()),
            ("THMB_IMG_MAIN", jpeg_payload()),
        ],
    );
    let result = EditableDecodeResult::from(
        CreoCodec
            .decode(
                &mut Cursor::new(bytes),
                &DecodeOptions {
                    demand: cadmpeg_core::decode::DecodeDepth::Container.into(),
                    ..DecodeOptions::default()
                },
            )
            .expect("container-only Creo decode"),
    );
    assert!(result.report().container_only());
    assert!(!result.report().geometry_transferred());
    assert!(result.ir().geometry.surfaces.is_empty());
    assert!(result.ir().design.features.is_empty());
    assert_eq!(result.ir().native_unknowns("creo").unwrap().len(), 2);
    assert!(!result.source_fidelity().retained_records().is_empty());
    assert_valid(&result);
}

mod assembly;

mod carrier_rejection;

mod loss_codes;

mod recovery;

mod principal_units;

mod shell_chain;

mod sheet_metal;

mod sweep_steps;

mod mirror_steps;

fn nist_ctc_01_rounded_hexagon_has_oblique_cylinder_intersection(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    for (curve_id, faces) in [
        (2445, [2283, 2308]),
        (2446, [2308, 2303]),
        (2447, [2303, 2298]),
        (2448, [2298, 2293]),
        (2449, [2288, 2283]),
        (2450, [2293, 2288]),
    ] {
        let curve = geometry
            .curves
            .iter()
            .find(|curve| curve.id.as_str() == format!("creo:visibgeom:curve#{curve_id}"))
            .expect("rounded-hexagon edge");
        assert!(matches!(
            curve.geometry,
            cadmpeg_ir::geometry::CurveGeometry::Solved(
                cadmpeg_ir::geometry::SolvedCurveGeometry::Nurbs(_)
            )
        ));
        for face in faces {
            assert!(geometry
                .faces
                .iter()
                .any(|item| item.id.as_str() == format!("creo:visibgeom:face#{face}")));
            assert!(geometry
                .pcurves
                .iter()
                .any(|pcurve| pcurve.id.as_str()
                    == format!("creo:visibgeom:pcurve#{curve_id}:{face}")));
        }
    }
}

fn nist_ctc_01_cylinder_intersections_have_surface_curves(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    for (curve_id, face_id) in [
        (1797, 1053),
        (1800, 1058),
        (1803, 1043),
        (1806, 1048),
        (1796, 1257),
        (1796, 1277),
        (1799, 1262),
        (1799, 1282),
        (1802, 1267),
        (1802, 1287),
        (1805, 1272),
        (1805, 1292),
    ] {
        let curve = geometry
            .curves
            .iter()
            .find(|curve| curve.id.as_str() == format!("creo:visibgeom:curve#{curve_id}"))
            .expect("intersection curve");
        assert!(matches!(
            curve.geometry,
            cadmpeg_ir::geometry::CurveGeometry::Solved(
                cadmpeg_ir::geometry::SolvedCurveGeometry::Nurbs(_)
            )
        ));
        assert!(geometry
            .faces
            .iter()
            .any(|face| { face.id.as_str() == format!("creo:visibgeom:face#{face_id}") }));
        let pcurve = geometry
            .pcurves
            .iter()
            .find(|pcurve| {
                pcurve.id.as_str() == format!("creo:visibgeom:pcurve#{curve_id}:{face_id}")
            })
            .expect("intersection surface curve");
        assert!(matches!(
            pcurve.geometry,
            cadmpeg_ir::geometry::pcurve::PcurveGeometry::PolarNurbs { .. }
        ));
    }
}

fn nist_ctc_01_cone_seams_follow_the_stored_generators(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    for (curve_id, faces) in [(2146, [2151, 2169]), (2187, [2192, 2210])] {
        let curve = geometry
            .curves
            .iter()
            .find(|curve| curve.id.as_str() == format!("creo:visibgeom:curve#{curve_id}"))
            .expect("cone generator");
        assert!(matches!(
            curve.geometry,
            cadmpeg_ir::geometry::CurveGeometry::Solved(
                cadmpeg_ir::geometry::SolvedCurveGeometry::Line(_)
            )
        ));
        for face_id in faces {
            assert!(geometry
                .faces
                .iter()
                .any(|face| face.id.as_str() == format!("creo:visibgeom:face#{face_id}")));
            assert!(geometry.pcurves.iter().any(|pcurve| pcurve.id.as_str()
                == format!("creo:visibgeom:pcurve#{curve_id}:{face_id}")));
        }
    }
}

fn nist_ctc_01_top_plane_keeps_its_boundary_and_holes(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let surface = geometry
        .surfaces
        .iter()
        .find(|surface| surface.id.as_str() == "creo:visibgeom:surface#2298")
        .expect("rounded hexagon carrier");
    assert!(matches!(
        surface.geometry,
        SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(_))
    ));
    let face = geometry
        .faces
        .iter()
        .find(|face| face.id.as_str() == "creo:visibgeom:face#106")
        .expect("top plane");
    assert_eq!(face.loops.stated().count(), 12);
    let outer = geometry
        .loops
        .iter()
        .find(|lp| lp.id.as_str() == "creo:visibgeom:loop#106")
        .expect("top boundary");
    assert_eq!(outer.coedges().len(), 44);
    let point = geometry
        .points
        .iter()
        .find(|point| point.id.as_str() == "creo:visibgeom:point#172")
        .expect("hexagon vertex")
        .position()
        .get();
    assert!(point.x.abs() < 1.0e-9);
    assert!((point.y - 110.0 / 3.0_f64.sqrt()).abs() < 1.0e-9);
    assert!(point.z.abs() < 1.0e-9);
}

fn nist_ctc_01_end_face_keeps_its_cut_boundaries(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let face = geometry
        .faces
        .iter()
        .find(|face| face.id.as_str() == "creo:visibgeom:face#254")
        .expect("end plane");
    assert_eq!(face.loops.stated().count(), 3);
    for face_id in [3741, 3743, 3745, 3765] {
        assert!(geometry
            .faces
            .iter()
            .any(|face| face.id.as_str() == format!("creo:visibgeom:face#{face_id}")));
    }
}

fn nist_ctc_01_planar_face_keeps_both_bores(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let face = geometry
        .faces
        .iter()
        .find(|face| face.id.as_str() == "creo:visibgeom:face#240")
        .expect("planar face between the two bores");
    assert_eq!(face.surface.as_str(), "creo:visibgeom:surface#240");
    assert_eq!(face.loops.stated().count(), 3);
    let edges: std::collections::BTreeSet<_> = face
        .loops
        .stated()
        .flat_map(|loop_id| {
            let lp = geometry
                .loops
                .iter()
                .find(|lp| &lp.id == loop_id)
                .expect("loop");
            lp.coedges().iter().map(|coedge_id| {
                &geometry
                    .coedges
                    .iter()
                    .find(|coedge| &coedge.id == coedge_id)
                    .expect("coedge")
                    .edge
            })
        })
        .collect();
    for edge in [122, 651, 2177, 2178, 2218, 2219] {
        assert!(edges
            .iter()
            .any(|id| id.as_str() == format!("creo:visibgeom:edge#{edge}")));
    }
    for (curve_id, x) in [(2177, -30.0), (2218, 30.0)] {
        let curve = geometry
            .curves
            .iter()
            .find(|curve| curve.id.as_str() == format!("creo:visibgeom:curve#{curve_id}"))
            .expect("bore boundary curve");
        let cadmpeg_ir::geometry::CurveGeometry::Solved(
            cadmpeg_ir::geometry::SolvedCurveGeometry::Circle(circle),
        ) = &curve.geometry
        else {
            panic!("bore boundary must be circular");
        };
        let center: [f64; 3] = circle.center().get().into();
        for (actual, expected) in center.into_iter().zip([x, -125.0, -25.0]) {
            assert!((actual - expected).abs() < 1.0e-9);
        }
        assert!((circle.radius().get() - 10.0).abs() < 1.0e-9);
    }
}

fn nist_ctc_01_boundary_planes_keep_step_orientation(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    for id in [228, 252] {
        let face = geometry
            .faces
            .iter()
            .find(|face| face.id.as_str() == format!("creo:visibgeom:face#{id}"))
            .expect("boundary face");
        let surface = geometry
            .surfaces
            .iter()
            .find(|surface| surface.id == face.surface)
            .expect("face surface");
        let cadmpeg_ir::geometry::SurfaceGeometry::Solved(
            cadmpeg_ir::geometry::SolvedSurfaceGeometry::Plane(plane),
        ) = &surface.geometry
        else {
            panic!("boundary plane");
        };
        let normal = *plane.frame().axis().as_raw();
        let oriented = match face.sense {
            cadmpeg_ir::topology::Sense::Forward => normal,
            cadmpeg_ir::topology::Sense::Reversed => normal.scale(-1.0),
        };
        assert!((oriented.x).abs() < 1.0e-12);
        assert!((oriented.y + 1.0).abs() < 1.0e-12);
        assert!((oriented.z).abs() < 1.0e-12);
    }
}

fn nist_ctc_01_cut_caps_keep_disjoint_boundaries(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let faces: Vec<_> = geometry
        .faces
        .iter()
        .filter(|face| face.surface.as_str() == "creo:visibgeom:surface#3682")
        .collect();
    assert_eq!(faces.len(), 2);
    for (outer, edge_count) in [(3683, 12), (3695, 20)] {
        let lp = geometry
            .loops
            .iter()
            .find(|lp| {
                faces
                    .iter()
                    .any(|face| face.loops.stated().any(|id| id == &lp.id))
                    && lp.coedges().iter().any(|id| {
                        geometry.coedges.iter().any(|coedge| {
                            &coedge.id == id
                                && coedge.edge.as_str() == format!("creo:visibgeom:edge#{outer}")
                        })
                    })
            })
            .expect("cut cap loop");
        assert_eq!(lp.coedges().len(), edge_count);
    }
}

fn nist_ctc_01_disjoint_planar_regions_keep_their_bores(result: &EditableDecodeResult) {
    let geometry = &result.ir().geometry;
    let faces: Vec<_> = geometry
        .faces
        .iter()
        .filter(|face| face.surface.as_str() == "creo:visibgeom:surface#158")
        .collect();
    assert_eq!(faces.len(), 4);
    for (outer, hole) in [(182, 163), (998, 159), (1006, 165), (1014, 161)] {
        let matching: Vec<_> = faces
            .iter()
            .filter(|face| {
                let edge_ids: std::collections::BTreeSet<_> = face
                    .loops
                    .stated()
                    .flat_map(|loop_id| {
                        let lp = geometry
                            .loops
                            .iter()
                            .find(|lp| &lp.id == loop_id)
                            .expect("face loop");
                        lp.coedges().iter().map(|coedge_id| {
                            &geometry
                                .coedges
                                .iter()
                                .find(|coedge| &coedge.id == coedge_id)
                                .expect("loop coedge")
                                .edge
                        })
                    })
                    .collect();
                edge_ids
                    .iter()
                    .any(|edge| edge.as_str() == format!("creo:visibgeom:edge#{outer}"))
                    && edge_ids
                        .iter()
                        .any(|edge| edge.as_str() == format!("creo:visibgeom:edge#{hole}"))
            })
            .collect();
        assert_eq!(matching.len(), 1);
        assert_eq!(matching[0].loops.stated().count(), 2);
    }
}

/// The blind depth of an extrude that starts on its sketch plane.
fn blind_depth_mm(ir: &cadmpeg_ir::CadIr, feature_id: u32) -> f64 {
    let extrude = design::extrude(design::feature(ir, feature_id));
    let Some(Span::Between { start, end }) = &extrude.span else {
        panic!("feature {feature_id} is blind: {:#?}", extrude.span);
    };
    assert_eq!(**start, Limit::AtOrigin);
    let Limit::Amount(Dimension::Literal(length)) = &**end else {
        panic!("feature {feature_id} states a depth: {end:#?}");
    };
    length.get()
}

/// Extrude 103 is 100 mm deep, from `z = 0` to `z = -100`, although the sides
/// of its profile arcs are 50 mm long. Cut 618 runs from the lower face to
/// `z = -50`, and boss 2233 stands from `z = 0` to `z = 50`.
fn nist_ctc_01_extrusions_reach_their_cap_planes(ir: &cadmpeg_ir::CadIr) {
    const EPS_DEPTH: f64 = 1.0e-9;
    for (feature_id, depth) in [(103, 100.0), (618, 50.0), (2233, 50.0)] {
        let stated = blind_depth_mm(ir, feature_id);
        assert!(
            (stated - depth).abs() <= EPS_DEPTH,
            "feature {feature_id}: {stated}"
        );
    }
}

/// The native model has a 2 mm blind cut that its STEP twin lacks. The cut
/// removes its bottom faces' area times its depth from the STEP volume.
fn nist_ctc_01_closed_solid_volume_accounts_for_native_blind_cut(result: &EditableDecodeResult) {
    const UNOWNED_SOURCE_FACES: [u32; 4] = [336, 409, 476, 543];
    const STEP_TWIN_VOLUME_MM3: f64 = 14_644_820.506;
    const CUT_BOTTOM_SURFACE: &str = "creo:visibgeom:surface#3682";
    const NATIVE_CUT_DEPTH_MM: f64 = 2.0;
    const FEATURE_LENGTH_TOLERANCE_MM: f64 = 1.0e-12;

    assert!(result.report().geometry_transferred());

    let ir = result.ir();
    let [body] = ir.geometry.bodies.as_slice() else {
        panic!("one native body");
    };
    assert!(matches!(&body.kind, BodyKind::Solid));

    let native = ir
        .native
        .namespace_any("creo")
        .expect("native Creo records");
    let surface_rows = native.arenas().get("surface_rows").expect("surface rows");
    let surface_parameters = native
        .arenas()
        .get("surface_parameters")
        .expect("surface parameters");
    let unowned_surface_losses = result
        .report()
        .losses
        .iter()
        .filter(|loss| {
            loss.code == crate::loss::CreoLossCode::TopologyExplicitUnownedSurface.kind()
        })
        .collect::<Vec<_>>();
    assert_eq!(unowned_surface_losses.len(), UNOWNED_SOURCE_FACES.len());
    for face_id in UNOWNED_SOURCE_FACES {
        let face_identity = format!("creo:visibgeom:face#{face_id}");
        for region in ir.geometry.stated_body_regions(&body.id) {
            for shell_id in &region.stated_shells().cloned().collect::<Vec<_>>() {
                assert!(ir
                    .geometry
                    .stated_shell_faces(shell_id)
                    .all(|shell_face| shell_face.id.as_str() != face_identity));
            }
        }

        let surface_row_identity = format!("creo:visibgeom:surface_row#{face_id}");
        assert!(surface_rows
            .iter()
            .any(|record| record.id() == surface_row_identity));
        let surface_parameter_identity = format!("creo:visibgeom:surface_parameter#{face_id}");
        assert!(surface_parameters
            .iter()
            .any(|record| record.id() == surface_parameter_identity));

        let face_loss_fragment = format!("source face {face_id}");
        assert_eq!(
            unowned_surface_losses
                .iter()
                .filter(|loss| loss.message.contains(&face_loss_fragment))
                .count(),
            1
        );
    }

    let cut = design::extrude(design::feature(ir, 3646));
    assert!(matches!(
        cut.output.boolean,
        Some(Boolean::Apply {
            op: BooleanOp::Cut,
            ..
        })
    ));
    assert!(matches!(
        &cut.profile.picks,
        Picks::Named(picks)
            if matches!(
                &picks.as_slice()[0].target,
                PickTarget::Sketch(sketch) if sketch.as_str() == "creo:model:sketch#3646"
            )
    ));
    // The sketch lies on the end face x = 400 with its normal outward; the
    // floor of the cut is at x = 398.
    assert_eq!(
        cut.direction,
        Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(true)),
        })
    );
    let Some(Span::Between { start, end }) = &cut.span else {
        panic!("feature 3646 has a blind termination: {:#?}", cut.span);
    };
    assert_eq!(**start, Limit::AtOrigin);
    let Limit::Amount(Dimension::Literal(length)) = &**end else {
        panic!("feature 3646 has a blind termination: {end:#?}");
    };
    let cut_depth_mm = length.get();
    assert!((cut_depth_mm - NATIVE_CUT_DEPTH_MM).abs() <= FEATURE_LENGTH_TOLERANCE_MM);

    let arena = DecodeArena::new();
    let policy = DecodePolicy::service();
    let ctx = DecodeContext::for_loaded_input(&arena, &policy, 0).expect("measure context");
    let report = Measurer::new(
        MeasureInput {
            ir,
            fidelity: None,
            geometry_transferred: result.report().geometry_transferred(),
        },
        MeasureOptions::default(),
    )
    .measure(&ctx, &Selection::default())
    .expect("measure CTC-01 body");

    let [measured_body] = report.bodies().as_slice() else {
        panic!("one measured body");
    };
    assert!(matches!(measured_body.kind(), BodyKind::Solid));
    assert!(!measured_body.shells().is_empty());
    assert!(measured_body.shells().iter().all(|shell| *shell.closed()));
    let measured_volume = measured_body
        .volume()
        .as_ref()
        .and_then(cadmpeg_measure::value::Quantity::measured)
        .expect("closed native body has a measured volume");

    let bottom_faces = ir
        .geometry
        .faces
        .iter()
        .filter(|face| face.surface.as_str() == CUT_BOTTOM_SURFACE)
        .map(|face| face.id.clone())
        .collect::<Vec<_>>();
    assert_eq!(bottom_faces.len(), 2);
    let face_report = Measurer::new(
        MeasureInput {
            ir,
            fidelity: None,
            geometry_transferred: result.report().geometry_transferred(),
        },
        MeasureOptions::default(),
    )
    .measure(
        &ctx,
        &Selection {
            faces: bottom_faces,
            ..Selection::default()
        },
    )
    .expect("measure CTC-01 cut bottoms");
    ctx.finish_session()
        .expect("measurement session stays unrefused");
    let (bottom_area_mm2, bottom_area_error_mm2) =
        face_report
            .faces()
            .iter()
            .fold((0.0, 0.0), |(value, error), face| {
                let area = face
                    .measures()
                    .area()
                    .measured()
                    .expect("measured cut bottom");
                (
                    value + area.value().value.get(),
                    error + area.numeric_error().get() + area.model_uncertainty().get(),
                )
            });
    let cut_volume_mm3 = cut_depth_mm * bottom_area_mm2;
    let expected_volume_mm3 = STEP_TWIN_VOLUME_MM3 - cut_volume_mm3;
    let measurement_error_mm3 = measured_volume.numeric_error().get()
        + measured_volume.model_uncertainty().get()
        + cut_depth_mm * bottom_area_error_mm2;
    assert!(measurement_error_mm3 < cut_volume_mm3);
    assert!(
        (measured_volume.value().value.get() - expected_volume_mm3).abs() <= measurement_error_mm3,
        "measured volume agrees with STEP volume less the native cut within measurement error"
    );
}
