// SPDX-License-Identifier: Apache-2.0
//! Per-face unavailability counts on body rows, public per-face work limits,
//! and body-level early-stop behavior.

use std::f64::consts::TAU;

use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_ir::geometry::surface_payloads::ExtrusionSurfaceConstruction;
use cadmpeg_ir::geometry::{ProceduralSurface, SolvedCurveGeometry, SurfaceGeometry};
use cadmpeg_ir::ids::{FaceId, ProceduralSurfaceId, SurfaceId, VertexId};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::check::Check;
use cadmpeg_ir::scalar::FiniteVector3;
use cadmpeg_ir::topology::{BodyKind, Sense};
use cadmpeg_ir::CadIr;

use super::parallel;
use crate::reason::{Category, UnavailableReason};
use crate::report::{BodyMeasures, MeasureReport, UnavailableFaceCount};
use crate::select::Selection;
use crate::test_support::builders::{add_curve, measure, service_context, Builder, Frame};
use crate::value::Quantity;
use crate::{findings, MeasureInput, MeasureOptions, Measurer, MAX_FACE_MEASURE_WORK};

fn only_body(report: &MeasureReport) -> &BodyMeasures {
    let [body] = report.bodies().as_slice() else {
        panic!("expected one body row");
    };
    body
}

fn measure_with(ir: &CadIr, selection: &Selection, options: MeasureOptions) -> MeasureReport {
    let ctx = service_context();
    let input = MeasureInput {
        ir,
        fidelity: None,
        geometry_transferred: true,
    };
    let report = Measurer::new(input, options)
        .measure(&ctx, selection)
        .expect("measurement completes");
    ctx.finish_session().expect("session stays unrefused");
    report
}

fn all_faces() -> Selection {
    Selection {
        all_faces: true,
        ..Selection::default()
    }
}

/// Build a topologically closed `sides`-sided prism whose `sides` lateral faces
/// are classified-ring bilinear NURBS patches and whose two end caps are planes.
fn closed_nurbs_prism(sides: u32) -> (CadIr, Vec<FaceId>) {
    let count = usize::try_from(sides).expect("sides fits usize");
    let radius = 10.0;
    let height = 20.0;
    let mut builder = Builder::new();
    let mut bottom_verts: Vec<VertexId> = Vec::with_capacity(count);
    let mut top_verts: Vec<VertexId> = Vec::with_capacity(count);
    for idx in 0..sides {
        let angle = TAU * f64::from(idx) / f64::from(sides);
        let x = radius * angle.cos();
        let y = radius * angle.sin();
        bottom_verts.push(builder.vertex([x, y, 0.0]));
        top_verts.push(builder.vertex([x, y, height]));
    }
    let mut bottom_edges = Vec::with_capacity(count);
    let mut top_edges = Vec::with_capacity(count);
    let mut vertical_edges = Vec::with_capacity(count);
    for idx in 0..count {
        let next = (idx + 1) % count;
        bottom_edges.push(builder.line(&bottom_verts[idx], &bottom_verts[next]));
        top_edges.push(builder.line(&top_verts[idx], &top_verts[next]));
        vertical_edges.push(builder.line(&bottom_verts[idx], &top_verts[idx]));
    }
    let mut side_faces = Vec::with_capacity(count);
    for idx in 0..sides {
        let next_u32 = (idx + 1) % sides;
        let idx_us = usize::try_from(idx).expect("idx fits usize");
        let next_us = usize::try_from(next_u32).expect("next fits usize");
        let a0 = TAU * f64::from(idx) / f64::from(sides);
        let a1 = TAU * f64::from(next_u32) / f64::from(sides);
        let p00 = [radius * a0.cos(), radius * a0.sin(), 0.0];
        let p10 = [radius * a1.cos(), radius * a1.sin(), 0.0];
        let p01 = [p00[0], p00[1], height];
        let p11 = [p10[0], p10[1], height];
        let surface = builder.nurbs(
            (1, vec![0.0, 0.0, 1.0, 1.0]),
            (1, vec![0.0, 0.0, 1.0, 1.0]),
            &[vec![(p00, 1.0), (p01, 1.0)], vec![(p10, 1.0), (p11, 1.0)]],
        );
        let ring = vec![
            (bottom_edges[idx_us].clone(), Sense::Forward),
            (vertical_edges[next_us].clone(), Sense::Forward),
            (top_edges[idx_us].clone(), Sense::Reversed),
            (vertical_edges[idx_us].clone(), Sense::Reversed),
        ];
        side_faces.push(builder.face(&surface, Sense::Forward, &[ring], true));
    }
    let bottom_plane = builder.plane([0.0, 0.0, 0.0], [0.0, 0.0, -1.0], [1.0, 0.0, 0.0]);
    let bottom_ring: Vec<_> = (0..count)
        .rev()
        .map(|idx| (bottom_edges[idx].clone(), Sense::Reversed))
        .collect();
    builder.face(&bottom_plane, Sense::Forward, &[bottom_ring], true);

    let top_plane = builder.plane([0.0, 0.0, height], [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]);
    let top_ring: Vec<_> = (0..count)
        .map(|idx| (top_edges[idx].clone(), Sense::Forward))
        .collect();
    builder.face(&top_plane, Sense::Forward, &[top_ring], true);

    (builder.finish(BodyKind::Solid), side_faces)
}

fn replace_surface_with_unevaluated_procedural(ir: &mut CadIr, face: &FaceId, tag: &str) {
    let surface_id = ir
        .geometry
        .faces
        .iter()
        .find(|candidate| candidate.id == *face)
        .expect("face")
        .surface
        .clone();
    let directrix = add_curve(ir, tag, SolvedCurveGeometry::Unknown { record: None });
    let construction =
        ProceduralSurfaceId::mint(format!("test:model:surface-construction#{tag}")).unwrap();
    ir.geometry.procedural_surfaces.push(ProceduralSurface::new(
        construction.clone(),
        ProceduralSurfaceDefinition::Extrusion(ExtrusionSurfaceConstruction::legacy(
            directrix,
            None,
            FiniteVector3::new(Vector3::new(0.0, 0.0, 1.0)).unwrap(),
            None,
            None,
        )),
        None,
    ));
    ir.geometry
        .surfaces
        .iter_mut()
        .find(|surface| surface.id == surface_id)
        .expect("surface")
        .geometry = SurfaceGeometry::Procedural {
        construction,
        cache: None,
    };
    ir.finalize();
}

#[test]
fn healthy_body_omits_unavailable_faces_from_json() {
    let (ir, _) = closed_nurbs_prism(16);
    let report = measure(&ir, &Selection::default());
    let body = only_body(&report);
    assert!(body.area().as_ref().and_then(Quantity::measured).is_some());
    assert!(body
        .volume()
        .as_ref()
        .and_then(Quantity::measured)
        .is_some());
    assert!(body.bbox().measured().is_some());
    assert!(body.unavailable_faces().is_empty());

    let serialized = json::to_value(body).expect("body json");
    let object = serialized.as_object().expect("body object");
    assert!(!object.contains_key("unavailable_faces"));
}

#[test]
fn body_only_stops_early_on_non_work_exhausted_failure_and_reports_face_reason() {
    let (mut ir, side_faces) = closed_nurbs_prism(16);
    replace_surface_with_unevaluated_procedural(&mut ir, &side_faces[1], "uneval-side-1");

    let body_report = measure(&ir, &Selection::default());
    let faces_report = measure(&ir, &all_faces());
    assert!(
        body_report.document().work().used() < faces_report.document().work().used(),
        "body-only pass should stop early after non-work-exhausted face failure: {} < {}",
        body_report.document().work().used(),
        faces_report.document().work().used()
    );

    let body = only_body(&body_report);
    assert_eq!(
        body.area()
            .as_ref()
            .and_then(Quantity::unavailable)
            .map(|u| (u.reason(), u.category())),
        Some((
            UnavailableReason::AggregateMemberUnavailable,
            Category::Unsupported
        ))
    );
    assert_eq!(
        body.volume()
            .as_ref()
            .and_then(Quantity::unavailable)
            .map(|u| (u.reason(), u.category())),
        Some((
            UnavailableReason::AggregateMemberUnavailable,
            Category::Unsupported
        ))
    );
    assert_eq!(
        body.bbox()
            .unavailable()
            .map(|u| (u.reason(), u.category())),
        Some((
            UnavailableReason::AggregateMemberUnavailable,
            Category::Unsupported
        ))
    );
    assert_eq!(
        body.unavailable_faces(),
        &[UnavailableFaceCount {
            reason: UnavailableReason::CarrierProceduralUnevaluated,
            category: Category::Unsupported,
            faces: 1,
        }]
    );
    assert_eq!(body.surface_kinds().values().sum::<usize>(), 18);

    let serialized = json::to_value(body).expect("body json");
    assert_eq!(
        serialized["unavailable_faces"],
        cadmpeg_core::json!([{
            "reason": "carrier.procedural-unevaluated",
            "category": "unsupported",
            "faces": 1
        }])
    );
}

#[test]
fn open_body_stops_early_on_region_domain_unsupported_and_reports_reason() {
    let mut builder = Builder::new();
    let patch0 = super::nurbs::square_patch(&mut builder);
    let ring0 = super::nurbs::square_ring(&mut builder, super::nurbs::INNER);
    builder.face(&patch0, Sense::Forward, &[ring0], true);

    // Unselected spindle torus yields `region.domain-unsupported`.
    let major = 1.0_f64;
    let minor = 5.0_f64;
    let lower = parallel(
        &mut builder,
        -1.0,
        major + minor.mul_add(minor, -1.0).sqrt(),
    );
    let upper = parallel(&mut builder, 1.0, major + minor.mul_add(minor, -1.0).sqrt());
    let spindle = builder.torus(Frame::z_up([0.0; 3]), major, minor);
    builder.face(
        &spindle,
        Sense::Forward,
        &[
            vec![(lower, Sense::Forward)],
            vec![(upper, Sense::Reversed)],
        ],
        false,
    );

    for _ in 0..5 {
        let patch = super::nurbs::square_patch(&mut builder);
        let ring = super::nurbs::square_ring(&mut builder, super::nurbs::INNER);
        builder.face(&patch, Sense::Forward, &[ring], true);
    }
    let ir = builder.finish(BodyKind::Sheet);

    let body_report = measure(&ir, &Selection::default());
    let faces_report = measure(&ir, &all_faces());
    assert!(
        body_report.document().work().used() < faces_report.document().work().used(),
        "open body-only pass should stop early on region.domain-unsupported: {} < {}",
        body_report.document().work().used(),
        faces_report.document().work().used()
    );

    let body = only_body(&body_report);
    assert_eq!(
        body.unavailable_faces(),
        &[UnavailableFaceCount {
            reason: UnavailableReason::RegionDomainUnsupported,
            category: Category::Unsupported,
            faces: 1,
        }]
    );
    assert_eq!(body.surface_kinds().values().sum::<usize>(), 7);
}

#[test]
fn tight_face_work_limit_reports_work_exhausted_and_continues_past_budget_stops() {
    let (ir, side_faces) = closed_nurbs_prism(16);
    let options = MeasureOptions::default().with_face_work_limit(10);
    let report = measure_with(&ir, &Selection::default(), options.clone());
    assert!(!report.document().work().exhausted());

    let body = only_body(&report);
    assert_eq!(
        body.area()
            .as_ref()
            .and_then(Quantity::unavailable)
            .map(|u| (u.reason(), u.category())),
        Some((
            UnavailableReason::AggregateMemberUnavailable,
            Category::Budget
        ))
    );
    assert_eq!(
        body.unavailable_faces(),
        &[UnavailableFaceCount {
            reason: UnavailableReason::EvaluationWorkExhausted,
            category: Category::Budget,
            faces: 18,
        }]
    );

    // When a non-work-exhausted failure appears after earlier work-exhausted
    // faces, body-only measurement continues past the budget stops, cuts at the
    // non-budget failure, and reports both reasons.
    let mut mixed = ir;
    replace_surface_with_unevaluated_procedural(&mut mixed, &side_faces[3], "uneval-side-3");
    let mixed_body_report = measure_with(&mixed, &Selection::default(), options.clone());
    let mixed_faces_report = measure_with(&mixed, &all_faces(), options);
    assert!(
        mixed_body_report.document().work().used() < mixed_faces_report.document().work().used(),
        "body-only pass should stop at face 3 instead of exhausting all remaining faces: {} < {}",
        mixed_body_report.document().work().used(),
        mixed_faces_report.document().work().used()
    );
    let mixed_body = only_body(&mixed_body_report);
    assert_eq!(
        mixed_body.unavailable_faces(),
        &[
            UnavailableFaceCount {
                reason: UnavailableReason::CarrierProceduralUnevaluated,
                category: Category::Unsupported,
                faces: 1,
            },
            UnavailableFaceCount {
                reason: UnavailableReason::EvaluationWorkExhausted,
                category: Category::Budget,
                faces: 3,
            },
        ]
    );
}

#[test]
fn face_work_limit_clamps_ceiling_handles_zero_and_threads_into_findings() {
    assert_eq!(MAX_FACE_MEASURE_WORK, 1 << 26);
    assert_eq!(
        MeasureOptions::default().effective_face_work_limit(),
        MAX_FACE_MEASURE_WORK
    );
    assert_eq!(
        MeasureOptions::default()
            .with_face_work_limit(usize::MAX)
            .effective_face_work_limit(),
        MAX_FACE_MEASURE_WORK
    );
    let direct = MeasureOptions {
        face_work_limit: Some(usize::MAX),
        ..MeasureOptions::default()
    };
    assert_eq!(direct.effective_face_work_limit(), MAX_FACE_MEASURE_WORK);

    let (ir, _) = closed_nurbs_prism(4);
    let zero_options = MeasureOptions::default().with_face_work_limit(0);
    assert_eq!(zero_options.effective_face_work_limit(), 0);

    let report = measure_with(&ir, &Selection::default(), zero_options.clone());
    assert!(!report.document().work().exhausted());
    let body = only_body(&report);
    assert_eq!(
        body.unavailable_faces(),
        &[UnavailableFaceCount {
            reason: UnavailableReason::EvaluationWorkExhausted,
            category: Category::Budget,
            faces: 6,
        }]
    );

    let ctx = service_context();
    let found = findings(&ctx, &ir, zero_options).expect("findings complete");
    ctx.finish_session().expect("session");
    assert!(
        found
            .iter()
            .any(|finding| finding.check == Check::MeasurementIncomplete),
        "zero face_work_limit should trigger Check::MeasurementIncomplete in findings"
    );
}

#[test]
fn flux_only_face_unavailability_is_recorded_on_body_row() {
    let (ir, _) = closed_nurbs_prism(4);
    let full = measure(&ir, &Selection::default());
    let full_work = full.document().work().used();

    // Binary search for a per-face limit where area and bbox succeed on every
    // face, while flux integration exhausts the slice on the 4 NURBS faces.
    let mut low = 1_usize;
    let mut high = full_work;
    let mut flux_only_report = None;
    while low <= high {
        let mid = low + (high - low) / 2;
        let report = measure_with(
            &ir,
            &Selection::default(),
            MeasureOptions::default().with_face_work_limit(mid),
        );
        let body = only_body(&report);
        let area_ok = body.area().as_ref().and_then(Quantity::measured).is_some();
        let bbox_ok = body.bbox().measured().is_some();
        let vol_ok = body
            .volume()
            .as_ref()
            .and_then(Quantity::measured)
            .is_some();
        if area_ok && bbox_ok && !vol_ok {
            flux_only_report = Some(report);
            break;
        }
        if !area_ok || !bbox_ok {
            low = mid + 1;
        } else {
            high = mid - 1;
        }
    }

    let report = flux_only_report.expect("found a face_work_limit where only flux exhausts");
    let body = only_body(&report);
    assert!(body.area().as_ref().and_then(Quantity::measured).is_some());
    assert!(body.bbox().measured().is_some());
    assert_eq!(
        body.volume()
            .as_ref()
            .and_then(Quantity::unavailable)
            .map(|u| (u.reason(), u.category())),
        Some((
            UnavailableReason::AggregateMemberUnavailable,
            Category::Budget
        ))
    );
    let [entry] = body.unavailable_faces().as_slice() else {
        panic!(
            "expected a single work-exhausted entry, got {:?}",
            body.unavailable_faces()
        );
    };
    assert_eq!(*entry.reason(), UnavailableReason::EvaluationWorkExhausted);
    assert_eq!(*entry.category(), Category::Budget);
    assert!((1..=4).contains(entry.faces()));
}

#[test]
fn multiple_unavailability_reasons_are_sorted_and_deduplicated_per_face() {
    let mut cube = cadmpeg_ir::examples::unit_cube().expect("unit cube");
    let mut ids: Vec<FaceId> = cube
        .geometry
        .faces
        .iter()
        .map(|face| face.id.clone())
        .collect();
    ids.sort();
    for unresolved in [&ids[0], &ids[2]] {
        cube.geometry
            .faces
            .iter_mut()
            .find(|face| face.id == *unresolved)
            .expect("face")
            .surface = SurfaceId::mint("test:model:surface#missing").expect("identity");
    }
    replace_surface_with_unevaluated_procedural(&mut cube, &ids[1], "cube-uneval-1");

    let report = measure(&cube, &Selection::default());
    let body = only_body(&report);
    assert_eq!(
        body.unavailable_faces(),
        &[
            UnavailableFaceCount {
                reason: UnavailableReason::CarrierUnresolved,
                category: Category::Input,
                faces: 2,
            },
            UnavailableFaceCount {
                reason: UnavailableReason::CarrierProceduralUnevaluated,
                category: Category::Unsupported,
                faces: 1,
            },
        ]
    );
}
