// SPDX-License-Identifier: Apache-2.0
use super::*;
use cadmpeg_ir::geometry::analytic::{CylinderSurface, PlaneSurface};
use cadmpeg_ir::geometry::{Surface, SurfaceGeometry};
use cadmpeg_ir::ids::{FaceId, RegionId, ShellId, SurfaceId};
use cadmpeg_ir::topology::{Body, BodyKind, Face, FaceLoops, Region, Sense, Shell};

fn cylinder(radius: f64) -> CylinderSurface {
    CylinderSurface::try_new(
        Point3::new(0.0, 0.0, 12.0),
        Vector3::new(0.0, 0.0, -1.0),
        Vector3::new(1.0, 0.0, 0.0),
        radius,
    )
    .unwrap()
}

fn state(count: usize) -> (Topology, BodyId) {
    let body = BodyId::mint("f3d:test:body#1").unwrap();
    let region = RegionId::mint("f3d:test:region#1").unwrap();
    let shell = ShellId::mint("f3d:test:shell#1").unwrap();
    let surface = SurfaceId::mint("f3d:test:surface#1").unwrap();
    let mut state = Topology::default();
    state.bodies.push(Body {
        id: body.clone(),
        kind: BodyKind::Solid,
        transform: None,
        name: None,
        color: None,
        visible: None,
        unstated: None,
    });
    state.regions.push(Region::new(
        region.clone(),
        body.clone(),
        vec![shell.clone()],
    ));
    state
        .shells
        .push(Shell::with_members(shell.clone(), region, vec![], vec![]));
    state.surfaces.push(Surface {
        id: surface.clone(),
        source_object: None,
        geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder(4.0))),
    });
    for i in 0..count {
        state.faces.push(Face {
            id: FaceId::mint(format!("f3d:test:face#{i}")).unwrap(),
            shell: shell.clone(),
            surface: surface.clone(),
            sense: Sense::Forward,
            loops: FaceLoops::unspecified(vec![]),
            name: None,
            color: None,
            tolerance: None,
        });
    }
    (state, body)
}

fn pick() -> Picked {
    let witness = CylinderSurface::try_new(
        Point3::new(0.0, 0.0, 0.0),
        Vector3::new(0.0, 0.0, 1.0),
        Vector3::new(1.0, 0.0, 0.0),
        4.0000001,
    )
    .unwrap();
    Picked {
        witness: Some(cadmpeg_ir::design::selection::Witness {
            surface: Some(InlineSurface::Cylinder(witness)),
            ..Default::default()
        }),
        ..super::super::selections::picked(PickTarget::Native { within: None })
    }
}

#[test]
fn one_face_of_the_input_body_resolves_without_changing_the_witness() {
    let (state, body) = state(1);
    let mut pick = pick();
    let witness = pick.witness.clone();
    let mut losses = Vec::new();
    resolve_pick(
        &mut pick,
        Some(&state),
        &[body],
        &Tolerances::new(1e-6, 1e-9).unwrap(),
        &FeatureId::compose(
            &cadmpeg_ir::identity_namespace!("f3d", "test", "feature"),
            cadmpeg_ir::ids::IdentityKey::from(2usize),
        ),
        &mut losses,
    );
    assert_eq!(
        pick.resolved,
        Some(vec![EntityRef::Face(state.faces[0].id.clone())])
    );
    assert_eq!(pick.witness, witness);
    assert!(losses.is_empty());
}

#[test]
fn two_matching_faces_keep_the_pick_native_and_charge_the_existing_loss() {
    let (state, body) = state(2);
    let mut pick = pick();
    let before = pick.clone();
    let mut losses = Vec::new();
    resolve_pick(
        &mut pick,
        Some(&state),
        &[body],
        &Tolerances::new(1e-6, 1e-9).unwrap(),
        &FeatureId::compose(
            &cadmpeg_ir::identity_namespace!("f3d", "test", "feature"),
            cadmpeg_ir::ids::IdentityKey::from(2usize),
        ),
        &mut losses,
    );
    assert_eq!(pick, before);
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        F3dLossCode::FeatureDesignOperandNative.kind()
    );
}

#[test]
fn a_face_outside_the_base_body_does_not_resolve() {
    let (state, _) = state(1);
    let mut pick = pick();
    let mut losses = Vec::new();
    resolve_pick(
        &mut pick,
        Some(&state),
        &[BodyId::mint("f3d:test:body#9").unwrap()],
        &Tolerances::default(),
        &FeatureId::compose(
            &cadmpeg_ir::identity_namespace!("f3d", "test", "feature"),
            cadmpeg_ir::ids::IdentityKey::from(2usize),
        ),
        &mut losses,
    );
    assert!(pick.resolved.is_none());
    assert_eq!(losses.len(), 1);
}

#[test]
fn planes_match_by_normal_and_offset_and_cylinders_require_the_same_radius() {
    let plane = |z| {
        PlaneSurface::try_new(
            Point3::new(3.0, 4.0, z),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .unwrap()
    };
    let tolerances = Tolerances::new(1e-6, 1e-9).unwrap();
    assert!(same_surface(
        &InlineSurface::Plane(plane(0.0)),
        &SolvedSurfaceGeometry::Plane(plane(0.0000001)),
        &tolerances
    ));
    assert!(!same_surface(
        &InlineSurface::Plane(plane(0.0)),
        &SolvedSurfaceGeometry::Plane(plane(1.0)),
        &tolerances
    ));
    assert!(!same_surface(
        &InlineSurface::Cylinder(cylinder(4.0)),
        &SolvedSurfaceGeometry::Cylinder(cylinder(5.0)),
        &tolerances
    ));
}
