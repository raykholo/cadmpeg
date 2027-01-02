// SPDX-License-Identifier: Apache-2.0
//! Concavity detection, reporting, and convex decomposition in `complete` and
//! [`crate::robot::Robot`].

use cadmpeg_ir::ids::{BodyId, ColliderId, ProductDefinitionId, TessellationId};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::physics::{Collider, ColliderShape, PhysicsTarget};
use cadmpeg_ir::products::{Occurrence, ProductDefinition};
use cadmpeg_ir::tessellation::{Meshed, Tessellation, TessellationMesh};
use cadmpeg_ir::topology::{Body, BodyKind};
use cadmpeg_ir::CadIr;

use super::*;
use crate::robot::{Form, Robot};

/// Open box (40 x 30 x 20 mm, 2 mm walls) as an indexed `TessellationMesh`.
fn open_box_mesh() -> TessellationMesh {
    let (width, depth, height, wall) = (40.0, 30.0, 20.0, 2.0);
    let vertices = vec![
        Point3::new(0.0, 0.0, 0.0),
        Point3::new(width, 0.0, 0.0),
        Point3::new(width, depth, 0.0),
        Point3::new(0.0, depth, 0.0),
        Point3::new(0.0, 0.0, height),
        Point3::new(width, 0.0, height),
        Point3::new(width, depth, height),
        Point3::new(0.0, depth, height),
        Point3::new(wall, wall, wall),
        Point3::new(width - wall, wall, wall),
        Point3::new(width - wall, depth - wall, wall),
        Point3::new(wall, depth - wall, wall),
        Point3::new(wall, wall, height),
        Point3::new(width - wall, wall, height),
        Point3::new(width - wall, depth - wall, height),
        Point3::new(wall, depth - wall, height),
    ];
    let quads = [
        [0, 3, 2, 1],
        [0, 1, 5, 4],
        [1, 2, 6, 5],
        [2, 3, 7, 6],
        [3, 0, 4, 7],
        [4, 5, 13, 12],
        [5, 6, 14, 13],
        [6, 7, 15, 14],
        [7, 4, 12, 15],
        [12, 13, 9, 8],
        [13, 14, 10, 9],
        [14, 15, 11, 10],
        [15, 12, 8, 11],
        [8, 9, 10, 11],
    ];
    let mut triangles = Vec::new();
    for [q0, q1, q2, q3] in quads {
        triangles.push([q0, q1, q2]);
        triangles.push([q0, q2, q3]);
    }
    TessellationMesh::List {
        vertices,
        triangles,
    }
}

/// Builds a single-part `CadIr` holding one named hollow open box solid body.
fn hollow_box_ir() -> (CadIr, BodyId) {
    let mut ir = CadIr::empty();
    let body_id = BodyId::mint("test:geometry:body#open_box").unwrap();
    let mut body = Body::new(body_id.clone(), BodyKind::Solid);
    body.name = Some("OpenBox".to_owned());
    ir.geometry.bodies.push(body);

    let mut root = two_cubes()
        .model
        .product_definitions
        .into_iter()
        .find(ProductDefinition::is_root)
        .unwrap();
    root.bodies = vec![body_id.clone()];
    root.occurrences.clear();
    ir.model.product_definitions.push(root);

    let mesh_id = TessellationId::mint("test:model:tessellation#open_box").unwrap();
    let mut tess = Tessellation::new(mesh_id, open_box_mesh(), Vec::new()).unwrap();
    tess.of = Meshed::Body {
        body: body_id.clone(),
        faces: Vec::new(),
    };
    ir.model.tessellations.push(tess);

    ir.finalize();
    (ir, body_id)
}

#[test]
fn concave_body_gets_convex_decomposition_and_is_reported() {
    let (mut ir, body_id) = hollow_box_ir();
    let losses = complete(&mut ir, Some(1000.0));
    let loss_codes = codes(&losses);
    assert!(
        loss_codes.contains(&"mechanism/collider.concave".to_owned()),
        "{loss_codes:?}"
    );
    let concave_note = losses
        .iter()
        .find(|loss| loss.code.local_code() == "collider.concave")
        .expect("concave loss note");
    assert!(
        concave_note.message.contains("OpenBox") && concave_note.message.contains(body_id.as_str()),
        "{}",
        concave_note.message
    );
    let [collider] = ir.model.colliders.as_slice() else {
        panic!("expected one collider: {:?}", ir.model.colliders);
    };
    assert_eq!(collider.shape, ColliderShape::ConvexDecomposition);

    // Second run is idempotent on IR and does not emit duplicate collider.concave.
    let once = ir.clone();
    let second_losses = complete(&mut ir, Some(1000.0));
    assert_eq!(ir, once);
    assert!(!codes(&second_losses).contains(&"mechanism/collider.concave".to_owned()));
}

#[test]
fn source_stated_convex_hull_on_concave_body_is_kept_and_reported() {
    let (mut ir, body_id) = hollow_box_ir();
    let collider_id = ColliderId::mint("test:model:collider#forced_hull").unwrap();
    ir.model.colliders.push(Collider::new(
        collider_id,
        PhysicsTarget::Body {
            body: body_id.clone(),
        }
        .into(),
        ColliderShape::ConvexHull,
        true,
    ));
    ir.finalize();

    let losses = complete(&mut ir, Some(1000.0));
    let loss_codes = codes(&losses);
    assert!(
        loss_codes.contains(&"mechanism/collider.hull".to_owned()),
        "{loss_codes:?}"
    );
    let hull_note = losses
        .iter()
        .find(|loss| loss.code.local_code() == "collider.hull")
        .expect("hull loss note");
    assert!(
        hull_note.message.contains("OpenBox"),
        "{}",
        hull_note.message
    );
    assert_eq!(ir.model.colliders.len(), 1);
    assert_eq!(ir.model.colliders[0].shape, ColliderShape::ConvexHull);
}

#[test]
fn robot_model_emits_visual_mesh_and_separate_convex_collision_pieces() {
    let (ir, _) = hollow_box_ir();
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let (robot, losses) = Robot::of(&ctx, &ir).expect("robot");
    let loss_codes = codes(&losses);
    assert!(
        loss_codes.contains(&"mechanism/collider.concave".to_owned()),
        "{loss_codes:?}"
    );
    assert!(
        !loss_codes.contains(&"mechanism/collider.hull".to_owned()),
        "decomposed body must not report collider.hull: {loss_codes:?}"
    );

    assert_eq!(robot.links.len(), 1);
    let shapes = &robot.links[0].shapes;
    let visual: Vec<_> = shapes.iter().filter(|s| s.shown).collect();
    let collision: Vec<_> = shapes.iter().filter(|s| s.contact.is_some()).collect();
    assert_eq!(visual.len(), 1);
    assert!(visual[0].contact.is_none());
    assert_eq!(collision.len(), 5, "floor + 4 walls");
    assert!(collision.iter().all(|s| !s.shown));
    // 1 visual mesh + 5 convex piece meshes.
    assert_eq!(robot.meshes.len(), 6);
    assert_eq!(robot.meshes[0].name, "OpenBox");
}

#[test]
fn repeated_concave_occurrences_share_cached_convex_piece_meshes() {
    let (mut ir, body_id) = hollow_box_ir();
    ir.model.product_definitions[0].bodies.clear();

    let part_id = ProductDefinitionId::mint("test:model:product_definition#box_part").unwrap();
    let part_def = part_definition(part_id.as_str(), vec![body_id]);
    ir.model.product_definitions.push(part_def);

    for (key, x) in [("first", 0.0), ("second", 100.0)] {
        let occ = occurrence(key);
        ir.model.product_definitions[0]
            .occurrences
            .push(occ.clone());
        ir.model.occurrences.push(Occurrence::new(
            occ,
            part_id.clone(),
            Some(translation(x, 0.0, 0.0)),
        ));
    }
    ir.finalize();

    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let (robot, _) = Robot::of(&ctx, &ir).expect("robot");
    assert_eq!(robot.links.len(), 2);
    // Both links share the exact same 1 visual mesh + 5 piece meshes.
    assert_eq!(robot.meshes.len(), 6);
    for link in &robot.links {
        let collision_meshes: Vec<usize> = link
            .shapes
            .iter()
            .filter(|s| s.contact.is_some())
            .filter_map(|s| match s.form {
                Form::Mesh(idx) => Some(idx),
                _ => None,
            })
            .collect();
        assert_eq!(collision_meshes, [1, 2, 3, 4, 5]);
    }
}

#[test]
fn convex_part_output_is_unchanged() {
    let ir = pair();
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let (robot, losses) = Robot::of(&ctx, &ir).expect("robot");
    let loss_codes = codes(&losses);
    assert!(!loss_codes.contains(&"mechanism/collider.concave".to_owned()));
    assert!(!loss_codes.contains(&"mechanism/collider.hull".to_owned()));
    // Two distinct cube bodies -> 2 meshes, each shape both shown and colliding.
    assert_eq!(robot.meshes.len(), 2);
    for link in &robot.links {
        assert_eq!(link.shapes.len(), 1);
        assert!(link.shapes[0].shown && link.shapes[0].contact.is_some());
    }
}
