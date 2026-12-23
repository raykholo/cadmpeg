// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::products::ProductDefinitionKind;
use cadmpeg_ir::scalar::NonZeroLength;
use serde_json::Value;

use super::super::{project, root_definition};
use super::*;
use crate::decode::operation::{
    Chamfer, Effect, Extrude, ExtrudeExtent, Operand, Profile, Round, Travel,
};
use crate::decode::section::test_support::{entity, section};
use crate::decode::section::SectionGeometry;
use crate::decode::sketch_ids::sketch_entity_id;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::entity::{EntryPayload, FeatureEntityTable, FeatureEntityTableEntry};
use crate::feature::rows::{AffectedIdKind, FeatureAffectedIds};

fn plane(origin: [f64; 3], normal: [f64; 3]) -> Surface {
    Surface::Plane(Plane {
        origin,
        normal: normalize(normal).expect("normal"),
    })
}

fn line(origin: [f64; 3], direction: [f64; 3]) -> Line {
    Line {
        origin,
        direction: normalize(direction).expect("direction"),
    }
}

/// Records that two faces share an edge.
fn join(solid: &mut Solid, face: u32, other: u32, edge: Option<Line>) {
    for (from, to) in [(face, other), (other, face)] {
        solid
            .neighbors
            .entry(from)
            .or_default()
            .entry(to)
            .or_default()
            .push(edge);
    }
}

/// A box corner along z, rounded with radius 2: blend face 9, sides 1 and 2,
/// caps 3 and 4.
fn rounded() -> Solid {
    let mut solid = Solid {
        surfaces: BTreeMap::from([
            (
                9,
                Surface::Cylinder {
                    axis: line([8.0, 13.0, 0.0], [0.0, 0.0, 1.0]),
                    radius: 2.0,
                },
            ),
            (1, plane([0.0, 15.0, 0.0], [0.0, 1.0, 0.0])),
            (2, plane([10.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
            (3, plane([0.0, 0.0, 0.0], [0.0, 0.0, 1.0])),
            (4, plane([0.0, 0.0, 10.0], [0.0, 0.0, 1.0])),
        ]),
        neighbors: BTreeMap::new(),
    };
    join(
        &mut solid,
        9,
        1,
        Some(line([8.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(
        &mut solid,
        9,
        2,
        Some(line([10.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(&mut solid, 9, 3, None);
    join(&mut solid, 9, 4, None);
    solid
}

/// The top edge along x at y = 15, z = 10, chamfered by `side` down the face
/// y = 15 (face 2) and `top` across the face z = 10 (face 1); caps 3 and 4.
fn chamfered(top: f64, side: f64) -> Solid {
    let (y, z) = (15.0 - top, 10.0 - side);
    let mut solid = Solid {
        surfaces: BTreeMap::from([
            (9, plane([0.0, y, 10.0], [0.0, side, top])),
            (1, plane([0.0, 0.0, 10.0], [0.0, 0.0, 1.0])),
            (2, plane([0.0, 15.0, 0.0], [0.0, 1.0, 0.0])),
            (3, plane([10.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
            (4, plane([-10.0, 0.0, 0.0], [-1.0, 0.0, 0.0])),
        ]),
        neighbors: BTreeMap::new(),
    };
    join(
        &mut solid,
        9,
        1,
        Some(line([0.0, y, 10.0], [1.0, 0.0, 0.0])),
    );
    join(
        &mut solid,
        9,
        2,
        Some(line([0.0, 15.0, z], [1.0, 0.0, 0.0])),
    );
    join(
        &mut solid,
        9,
        3,
        Some(line([10.0, y, 10.0], [0.0, top, -side])),
    );
    join(
        &mut solid,
        9,
        4,
        Some(line([-10.0, y, 10.0], [0.0, top, -side])),
    );
    solid
}

fn faces(solid: &Solid, treatment: Treatment) -> Option<[u32; 2]> {
    supports(solid, 9, treatment).map(|edge| edge.faces)
}

const ROUND: Treatment = Treatment::Round { radius: 2.0 };

#[test]
fn a_round_names_the_two_faces_tangent_to_it() {
    assert_eq!(faces(&rounded(), ROUND), Some([1, 2]));
}

#[test]
fn a_round_with_three_tangent_neighbors_names_no_edge() {
    let mut solid = rounded();
    solid
        .surfaces
        .insert(5, plane([6.0, 0.0, 0.0], [1.0, 0.0, 0.0]));
    join(
        &mut solid,
        9,
        5,
        Some(line([6.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    assert_eq!(faces(&solid, ROUND), None);
}

#[test]
fn a_round_whose_radius_does_not_fit_names_no_edge() {
    assert_eq!(faces(&rounded(), Treatment::Round { radius: 3.0 }), None);
}

#[test]
fn a_neighbor_that_is_not_a_plane_leaves_the_edge_unread() {
    let mut solid = rounded();
    solid.surfaces.insert(3, Surface::Other);
    assert_eq!(faces(&solid, ROUND), None);
}

#[test]
fn an_equal_chamfer_names_its_two_faces_and_one_distance() {
    let solid = chamfered(1.0, 1.0);
    let stated = Treatment::Chamfer {
        distance: Some(1.0),
    };
    assert_eq!(faces(&solid, stated), Some([1, 2]));
    let edges =
        replaced_edges(&solid, &[9], Treatment::Chamfer { distance: None }).expect("one edge");
    assert!(matches!(
        chamfer_size(&edges),
        Some(ChamferSize::Distance(_))
    ));
}

#[test]
fn an_unequal_chamfer_states_both_setbacks() {
    let solid = chamfered(1.0, 2.0);
    let edges =
        replaced_edges(&solid, &[9], Treatment::Chamfer { distance: None }).expect("one edge");
    assert_eq!(edges.first().map(|edge| edge.faces), Some([1, 2]));
    let Some(ChamferSize::Distances {
        first: Some(Dimension::Literal(first)),
        second: Some(Dimension::Literal(second)),
    }) = chamfer_size(&edges)
    else {
        panic!("two setbacks");
    };
    assert!((first.get() - 1.0).abs() < LINEAR && (second.get() - 2.0).abs() < LINEAR);
}

#[test]
fn a_stated_chamfer_distance_that_does_not_fit_names_no_edge() {
    let stated = Treatment::Chamfer {
        distance: Some(1.5),
    };
    assert_eq!(faces(&chamfered(1.0, 1.0), stated), None);
}

#[test]
fn every_blend_face_names_its_own_edge() {
    let mut solid = rounded();
    solid.surfaces.insert(
        8,
        Surface::Cylinder {
            axis: line([-8.0, 13.0, 0.0], [0.0, 0.0, 1.0]),
            radius: 2.0,
        },
    );
    solid
        .surfaces
        .insert(5, plane([-10.0, 0.0, 0.0], [-1.0, 0.0, 0.0]));
    join(
        &mut solid,
        8,
        1,
        Some(line([-8.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(
        &mut solid,
        8,
        5,
        Some(line([-10.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    let edges = replaced_edges(&solid, &[8, 9], ROUND).expect("two edges");
    let pairs = edges.iter().map(|edge| edge.faces).collect::<Vec<_>>();
    assert_eq!(pairs, [[1, 5], [1, 2]]);
}

#[test]
fn a_blend_face_that_is_not_in_the_body_leaves_every_edge_unread() {
    assert_eq!(replaced_edges(&rounded(), &[9, 7], ROUND), None);
}

#[test]
fn support_faces_that_still_share_an_edge_name_no_single_edge() {
    let mut solid = rounded();
    join(
        &mut solid,
        1,
        2,
        Some(line([10.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    assert_eq!(replaced_edges(&solid, &[9], ROUND), None);
}

#[test]
fn a_support_is_refused_where_a_later_feature_touches_it() {
    let precedes = |feature: u32| feature < 10;
    assert!(admitted(1, &[1, 2], 4, [10, 5], precedes, 10));
    assert!(!admitted(1, &[1, 2], 4, [12], precedes, 10));
    assert!(!admitted(1, &[1, 2], 12, [], precedes, 10));
    assert!(!admitted(3, &[1, 2], 4, [], precedes, 10));
}

#[test]
fn caps_are_the_two_planes_across_the_sweep() {
    let solid = rounded();
    let up = [0.0, 0.0, 1.0];
    assert_eq!(caps(&solid, &[1, 2, 4, 3], up), Some([3, 4]));
    assert_eq!(caps(&solid, &[1, 2, 4, 3], [0.0, 0.0, -1.0]), Some([4, 3]));
    assert_eq!(caps(&solid, &[1, 2, 3], up), None);
}

#[test]
fn the_body_states_which_faces_share_which_edges() {
    fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
        serde_json::from_str(&value.to_string()).expect("topology record")
    }
    let mut geometry = Topology::default();
    for face in [1, 2] {
        geometry.surfaces.push(item(&json!({
            "id": format!("creo:visibgeom:surface#{face}"),
            "geometry": {"kind": "solved", "value": {"kind": "plane",
                "origin": {"x": 0.0, "y": 0.0, "z": 0.0},
                "normal": {"x": 1.0, "y": 0.0, "z": 0.0},
                "u_axis": {"x": 0.0, "y": 1.0, "z": 0.0}}},
        })));
        geometry.faces.push(item(&json!({
            "id": format!("creo:visibgeom:face#{face}"),
            "surface": format!("creo:visibgeom:surface#{face}"),
            "shell": "creo:visibgeom:shell#1",
            "sense": "forward",
            "loops": {"kind": "classified", "outer": format!("creo:visibgeom:loop#{face}"), "inner": []},
        })));
        geometry.loops.push(item(&json!({
            "id": format!("creo:visibgeom:loop#{face}"),
            "face": format!("creo:visibgeom:face#{face}"),
            "boundary": {"kind": "ring", "vertex_uses": [],
                "coedges": [format!("creo:visibgeom:coedge#3:{face}")]},
        })));
        geometry.coedges.push(item(&json!({
            "id": format!("creo:visibgeom:coedge#3:{face}"),
            "edge": "creo:visibgeom:edge#3",
            "owner_loop": format!("creo:visibgeom:loop#{face}"),
            "radial_next": format!("creo:visibgeom:coedge#3:{}", 3 - face),
            "sense": "forward",
            "pcurves": [],
        })));
    }
    geometry.curves.push(item(&json!({
        "id": "creo:visibgeom:curve#3",
        "geometry": {"kind": "solved", "value": {"kind": "line",
            "origin": {"x": 0.0, "y": 0.0, "z": 0.0},
            "direction": {"x": 0.0, "y": 0.0, "z": 1.0}}},
    })));
    geometry.edges.push(item(&json!({
        "id": "creo:visibgeom:edge#3",
        "carrier": {"curve": "creo:visibgeom:curve#3", "param_range": [0.0, 1.0]},
    })));
    let solid = solid(&geometry);
    let shared = solid
        .neighbors
        .get(&1)
        .and_then(|beside| beside.get(&2))
        .expect("faces share the edge");
    assert!(matches!(shared.as_slice(), [Some(_)]));
    assert_eq!(solid.surfaces.len(), 2);
}

/// The faces and edges of `solid`, whose planes and cylinder axes it states.
fn topology(solid: &Solid) -> Topology {
    fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
        serde_json::from_str(&value.to_string()).expect("topology record")
    }
    let xyz = |[x, y, z]: [f64; 3]| json!({"x": x, "y": y, "z": z});
    let across = |axis: [f64; 3]| {
        let other = if axis[0].abs() < 0.9 {
            [1.0, 0.0, 0.0]
        } else {
            [0.0, 1.0, 0.0]
        };
        normalize(cross(axis, other)).expect("direction across the axis")
    };
    let mut geometry = Topology::default();
    let mut edges = BTreeMap::new();
    for (&face, surface) in &solid.surfaces {
        let value = match *surface {
            Surface::Plane(plane) => json!({"kind": "plane", "origin": xyz(plane.origin),
                "normal": xyz(plane.normal), "u_axis": xyz(across(plane.normal))}),
            Surface::Cylinder { axis, radius } => json!({"kind": "cylinder",
                "origin": xyz(axis.origin), "axis": xyz(axis.direction),
                "ref_direction": xyz(across(axis.direction)), "radius": radius}),
            Surface::Other => panic!("no carrier for this face"),
        };
        geometry.surfaces.push(item(&json!({
            "id": format!("creo:visibgeom:surface#{face}"),
            "geometry": {"kind": "solved", "value": value},
        })));
        let mut coedges = Vec::new();
        for (&other, shared) in solid.neighbors.get(&face).into_iter().flatten() {
            let edge = face.min(other) * 100 + face.max(other);
            coedges.push(format!("creo:visibgeom:coedge#{edge}:{face}"));
            edges.insert(edge, (face.min(other), face.max(other), shared[0]));
        }
        geometry.faces.push(item(&json!({
            "id": format!("creo:visibgeom:face#{face}"),
            "surface": format!("creo:visibgeom:surface#{face}"),
            "shell": "creo:visibgeom:shell#1",
            "sense": "forward",
            "loops": {"kind": "classified",
                "outer": format!("creo:visibgeom:loop#{face}"), "inner": []},
        })));
        geometry.loops.push(item(&json!({
            "id": format!("creo:visibgeom:loop#{face}"),
            "face": format!("creo:visibgeom:face#{face}"),
            "boundary": {"kind": "ring", "vertex_uses": [], "coedges": coedges},
        })));
    }
    for (edge, (first, second, carrier)) in edges {
        for (face, other) in [(first, second), (second, first)] {
            geometry.coedges.push(item(&json!({
                "id": format!("creo:visibgeom:coedge#{edge}:{face}"),
                "edge": format!("creo:visibgeom:edge#{edge}"),
                "owner_loop": format!("creo:visibgeom:loop#{face}"),
                "radial_next": format!("creo:visibgeom:coedge#{edge}:{other}"),
                "sense": "forward",
                "pcurves": [],
            })));
        }
        let line = carrier.unwrap_or(Line {
            origin: [0.0; 3],
            direction: [0.0, 0.0, 1.0],
        });
        geometry.curves.push(item(&json!({
            "id": format!("creo:visibgeom:curve#{edge}"),
            "geometry": {"kind": "solved", "value": {"kind": "line",
                "origin": xyz(line.origin), "direction": xyz(line.direction)}},
        })));
        geometry.edges.push(item(&json!({
            "id": format!("creo:visibgeom:edge#{edge}"),
            "carrier": {"curve": format!("creo:visibgeom:curve#{edge}"),
                "param_range": [0.0, 1.0]},
        })));
    }
    geometry
}

/// The design of extrusion 10, which made faces 1 to 4 of `solid`, and blend
/// 50, which made face 9 and lists `listed`; and the losses of its projection.
fn decoded(solid: &Solid, blend: Operation, listed: &[u32]) -> (CadIr, Vec<LossNote>) {
    let feature =
        |key: u32| FeatureId::mint(format!("creo:model:feature#{key}")).expect("feature id");
    let sketch = SketchId::mint("creo:model:sketch#10").expect("sketch id");
    let curve = |source| sketch_entity_id(&sketch, source).expect("sketch entity id");
    let section = section(
        &sketch,
        [21, 22]
            .map(|source| {
                let line = SectionGeometry::line(
                    Point2::new(0.0, f64::from(source)),
                    Point2::new(1.0, f64::from(source)),
                )
                .expect("line");
                entity(&curve(source), line)
            })
            .to_vec(),
        Vec::new(),
    );
    let extrude = Operation::Extrude(Extrude {
        measured_from_section: true,
        profile: Profile::Sketch(sketch.clone()),
        travel: Travel::new([0.0, 0.0, 1.0]),
        extent: Some(ExtrudeExtent::OneSided(
            NonZeroLength::new(10.0).expect("depth"),
        )),
        effect: Effect::Join,
        solid: Some(true),
    });
    let mut carriers = SourceUnitCarriers::default();
    for record in [
        FeatureRecord::new(feature(10), extrude),
        FeatureRecord::new(feature(50), blend),
    ] {
        carriers.admit_feature(record).expect("feature");
    }
    carriers.admit_section(section);

    let mut scan = crate::test_support::empty_container_scan();
    scan.surfaces.rows = [(1, 10), (2, 10), (3, 10), (4, 10), (9, 50)]
        .map(|(id, feature_id)| crate::surface::SurfaceRow {
            id,
            kind: crate::surface::SurfaceKind::Plane,
            feature_id,
            reversed: false,
            boundary_type: crate::surface::BoundaryType::Code00,
            next_surface: 0,
            offset: 0,
        })
        .to_vec();
    let side = |entity_id, source| FeatureEntityTableEntry {
        entity_id,
        payload: EntryPayload::Source {
            entity: Some(source),
        },
        prefixed: false,
        offset: 0,
        end_offset: 1,
    };
    scan.features.entity_tables = vec![FeatureEntityTable::new(
        10,
        29,
        vec![side(1, 21), side(2, 22)],
        &BTreeSet::from([1, 2]),
        0,
    )];
    scan.features.affected_ids = vec![FeatureAffectedIds {
        feature_id: 50,
        kind: AffectedIdKind::Geometry,
        ids: listed.to_vec(),
        offset: 0,
    }];

    let mut ir = CadIr::empty();
    ir.geometry = topology(solid);
    let definition = crate::decode::with_service_context(|ctx| {
        root_definition(ctx, &mut ir, ProductDefinitionKind::Part)
    })
    .expect("root definition");
    let mut losses = Vec::new();
    crate::decode::with_service_context(|ctx| {
        project(ctx, &scan, &carriers, &mut ir, &definition, &mut losses)
    })
    .expect("projection");
    (ir, losses)
}

/// The note that a blend's edges are inferred.
fn inferred(losses: &[LossNote]) -> Option<&str> {
    let kind = crate::loss::CreoLossCode::FeatureBlendEdgeInferred.kind();
    losses
        .iter()
        .find(|loss| loss.code == kind)
        .map(|loss| loss.message.as_str())
}

#[test]
fn a_decoded_round_names_its_edge_only_where_every_listed_face_borders_it() {
    let round = || {
        Operation::Round(Round {
            edges: Operand::Unread,
            radius: PositiveLength::new(2.0),
        })
    };
    let (ir, losses) = decoded(&rounded(), round(), &[1, 2, 3, 4]);
    assert!(inferred(&losses).is_some());
    let blend = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id.as_str() == "creo:model:feature#50")
        .expect("blend feature");
    let wire = serde_json::to_string(&blend.definition.operation).expect("operation");
    assert!(wire.contains("creo:featdefs:sketch_entity#10:21"), "{wire}");
    assert!(wire.contains("creo:featdefs:sketch_entity#10:22"), "{wire}");

    // Face 7 is listed and borders no blend face that is left.
    let (_, losses) = decoded(&rounded(), round(), &[1, 2, 3, 4, 7]);
    assert_eq!(inferred(&losses), None);
}

#[test]
fn a_decoded_chamfer_says_that_unequal_setbacks_have_no_known_order() {
    let chamfer = || {
        Operation::Chamfer(Chamfer {
            edges: Operand::Unread,
            distance: None,
            distance_from_dimension: false,
        })
    };
    for (top, side, unordered) in [(1.0, 2.0, true), (1.0, 1.0, false)] {
        let (_, losses) = decoded(&chamfered(top, side), chamfer(), &[1, 2, 3, 4]);
        let note = inferred(&losses).expect("inferred edge");
        assert_eq!(note.contains("order"), unordered, "{note}");
    }
}
