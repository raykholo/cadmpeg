// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::history_records::{
    AsmHistoricalCarrierBinding, AsmHistoricalCoedge, AsmHistoricalEdge, AsmHistoricalEdgeSample,
    AsmHistoricalFaceSample, AsmHistoricalPoint, AsmHistoricalRelation,
    SharedHistoricalNurbsSurface,
};
use cadmpeg_ir::geometry::analytic::CylinderSurface;
use cadmpeg_ir::geometry::nurbs::{NurbsPoleGrid, NurbsSurfaceAxis};

/// A prism along y: the faces between the corners of an outline in the xz
/// plane, in the order that keeps the material on the left of a walk seen
/// against +y, and its two end faces. Side face `i` runs from corner `i` to
/// the next one, and edge `i` stands on corner `i`.
pub(in crate::history::input_states) fn prism(outline: &[[f64; 2]]) -> AsmHistoricalTopology {
    const DEPTH: f64 = 30.0;
    let count = outline.len();
    let id = |index: usize| i64::try_from(index).unwrap();
    let next = |index: usize| (index + 1) % count;
    let [upright, near, far] = [0, count, 2 * count].map(|first| move |i: usize| id(first + i));
    let mut points = Vec::new();
    for y in [0.0, DEPTH] {
        points.extend(outline.iter().map(|[x, z]| Point3::new(*x, y, *z)));
    }
    let edge = |edge, start: usize, end: usize| AsmHistoricalEdge {
        edge,
        start_vertex: id(start),
        end_vertex: id(end),
    };
    let mut edges = Vec::new();
    let mut faces = Vec::new();
    let mut surfaces = Vec::new();
    for i in 0..count {
        edges.push(edge(upright(i), i, count + i));
        edges.push(edge(near(i), i, next(i)));
        edges.push(edge(far(i), count + i, count + next(i)));
        faces.push(vec![upright(i), near(i), upright(next(i)), far(i)]);
        let [[x0, z0], [x1, z1]] = [outline[i], outline[next(i)]];
        let normal = Vector3::new(z1 - z0, 0.0, x0 - x1).unit().unwrap();
        surfaces.push((points[i], normal));
    }
    for (first, end, y) in [(0, near(0), -1.0), (count, far(0), 1.0)] {
        faces.push((end..end + id(count)).collect());
        surfaces.push((points[first], Vector3::new(0.0, y, 0.0)));
    }
    edges.sort_by_key(|edge| edge.edge);
    let uses = faces
        .iter()
        .enumerate()
        .flat_map(|(face, own)| own.iter().map(move |edge| (face, *edge)));
    let coedges = uses
        .enumerate()
        .map(|(coedge, (face, edge))| AsmHistoricalCoedge {
            coedge: id(coedge),
            owner_loop: id(face),
            edge,
            next: 0,
            previous: 0,
            radial_next: 0,
        });
    let relation = |owner_ref, member_refs| AsmHistoricalRelation {
        owner_ref,
        member_refs,
    };
    let held = (0..points.len()).map(id);
    AsmHistoricalTopology {
        faces: (0..faces.len()).map(id).collect(),
        coedge_topology: coedges.collect::<Vec<_>>().into(),
        face_loops: (0..faces.len())
            .map(|face| relation(id(face), vec![id(face)]))
            .collect::<Vec<_>>()
            .into(),
        shell_faces: vec![relation(0, (0..faces.len()).map(id).collect())].into(),
        face_samples: surfaces
            .into_iter()
            .enumerate()
            .map(|(face, (origin, outward))| sample(id(face), origin, outward, face % 2 == 1))
            .collect::<Vec<_>>()
            .into(),
        face_surfaces: (0..faces.len())
            .map(|face| AsmHistoricalCarrierBinding {
                entity: id(face),
                carrier: 500 + id(face),
            })
            .collect::<Vec<_>>()
            .into(),
        edge_vertices: edges.into(),
        vertex_points: held
            .map(|entity| AsmHistoricalCarrierBinding {
                entity,
                carrier: entity,
            })
            .collect::<Vec<_>>()
            .into(),
        point_positions: points
            .into_iter()
            .enumerate()
            .map(|(point, position)| AsmHistoricalPoint {
                point: id(point),
                position,
            })
            .collect::<Vec<_>>()
            .into(),
        ..AsmHistoricalTopology::default()
    }
}

/// A plane face whose surface looks against the outward normal where it is
/// `reversed`.
fn sample(face: i64, origin: Point3, outward: Vector3, reversed: bool) -> AsmHistoricalFaceSample {
    let normal = outward.scale(if reversed { -1.0 } else { 1.0 });
    let along = if outward.y.abs() > 0.5 {
        Vector3::new(1.0, 0.0, 0.0)
    } else {
        Vector3::new(0.0, 1.0, 0.0)
    };
    AsmHistoricalFaceSample {
        face,
        surface: HistoricalFaceSurface::Plane(
            PlaneSurface::try_new(origin, normal, along).unwrap(),
        ),
        reversed,
    }
}

pub(in crate::history::input_states) const BLOCK: [[f64; 2]; 4] =
    [[0.0, 0.0], [40.0, 0.0], [40.0, 10.0], [0.0, 10.0]];

/// The outline of an L whose inner corner is corner 3.
const ANGLE: [[f64; 2]; 6] = [
    [0.0, 0.0],
    [40.0, 0.0],
    [40.0, 20.0],
    [20.0, 20.0],
    [20.0, 40.0],
    [0.0, 40.0],
];

/// The edges 0 to `count` that are plain in `topology`.
fn plain(topology: &AsmHistoricalTopology, count: i64) -> Vec<i64> {
    let index = PlainEdges::new(topology);
    (0..count).filter(|edge| index.contains(*edge)).collect()
}

#[test]
fn every_edge_of_a_block_is_plain() {
    assert_eq!(plain(&prism(&BLOCK), 12), (0..12).collect::<Vec<_>>());
}

#[test]
fn the_edges_of_a_wedge_are_plain_at_acute_and_obtuse_angles() {
    let wedge = [[0.0, 0.0], [40.0, 0.0], [55.0, 26.0]];
    assert_eq!(plain(&prism(&wedge), 9), (0..9).collect::<Vec<_>>());
}

/// The faces at the inner corner reach in front of each other. The two faces
/// beside them that end at the outer corners 2 and 4 stay behind.
#[test]
fn the_concave_edge_of_an_angle_is_not_plain() {
    let found = plain(&prism(&ANGLE), 6);
    assert!(!found.contains(&3), "{found:?}");
    assert!(found.contains(&0), "{found:?}");
}

/// The parts of a split face share its surface.
#[test]
fn an_edge_of_a_face_that_shares_its_surface_is_not_plain() {
    let mut topology = prism(&BLOCK);
    let mut surfaces = topology.face_surfaces.iter().cloned().collect::<Vec<_>>();
    // Face 2 is the top; the edges 2 and 3 stand on its corners.
    surfaces.push(AsmHistoricalCarrierBinding {
        entity: 99,
        carrier: surfaces[2].carrier,
    });
    topology.face_surfaces = surfaces.into();
    assert_eq!(plain(&topology, 4), [0, 1]);
}

/// The parts of a split face meet at an edge between parallel planes, also
/// where each part has a surface of its own.
#[test]
fn an_edge_of_a_face_that_continues_in_its_plane_is_not_plain() {
    let split = [
        [0.0, 0.0],
        [40.0, 0.0],
        [40.0, 10.0],
        [20.0, 10.0],
        [0.0, 10.0],
    ];
    assert_eq!(plain(&prism(&split), 5), [0, 1]);
}

/// `one` and `other` as two bodies of one state that share no row and no
/// surface.
fn two_bodies(one: &[[f64; 2]], other: &[[f64; 2]]) -> AsmHistoricalTopology {
    const SHIFT: i64 = 1000;
    let (first, second) = (prism(one), prism(other));
    let relations = |own: &[AsmHistoricalRelation], more: &[AsmHistoricalRelation]| {
        let more = more.iter().map(|relation| AsmHistoricalRelation {
            owner_ref: relation.owner_ref + SHIFT,
            member_refs: relation.member_refs.iter().map(|id| id + SHIFT).collect(),
        });
        own.iter().cloned().chain(more).collect::<Vec<_>>()
    };
    let bindings = |own: &[AsmHistoricalCarrierBinding], more: &[AsmHistoricalCarrierBinding]| {
        let more = more.iter().map(|binding| AsmHistoricalCarrierBinding {
            entity: binding.entity + SHIFT,
            carrier: binding.carrier + SHIFT,
        });
        own.iter().cloned().chain(more).collect::<Vec<_>>()
    };
    let mut coedges = first.coedge_topology.to_vec();
    coedges.extend(second.coedge_topology.iter().cloned().map(|mut coedge| {
        coedge.owner_loop += SHIFT;
        coedge.edge += SHIFT;
        coedge
    }));
    let mut samples = first.face_samples.to_vec();
    samples.extend(second.face_samples.iter().cloned().map(|mut sample| {
        sample.face += SHIFT;
        sample
    }));
    let mut edges = first.edge_vertices.to_vec();
    edges.extend(second.edge_vertices.iter().cloned().map(|mut edge| {
        edge.edge += SHIFT;
        edge.start_vertex += SHIFT;
        edge.end_vertex += SHIFT;
        edge
    }));
    let mut points = first.point_positions.to_vec();
    points.extend(second.point_positions.iter().cloned().map(|mut held| {
        held.point += SHIFT;
        held
    }));
    let more_faces = second.faces.iter().map(|face| face + SHIFT);
    AsmHistoricalTopology {
        faces: first.faces.iter().copied().chain(more_faces).collect(),
        coedge_topology: coedges.into(),
        face_loops: relations(&first.face_loops, &second.face_loops).into(),
        shell_faces: relations(&first.shell_faces, &second.shell_faces).into(),
        face_samples: samples.into(),
        face_surfaces: bindings(&first.face_surfaces, &second.face_surfaces).into(),
        edge_vertices: edges.into(),
        vertex_points: bindings(&first.vertex_points, &second.vertex_points).into(),
        point_positions: points.into(),
        ..AsmHistoricalTopology::default()
    }
}

/// The outline of a block from `left` to `right` between the heights `low` and
/// `high`.
fn block(left: f64, right: f64, low: f64, high: f64) -> [[f64; 2]; 4] {
    [[left, low], [right, low], [right, high], [left, high]]
}

/// A slot through a block of 40 mm x 30 mm x 10 mm leaves two bodies. The top,
/// the bottom, the front and the back of each lie in the planes of the other
/// body, on surfaces of their own, and do not touch it. Every edge of a block
/// has one of these four faces.
#[test]
fn an_edge_of_a_block_that_a_slot_cuts_in_two_is_not_plain() {
    let cut = two_bodies(&block(0.0, 15.0, 0.0, 10.0), &block(25.0, 40.0, 0.0, 10.0));
    assert!(plain(&cut, 12).is_empty());
}

/// The edges 0 and 1 are at the bottom of the first block, 2 and 3 at its top.
#[test]
fn a_face_in_the_plane_of_another_body_makes_its_own_edges_not_plain() {
    let first = block(0.0, 15.0, 0.0, 10.0);
    let beside = |low, high| two_bodies(&first, &block(25.0, 40.0, low, high));
    assert_eq!(plain(&beside(0.0, 12.0), 4), [2, 3]);
    assert_eq!(plain(&beside(-5.0, 10.0), 4), [0, 1]);
    assert_eq!(plain(&beside(-5.0, 12.0), 4), [0, 1, 2, 3]);
    // The bottom of the second block looks against the top of the first.
    assert_eq!(plain(&beside(10.0, 20.0), 4), [0, 1]);
}

/// The top of the far block rises by 4e-5 of its width: its normal is parallel
/// to the top of the first block within the tolerance, and its first corner is
/// in that plane. The distance of the two planes from a point near the first
/// block differs by 0.04 mm.
#[test]
fn a_far_face_with_a_normal_in_tolerance_shares_the_plane() {
    let far = [
        [1000.0, 5.0],
        [1040.0, 5.0],
        [1040.0, 10.0],
        [1000.0, 10.0016],
    ];
    let state = two_bodies(&block(0.0, 15.0, 0.0, 10.0), &far);
    assert_eq!(plain(&state, 4), [0, 1]);
}

/// A face of another body whose surface is not read can lie in the plane of any
/// face.
#[test]
fn no_edge_is_plain_beside_a_face_of_an_unread_surface() {
    let first = block(0.0, 15.0, 0.0, 10.0);
    let mut state = two_bodies(&first, &block(25.0, 40.0, -5.0, 12.0));
    assert_eq!(plain(&state, 4), [0, 1, 2, 3]);
    // Face 1002 is the top of the second block.
    state.face_samples = state
        .face_samples
        .iter()
        .filter(|sample| sample.face != 1002)
        .cloned()
        .collect::<Vec<_>>()
        .into();
    assert!(plain(&state, 4).is_empty());
}

/// A spline surface of degree one in both directions with the pole pairs `rows`
/// and the knots `knots` across them.
fn spline(rows: &[[[f64; 3]; 2]], knots: &[f64]) -> HistoricalFaceSurface {
    let rows = rows
        .iter()
        .map(|pair| pair.map(Point3::from).to_vec())
        .collect();
    let surface = NurbsSurface::new(
        NurbsSurfaceAxis::new(1, knots.to_vec(), false),
        NurbsSurfaceAxis::new(1, vec![0.0, 0.0, 1.0, 1.0], false),
        NurbsPoleGrid::Polynomial { rows },
        false,
    )
    .unwrap();
    HistoricalFaceSurface::Nurbs(SharedHistoricalNurbsSurface(std::sync::Arc::new(surface)))
}

const ONE_SPAN: [f64; 4] = [0.0, 0.0, 1.0, 1.0];

/// A block with the spline face 99 of another body.
fn block_beside(surface: HistoricalFaceSurface) -> AsmHistoricalTopology {
    let mut topology = prism(&BLOCK);
    topology.faces.push(99);
    let mut samples = topology.face_samples.to_vec();
    samples.push(AsmHistoricalFaceSample {
        face: 99,
        surface,
        reversed: false,
    });
    topology.face_samples = samples.into();
    topology
}

/// The top of the block is at z = 10. The second surface leaves that plane in
/// its second span.
#[test]
fn an_edge_of_a_face_in_the_plane_of_a_flat_spline_face_is_not_plain() {
    let low = [[60.0, 0.0, 10.0], [60.0, 30.0, 10.0]];
    let far = [[80.0, 0.0, 10.0], [80.0, 30.0, 10.0]];
    let risen = [[90.0, 0.0, 15.0], [90.0, 30.0, 15.0]];
    let flat = block_beside(spline(&[low, far], &ONE_SPAN));
    assert_eq!(plain(&flat, 4), [0, 1]);
    let flat_part = block_beside(spline(&[low, far, risen], &[0.0, 0.0, 1.0, 2.0, 2.0]));
    assert_eq!(plain(&flat_part, 4), [0, 1]);
}

#[test]
fn a_spline_face_with_one_pole_off_the_plane_leaves_the_edges_plain() {
    let low = [[60.0, 0.0, 10.0], [60.0, 30.0, 10.0]];
    let bent = [[80.0, 0.0, 10.0], [80.0, 30.0, 11.0]];
    let state = block_beside(spline(&[low, bent], &ONE_SPAN));
    assert_eq!(plain(&state, 4), [0, 1, 2, 3]);
}

/// Each other face of the block has an edge on its top.
#[test]
fn an_edge_of_a_support_face_that_is_a_flat_spline_is_not_plain() {
    let mut topology = prism(&BLOCK);
    let mut samples = topology.face_samples.to_vec();
    samples[2].surface = spline(
        &[
            [[40.0, 0.0, 10.0], [40.0, 30.0, 10.0]],
            [[0.0, 0.0, 10.0], [0.0, 30.0, 10.0]],
        ],
        &ONE_SPAN,
    );
    topology.face_samples = samples.into();
    assert!(plain(&topology, 4).is_empty());
}

/// A boundary edge on a curved face can leave the hull of its ends.
#[test]
fn an_edge_of_a_face_beside_a_curved_face_is_not_plain() {
    let mut topology = prism(&BLOCK);
    let mut samples = topology.face_samples.iter().cloned().collect::<Vec<_>>();
    samples[3].surface = HistoricalFaceSurface::Cylinder(
        CylinderSurface::try_new(
            Point3::new(5.0, 0.0, 5.0),
            Vector3::new(0.0, 1.0, 0.0),
            Vector3::new(1.0, 0.0, 0.0),
            5.0,
        )
        .unwrap(),
    );
    topology.face_samples = samples.into();
    assert!(plain(&topology, 12).is_empty());
}

/// The face sense of an open shell names no outside.
#[test]
fn an_edge_of_an_open_shell_is_not_plain() {
    let mut topology = prism(&BLOCK);
    let near = i64::try_from(BLOCK.len()).unwrap();
    topology.coedge_topology = topology
        .coedge_topology
        .iter()
        .filter(|coedge| coedge.owner_loop != near)
        .cloned()
        .collect::<Vec<_>>()
        .into();
    topology.shell_faces = vec![AsmHistoricalRelation {
        owner_ref: 0,
        member_refs: (0..=near + 1).filter(|face| *face != near).collect(),
    }]
    .into();
    assert!(plain(&topology, 12).is_empty());
    topology = prism(&BLOCK);
    topology.shell_faces = Vec::new().into();
    assert!(plain(&topology, 12).is_empty());
}

/// A solid of revolution about z. Edge `i` is the circle of radius `radius` at
/// height `z` of `circles[i]`, and face `f` has the edges of `faces[f]`, one
/// loop for each.
fn turned(
    circles: &[[f64; 2]],
    faces: &[(HistoricalFaceSurface, &[i64])],
) -> AsmHistoricalTopology {
    let id = |index: usize| i64::try_from(index).unwrap();
    let mut coedges = Vec::new();
    let mut loops = Vec::new();
    for (face, (_, edges)) in faces.iter().enumerate() {
        let mut own = Vec::new();
        for edge in *edges {
            let owner_loop = id(coedges.len());
            coedges.push(AsmHistoricalCoedge {
                coedge: owner_loop,
                owner_loop,
                edge: *edge,
                next: 0,
                previous: 0,
                radial_next: 0,
            });
            own.push(owner_loop);
        }
        loops.push(AsmHistoricalRelation {
            owner_ref: id(face),
            member_refs: own,
        });
    }
    let bindings = |count: usize, first: i64| {
        (0..count)
            .map(|entity| AsmHistoricalCarrierBinding {
                entity: id(entity),
                carrier: first + id(entity),
            })
            .collect::<Vec<_>>()
    };
    AsmHistoricalTopology {
        faces: (0..faces.len()).map(id).collect(),
        coedge_topology: coedges.into(),
        face_loops: loops.into(),
        shell_faces: vec![AsmHistoricalRelation {
            owner_ref: 0,
            member_refs: (0..faces.len()).map(id).collect(),
        }]
        .into(),
        face_samples: faces
            .iter()
            .enumerate()
            .map(|(face, (surface, _))| AsmHistoricalFaceSample {
                face: id(face),
                surface: surface.clone(),
                reversed: false,
            })
            .collect::<Vec<_>>()
            .into(),
        face_surfaces: bindings(faces.len(), 500).into(),
        edge_vertices: (0..circles.len())
            .map(|edge| AsmHistoricalEdge {
                edge: id(edge),
                start_vertex: id(edge),
                end_vertex: id(edge),
            })
            .collect::<Vec<_>>()
            .into(),
        vertex_points: bindings(circles.len(), 0).into(),
        point_positions: circles
            .iter()
            .enumerate()
            .map(|(point, [radius, z])| AsmHistoricalPoint {
                point: id(point),
                position: Point3::new(*radius, 0.0, *z),
            })
            .collect::<Vec<_>>()
            .into(),
        edge_samples: circles
            .iter()
            .enumerate()
            .map(|(edge, [radius, z])| AsmHistoricalEdgeSample {
                edge: id(edge),
                interior: Point3::new(-radius, 0.0, *z),
                tangent: None,
                bounds: None,
                carrier: None,
            })
            .collect::<Vec<_>>()
            .into(),
        ..AsmHistoricalTopology::default()
    }
}

/// The plane face at height `z` with the outward normal `up` along z.
fn flat(z: f64, up: f64) -> HistoricalFaceSurface {
    HistoricalFaceSurface::Plane(
        PlaneSurface::try_new(
            Point3::new(0.0, 0.0, z),
            Vector3::new(0.0, 0.0, up),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .unwrap(),
    )
}

/// The cylinder of `radius` about an axis along `axis` through the origin.
fn round(radius: f64, axis: Vector3) -> HistoricalFaceSurface {
    let across = Vector3::new(0.0, 1.0, 0.0);
    HistoricalFaceSurface::Cylinder(
        CylinderSurface::try_new(Point3::new(0.0, 0.0, 0.0), axis, across, radius).unwrap(),
    )
}

const Z: Vector3 = Vector3 {
    x: 0.0,
    y: 0.0,
    z: 1.0,
};

/// A boss of radius 5 from height 0 to 10 on a disk of radius 20 from height -4
/// to 0. Edge 1 is the concave circle at the foot of the boss.
pub(in crate::history::input_states) fn boss() -> AsmHistoricalTopology {
    turned(
        &[[5.0, 10.0], [5.0, 0.0], [20.0, 0.0], [20.0, -4.0]],
        &[
            (flat(10.0, 1.0), &[0]),
            (round(5.0, Z), &[0, 1]),
            (flat(0.0, 1.0), &[1, 2]),
            (round(20.0, Z), &[2, 3]),
            (flat(-4.0, -1.0), &[3]),
        ],
    )
}

/// The edges 0 to `count` that are rims in `topology`.
fn rims(topology: &AsmHistoricalTopology, count: i64) -> Vec<i64> {
    let index = PlainEdges::new(topology);
    (0..count)
        .filter(|edge| index.contains_rim(*edge))
        .collect()
}

#[test]
fn the_convex_circles_of_a_boss_are_rims() {
    assert_eq!(rims(&boss(), 4), [0, 2, 3]);
    assert!(plain(&boss(), 4).is_empty());
}

/// A bore of radius 5 through a disk: both of its ends are convex.
#[test]
fn the_ends_of_a_bore_are_rims() {
    let tube = turned(
        &[[5.0, 10.0], [5.0, 0.0], [20.0, 10.0], [20.0, 0.0]],
        &[
            (flat(10.0, 1.0), &[0, 2]),
            (flat(0.0, -1.0), &[1, 3]),
            (round(5.0, Z), &[0, 1]),
            (round(20.0, Z), &[2, 3]),
        ],
    );
    assert_eq!(rims(&tube, 4), [0, 1, 2, 3]);
}

#[test]
fn an_edge_of_a_block_is_no_rim() {
    assert!(rims(&prism(&BLOCK), 12).is_empty());
}

#[test]
fn an_arc_is_no_rim() {
    let mut topology = boss();
    let mut edges = topology.edge_vertices.to_vec();
    edges[0].end_vertex = 1;
    topology.edge_vertices = edges.into();
    assert_eq!(rims(&topology, 4), [2, 3]);
}

/// The circle of an oblique cylinder in a plane is an ellipse.
#[test]
fn an_edge_beside_an_oblique_cylinder_is_no_rim() {
    let mut topology = boss();
    let mut samples = topology.face_samples.to_vec();
    samples[1].surface = round(5.0, Vector3::new(0.6, 0.0, 0.8));
    topology.face_samples = samples.into();
    assert_eq!(rims(&topology, 4), [2, 3]);
}

/// Face 1 is the cylinder of the boss. Another face shares its surface.
#[test]
fn an_edge_of_a_shared_cylinder_is_no_rim() {
    let mut topology = boss();
    let mut surfaces = topology.face_surfaces.to_vec();
    surfaces.push(AsmHistoricalCarrierBinding {
        entity: 99,
        carrier: surfaces[1].carrier,
    });
    topology.face_surfaces = surfaces.into();
    assert_eq!(rims(&topology, 4), [2, 3]);
}

/// Face 99 lies in the plane of the top of the boss.
#[test]
fn an_edge_of_a_plane_face_that_shares_its_plane_is_no_rim() {
    let mut topology = boss();
    topology.faces.push(99);
    let mut samples = topology.face_samples.to_vec();
    samples.push(AsmHistoricalFaceSample {
        face: 99,
        surface: flat(10.0, 1.0),
        reversed: false,
    });
    topology.face_samples = samples.into();
    assert_eq!(rims(&topology, 4), [2, 3]);
}

#[test]
fn no_edge_is_a_rim_beside_an_unread_face_or_in_an_open_shell() {
    let mut unread = boss();
    unread.faces.push(99);
    assert!(rims(&unread, 4).is_empty());
    let mut open = boss();
    open.shell_faces = Vec::new().into();
    assert!(rims(&open, 4).is_empty());
}

/// Without a point between its ends, the far edge of a cylinder does not show
/// on which side of the plane the cylinder lies.
#[test]
fn an_edge_beside_an_unsampled_edge_is_no_rim() {
    let mut topology = boss();
    topology.edge_samples = topology
        .edge_samples
        .iter()
        .filter(|sample| sample.edge != 1)
        .cloned()
        .collect::<Vec<_>>()
        .into();
    assert_eq!(rims(&topology, 4), [2, 3]);
}
