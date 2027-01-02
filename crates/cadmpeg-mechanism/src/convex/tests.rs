// SPDX-License-Identifier: Apache-2.0
use std::f64::consts::TAU;

use cadmpeg_core::convert::{f32_from_f64, f64_from_index};
use cadmpeg_ir::math::{array, Point3};

use super::hull::{convex_hull_volume, signed_volume};
use super::{decompose_indexed_mesh, measure_triangles, ConvexPiece, MeshDecomposition};

const MM: f64 = 1e-3;

fn decompose_piece(mesh: &ConvexPiece) -> MeshDecomposition {
    decompose_indexed_mesh(&mesh.vertices, &mesh.triangles)
}

/// Builds a closed outward-oriented axis-aligned box `[min, max]` as triangles.
fn box_triangles(min: [f64; 3], max: [f64; 3]) -> Vec<[Point3; 3]> {
    let [x0, y0, z0] = min;
    let [x1, y1, z1] = max;
    let v = [
        Point3::new(x0, y0, z0), // 0
        Point3::new(x1, y0, z0), // 1
        Point3::new(x1, y1, z0), // 2
        Point3::new(x0, y1, z0), // 3
        Point3::new(x0, y0, z1), // 4
        Point3::new(x1, y0, z1), // 5
        Point3::new(x1, y1, z1), // 6
        Point3::new(x0, y1, z1), // 7
    ];
    let faces = [
        [0, 3, 2],
        [0, 2, 1], // z0 (-z)
        [4, 5, 6],
        [4, 6, 7], // z1 (+z)
        [0, 1, 5],
        [0, 5, 4], // y0 (-y)
        [2, 3, 7],
        [2, 7, 6], // y1 (+y)
        [0, 4, 7],
        [0, 7, 3], // x0 (-x)
        [1, 2, 6],
        [1, 6, 5], // x1 (+x)
    ];
    faces.into_iter().map(|tri| tri.map(|i| v[i])).collect()
}

/// Converts triangles in millimetres into an indexed mesh in metres.
fn mesh_from_mm_triangles(tris: &[[Point3; 3]]) -> ConvexPiece {
    let mut vertices = Vec::new();
    let mut triangles = Vec::new();
    let mut map = std::collections::HashMap::new();
    for corners in tris {
        let mut tri = [0_u32; 3];
        for (slot, corner) in tri.iter_mut().zip(corners) {
            let v = [
                f32_from_f64(corner.x * MM).unwrap() + 0.0,
                f32_from_f64(corner.y * MM).unwrap() + 0.0,
                f32_from_f64(corner.z * MM).unwrap() + 0.0,
            ];
            let key = v.map(f32::to_bits);
            *slot = *map.entry(key).or_insert_with(|| {
                let idx = u32::try_from(vertices.len()).unwrap();
                vertices.push(v);
                idx
            });
        }
        triangles.push(tri);
    }
    ConvexPiece {
        vertices,
        triangles,
    }
}

/// Open box matching `corpus/f3d/shell_one_face.f3d`: 40 x 30 x 20 mm with 2 mm
/// walls and open +Z top.
fn open_box_mm(width: f64, depth: f64, height: f64, wall: f64) -> Vec<[Point3; 3]> {
    let verts = [
        // Outer bottom (0..4)
        Point3::new(0.0, 0.0, 0.0),
        Point3::new(width, 0.0, 0.0),
        Point3::new(width, depth, 0.0),
        Point3::new(0.0, depth, 0.0),
        // Outer top (4..8)
        Point3::new(0.0, 0.0, height),
        Point3::new(width, 0.0, height),
        Point3::new(width, depth, height),
        Point3::new(0.0, depth, height),
        // Inner floor (8..12)
        Point3::new(wall, wall, wall),
        Point3::new(width - wall, wall, wall),
        Point3::new(width - wall, depth - wall, wall),
        Point3::new(wall, depth - wall, wall),
        // Inner top rim (12..16)
        Point3::new(wall, wall, height),
        Point3::new(width - wall, wall, height),
        Point3::new(width - wall, depth - wall, height),
        Point3::new(wall, depth - wall, height),
    ];
    let quads = [
        // Outer bottom (-z)
        [0, 3, 2, 1],
        // Outer walls
        [0, 1, 5, 4], // y = 0 (-y)
        [1, 2, 6, 5], // x = width (+x)
        [2, 3, 7, 6], // y = depth (+y)
        [3, 0, 4, 7], // x = 0 (-x)
        // Top rim (+z)
        [4, 5, 13, 12],
        [5, 6, 14, 13],
        [6, 7, 15, 14],
        [7, 4, 12, 15],
        // Inner walls (normals point into cavity)
        [12, 13, 9, 8],
        [13, 14, 10, 9],
        [14, 15, 11, 10],
        [15, 12, 8, 11],
        // Inner floor (+z)
        [8, 9, 10, 11],
    ];
    let mut tris = Vec::new();
    for [q0, q1, q2, q3] in quads {
        tris.push([verts[q0], verts[q1], verts[q2]]);
        tris.push([verts[q0], verts[q2], verts[q3]]);
    }
    tris
}

/// Extrudes a closed 2D CCW polygon `(x, y)` from `z0` to `z1` into a closed
/// watertight 3D triangle mesh (for L-brackets, U-channels, etc.).
fn extrude_ccw_polygon_mm(
    poly: &[[f64; 2]],
    z0: f64,
    z1: f64,
    cap_tris: &[[usize; 3]],
) -> Vec<[Point3; 3]> {
    let n = poly.len();
    let bot: Vec<Point3> = poly.iter().map(|&[x, y]| Point3::new(x, y, z0)).collect();
    let top: Vec<Point3> = poly.iter().map(|&[x, y]| Point3::new(x, y, z1)).collect();
    let mut tris = Vec::new();
    for &[a, b, c] in cap_tris {
        tris.push([top[a], top[b], top[c]]);
        tris.push([bot[a], bot[c], bot[b]]);
    }
    for i in 0..n {
        let j = (i + 1) % n;
        tris.push([bot[i], bot[j], top[j]]);
        tris.push([bot[i], top[j], top[i]]);
    }
    tris
}

/// Closed convex cylinder along Z.
fn cylinder_mm(radius: f64, height: f64, segs: usize) -> Vec<[Point3; 3]> {
    let mut tris = Vec::new();
    let nf = f64_from_index(segs).unwrap();
    let ring = |z: f64| -> Vec<Point3> {
        (0..segs)
            .map(|i| {
                let a = TAU * f64_from_index(i).unwrap() / nf;
                Point3::new(radius * a.cos(), radius * a.sin(), z)
            })
            .collect()
    };
    let bot = ring(0.0);
    let top = ring(height);
    let c_bot = Point3::new(0.0, 0.0, 0.0);
    let c_top = Point3::new(0.0, 0.0, height);
    for i in 0..segs {
        let j = (i + 1) % segs;
        tris.push([c_bot, bot[j], bot[i]]);
        tris.push([c_top, top[i], top[j]]);
        tris.push([bot[i], bot[j], top[j]]);
        tris.push([bot[i], top[j], top[i]]);
    }
    tris
}

/// Closed hollow cylindrical cup (open +Z top, floor thickness `floor`).
fn hollow_cup_mm(r_out: f64, r_in: f64, height: f64, floor: f64, segs: usize) -> Vec<[Point3; 3]> {
    let nf = f64_from_index(segs).unwrap();
    let ring = |radius: f64, z_coord: f64| -> Vec<Point3> {
        (0..segs)
            .map(|step| {
                let angle = TAU * f64_from_index(step).unwrap() / nf;
                Point3::new(radius * angle.cos(), radius * angle.sin(), z_coord)
            })
            .collect()
    };
    let out_bot = ring(r_out, 0.0);
    let out_top = ring(r_out, height);
    let in_bot = ring(r_in, floor);
    let in_top = ring(r_in, height);
    let c_bot = Point3::new(0.0, 0.0, 0.0);
    let c_floor = Point3::new(0.0, 0.0, floor);

    let mut tris = Vec::new();
    for idx in 0..segs {
        let next = (idx + 1) % segs;
        // Outer bottom (-z)
        tris.push([c_bot, out_bot[next], out_bot[idx]]);
        // Outer side
        tris.push([out_bot[idx], out_bot[next], out_top[next]]);
        tris.push([out_bot[idx], out_top[next], out_top[idx]]);
        // Top rim (+z)
        tris.push([out_top[idx], out_top[next], in_top[next]]);
        tris.push([out_top[idx], in_top[next], in_top[idx]]);
        // Inner side (normals point inward)
        tris.push([in_top[idx], in_top[next], in_bot[next]]);
        tris.push([in_top[idx], in_bot[next], in_bot[idx]]);
        // Inner floor (+z)
        tris.push([c_floor, in_bot[idx], in_bot[next]]);
    }
    tris
}

/// Closed hollow cylindrical pipe / ring (open at both ends).
fn hollow_ring_mm(r_out: f64, r_in: f64, height: f64, segs: usize) -> Vec<[Point3; 3]> {
    let nf = f64_from_index(segs).unwrap();
    let ring = |radius: f64, z_coord: f64| -> Vec<Point3> {
        (0..segs)
            .map(|step| {
                let angle = TAU * f64_from_index(step).unwrap() / nf;
                Point3::new(radius * angle.cos(), radius * angle.sin(), z_coord)
            })
            .collect()
    };
    let out_bot = ring(r_out, 0.0);
    let out_top = ring(r_out, height);
    let in_bot = ring(r_in, 0.0);
    let in_top = ring(r_in, height);

    let mut tris = Vec::new();
    for idx in 0..segs {
        let next = (idx + 1) % segs;
        // Outer side
        tris.push([out_bot[idx], out_bot[next], out_top[next]]);
        tris.push([out_bot[idx], out_top[next], out_top[idx]]);
        // Top rim (+z)
        tris.push([out_top[idx], out_top[next], in_top[next]]);
        tris.push([out_top[idx], in_top[next], in_top[idx]]);
        // Inner side
        tris.push([in_top[idx], in_top[next], in_bot[next]]);
        tris.push([in_top[idx], in_bot[next], in_bot[idx]]);
        // Bottom rim (-z)
        tris.push([in_bot[idx], in_bot[next], out_bot[next]]);
        tris.push([in_bot[idx], out_bot[next], out_bot[idx]]);
    }
    tris
}

/// Exact distance from `point` to 3D triangle `(v0, v1, v2)` (Ericson).
fn point_triangle_distance(point: [f64; 3], v0: [f64; 3], v1: [f64; 3], v2: [f64; 3]) -> f64 {
    let ab = array::sub(v1, v0);
    let ac = array::sub(v2, v0);
    let ap = array::sub(point, v0);
    let d1 = array::dot(ab, ap);
    let d2 = array::dot(ac, ap);
    if d1 <= 0.0 && d2 <= 0.0 {
        return array::norm(ap);
    }
    let bp = array::sub(point, v1);
    let d3 = array::dot(ab, bp);
    let d4 = array::dot(ac, bp);
    if d3 >= 0.0 && d4 <= d3 {
        return array::norm(bp);
    }
    let vc = d1 * d4 - d3 * d2;
    if vc <= 0.0 && d1 >= 0.0 && d3 <= 0.0 {
        let bary_v = d1 / (d1 - d3);
        let closest = array::add(v0, array::scale(ab, bary_v));
        return array::norm(array::sub(point, closest));
    }
    let cp = array::sub(point, v2);
    let d5 = array::dot(ab, cp);
    let d6 = array::dot(ac, cp);
    if d6 >= 0.0 && d5 <= d6 {
        return array::norm(cp);
    }
    let vb = d5 * d2 - d1 * d6;
    if vb <= 0.0 && d2 >= 0.0 && d6 <= 0.0 {
        let bary_w = d2 / (d2 - d6);
        let closest = array::add(v0, array::scale(ac, bary_w));
        return array::norm(array::sub(point, closest));
    }
    let va = d3 * d6 - d5 * d4;
    if va <= 0.0 && (d4 - d3) >= 0.0 && (d5 - d6) >= 0.0 {
        let bary_w = (d4 - d3) / ((d4 - d3) + (d5 - d6));
        let closest = array::add(v1, array::scale(array::sub(v2, v1), bary_w));
        return array::norm(array::sub(point, closest));
    }
    let denom = 1.0 / (va + vb + vc);
    let bary_v = vb * denom;
    let bary_w = vc * denom;
    let closest = array::add(
        v0,
        array::add(array::scale(ab, bary_v), array::scale(ac, bary_w)),
    );
    array::norm(array::sub(point, closest))
}

/// Exact signed distance from `point` to an outward-oriented closed convex
/// polyhedron `mesh` (negative inside, zero on boundary, positive outside).
fn signed_distance_to_convex_mesh(point: [f64; 3], mesh: &ConvexPiece) -> f64 {
    let mut inside = true;
    let mut min_dist = f64::INFINITY;
    for &[ia, ib, ic] in &mesh.triangles {
        let a = mesh.vertices[usize::try_from(ia).unwrap()].map(f64::from);
        let b = mesh.vertices[usize::try_from(ib).unwrap()].map(f64::from);
        let c = mesh.vertices[usize::try_from(ic).unwrap()].map(f64::from);
        let normal = array::cross(array::sub(b, a), array::sub(c, a));
        let len = array::norm(normal);
        if len > 0.0 {
            let signed = array::dot(normal, array::sub(point, a)) / len;
            if signed > 0.0 {
                inside = false;
            }
        }
        let d = point_triangle_distance(point, a, b, c);
        if d < min_dist {
            min_dist = d;
        }
    }
    if inside {
        -min_dist
    } else {
        min_dist
    }
}

/// Minimum signed distance from `point` to the union of convex `pieces`.
fn union_distance(point: [f64; 3], pieces: &[ConvexPiece]) -> f64 {
    pieces
        .iter()
        .map(|piece| signed_distance_to_convex_mesh(point, piece))
        .fold(f64::INFINITY, f64::min)
}

/// Verifies every piece is closed, outward-oriented, finite, and convex.
fn assert_valid_convex_pieces(pieces: &[ConvexPiece]) -> f64 {
    assert!(!pieces.is_empty());
    let budget = cadmpeg_core::decode::WorkBudget::new(1_000_000);
    let mut total_vol = 0.0;
    for piece in pieces {
        assert!(piece.triangles.len() >= 4, "piece too small: {piece:?}");
        let verts: Vec<[f64; 3]> = piece.vertices.iter().map(|v| v.map(f64::from)).collect();
        let tris: Vec<[usize; 3]> = piece
            .triangles
            .iter()
            .map(|t| t.map(|i| usize::try_from(i).unwrap()))
            .collect();
        let vol = signed_volume(&verts, &tris).expect("piece volume");
        assert!(vol > 0.0, "piece must be outward-oriented: {vol}");
        let hull_vol = convex_hull_volume(&verts, &budget).expect("piece hull");
        assert!(
            hull_vol <= vol * 1.01,
            "piece must be convex: vol={vol} hull={hull_vol}"
        );
        total_vol += vol;
    }
    total_vol
}

#[test]
fn convex_solids_are_not_concave_and_stay_unsplit() {
    let box_tris = box_triangles([0.0, 0.0, 0.0], [40.0, 30.0, 20.0]);
    let box_c = measure_triangles(&box_tris).expect("box concavity");
    assert!((box_c.mesh_volume - 24_000.0).abs() < 1e-6);
    assert!((box_c.hull_volume - 24_000.0).abs() < 1e-6);
    assert!(!box_c.is_concave());
    assert!(matches!(
        decompose_piece(&mesh_from_mm_triangles(&box_tris)),
        MeshDecomposition::AlreadyConvex
    ));

    let cyl_tris = cylinder_mm(10.0, 25.0, 32);
    let cyl_c = measure_triangles(&cyl_tris).expect("cylinder concavity");
    assert!(!cyl_c.is_concave(), "{cyl_c:?}");
    assert!(matches!(
        decompose_piece(&mesh_from_mm_triangles(&cyl_tris)),
        MeshDecomposition::AlreadyConvex
    ));
}

#[test]
fn open_box_decomposes_into_exact_walls_and_floor_for_ball_drop() {
    let tris = open_box_mm(40.0, 30.0, 20.0, 2.0);
    let c = measure_triangles(&tris).expect("open box concavity");
    assert!((c.mesh_volume - 7_152.0).abs() < 1e-5, "{c:?}");
    assert!((c.hull_volume - 24_000.0).abs() < 1e-5, "{c:?}");
    assert!(c.is_concave());

    let mesh = mesh_from_mm_triangles(&tris);
    let MeshDecomposition::Pieces(pieces) = decompose_piece(&mesh) else {
        panic!("expected convex decomposition");
    };
    assert_eq!(pieces.len(), 5, "floor + 4 walls");
    let total_vol = assert_valid_convex_pieces(&pieces);
    assert!(
        (total_vol - 7_152.0 * MM * MM * MM).abs() < 1e-9,
        "exact volume conservation: {total_vol}"
    );

    // Drop a 5 mm radius ball at (20 mm, 15 mm, z) down into the cavity.
    let r = 5.0 * MM;
    for z_mm in [40.0, 24.6, 20.0, 15.0, 10.0, 7.2] {
        let d = union_distance([20.0 * MM, 15.0 * MM, z_mm * MM], &pieces);
        assert!(
            d > r,
            "ball at z={z_mm} mm must not collide with cavity (dist={d}, r={r})"
        );
    }
    // Resting on the 2 mm floor -> center at z = 7.0 mm.
    let at_floor = union_distance([20.0 * MM, 15.0 * MM, 7.0 * MM], &pieces);
    assert!(
        (at_floor - r).abs() < 1e-5,
        "ball should touch floor at z=7 mm (dist={at_floor}, r={r})"
    );
    // Lateral wall clearance: x in [2 + 5, 38 - 5] = [7, 33] mm.
    assert!(union_distance([7.2 * MM, 15.0 * MM, 10.0 * MM], &pieces) > r);
    assert!(union_distance([6.8 * MM, 15.0 * MM, 10.0 * MM], &pieces) < r);
    assert!(union_distance([32.8 * MM, 15.0 * MM, 10.0 * MM], &pieces) > r);
    assert!(union_distance([33.2 * MM, 15.0 * MM, 10.0 * MM], &pieces) < r);
}

#[test]
fn l_bracket_and_u_channel_decompose_cleanly() {
    // L-bracket in XY: [0,20]x[0,5] union [0,5]x[0,20], extruded z in [0,10].
    let l_poly = [
        [0.0, 0.0],
        [20.0, 0.0],
        [20.0, 5.0],
        [5.0, 5.0],
        [5.0, 20.0],
        [0.0, 20.0],
    ];
    let l_tris = extrude_ccw_polygon_mm(
        &l_poly,
        0.0,
        10.0,
        &[[0, 1, 2], [0, 2, 3], [0, 3, 4], [0, 4, 5]],
    );
    let l_conc = measure_triangles(&l_tris).expect("L concavity");
    assert!(l_conc.is_concave(), "{l_conc:?}");
    let MeshDecomposition::Pieces(l_pieces) = decompose_piece(&mesh_from_mm_triangles(&l_tris))
    else {
        panic!("expected L decomposition");
    };
    assert_eq!(l_pieces.len(), 2);
    let l_vol = assert_valid_convex_pieces(&l_pieces);
    assert!((l_vol - 1_750.0 * MM * MM * MM).abs() < 1e-9);
    // Point in the open L cutout (15, 15, 5) is well outside all pieces.
    assert!(union_distance([15.0 * MM, 15.0 * MM, 5.0 * MM], &l_pieces) > 9.0 * MM);

    // U-channel: 20x20 with central 10x15 cutout (base y in [0,5], walls x in [0,5] & [15,20]).
    let u_poly = [
        [0.0, 0.0],
        [20.0, 0.0],
        [20.0, 20.0],
        [15.0, 20.0],
        [15.0, 5.0],
        [5.0, 5.0],
        [5.0, 20.0],
        [0.0, 20.0],
    ];
    let u_caps = [
        [0, 1, 4],
        [0, 4, 5],
        [1, 2, 3],
        [1, 3, 4],
        [0, 5, 6],
        [0, 6, 7],
    ];
    let u_tris = extrude_ccw_polygon_mm(&u_poly, 0.0, 10.0, &u_caps);
    let u_conc = measure_triangles(&u_tris).expect("U concavity");
    assert!(u_conc.is_concave(), "{u_conc:?}");
    let MeshDecomposition::Pieces(u_pieces) = decompose_piece(&mesh_from_mm_triangles(&u_tris))
    else {
        panic!("expected U decomposition");
    };
    assert_eq!(u_pieces.len(), 3);
    let u_vol = assert_valid_convex_pieces(&u_pieces);
    assert!((u_vol - 2_500.0 * MM * MM * MM).abs() < 1e-9);
    // Center of slot (10, 14, 5) is 5 mm away from both walls.
    assert!(union_distance([10.0 * MM, 14.0 * MM, 5.0 * MM], &u_pieces) > 4.9 * MM);
}

#[test]
fn curved_hollow_cup_and_ring_keep_cavities_open() {
    // Cup: outer R=20 mm, inner r=16 mm, height=30 mm, floor=2 mm.
    let cup_tris = hollow_cup_mm(20.0, 16.0, 30.0, 2.0, 32);
    let cup_conc = measure_triangles(&cup_tris).expect("cup concavity");
    assert!(cup_conc.is_concave(), "{cup_conc:?}");
    let MeshDecomposition::Pieces(cup_pieces) = decompose_piece(&mesh_from_mm_triangles(&cup_tris))
    else {
        panic!("expected cup decomposition");
    };
    assert!((5..=32).contains(&cup_pieces.len()));
    let _ = assert_valid_convex_pieces(&cup_pieces);
    // A 5 mm radius ball drops freely down the cup axis to the 2 mm floor (z = 7 mm).
    let r = 5.0 * MM;
    for z_mm in [35.0, 25.0, 15.0, 10.0, 7.2] {
        let d = union_distance([0.0, 0.0, z_mm * MM], &cup_pieces);
        assert!(d > r, "cup cavity blocked at z={z_mm} mm: d={d}");
    }
    let at_floor = union_distance([0.0, 0.0, 7.0 * MM], &cup_pieces);
    assert!(
        (at_floor - r).abs() < 1e-4,
        "cup floor at z=7 mm: {at_floor}"
    );

    // Through-hole ring: outer R=20 mm, inner r=15 mm, height=20 mm.
    let ring_tris = hollow_ring_mm(20.0, 15.0, 20.0, 32);
    let MeshDecomposition::Pieces(ring_pieces) =
        decompose_piece(&mesh_from_mm_triangles(&ring_tris))
    else {
        panic!("expected ring decomposition");
    };
    let _ = assert_valid_convex_pieces(&ring_pieces);
    // A 5 mm radius ball passes completely through the hole along the axis.
    for z_mm in [-10.0, 0.0, 5.0, 10.0, 15.0, 20.0, 30.0] {
        let d = union_distance([0.0, 0.0, z_mm * MM], &ring_pieces);
        assert!(d > r, "ring hole blocked at z={z_mm} mm: d={d}");
    }
}

#[test]
fn open_and_degenerate_meshes_fall_back_safely() {
    // Remove top face (2 triangles) from a box so it is open.
    let mut open = box_triangles([0.0, 0.0, 0.0], [10.0, 10.0, 10.0]);
    open.truncate(10);
    assert!(measure_triangles(&open).is_none());
    assert!(matches!(
        decompose_piece(&mesh_from_mm_triangles(&open)),
        MeshDecomposition::Fallback
    ));

    // Flat quad has no volume.
    let flat = ConvexPiece {
        vertices: vec![
            [0.0, 0.0, 0.0],
            [1.0, 0.0, 0.0],
            [1.0, 1.0, 0.0],
            [0.0, 1.0, 0.0],
        ],
        triangles: vec![[0, 1, 2], [0, 2, 3]],
    };
    assert!(matches!(
        decompose_piece(&flat),
        MeshDecomposition::Fallback
    ));
}
