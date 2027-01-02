// SPDX-License-Identifier: Apache-2.0
//! Exact plane clipping of closed triangle meshes with 2D planar hole capping.

use std::collections::{BTreeMap, HashMap};

use cadmpeg_core::decode::WorkBudget;
use cadmpeg_ir::math::array;

use super::hull::{bounding_box, signed_volume, surface_closure_ratio, Polyhedron};

/// Relative plane-snap tolerance against the mesh extent.
const PLANE_SNAP_TOLERANCE: f64 = 1e-6;

/// Relative 2D weld tolerance for planar cap boundary vertices.
const CAP_WELD_TOLERANCE: f64 = 1e-6;

/// Relative squared-length floor for a non-degenerate triangle cross product.
const AREA_TOLERANCE: f64 = 1e-18;

/// Maximum relative volume discrepancy allowed between parent and clipped halves.
const VOLUME_CONSERVATION_TOLERANCE: f64 = 0.02;

/// Maximum surface closure ratio permitted for each clipped half.
const CLIP_CLOSURE_LIMIT: f64 = 0.05;

/// Relative fraction of parent volume below which a half is considered empty.
const MIN_HALF_VOLUME_SHARE: f64 = 1e-4;

/// Relative 2D collinearity tolerance when testing ear triangles and loops.
const COLLINEAR_TOLERANCE: f64 = 1e-10;

/// Maximum planar cap vertices permitted during ear-clipping triangulation.
// resource-cap: MAX_CAP_VERTICES = 4
const MAX_CAP_VERTICES: usize = 8_192;

/// A cutting plane `dot(normal, p) = offset` with unit `normal`.
#[derive(Debug, Clone, Copy)]
pub(super) struct Plane {
    pub(super) normal: [f64; 3],
    pub(super) offset: f64,
}

/// The two watertight sub-meshes produced by clipping along a [`Plane`].
#[derive(Debug)]
pub(super) struct ClipResult {
    pub(super) neg: Polyhedron,
    pub(super) pos: Polyhedron,
    /// Number of hole loops in the planar cross-section cap.
    pub(super) hole_count: usize,
}

/// Clips closed outward-oriented `mesh` by `plane` into closed negative
/// (`dot(n, p) <= offset`) and positive (`dot(n, p) >= offset`) halves.
pub(super) fn clip_mesh(
    mesh: &Polyhedron,
    mesh_vol: f64,
    plane: Plane,
    budget: &WorkBudget,
) -> Option<ClipResult> {
    if !budget.charge_by(mesh.vertices.len().checked_add(mesh.triangles.len())?) {
        return None;
    }
    let (_, _, extent) = bounding_box(&mesh.vertices)?;
    let plane_eps = PLANE_SNAP_TOLERANCE * extent;
    let area_eps = AREA_TOLERANCE * extent * extent;

    let mut dists: Vec<f64> = Vec::new();
    let mut sides: Vec<i8> = Vec::new();
    let mut has_pos = false;
    let mut has_neg = false;
    let mut pool: Vec<[f64; 3]> = Vec::new();
    let mut on_plane: Vec<bool> = Vec::new();

    for &v in &mesh.vertices {
        let d = array::dot(plane.normal, v) - plane.offset;
        if !d.is_finite() {
            return None;
        }
        dists.push(d);
        if d > plane_eps {
            sides.push(1);
            has_pos = true;
            pool.push(v);
            on_plane.push(false);
        } else if d < -plane_eps {
            sides.push(-1);
            has_neg = true;
            pool.push(v);
            on_plane.push(false);
        } else {
            sides.push(0);
            pool.push(array::sub(v, array::scale(plane.normal, d)));
            on_plane.push(true);
        }
    }
    if !has_pos || !has_neg {
        return None;
    }

    let mut cut_cache: HashMap<(usize, usize), usize> = HashMap::new();
    let mut neg_tris: Vec<[usize; 3]> = Vec::new();
    let mut pos_tris: Vec<[usize; 3]> = Vec::new();

    for &[i0, i1, i2] in &mesh.triangles {
        let tri_sides = [sides[i0], sides[i1], sides[i2]];
        if tri_sides == [0, 0, 0] {
            let normal = array::cross(
                array::sub(pool[i1], pool[i0]),
                array::sub(pool[i2], pool[i0]),
            );
            if array::norm(normal) <= area_eps {
                continue;
            }
            if array::dot(normal, plane.normal) > 0.0 {
                neg_tris.push([i0, i1, i2]);
            } else {
                pos_tris.push([i0, i1, i2]);
            }
            continue;
        }
        if tri_sides[0] >= 0 && tri_sides[1] >= 0 && tri_sides[2] >= 0 {
            pos_tris.push([i0, i1, i2]);
            continue;
        }
        if tri_sides[0] <= 0 && tri_sides[1] <= 0 && tri_sides[2] <= 0 {
            neg_tris.push([i0, i1, i2]);
            continue;
        }

        // Rotate cyclically so vertex 0 is the lone side or the on-plane vertex.
        let (v0, v1, v2) = if tri_sides[0] == 0 {
            (i0, i1, i2)
        } else if tri_sides[1] == 0 {
            (i1, i2, i0)
        } else if tri_sides[2] == 0 {
            (i2, i0, i1)
        } else if tri_sides[0] != tri_sides[1] && tri_sides[0] != tri_sides[2] {
            (i0, i1, i2)
        } else if tri_sides[1] != tri_sides[0] && tri_sides[1] != tri_sides[2] {
            (i1, i2, i0)
        } else {
            (i2, i0, i1)
        };

        let side0 = sides[v0];
        if side0 == 0 {
            let mid = edge_cut(v1, v2, &dists, &mut pool, &mut on_plane, &mut cut_cache)?;
            if sides[v1] > 0 {
                pos_tris.push([v0, v1, mid]);
                neg_tris.push([v0, mid, v2]);
            } else {
                neg_tris.push([v0, v1, mid]);
                pos_tris.push([v0, mid, v2]);
            }
        } else {
            let mid01 = edge_cut(v0, v1, &dists, &mut pool, &mut on_plane, &mut cut_cache)?;
            let mid20 = edge_cut(v2, v0, &dists, &mut pool, &mut on_plane, &mut cut_cache)?;
            if side0 > 0 {
                pos_tris.push([v0, mid01, mid20]);
                neg_tris.push([mid01, v1, v2]);
                neg_tris.push([mid01, v2, mid20]);
            } else {
                neg_tris.push([v0, mid01, mid20]);
                pos_tris.push([mid01, v1, v2]);
                pos_tris.push([mid01, v2, mid20]);
            }
        }
    }

    let (neg_cap, neg_holes) = cap_side(&pool, &on_plane, &neg_tris, plane.normal, extent, budget)?;
    let (pos_cap, pos_holes) = cap_side(
        &pool,
        &on_plane,
        &pos_tris,
        array::scale(plane.normal, -1.0),
        extent,
        budget,
    )?;
    neg_tris.extend(neg_cap);
    pos_tris.extend(pos_cap);

    let neg = compact_polyhedron(&pool, &neg_tris);
    let pos = compact_polyhedron(&pool, &pos_tris);
    if neg.triangles.len() < 4 || pos.triangles.len() < 4 {
        return None;
    }

    let vol_neg = signed_volume(&neg.vertices, &neg.triangles)?;
    let vol_pos = signed_volume(&pos.vertices, &pos.triangles)?;
    if vol_neg <= MIN_HALF_VOLUME_SHARE * mesh_vol || vol_pos <= MIN_HALF_VOLUME_SHARE * mesh_vol {
        return None;
    }
    if ((vol_neg + vol_pos) - mesh_vol).abs() > VOLUME_CONSERVATION_TOLERANCE * mesh_vol {
        return None;
    }
    let close_neg = surface_closure_ratio(&neg.vertices, &neg.triangles)?;
    let close_pos = surface_closure_ratio(&pos.vertices, &pos.triangles)?;
    if close_neg > CLIP_CLOSURE_LIMIT || close_pos > CLIP_CLOSURE_LIMIT {
        return None;
    }

    Some(ClipResult {
        neg,
        pos,
        hole_count: neg_holes.max(pos_holes),
    })
}

/// Deterministic intersection vertex of crossing edge `(start, end)` with the plane.
fn edge_cut(
    start: usize,
    end: usize,
    dists: &[f64],
    pool: &mut Vec<[f64; 3]>,
    on_plane: &mut Vec<bool>,
    cache: &mut HashMap<(usize, usize), usize>,
) -> Option<usize> {
    let key = if start < end {
        (start, end)
    } else {
        (end, start)
    };
    if let Some(&idx) = cache.get(&key) {
        return Some(idx);
    }
    let (lo, hi) = key;
    let d_lo = dists[lo];
    let d_hi = dists[hi];
    let denom = d_lo - d_hi;
    if !denom.is_finite() || denom.abs() <= f64::MIN_POSITIVE {
        return None;
    }
    let frac = (d_lo / denom).clamp(0.0, 1.0);
    let p_lo = pool[lo];
    let p_hi = pool[hi];
    let point = array::add(p_lo, array::scale(array::sub(p_hi, p_lo), frac));
    if !point.iter().all(|coord| coord.is_finite()) {
        return None;
    }
    let idx = pool.len();
    pool.push(point);
    on_plane.push(true);
    cache.insert(key, idx);
    Some(idx)
}

/// Compacts `tris` over `pool` into a standalone [`Polyhedron`].
fn compact_polyhedron(pool: &[[f64; 3]], tris: &[[usize; 3]]) -> Polyhedron {
    let mut remap: HashMap<usize, usize> = HashMap::new();
    let mut vertices: Vec<[f64; 3]> = Vec::new();
    let mut triangles: Vec<[usize; 3]> = Vec::new();
    for &[a, b, c] in tris {
        if a == b || b == c || c == a {
            continue;
        }
        let mut mapped = [0_usize; 3];
        for (slot, orig) in mapped.iter_mut().zip([a, b, c]) {
            if let Some(&idx) = remap.get(&orig) {
                *slot = idx;
            } else {
                let idx = vertices.len();
                vertices.push(pool[orig]);
                remap.insert(orig, idx);
                *slot = idx;
            }
        }
        triangles.push(mapped);
    }
    Polyhedron {
        vertices,
        triangles,
    }
}

/// Builds an orthonormal 2D basis `(u_axis, v_axis)` such that
/// `cross(u_axis, v_axis) == cap_normal`.
fn tangent_basis(cap_normal: [f64; 3]) -> Option<([f64; 3], [f64; 3])> {
    let helper = if cap_normal[0].abs() < 0.9 {
        [1.0, 0.0, 0.0]
    } else {
        [0.0, 1.0, 0.0]
    };
    let raw_u = array::cross(helper, cap_normal);
    let len_u = array::norm(raw_u);
    if !len_u.is_finite() || len_u <= 0.0 {
        return None;
    }
    let u_axis = array::scale(raw_u, 1.0 / len_u);
    let v_axis = array::cross(cap_normal, u_axis);
    Some((u_axis, v_axis))
}

/// Triangulates the open planar boundary of `side_tris` lying on the cut plane
/// with outward cap normal `cap_normal`. Returns `(cap_triangles, hole_count)`.
fn cap_side(
    pool: &[[f64; 3]],
    on_plane: &[bool],
    side_tris: &[[usize; 3]],
    cap_normal: [f64; 3],
    extent: f64,
    budget: &WorkBudget,
) -> Option<(Vec<[usize; 3]>, usize)> {
    let (u_axis, v_axis) = tangent_basis(cap_normal)?;
    let weld_eps = CAP_WELD_TOLERANCE * extent;
    let weld_eps_sq = weld_eps * weld_eps;
    let area_eps = AREA_TOLERANCE * extent * extent;

    let mut welder = CapWelder {
        basis: [u_axis, v_axis],
        weld_eps_sq,
        pts_2d: Vec::new(),
        rep_3d: Vec::new(),
        pool_to_2d: HashMap::new(),
    };
    let mut raw_edges: Vec<(usize, usize)> = Vec::new();

    for &[a, b, c] in side_tris {
        for (p, q) in [(a, b), (b, c), (c, a)] {
            if !on_plane[p] || !on_plane[q] || p == q {
                continue;
            }
            let ip = welder.map_or_weld(p, pool)?;
            let iq = welder.map_or_weld(q, pool)?;
            if ip != iq {
                raw_edges.push((ip, iq));
            }
        }
    }
    let pts_2d = welder.pts_2d;
    let rep_3d = welder.rep_3d;
    if raw_edges.is_empty() {
        return Some((Vec::new(), 0));
    }
    if pts_2d.len() > MAX_CAP_VERTICES {
        return None;
    }

    // Split collinear overlapping segments at any other planar vertex strictly
    // inside the segment so coplanar ledge/step boundaries cancel cleanly.
    let split_edges = split_collinear_edges(&pts_2d, &raw_edges, weld_eps, budget)?;

    // Reverse every boundary edge `(a -> b)` to cap edge `(b -> a)` and cancel
    // opposite pairs.
    let mut edge_balance: BTreeMap<(usize, usize), i32> = BTreeMap::new();
    for (a, b) in split_edges {
        if a == b {
            continue;
        }
        // Cap edge is `b -> a`.
        let (key, delta) = if b < a {
            ((b, a), 1_i32)
        } else {
            ((a, b), -1_i32)
        };
        let entry = edge_balance.entry(key).or_insert(0);
        *entry = entry.checked_add(delta)?;
    }

    let mut directed: Vec<(usize, usize)> = Vec::new();
    for ((u, v), count) in edge_balance {
        if count > 0 {
            for _ in 0..count {
                directed.push((u, v));
            }
        } else if count < 0 {
            for _ in 0..count.checked_neg()? {
                directed.push((v, u));
            }
        }
    }
    if directed.is_empty() {
        return Some((Vec::new(), 0));
    }

    let loops = trace_2d_loops(&pts_2d, &directed, budget)?;
    let mut outers: Vec<(Vec<usize>, f64)> = Vec::new();
    let mut holes: Vec<Vec<usize>> = Vec::new();

    for raw_loop in loops {
        let cleaned = simplify_collinear_loop(&pts_2d, &raw_loop, weld_eps);
        if cleaned.len() < 3 {
            continue;
        }
        let area = polygon_signed_area(&pts_2d, &cleaned);
        if area > area_eps {
            outers.push((cleaned, area));
        } else if area < -area_eps {
            holes.push(cleaned);
        }
    }
    if outers.is_empty() {
        return if holes.is_empty() {
            Some((Vec::new(), 0))
        } else {
            None
        };
    }

    // Assign each hole to the smallest-area outer loop containing it.
    let mut outer_holes: Vec<Vec<Vec<usize>>> = (0..outers.len()).map(|_| Vec::new()).collect();
    let hole_count = holes.len();
    for hole in holes {
        let probe = pts_2d[hole[0]];
        let mut best_outer: Option<(usize, f64)> = None;
        for (idx, (outer, area)) in outers.iter().enumerate() {
            if point_in_polygon(&pts_2d, outer, probe)
                && best_outer.is_none_or(|(_, best_area)| *area < best_area)
            {
                best_outer = Some((idx, *area));
            }
        }
        let (outer_idx, _) = best_outer?;
        outer_holes[outer_idx].push(hole);
    }

    let mut cap_tris: Vec<[usize; 3]> = Vec::new();
    for ((outer, _), mut my_holes) in outers.into_iter().zip(outer_holes) {
        let merged = merge_holes(&pts_2d, outer, &mut my_holes, budget)?;
        let tris_2d = ear_clip(&pts_2d, &merged, extent, budget)?;
        for [a, b, c] in tris_2d {
            let tri_3d = [rep_3d[a], rep_3d[b], rep_3d[c]];
            if tri_3d[0] != tri_3d[1] && tri_3d[1] != tri_3d[2] && tri_3d[2] != tri_3d[0] {
                cap_tris.push(tri_3d);
            }
        }
    }

    Some((cap_tris, hole_count))
}

struct CapWelder {
    basis: [[f64; 3]; 2],
    weld_eps_sq: f64,
    pts_2d: Vec<[f64; 2]>,
    rep_3d: Vec<usize>,
    pool_to_2d: HashMap<usize, usize>,
}

impl CapWelder {
    fn map_or_weld(&mut self, pool_idx: usize, pool: &[[f64; 3]]) -> Option<usize> {
        if let Some(&id) = self.pool_to_2d.get(&pool_idx) {
            return Some(id);
        }
        let p3 = pool[pool_idx];
        let p2 = [array::dot(p3, self.basis[0]), array::dot(p3, self.basis[1])];
        for (idx, &existing) in self.pts_2d.iter().enumerate() {
            let du = p2[0] - existing[0];
            let dv = p2[1] - existing[1];
            if du * du + dv * dv <= self.weld_eps_sq {
                self.pool_to_2d.insert(pool_idx, idx);
                return Some(idx);
            }
        }
        if self.pts_2d.len() >= MAX_CAP_VERTICES {
            return None;
        }
        let idx = self.pts_2d.len();
        self.pts_2d.push(p2);
        self.rep_3d.push(pool_idx);
        self.pool_to_2d.insert(pool_idx, idx);
        Some(idx)
    }
}

#[inline]
fn cross2(a: [f64; 2], b: [f64; 2]) -> f64 {
    a[0] * b[1] - a[1] * b[0]
}

#[inline]
fn dot2(a: [f64; 2], b: [f64; 2]) -> f64 {
    a[0] * b[0] + a[1] * b[1]
}

#[inline]
fn sub2(a: [f64; 2], b: [f64; 2]) -> [f64; 2] {
    [a[0] - b[0], a[1] - b[1]]
}

#[inline]
fn dist_sq2(a: [f64; 2], b: [f64; 2]) -> f64 {
    let d = sub2(a, b);
    dot2(d, d)
}

/// Splits every directed segment `(a, b)` at any other vertex lying strictly on
/// its interior within `eps`.
fn split_collinear_edges(
    pts: &[[f64; 2]],
    edges: &[(usize, usize)],
    eps: f64,
    budget: &WorkBudget,
) -> Option<Vec<(usize, usize)>> {
    if !budget.charge_by(edges.len().checked_mul(pts.len().max(1))?) {
        return None;
    }
    let mut out: Vec<(usize, usize)> = Vec::new();
    let mut splits: Vec<(f64, usize)> = Vec::new();

    for &(a, b) in edges {
        let pa = pts[a];
        let pb = pts[b];
        let ab = sub2(pb, pa);
        let len_sq = dot2(ab, ab);
        let len = len_sq.sqrt();
        if !len.is_finite() || len <= eps {
            continue;
        }
        let min_u = pa[0].min(pb[0]) - eps;
        let max_u = pa[0].max(pb[0]) + eps;
        let min_v = pa[1].min(pb[1]) - eps;
        let max_v = pa[1].max(pb[1]) + eps;

        splits.clear();
        for (c, &pc) in pts.iter().enumerate() {
            if c == a || c == b {
                continue;
            }
            if pc[0] < min_u || pc[0] > max_u || pc[1] < min_v || pc[1] > max_v {
                continue;
            }
            let ac = sub2(pc, pa);
            let perp = cross2(ac, ab).abs() / len;
            if perp > eps {
                continue;
            }
            let proj = dot2(ac, ab) / len;
            if proj > eps && proj < len - eps {
                splits.push((proj, c));
            }
        }
        if splits.is_empty() {
            out.push((a, b));
            continue;
        }
        splits.sort_by(|x, y| x.0.total_cmp(&y.0).then_with(|| x.1.cmp(&y.1)));
        let mut prev = a;
        for &(_, mid) in &splits {
            if mid != prev {
                out.push((prev, mid));
                prev = mid;
            }
        }
        if prev != b {
            out.push((prev, b));
        }
    }
    Some(out)
}

/// Monotonic key for the CCW angle from unit vector `back` to unit vector `out`
/// in `(0, 2*pi]`. Larger keys correspond to tighter left-hand turns that keep
/// the polygon interior on the left.
fn ccw_angle_key(back: [f64; 2], out: [f64; 2]) -> (u8, f64) {
    let c = cross2(back, out);
    let d = dot2(back, out);
    if c > 0.0 || (c == 0.0 && d < 0.0) {
        (0, -d)
    } else {
        (1, d)
    }
}

/// Chains directed 2D cap edges into closed loops, resolving pinch vertices by
/// taking the sharpest left-hand turn.
fn trace_2d_loops(
    pts: &[[f64; 2]],
    directed: &[(usize, usize)],
    budget: &WorkBudget,
) -> Option<Vec<Vec<usize>>> {
    let mut outgoing: BTreeMap<usize, Vec<usize>> = BTreeMap::new();
    for (edge_idx, &(u, _)) in directed.iter().enumerate() {
        outgoing.entry(u).or_default().push(edge_idx);
    }
    let mut used: Vec<bool> = (0..directed.len()).map(|_| false).collect();
    let mut loops: Vec<Vec<usize>> = Vec::new();

    for start_edge in 0..directed.len() {
        if used[start_edge] {
            continue;
        }
        used[start_edge] = true;
        let (u0, v0) = directed[start_edge];
        let mut path: Vec<usize> = vec![u0, v0];

        loop {
            if !budget.charge() {
                return None;
            }
            let curr = *path.last()?;
            if curr == path[0] {
                path.pop();
                if path.len() >= 3 {
                    loops.push(path);
                }
                break;
            }
            // If a figure-8 pinch revisited an earlier interior vertex, split
            // off the closed sub-loop and continue tracing from that vertex.
            if let Some(pos) = path[..path.len() - 1].iter().position(|&v| v == curr) {
                let sub: Vec<usize> = path.drain(pos + 1..).collect();
                if sub.len() >= 3 {
                    loops.push(sub);
                }
            }
            let curr = *path.last()?;
            let prev = if path.len() >= 2 {
                path[path.len() - 2]
            } else {
                u0
            };
            let candidates = outgoing.get(&curr)?;
            let mut best_edge: Option<(usize, (u8, f64))> = None;
            let back_raw = sub2(pts[prev], pts[curr]);
            let back_len = dot2(back_raw, back_raw).sqrt();

            for &edge_idx in candidates {
                if used[edge_idx] {
                    continue;
                }
                let next = directed[edge_idx].1;
                let key = if back_len > 0.0 {
                    let out_raw = sub2(pts[next], pts[curr]);
                    let out_len = dot2(out_raw, out_raw).sqrt();
                    if out_len > 0.0 {
                        ccw_angle_key(
                            [back_raw[0] / back_len, back_raw[1] / back_len],
                            [out_raw[0] / out_len, out_raw[1] / out_len],
                        )
                    } else {
                        (0, 0.0)
                    }
                } else {
                    (0, 0.0)
                };
                if best_edge.is_none_or(|(best_idx, best_key)| {
                    key.0 > best_key.0
                        || (key.0 == best_key.0
                            && (key.1 > best_key.1
                                || (key.1.to_bits() == best_key.1.to_bits()
                                    && edge_idx < best_idx)))
                }) {
                    best_edge = Some((edge_idx, key));
                }
            }
            let (chosen, _) = best_edge?;
            used[chosen] = true;
            path.push(directed[chosen].1);
        }
    }
    Some(loops)
}

/// Removes consecutive duplicate or collinear vertices along straight edges of
/// a 2D loop.
fn simplify_collinear_loop(pts: &[[f64; 2]], raw: &[usize], eps: f64) -> Vec<usize> {
    let mut ring: Vec<usize> = raw.to_vec();
    let mut changed = true;
    while changed && ring.len() >= 3 {
        changed = false;
        let len = ring.len();
        let mut next_ring: Vec<usize> = Vec::new();
        for i in 0..len {
            let prev = ring[(i + len - 1) % len];
            let curr = ring[i];
            let next = ring[(i + 1) % len];
            if curr == prev || curr == next {
                changed = true;
                continue;
            }
            let a = sub2(pts[curr], pts[prev]);
            let b = sub2(pts[next], pts[curr]);
            let la = dot2(a, a).sqrt();
            let lb = dot2(b, b).sqrt();
            if la <= eps || lb <= eps {
                changed = true;
                continue;
            }
            let sin_angle = cross2(a, b).abs() / (la * lb);
            if sin_angle <= COLLINEAR_TOLERANCE && dot2(a, b) > 0.0 {
                changed = true;
                continue;
            }
            next_ring.push(curr);
        }
        ring = next_ring;
    }
    ring
}

fn polygon_signed_area(pts: &[[f64; 2]], poly: &[usize]) -> f64 {
    let len = poly.len();
    if len < 3 {
        return 0.0;
    }
    let mut twice = 0.0;
    for i in 0..len {
        let a = pts[poly[i]];
        let b = pts[poly[(i + 1) % len]];
        twice += cross2(a, b);
    }
    0.5 * twice
}

/// Standard ray-casting 2D point-in-polygon test.
fn point_in_polygon(pts: &[[f64; 2]], poly: &[usize], p: [f64; 2]) -> bool {
    let len = poly.len();
    let mut inside = false;
    for i in 0..len {
        let a = pts[poly[i]];
        let b = pts[poly[(i + 1) % len]];
        let crosses_v = (a[1] > p[1]) != (b[1] > p[1]);
        if crosses_v {
            let u_at = a[0] + (p[1] - a[1]) * (b[0] - a[0]) / (b[1] - a[1]);
            if p[0] < u_at {
                inside = !inside;
            }
        }
    }
    inside
}

/// Whether `target` lies inside the interior cone of CCW polygon vertex
/// `(prev, curr, next)`.
fn in_interior_cone(
    prev: [f64; 2],
    curr: [f64; 2],
    next: [f64; 2],
    target: [f64; 2],
    eps: f64,
) -> bool {
    let e1 = sub2(curr, prev);
    let e2 = sub2(next, curr);
    let t1 = sub2(target, prev);
    let t2 = sub2(target, curr);
    let turn = cross2(e1, e2);
    if turn >= -eps {
        // Convex (or straight) vertex.
        cross2(e1, t1) >= -eps && cross2(e2, t2) >= -eps
    } else {
        // Reflex vertex.
        cross2(e1, t1) >= -eps || cross2(e2, t2) >= -eps
    }
}

/// Whether open segments `(p0, p1)` and `(q0, q1)` properly intersect or touch
/// at an interior point.
fn segments_intersect_interior(
    p0: [f64; 2],
    p1: [f64; 2],
    q0: [f64; 2],
    q1: [f64; 2],
    eps: f64,
) -> bool {
    let dp = sub2(p1, p0);
    let dq = sub2(q1, q0);
    let denom = cross2(dp, dq);
    if denom.abs() <= eps {
        return false;
    }
    let pq = sub2(q0, p0);
    let param_p = cross2(pq, dq) / denom;
    let param_q = cross2(pq, dp) / denom;
    param_p > COLLINEAR_TOLERANCE
        && param_p < 1.0 - COLLINEAR_TOLERANCE
        && (-COLLINEAR_TOLERANCE..=1.0 + COLLINEAR_TOLERANCE).contains(&param_q)
}

/// Splices all CW `holes` into CCW `outer` via non-crossing visibility bridges.
fn merge_holes(
    pts: &[[f64; 2]],
    mut outer: Vec<usize>,
    holes: &mut [Vec<usize>],
    budget: &WorkBudget,
) -> Option<Vec<usize>> {
    if holes.is_empty() {
        return Some(outer);
    }
    // Pair each hole with its rightmost vertex index and sort rightmost-first.
    let mut order: Vec<(usize, usize, [f64; 2])> = Vec::new();
    for (hole_idx, hole) in holes.iter().enumerate() {
        let mut right_pos = 0_usize;
        let mut right_pt = pts[hole[0]];
        for (pos, &vid) in hole.iter().enumerate().skip(1) {
            let p = pts[vid];
            if p[0] > right_pt[0] || (p[0].to_bits() == right_pt[0].to_bits() && p[1] > right_pt[1])
            {
                right_pos = pos;
                right_pt = p;
            }
        }
        order.push((hole_idx, right_pos, right_pt));
    }
    order.sort_by(|a, b| {
        b.2[0]
            .total_cmp(&a.2[0])
            .then_with(|| b.2[1].total_cmp(&a.2[1]))
            .then_with(|| a.0.cmp(&b.0))
    });

    for (rank, &(hole_idx, right_pos, m_pt)) in order.iter().enumerate() {
        if !budget.charge_by(outer.len()) {
            return None;
        }
        let hole = &holes[hole_idx];
        let m_vid = hole[right_pos];
        let remaining_holes: Vec<&[usize]> = order[rank + 1..]
            .iter()
            .map(|&(idx, _, _)| holes[idx].as_slice())
            .collect();
        let outer_pos = find_bridge_vertex(pts, &outer, m_pt, hole, &remaining_holes)?;

        let mut merged: Vec<usize> = Vec::new();
        merged.extend_from_slice(&outer[..=outer_pos]);
        merged.extend_from_slice(&hole[right_pos..]);
        merged.extend_from_slice(&hole[..right_pos]);
        merged.push(m_vid);
        merged.push(outer[outer_pos]);
        merged.extend_from_slice(&outer[outer_pos + 1..]);
        outer = merged;
    }
    Some(outer)
}

/// Finds a mutually visible vertex position in CCW `outer` from rightmost hole
/// vertex `m_pt` using Eberly's `+u` ray method with a visibility fallback.
fn find_bridge_vertex(
    pts: &[[f64; 2]],
    outer: &[usize],
    m_pt: [f64; 2],
    current_hole: &[usize],
    other_holes: &[&[usize]],
) -> Option<usize> {
    let count = outer.len();
    let mut scale = 1.0_f64;
    for &vid in outer {
        let pt = pts[vid];
        scale = scale.max(pt[0].abs()).max(pt[1].abs());
    }
    let eps = COLLINEAR_TOLERANCE * scale * scale;

    // 1. Cast horizontal +u ray from `m_pt` to the nearest upward outer edge.
    let mut best_hit: Option<(f64, usize, usize)> = None;
    for idx in 0..count {
        let next_idx = (idx + 1) % count;
        let p0 = pts[outer[idx]];
        let p1 = pts[outer[next_idx]];
        // Upward edge has interior to its left, facing the +u ray from inside.
        if p1[1] <= p0[1] {
            continue;
        }
        if m_pt[1] < p0[1] - COLLINEAR_TOLERANCE * scale
            || m_pt[1] > p1[1] + COLLINEAR_TOLERANCE * scale
        {
            continue;
        }
        let frac = ((m_pt[1] - p0[1]) / (p1[1] - p0[1])).clamp(0.0, 1.0);
        let hit_u = p0[0] + frac * (p1[0] - p0[0]);
        if hit_u < m_pt[0] - COLLINEAR_TOLERANCE * scale {
            continue;
        }
        if best_hit.is_none_or(|(best_u, _, _)| hit_u < best_u) {
            best_hit = Some((hit_u, idx, next_idx));
        }
    }

    if let Some((hit_u, idx_a, idx_b)) = best_hit {
        let hit_pt = [hit_u, m_pt[1]];
        let pa = pts[outer[idx_a]];
        let pb = pts[outer[idx_b]];
        let p_pos = if pa[0] > pb[0] || (pa[0].to_bits() == pb[0].to_bits() && pa[1] >= pb[1]) {
            idx_a
        } else {
            idx_b
        };
        let p_pt = pts[outer[p_pos]];

        // Check if any reflex vertex of `outer` lies inside triangle `(m, hit, p)`.
        let mut chosen = p_pos;
        let mut best_cos = -2.0_f64;
        let mut best_dist = f64::INFINITY;
        for pos in 0..count {
            if outer[pos] == outer[p_pos] {
                continue;
            }
            let prev = pts[outer[(pos + count - 1) % count]];
            let curr = pts[outer[pos]];
            let next = pts[outer[(pos + 1) % count]];
            if cross2(sub2(curr, prev), sub2(next, curr)) >= 0.0 {
                continue;
            }
            if point_in_triangle_inclusive(m_pt, hit_pt, p_pt, curr, eps)
                && in_interior_cone(prev, curr, next, m_pt, eps)
            {
                let d_vec = sub2(curr, m_pt);
                let d_sq = dot2(d_vec, d_vec);
                let d_len = d_sq.sqrt();
                if d_len > 0.0 {
                    let cos_ang = d_vec[0] / d_len;
                    if cos_ang > best_cos + COLLINEAR_TOLERANCE
                        || ((cos_ang - best_cos).abs() <= COLLINEAR_TOLERANCE && d_sq < best_dist)
                    {
                        best_cos = cos_ang;
                        best_dist = d_sq;
                        chosen = pos;
                    }
                }
            }
        }
        // If `outer[chosen]` appears more than once (prior bridge), pick the
        // occurrence whose interior cone contains `m_pt`.
        let target_vid = outer[chosen];
        for pos in 0..count {
            if outer[pos] != target_vid {
                continue;
            }
            let prev = pts[outer[(pos + count - 1) % count]];
            let curr = pts[outer[pos]];
            let next = pts[outer[(pos + 1) % count]];
            if in_interior_cone(prev, curr, next, m_pt, eps)
                && bridge_clear(pts, m_pt, curr, outer, current_hole, other_holes, eps)
            {
                return Some(pos);
            }
        }
    }

    // 2. General fallback: shortest visible bridge to any outer vertex whose
    // interior cone contains `m_pt`.
    let mut best_fallback: Option<(usize, f64)> = None;
    for pos in 0..count {
        let prev = pts[outer[(pos + count - 1) % count]];
        let curr = pts[outer[pos]];
        let next = pts[outer[(pos + 1) % count]];
        if !in_interior_cone(prev, curr, next, m_pt, eps) {
            continue;
        }
        let d_sq = dist_sq2(m_pt, curr);
        if best_fallback.is_some_and(|(_, best)| d_sq >= best) {
            continue;
        }
        if bridge_clear(pts, m_pt, curr, outer, current_hole, other_holes, eps) {
            best_fallback = Some((pos, d_sq));
        }
    }
    best_fallback.map(|(pos, _)| pos)
}

fn bridge_clear(
    pts: &[[f64; 2]],
    a: [f64; 2],
    b: [f64; 2],
    outer: &[usize],
    current_hole: &[usize],
    other_holes: &[&[usize]],
    eps: f64,
) -> bool {
    let loops = [outer, current_hole]
        .into_iter()
        .chain(other_holes.iter().copied());
    for poly in loops {
        let len = poly.len();
        for i in 0..len {
            let p = pts[poly[i]];
            let q = pts[poly[(i + 1) % len]];
            if dist_sq2(p, a) <= eps
                || dist_sq2(q, a) <= eps
                || dist_sq2(p, b) <= eps
                || dist_sq2(q, b) <= eps
            {
                continue;
            }
            if segments_intersect_interior(a, b, p, q, eps) {
                return false;
            }
        }
    }
    true
}

fn point_in_triangle_inclusive(
    a: [f64; 2],
    b: [f64; 2],
    c: [f64; 2],
    p: [f64; 2],
    eps: f64,
) -> bool {
    let orient = cross2(sub2(b, a), sub2(c, a));
    let (v0, v1, v2) = if orient >= 0.0 { (a, b, c) } else { (a, c, b) };
    cross2(sub2(v1, v0), sub2(p, v0)) >= -eps
        && cross2(sub2(v2, v1), sub2(p, v1)) >= -eps
        && cross2(sub2(v0, v2), sub2(p, v2)) >= -eps
}

/// Triangulates a simple CCW 2D polygon by ear clipping.
fn ear_clip(
    pts: &[[f64; 2]],
    poly: &[usize],
    extent: f64,
    budget: &WorkBudget,
) -> Option<Vec<[usize; 3]>> {
    let mut ring: Vec<usize> = poly.to_vec();
    let mut tris: Vec<[usize; 3]> = Vec::new();
    let area_eps = AREA_TOLERANCE * extent * extent;
    let pos_eps_sq = (CAP_WELD_TOLERANCE * extent) * (CAP_WELD_TOLERANCE * extent);

    while ring.len() > 3 {
        if !budget.charge_by(ring.len()) {
            return None;
        }
        let n = ring.len();

        // Remove zero-width bridge spikes or consecutive duplicate vertices.
        let mut removed_spike = false;
        for i in 0..n {
            let prev = ring[(i + n - 1) % n];
            let curr = ring[i];
            let next = ring[(i + 1) % n];
            if prev == curr || curr == next || prev == next {
                ring.remove(i);
                removed_spike = true;
                break;
            }
        }
        if removed_spike {
            continue;
        }

        // Strict ear pass: find a CCW ear containing no other polygon vertex.
        let mut best_ear: Option<(usize, f64)> = None;
        for i in 0..n {
            let prev = ring[(i + n - 1) % n];
            let curr = ring[i];
            let next = ring[(i + 1) % n];
            let pa = pts[prev];
            let pb = pts[curr];
            let pc = pts[next];
            let twice_area = cross2(sub2(pb, pa), sub2(pc, pa));
            if twice_area <= area_eps {
                continue;
            }
            let mut empty = true;
            for &vid in &ring {
                if vid == prev || vid == curr || vid == next {
                    continue;
                }
                let p = pts[vid];
                if dist_sq2(p, pa) <= pos_eps_sq
                    || dist_sq2(p, pb) <= pos_eps_sq
                    || dist_sq2(p, pc) <= pos_eps_sq
                {
                    continue;
                }
                if point_in_triangle_inclusive(pa, pb, pc, p, area_eps) {
                    empty = false;
                    break;
                }
            }
            if empty {
                let perim_sq = dist_sq2(pa, pb) + dist_sq2(pb, pc) + dist_sq2(pc, pa);
                let quality = if perim_sq > 0.0 {
                    twice_area / perim_sq
                } else {
                    0.0
                };
                if best_ear.is_none_or(|(_, best_q)| quality > best_q) {
                    best_ear = Some((i, quality));
                }
            }
        }

        if let Some((ear_idx, _)) = best_ear {
            let prev = ring[(ear_idx + n - 1) % n];
            let curr = ring[ear_idx];
            let next = ring[(ear_idx + 1) % n];
            tris.push([prev, curr, next]);
            ring.remove(ear_idx);
            continue;
        }

        // Degenerate collinear ear fallback: drop a zero-area straight vertex.
        let mut dropped_collinear = false;
        for i in 0..n {
            let prev = ring[(i + n - 1) % n];
            let curr = ring[i];
            let next = ring[(i + 1) % n];
            let pa = pts[prev];
            let pb = pts[curr];
            let pc = pts[next];
            let twice_area = cross2(sub2(pb, pa), sub2(pc, pa));
            if twice_area.abs() <= COLLINEAR_TOLERANCE * extent * extent {
                ring.remove(i);
                dropped_collinear = true;
                break;
            }
        }
        if !dropped_collinear {
            return None;
        }
    }

    if ring.len() == 3 {
        let [a, b, c] = [ring[0], ring[1], ring[2]];
        let twice_area = cross2(sub2(pts[b], pts[a]), sub2(pts[c], pts[a]));
        if twice_area > area_eps {
            tris.push([a, b, c]);
        }
    }
    Some(tris)
}
