// SPDX-License-Identifier: Apache-2.0
//! Bounded best-first BSP convex decomposition of closed triangle meshes.

use std::collections::{BTreeMap, HashMap};

use cadmpeg_core::convert::truncate_f64_to_i64;
use cadmpeg_core::decode::WorkBudget;
use cadmpeg_ir::math::array;

use super::clip::{clip_mesh, Plane};
use super::hull::{
    bounding_box, convex_hull, convex_hull_volume, signed_volume, surface_closure_ratio, Polyhedron,
};
use super::CONCAVITY_VOLUME_RATIO;

/// Per-piece ratio `V_hull / V_mesh` below which a piece needs no further split.
const PIECE_CONCAVITY_RATIO: f64 = 1.02;

/// Stop splitting once total excess hull volume across all pieces is at most
/// this fraction of the original mesh volume.
const TOTAL_EXCESS_STOP_RATIO: f64 = 0.02;

/// Minimum relative hull-volume reduction of a piece's excess to count as
/// immediate geometric progress.
const MEANINGFUL_REDUCTION: f64 = 0.02;

/// Relative volume share below which a disconnected sliver is dropped.
const MIN_COMPONENT_VOLUME_SHARE: f64 = 1e-5;

/// Decomposition must reduce total hull volume by at least this factor relative
/// to the single convex hull to be accepted over the single-hull fallback.
const MIN_IMPROVEMENT_FACTOR: f64 = 0.98;

/// Maximum surface closure ratio `||sum(area_vec)|| / sum(||area_vec||)` for
/// accepting a mesh as closed.
pub(super) const CLOSED_MESH_LIMIT: f64 = 0.02;

/// Minimum negative sine of exterior dihedral angle for a reflex edge (~0.06 deg).
const REFLEX_SIN_TOLERANCE: f64 = 1e-3;

/// Cosine threshold above which two candidate plane normals count as parallel.
const PLANE_DUPLICATE_COS: f64 = 0.999;

/// Relative offset distance below which parallel planes count as duplicates.
const PLANE_DUPLICATE_OFFSET: f64 = 1e-4;

/// Relative extent margin inside a piece's projection required for an interior split.
const SPLIT_MARGIN_RATIO: f64 = 1e-4;

/// Cosine threshold above which two candidate axes count as duplicate directions.
const AXIS_DUPLICATE_COS: f64 = 0.98;

/// Off-diagonal convergence tolerance for 3x3 symmetric Jacobi eigendecomposition.
const JACOBI_TOLERANCE: f64 = 1e-12;

/// Quantization factor for grouping coplanar face normals.
const COPLANAR_NORMAL_QUANT: f64 = 1e3;

/// Quantization factor for grouping coplanar face offsets (relative to extent).
const COPLANAR_OFFSET_QUANT: f64 = 1e3;

/// Relative distance within which a reflex edge endpoint counts as lying on a cut plane.
const REFLEX_ON_PLANE_TOLERANCE: f64 = 1e-5;

/// Minimum squared cross-product ratio for a non-degenerate triangle.
const TRIANGLE_AREA_TOLERANCE: f64 = 1e-18;

/// Minimum volume balance for a non-reflex ring-breaking cut.
const MIN_RING_BREAK_BALANCE: f64 = 0.1;

/// Maximum convex pieces emitted for a single concave body.
// resource-cap: MAX_DECOMPOSITION_PIECES = 4
const MAX_DECOMPOSITION_PIECES: usize = 32;

/// Maximum recursive BSP split depth per piece.
// resource-cap: MAX_DECOMPOSITION_DEPTH = 4
const MAX_DECOMPOSITION_DEPTH: usize = 12;

/// Maximum candidate cutting planes evaluated per split step.
// resource-cap: MAX_CANDIDATE_PLANES = 4
const MAX_CANDIDATE_PLANES: usize = 24;

/// Maximum coplanar interior face planes considered per split step.
// resource-cap: MAX_FACE_CANDIDATES = 4
const MAX_FACE_CANDIDATES: usize = 12;

/// Maximum consecutive non-reflex zero-reduction cuts allowed on one branch.
// resource-cap: MAX_ZERO_REDUCTION_STREAK = 4
const MAX_ZERO_REDUCTION_STREAK: usize = 2;

/// Maximum total work units for decomposing a single body.
// resource-cap: MAX_DECOMPOSITION_WORK = 4
const MAX_DECOMPOSITION_WORK: usize = 64_000_000;

/// Maximum sweeps for 3x3 symmetric Jacobi eigendecomposition.
// resource-cap: MAX_JACOBI_SWEEPS = 4
const MAX_JACOBI_SWEEPS: usize = 30;

/// Outcome of attempting to decompose a mesh into convex polyhedra.
#[derive(Debug)]
pub(super) enum DecomposeOutcome {
    /// The mesh is closed and already convex within [`CONCAVITY_VOLUME_RATIO`].
    AlreadyConvex,
    /// The mesh was decomposed into strictly convex outward-oriented polyhedra.
    Decomposed(Vec<Polyhedron>),
    /// The mesh could not be reliably decomposed (open, degenerate, or budget-capped).
    Fallback,
}

#[derive(Debug)]
struct Piece {
    mesh: Polyhedron,
    hull: Polyhedron,
    mesh_vol: f64,
    hull_vol: f64,
    depth: usize,
    zero_streak: usize,
    stuck: bool,
}

impl Piece {
    fn excess(&self) -> f64 {
        (self.hull_vol - self.mesh_vol).max(0.0)
    }
}

#[derive(Debug, Clone, Copy)]
struct ReflexEdge {
    u: usize,
    v: usize,
    dir: [f64; 3],
    length: f64,
    t1: usize,
    t2: usize,
}

#[derive(Debug, Clone, Copy)]
struct SplitScore {
    /// 3: meaningful hull reduction; 2: reflex face peel; 1: ring-breaking cut.
    tier: u8,
    primary: f64,
    secondary: f64,
    tertiary: f64,
    uses_zero_streak: bool,
}

impl SplitScore {
    fn is_better_than(self, other: Self) -> bool {
        if self.tier != other.tier {
            return self.tier > other.tier;
        }
        if (self.primary - other.primary).abs() > SPLIT_MARGIN_RATIO * self.primary.abs().max(1.0) {
            return self.primary > other.primary;
        }
        if (self.secondary - other.secondary).abs()
            > SPLIT_MARGIN_RATIO * self.secondary.abs().max(1.0)
        {
            return self.secondary > other.secondary;
        }
        self.tertiary > other.tertiary
    }
}

/// Decomposes a triangle mesh into convex polyhedra when it is closed and
/// concave beyond [`CONCAVITY_VOLUME_RATIO`].
pub(super) fn decompose_polyhedron(mut mesh: Polyhedron) -> DecomposeOutcome {
    let budget = WorkBudget::new(MAX_DECOMPOSITION_WORK);
    let Some(closure) = surface_closure_ratio(&mesh.vertices, &mesh.triangles) else {
        return DecomposeOutcome::Fallback;
    };
    if closure > CLOSED_MESH_LIMIT {
        return DecomposeOutcome::Fallback;
    }
    let Some(mut mesh_vol) = signed_volume(&mesh.vertices, &mesh.triangles) else {
        return DecomposeOutcome::Fallback;
    };
    if mesh_vol < 0.0 {
        for tri in &mut mesh.triangles {
            tri.swap(1, 2);
        }
        mesh_vol = -mesh_vol;
    }
    if !mesh_vol.is_finite() || mesh_vol <= 0.0 {
        return DecomposeOutcome::Fallback;
    }

    let Some((initial_hull, initial_hull_vol)) = convex_hull(&mesh.vertices, &budget) else {
        return DecomposeOutcome::Fallback;
    };
    if initial_hull_vol <= mesh_vol * CONCAVITY_VOLUME_RATIO {
        return DecomposeOutcome::AlreadyConvex;
    }

    let mut pieces: Vec<Piece> = Vec::new();
    let initial_components = split_connected_components(mesh, mesh_vol);
    if initial_components.len() == 1 {
        let Some((only_mesh, only_vol)) = initial_components.into_iter().next() else {
            return DecomposeOutcome::Fallback;
        };
        pieces.push(Piece {
            mesh: only_mesh,
            hull: initial_hull,
            mesh_vol: only_vol,
            hull_vol: initial_hull_vol,
            depth: 0,
            zero_streak: 0,
            stuck: false,
        });
    } else {
        for (comp_mesh, comp_vol) in initial_components {
            if pieces.len() >= MAX_DECOMPOSITION_PIECES {
                break;
            }
            let Some((comp_hull, comp_hull_vol)) = convex_hull(&comp_mesh.vertices, &budget) else {
                return DecomposeOutcome::Fallback;
            };
            pieces.push(Piece {
                mesh: comp_mesh,
                hull: comp_hull,
                mesh_vol: comp_vol,
                hull_vol: comp_hull_vol,
                depth: 0,
                zero_streak: 0,
                stuck: false,
            });
        }
        if pieces.is_empty() {
            return DecomposeOutcome::Fallback;
        }
    }

    while pieces.len() < MAX_DECOMPOSITION_PIECES {
        let total_excess: f64 = pieces.iter().map(Piece::excess).sum();
        if total_excess <= mesh_vol * TOTAL_EXCESS_STOP_RATIO {
            break;
        }

        // Select the splittable piece with the largest absolute excess volume.
        let mut target_idx: Option<(usize, f64)> = None;
        for (idx, piece) in pieces.iter().enumerate() {
            if piece.stuck
                || piece.depth >= MAX_DECOMPOSITION_DEPTH
                || piece.hull_vol <= piece.mesh_vol * PIECE_CONCAVITY_RATIO
            {
                continue;
            }
            let excess = piece.excess();
            if target_idx.is_none_or(|(_, best)| excess > best) {
                target_idx = Some((idx, excess));
            }
        }
        let Some((idx, _)) = target_idx else {
            break;
        };

        let slots_available = match MAX_DECOMPOSITION_PIECES.checked_sub(pieces.len()) {
            Some(extra) => match extra.checked_add(1) {
                Some(total) => total,
                None => break,
            },
            None => break,
        };

        let Some(children) = split_best(&pieces[idx], mesh_vol, slots_available, &budget) else {
            pieces[idx].stuck = true;
            continue;
        };
        pieces.swap_remove(idx);
        pieces.extend(children);
    }

    let final_hull_vol: f64 = pieces.iter().map(|piece| piece.hull_vol).sum();
    if final_hull_vol >= initial_hull_vol * MIN_IMPROVEMENT_FACTOR {
        return DecomposeOutcome::Fallback;
    }

    let hulls: Vec<Polyhedron> = pieces
        .into_iter()
        .filter(|piece| piece.hull.triangles.len() >= 4 && piece.hull_vol > 0.0)
        .map(|piece| piece.hull)
        .collect();
    if hulls.is_empty() {
        DecomposeOutcome::Fallback
    } else {
        DecomposeOutcome::Decomposed(hulls)
    }
}

/// Evaluates candidate cutting planes for `piece` and executes the best split.
fn split_best(
    piece: &Piece,
    total_mesh_vol: f64,
    max_children: usize,
    budget: &WorkBudget,
) -> Option<Vec<Piece>> {
    let (_, _, extent) = bounding_box(&piece.mesh.vertices)?;
    let reflex = detect_reflex_edges(&piece.mesh, extent, budget)?;
    let candidates = generate_candidate_planes(&piece.mesh, &reflex, extent, budget)?;
    let piece_excess = piece.excess();
    if piece_excess <= 0.0 {
        return None;
    }

    let mut best: Option<(SplitScore, Vec<(Polyhedron, f64)>)> = None;

    for plane in candidates {
        let Some(clipped) = clip_mesh(&piece.mesh, piece.mesh_vol, plane, budget) else {
            continue;
        };
        let vol_neg = signed_volume(&clipped.neg.vertices, &clipped.neg.triangles)?;
        let vol_pos = signed_volume(&clipped.pos.vertices, &clipped.pos.triangles)?;
        let mut child_meshes = split_connected_components(clipped.neg, total_mesh_vol);
        child_meshes.extend(split_connected_components(clipped.pos, total_mesh_vol));
        if child_meshes.len() < 2 || child_meshes.len() > max_children {
            continue;
        }

        let mut new_hull_sum = 0.0;
        let mut convex_peeled_vol = 0.0;
        let mut valid_children = true;
        for (child_mesh, child_vol) in &child_meshes {
            let Some(child_hull_vol) = convex_hull_volume(&child_mesh.vertices, budget) else {
                valid_children = false;
                break;
            };
            new_hull_sum += child_hull_vol;
            if child_hull_vol <= *child_vol * PIECE_CONCAVITY_RATIO {
                convex_peeled_vol += *child_vol;
            }
        }
        if !valid_children {
            continue;
        }

        let hull_reduction = (piece.hull_vol - new_hull_sum).max(0.0);
        let reduction_frac = hull_reduction / piece_excess;
        let denom = vol_neg + vol_pos;
        let balance = if denom > 0.0 {
            vol_neg.min(vol_pos) / denom
        } else {
            0.0
        };
        let resolved_reflex_len = resolved_reflex_length(&piece.mesh, &reflex, plane, extent);

        let score = if reduction_frac >= MEANINGFUL_REDUCTION {
            let peel_share = convex_peeled_vol / piece.mesh_vol;
            SplitScore {
                tier: 3,
                primary: reduction_frac + 0.05 * peel_share + 0.02 * balance,
                secondary: resolved_reflex_len / extent,
                tertiary: balance,
                uses_zero_streak: false,
            }
        } else if resolved_reflex_len > 0.0 {
            let has_convex_peel = if convex_peeled_vol > 0.0 { 1.0 } else { 0.0 };
            SplitScore {
                tier: 2,
                primary: has_convex_peel * 10.0 + (resolved_reflex_len / extent),
                secondary: convex_peeled_vol / piece.mesh_vol,
                tertiary: balance,
                uses_zero_streak: false,
            }
        } else if piece.zero_streak < MAX_ZERO_REDUCTION_STREAK && balance >= MIN_RING_BREAK_BALANCE
        {
            let hole_free = if clipped.hole_count == 0 { 1.0 } else { 0.0 };
            let parallelism = reflex_parallelism(&reflex, plane.normal);
            SplitScore {
                tier: 1,
                primary: hole_free * 2.0 + parallelism + 0.5 * balance,
                secondary: balance,
                tertiary: 0.0,
                uses_zero_streak: true,
            }
        } else {
            continue;
        };

        if best
            .as_ref()
            .is_none_or(|(best_score, _)| score.is_better_than(*best_score))
        {
            best = Some((score, child_meshes));
        }
    }

    let (best_score, child_meshes) = best?;
    let next_depth = piece.depth.checked_add(1)?;
    let next_zero = if best_score.uses_zero_streak {
        piece.zero_streak.checked_add(1)?
    } else {
        0
    };

    let mut built: Vec<Piece> = Vec::new();
    for (child_mesh, child_vol) in child_meshes {
        let (child_hull, child_hull_vol) = convex_hull(&child_mesh.vertices, budget)?;
        built.push(Piece {
            mesh: child_mesh,
            hull: child_hull,
            mesh_vol: child_vol,
            hull_vol: child_hull_vol,
            depth: next_depth,
            zero_streak: next_zero,
            stuck: false,
        });
    }
    Some(built)
}

/// Finds all concave (reflex) shared edges of `mesh`.
fn detect_reflex_edges(
    mesh: &Polyhedron,
    extent: f64,
    budget: &WorkBudget,
) -> Option<Vec<ReflexEdge>> {
    if !budget.charge_by(mesh.triangles.len()) {
        return None;
    }
    let area_eps = TRIANGLE_AREA_TOLERANCE * extent * extent;
    let mut normals: Vec<[f64; 3]> = Vec::new();
    let mut half_edges: HashMap<(usize, usize), usize> = HashMap::new();

    for (tri_idx, &[a, b, c]) in mesh.triangles.iter().enumerate() {
        let va = mesh.vertices[a];
        let vb = mesh.vertices[b];
        let vc = mesh.vertices[c];
        let raw = array::cross(array::sub(vb, va), array::sub(vc, va));
        let len = array::norm(raw);
        let unit = if len.is_finite() && len > area_eps {
            array::scale(raw, 1.0 / len)
        } else {
            [0.0; 3]
        };
        normals.push(unit);
        half_edges.insert((a, b), tri_idx);
        half_edges.insert((b, c), tri_idx);
        half_edges.insert((c, a), tri_idx);
    }

    let mut reflex: Vec<ReflexEdge> = Vec::new();
    for (t1, &[a, b, c]) in mesh.triangles.iter().enumerate() {
        let n1 = normals[t1];
        if array::norm(n1) <= 0.5 {
            continue;
        }
        for (u, v) in [(a, b), (b, c), (c, a)] {
            if u >= v {
                continue;
            }
            let Some(&t2) = half_edges.get(&(v, u)) else {
                continue;
            };
            let n2 = normals[t2];
            if array::norm(n2) <= 0.5 {
                continue;
            }
            let edge_vec = array::sub(mesh.vertices[v], mesh.vertices[u]);
            let length = array::norm(edge_vec);
            if !length.is_finite() || length <= REFLEX_ON_PLANE_TOLERANCE * extent {
                continue;
            }
            let dir = array::scale(edge_vec, 1.0 / length);
            let sin_dihedral = array::dot(array::cross(n1, n2), dir);
            if sin_dihedral < -REFLEX_SIN_TOLERANCE {
                reflex.push(ReflexEdge {
                    u,
                    v,
                    dir,
                    length,
                    t1,
                    t2,
                });
            }
        }
    }
    Some(reflex)
}

/// Total length of reflex edges lying on `plane`.
fn resolved_reflex_length(
    mesh: &Polyhedron,
    reflex: &[ReflexEdge],
    plane: Plane,
    extent: f64,
) -> f64 {
    let eps = REFLEX_ON_PLANE_TOLERANCE * extent;
    let mut total = 0.0;
    for edge in reflex {
        let du = (array::dot(plane.normal, mesh.vertices[edge.u]) - plane.offset).abs();
        let dv = (array::dot(plane.normal, mesh.vertices[edge.v]) - plane.offset).abs();
        if du <= eps && dv <= eps {
            total += edge.length;
        }
    }
    total
}

/// Weighted average of `1 - |dot(normal, edge_dir)|` over all reflex edges.
fn reflex_parallelism(reflex: &[ReflexEdge], normal: [f64; 3]) -> f64 {
    let mut weighted = 0.0;
    let mut total_len = 0.0;
    for edge in reflex {
        weighted += edge.length * (1.0 - array::dot(normal, edge.dir).abs());
        total_len += edge.length;
    }
    if total_len > 0.0 {
        weighted / total_len
    } else {
        0.5
    }
}

/// Canonicalizes a plane so its first significant normal component is positive.
fn canonical_plane(mut normal: [f64; 3], mut offset: f64) -> Option<Plane> {
    let len = array::norm(normal);
    if !len.is_finite() || len <= 0.0 || !offset.is_finite() {
        return None;
    }
    normal = array::scale(normal, 1.0 / len);
    offset /= len;
    let flip = if normal[0].abs() > REFLEX_SIN_TOLERANCE {
        normal[0] < 0.0
    } else if normal[1].abs() > REFLEX_SIN_TOLERANCE {
        normal[1] < 0.0
    } else {
        normal[2] < 0.0
    };
    if flip {
        normal = array::scale(normal, -1.0);
        offset = -offset;
    }
    Some(Plane { normal, offset })
}

fn plane_is_interior(vertices: &[[f64; 3]], plane: Plane, extent: f64) -> bool {
    let margin = SPLIT_MARGIN_RATIO * extent;
    let mut min_d = f64::INFINITY;
    let mut max_d = f64::NEG_INFINITY;
    for &v in vertices {
        let d = array::dot(plane.normal, v) - plane.offset;
        if d < min_d {
            min_d = d;
        }
        if d > max_d {
            max_d = d;
        }
    }
    min_d < -margin && max_d > margin
}

fn push_unique_plane(planes: &mut Vec<Plane>, candidate: Plane, extent: f64) {
    let offset_eps = PLANE_DUPLICATE_OFFSET * extent;
    for existing in planes.iter() {
        let dot = array::dot(existing.normal, candidate.normal);
        if dot.abs() > PLANE_DUPLICATE_COS {
            let signed_offset = if dot >= 0.0 {
                candidate.offset
            } else {
                -candidate.offset
            };
            if (existing.offset - signed_offset).abs() <= offset_eps {
                return;
            }
        }
    }
    planes.push(candidate);
}

/// Generates candidate splitting planes: interior coplanar face planes
/// (prioritizing planes incident to reflex edges) plus PCA and world-axis
/// fallback planes.
fn generate_candidate_planes(
    mesh: &Polyhedron,
    reflex: &[ReflexEdge],
    extent: f64,
    budget: &WorkBudget,
) -> Option<Vec<Plane>> {
    if !budget.charge_by(mesh.triangles.len()) {
        return None;
    }
    let area_eps = TRIANGLE_AREA_TOLERANCE * extent * extent;

    // Accumulate total reflex edge length touching each triangle.
    let mut tri_reflex_len: Vec<f64> = (0..mesh.triangles.len()).map(|_| 0.0).collect();
    for edge in reflex {
        tri_reflex_len[edge.t1] += edge.length;
        tri_reflex_len[edge.t2] += edge.length;
    }

    // Group coplanar triangles by quantized canonical `(normal, offset)`.
    let mut groups: BTreeMap<[i64; 4], (Plane, f64, f64)> = BTreeMap::new();
    for (tri_idx, &[a, b, c]) in mesh.triangles.iter().enumerate() {
        let va = mesh.vertices[a];
        let vb = mesh.vertices[b];
        let vc = mesh.vertices[c];
        let raw = array::cross(array::sub(vb, va), array::sub(vc, va));
        let len = array::norm(raw);
        if !len.is_finite() || len <= area_eps {
            continue;
        }
        let unit = array::scale(raw, 1.0 / len);
        let offset = array::dot(unit, va);
        let Some(plane) = canonical_plane(unit, offset) else {
            continue;
        };
        let key_opt = (
            truncate_f64_to_i64((plane.normal[0] * COPLANAR_NORMAL_QUANT).round()),
            truncate_f64_to_i64((plane.normal[1] * COPLANAR_NORMAL_QUANT).round()),
            truncate_f64_to_i64((plane.normal[2] * COPLANAR_NORMAL_QUANT).round()),
            truncate_f64_to_i64(((plane.offset / extent) * COPLANAR_OFFSET_QUANT).round()),
        );
        let (Some(kx), Some(ky), Some(kz), Some(kd)) = key_opt else {
            continue;
        };
        let area = 0.5 * len;
        let rlen = tri_reflex_len[tri_idx];
        let entry = groups.entry([kx, ky, kz, kd]).or_insert((plane, 0.0, 0.0));
        entry.1 += rlen;
        entry.2 += area;
    }

    let mut face_planes: Vec<(Plane, f64, f64)> = groups
        .into_values()
        .filter(|(plane, _, _)| plane_is_interior(&mesh.vertices, *plane, extent))
        .collect();
    face_planes.sort_by(|a, b| {
        (b.1 > 0.0)
            .cmp(&(a.1 > 0.0))
            .then_with(|| b.1.total_cmp(&a.1))
            .then_with(|| b.2.total_cmp(&a.2))
    });

    let mut planes: Vec<Plane> = Vec::new();
    for (plane, _, _) in face_planes.into_iter().take(MAX_FACE_CANDIDATES) {
        push_unique_plane(&mut planes, plane, extent);
    }

    // Add PCA principal axes + world axes (deduplicated).
    let mut axes: Vec<[f64; 3]> = Vec::new();
    for axis in
        pca_axes(mesh)
            .into_iter()
            .chain([[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]])
    {
        if !axes
            .iter()
            .any(|existing| array::dot(*existing, axis).abs() > AXIS_DUPLICATE_COS)
        {
            axes.push(axis);
        }
    }

    for frac in [0.5, 0.25, 0.75] {
        for &axis in &axes {
            if planes.len() >= MAX_CANDIDATE_PLANES {
                break;
            }
            let mut min_p = f64::INFINITY;
            let mut max_p = f64::NEG_INFINITY;
            for &v in &mesh.vertices {
                let p = array::dot(axis, v);
                if p < min_p {
                    min_p = p;
                }
                if p > max_p {
                    max_p = p;
                }
            }
            if max_p - min_p <= SPLIT_MARGIN_RATIO * extent * 2.0 {
                continue;
            }
            let offset = min_p + frac * (max_p - min_p);
            if let Some(plane) = canonical_plane(axis, offset) {
                if plane_is_interior(&mesh.vertices, plane, extent) {
                    push_unique_plane(&mut planes, plane, extent);
                }
            }
        }
    }
    planes.truncate(MAX_CANDIDATE_PLANES);
    Some(planes)
}

/// Computes the 3 principal axes of `mesh` (sorted largest-variance first) via
/// 3x3 symmetric Jacobi eigendecomposition of the area-weighted centroid
/// covariance matrix.
fn pca_axes(mesh: &Polyhedron) -> [[f64; 3]; 3] {
    let default_axes = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]];
    let mut total_area = 0.0;
    let mut mean = [0.0; 3];
    for &[a, b, c] in &mesh.triangles {
        let va = mesh.vertices[a];
        let vb = mesh.vertices[b];
        let vc = mesh.vertices[c];
        let area = array::norm(array::cross(array::sub(vb, va), array::sub(vc, va)));
        if !area.is_finite() || area <= 0.0 {
            continue;
        }
        let centroid = array::scale(array::add(array::add(va, vb), vc), 1.0 / 3.0);
        mean = array::add(mean, array::scale(centroid, area));
        total_area += area;
    }
    if !total_area.is_finite() || total_area <= 0.0 {
        return default_axes;
    }
    mean = array::scale(mean, 1.0 / total_area);

    let mut cov = [[0.0_f64; 3]; 3];
    for &[a, b, c] in &mesh.triangles {
        let va = mesh.vertices[a];
        let vb = mesh.vertices[b];
        let vc = mesh.vertices[c];
        let area = array::norm(array::cross(array::sub(vb, va), array::sub(vc, va)));
        if !area.is_finite() || area <= 0.0 {
            continue;
        }
        let centroid = array::scale(array::add(array::add(va, vb), vc), 1.0 / 3.0);
        let d = array::sub(centroid, mean);
        for row in 0..3 {
            for col in 0..3 {
                cov[row][col] += area * d[row] * d[col];
            }
        }
    }

    let mut eigvecs = default_axes;
    for _ in 0..MAX_JACOBI_SWEEPS {
        let pairs = [(0, 1), (0, 2), (1, 2)];
        let mut row_p = 0;
        let mut col_q = 1;
        let mut max_off = cov[0][1].abs();
        for &(row_i, col_j) in &pairs[1..] {
            let val = cov[row_i][col_j].abs();
            if val > max_off {
                max_off = val;
                row_p = row_i;
                col_q = col_j;
            }
        }
        let scale = cov[0][0].abs() + cov[1][1].abs() + cov[2][2].abs();
        if max_off <= JACOBI_TOLERANCE * scale.max(1.0) {
            break;
        }
        let diff = cov[col_q][col_q] - cov[row_p][row_p];
        let apq = cov[row_p][col_q];
        let tau = diff / (2.0 * apq);
        let tan_val = if tau >= 0.0 {
            1.0 / (tau + (1.0 + tau * tau).sqrt())
        } else {
            -1.0 / (-tau + (1.0 + tau * tau).sqrt())
        };
        let cos_val = 1.0 / (1.0 + tan_val * tan_val).sqrt();
        let sin_val = tan_val * cos_val;

        let app = cov[row_p][row_p];
        let aqq = cov[col_q][col_q];
        cov[row_p][row_p] = app - tan_val * apq;
        cov[col_q][col_q] = aqq + tan_val * apq;
        cov[row_p][col_q] = 0.0;
        cov[col_q][row_p] = 0.0;
        for row_r in 0..3 {
            if row_r != row_p && row_r != col_q {
                let arp = cov[row_r][row_p];
                let arq = cov[row_r][col_q];
                cov[row_r][row_p] = cos_val * arp - sin_val * arq;
                cov[row_p][row_r] = cov[row_r][row_p];
                cov[row_r][col_q] = sin_val * arp + cos_val * arq;
                cov[col_q][row_r] = cov[row_r][col_q];
            }
            let vp = eigvecs[row_p][row_r];
            let vq = eigvecs[col_q][row_r];
            eigvecs[row_p][row_r] = cos_val * vp - sin_val * vq;
            eigvecs[col_q][row_r] = sin_val * vp + cos_val * vq;
        }
    }

    let mut indexed = [
        (cov[0][0], eigvecs[0]),
        (cov[1][1], eigvecs[1]),
        (cov[2][2], eigvecs[2]),
    ];
    indexed.sort_by(|a, b| b.0.total_cmp(&a.0));
    let mut out = default_axes;
    for (slot, (_, vec)) in out.iter_mut().zip(indexed) {
        let len = array::norm(vec);
        if len.is_finite() && len > 0.0 {
            *slot = array::scale(vec, 1.0 / len);
        }
    }
    out
}

/// Splits `mesh` into vertex-connected components, dropping negligible slivers.
fn split_connected_components(mesh: Polyhedron, total_mesh_vol: f64) -> Vec<(Polyhedron, f64)> {
    let n = mesh.vertices.len();
    if n == 0 || mesh.triangles.is_empty() {
        return Vec::new();
    }
    let mut parent: Vec<usize> = (0..n).collect();
    for &[a, b, c] in &mesh.triangles {
        uf_union(&mut parent, a, b);
        uf_union(&mut parent, b, c);
    }

    let mut groups: BTreeMap<usize, Vec<[usize; 3]>> = BTreeMap::new();
    for &tri in &mesh.triangles {
        let root = uf_find(&mut parent, tri[0]);
        groups.entry(root).or_default().push(tri);
    }

    if groups.len() == 1 {
        let Some(vol) = signed_volume(&mesh.vertices, &mesh.triangles) else {
            return Vec::new();
        };
        if vol > MIN_COMPONENT_VOLUME_SHARE * total_mesh_vol {
            return vec![(mesh, vol)];
        }
        return Vec::new();
    }

    let mut result: Vec<(Polyhedron, f64)> = Vec::new();
    let mut has_internal_void = false;
    for tris in groups.into_values() {
        if tris.len() < 4 {
            continue;
        }
        let mut remap: HashMap<usize, usize> = HashMap::new();
        let mut verts: Vec<[f64; 3]> = Vec::new();
        let mut remapped: Vec<[usize; 3]> = Vec::new();
        for [a, b, c] in tris {
            let mut tri = [0_usize; 3];
            for (slot, orig) in tri.iter_mut().zip([a, b, c]) {
                if let Some(&idx) = remap.get(&orig) {
                    *slot = idx;
                } else {
                    let idx = verts.len();
                    verts.push(mesh.vertices[orig]);
                    remap.insert(orig, idx);
                    *slot = idx;
                }
            }
            remapped.push(tri);
        }
        if let Some(vol) = signed_volume(&verts, &remapped) {
            if vol < -MIN_COMPONENT_VOLUME_SHARE * total_mesh_vol {
                has_internal_void = true;
                break;
            }
            if vol > MIN_COMPONENT_VOLUME_SHARE * total_mesh_vol {
                result.push((
                    Polyhedron {
                        vertices: verts,
                        triangles: remapped,
                    },
                    vol,
                ));
            }
        }
    }
    if has_internal_void {
        if let Some(vol) = signed_volume(&mesh.vertices, &mesh.triangles) {
            if vol > MIN_COMPONENT_VOLUME_SHARE * total_mesh_vol {
                return vec![(mesh, vol)];
            }
        }
        return Vec::new();
    }
    result
}

fn uf_find(parent: &mut [usize], mut x: usize) -> usize {
    while parent[x] != x {
        parent[x] = parent[parent[x]];
        x = parent[x];
    }
    x
}

fn uf_union(parent: &mut [usize], a: usize, b: usize) {
    let ra = uf_find(parent, a);
    let rb = uf_find(parent, b);
    if ra != rb {
        if ra < rb {
            parent[rb] = ra;
        } else {
            parent[ra] = rb;
        }
    }
}
