// SPDX-License-Identifier: Apache-2.0
//! Concavity analysis and bounded pure-Rust 3D convex decomposition.

mod clip;
mod decompose;
mod hull;

use std::collections::HashMap;

use cadmpeg_core::convert::f32_from_f64;
use cadmpeg_core::decode::WorkBudget;
use cadmpeg_ir::math::Point3;

/// Ratio `V_hull / V_mesh` above which a closed solid counts as concave.
pub(crate) const CONCAVITY_VOLUME_RATIO: f64 = 1.05;

use decompose::{decompose_polyhedron, DecomposeOutcome, CLOSED_MESH_LIMIT};
use hull::{convex_hull_volume, signed_volume, surface_closure_ratio, Polyhedron, MAX_HULL_WORK};

/// Measured volume and convex-hull volume of a closed mesh.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Concavity {
    /// Enclosed volume of the mesh.
    pub(crate) mesh_volume: f64,
    /// Enclosed volume of the 3D convex hull of the mesh vertices.
    pub(crate) hull_volume: f64,
}

impl Concavity {
    /// Whether the convex hull is significantly larger than the solid itself.
    pub(crate) fn is_concave(self) -> bool {
        self.mesh_volume > 0.0
            && self.hull_volume.is_finite()
            && self.hull_volume > self.mesh_volume * CONCAVITY_VOLUME_RATIO
    }
}

/// A strictly convex outward-oriented triangle piece in binary32 coordinates.
#[derive(Debug, Clone)]
pub(crate) struct ConvexPiece {
    pub(crate) vertices: Vec<[f32; 3]>,
    pub(crate) triangles: Vec<[u32; 3]>,
}

/// Outcome of decomposing an indexed triangle mesh into strictly convex pieces.
#[derive(Debug)]
pub(crate) enum MeshDecomposition {
    /// The mesh is closed and already convex within [`CONCAVITY_VOLUME_RATIO`].
    AlreadyConvex,
    /// The mesh was decomposed into closed strictly convex polyhedra.
    Pieces(Vec<ConvexPiece>),
    /// Decomposition failed or could not improve on a single convex hull.
    Fallback,
}

/// Measures the enclosed volume and convex-hull volume of a triangle soup.
/// Returns `None` when the soup is open, flat, degenerate, non-finite, or
/// exceeds the local hull work cap.
pub(crate) fn measure_triangles(triangles: &[[Point3; 3]]) -> Option<Concavity> {
    let poly = polyhedron_from_triangles(triangles)?;
    measure_polyhedron(&poly)
}

/// Measures the enclosed volume and convex-hull volume of a closed [`Polyhedron`].
fn measure_polyhedron(poly: &Polyhedron) -> Option<Concavity> {
    let closure = surface_closure_ratio(&poly.vertices, &poly.triangles)?;
    if closure > CLOSED_MESH_LIMIT {
        return None;
    }
    let mesh_volume = signed_volume(&poly.vertices, &poly.triangles)?.abs();
    if !mesh_volume.is_finite() || mesh_volume <= 0.0 {
        return None;
    }
    let budget = WorkBudget::new(MAX_HULL_WORK);
    let hull_volume = convex_hull_volume(&poly.vertices, &budget)?;
    Some(Concavity {
        mesh_volume,
        hull_volume,
    })
}

/// Decomposes an indexed triangle mesh into strictly convex pieces suitable for
/// rigid-body simulators.
pub(crate) fn decompose_indexed_mesh(
    vertices: &[[f32; 3]],
    triangles: &[[u32; 3]],
) -> MeshDecomposition {
    let Some(poly) = polyhedron_from_indexed(vertices, triangles) else {
        return MeshDecomposition::Fallback;
    };
    match decompose_polyhedron(poly) {
        DecomposeOutcome::AlreadyConvex => MeshDecomposition::AlreadyConvex,
        DecomposeOutcome::Fallback => MeshDecomposition::Fallback,
        DecomposeOutcome::Decomposed(pieces) => {
            let mut out = Vec::new();
            for piece in pieces {
                if let Some(convex_piece) = piece_from_polyhedron(&piece) {
                    out.push(convex_piece);
                }
            }
            if out.is_empty() {
                MeshDecomposition::Fallback
            } else {
                MeshDecomposition::Pieces(out)
            }
        }
    }
}

/// Deduplicates a triangle soup into an indexed [`Polyhedron`].
fn polyhedron_from_triangles(triangles: &[[Point3; 3]]) -> Option<Polyhedron> {
    if triangles.len() < 4 {
        return None;
    }
    let mut vertices: Vec<[f64; 3]> = Vec::new();
    let mut indexed: Vec<[usize; 3]> = Vec::new();
    let mut map: HashMap<[u64; 3], usize> = HashMap::new();

    for corners in triangles {
        let mut tri = [0_usize; 3];
        for (slot, corner) in tri.iter_mut().zip(corners) {
            let coords = [corner.x, corner.y, corner.z];
            if !coords.iter().all(|c| c.is_finite()) {
                return None;
            }
            let canonical = coords.map(|c| c + 0.0);
            let key = canonical.map(f64::to_bits);
            *slot = *map.entry(key).or_insert_with(|| {
                let idx = vertices.len();
                vertices.push(canonical);
                idx
            });
        }
        if tri[0] != tri[1] && tri[1] != tri[2] && tri[2] != tri[0] {
            indexed.push(tri);
        }
    }
    if indexed.len() < 4 {
        return None;
    }
    Some(Polyhedron {
        vertices,
        triangles: indexed,
    })
}

/// Converts indexed `f32` vertices and `u32` triangles to an `f64` [`Polyhedron`].
fn polyhedron_from_indexed(
    raw_vertices: &[[f32; 3]],
    raw_triangles: &[[u32; 3]],
) -> Option<Polyhedron> {
    if raw_triangles.len() < 4 {
        return None;
    }
    let mut vertices: Vec<[f64; 3]> = Vec::new();
    for vertex in raw_vertices {
        let coords = vertex.map(f64::from);
        if !coords.iter().all(|c| c.is_finite()) {
            return None;
        }
        vertices.push(coords.map(|c| c + 0.0));
    }
    let mut triangles: Vec<[usize; 3]> = Vec::new();
    for &[a, b, c] in raw_triangles {
        let ia = usize::try_from(a).ok()?;
        let ib = usize::try_from(b).ok()?;
        let ic = usize::try_from(c).ok()?;
        if ia >= vertices.len() || ib >= vertices.len() || ic >= vertices.len() {
            return None;
        }
        if ia != ib && ib != ic && ic != ia {
            triangles.push([ia, ib, ic]);
        }
    }
    if triangles.len() < 4 {
        return None;
    }
    Some(Polyhedron {
        vertices,
        triangles,
    })
}

/// Converts a convex [`Polyhedron`] (`f64`) back into a compact `f32`
/// [`ConvexPiece`], ensuring finite coordinates and at least 4 non-degenerate
/// triangles.
fn piece_from_polyhedron(poly: &Polyhedron) -> Option<ConvexPiece> {
    let mut vertices: Vec<[f32; 3]> = Vec::new();
    let mut triangles: Vec<[u32; 3]> = Vec::new();
    let mut map: HashMap<[u32; 3], u32> = HashMap::new();

    for &[a, b, c] in &poly.triangles {
        let mut tri = [0_u32; 3];
        for (slot, orig) in tri.iter_mut().zip([a, b, c]) {
            let v = *poly.vertices.get(orig)?;
            let mut f32_v = [0.0_f32; 3];
            for (dst, src) in f32_v.iter_mut().zip(v) {
                *dst = f32_from_f64(src)? + 0.0;
            }
            let key = f32_v.map(f32::to_bits);
            *slot = if let Some(&existing) = map.get(&key) {
                existing
            } else {
                let next = u32::try_from(vertices.len()).ok()?;
                vertices.push(f32_v);
                map.insert(key, next);
                next
            };
        }
        if tri[0] != tri[1] && tri[1] != tri[2] && tri[2] != tri[0] {
            triangles.push(tri);
        }
    }

    if vertices.len() < 4 || triangles.len() < 4 {
        return None;
    }
    Some(ConvexPiece {
        vertices,
        triangles,
    })
}

#[cfg(test)]
mod tests;
