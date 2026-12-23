// SPDX-License-Identifier: Apache-2.0
//! The sphere that a `SPUN_SURF` of a circle states.
//!
//! A circle in a meridian plane, centred on the spin axis, revolves to a
//! sphere. The full circle covers that sphere twice with opposite normals. The
//! two stated degeneracies are the poles, and their order in the profile
//! parameter selects the half circle and so the side of the normal.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::geometry::analytic::{CircleCurve, SphereSurface};
use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
use cadmpeg_ir::ids::CurveId;
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::scalar::{NonZeroLength, PositiveLength};
use cadmpeg_ir::units::{FinitePoint3, OrthonormalFrame3};

use super::node_kind::NodeKind;
use super::topology::{Graph, SpunSurface};

/// The largest cosine between the circle normal and the spin axis of a
/// meridian circle.
const MERIDIAN_COSINE: f64 = 1.0e-9;

/// A `SPUN_SURF` record as a sphere.
#[derive(Debug, Clone, Copy)]
pub(crate) struct SpunSphere {
    pub(crate) surface: SphereSurface,
    /// Whether the normal of the record's parameters points to the centre.
    pub(crate) inward: bool,
}

/// The spun surfaces of `graph` that transfer as spheres, by XMT identity.
///
/// A sphere has other parameters than the `SPUN_SURF`, so a record is one only
/// where no edge and no offset states anything in those parameters: it carries
/// at least one FACE, every such FACE has vertex loops alone, and no
/// `OFFSET_SURF` names it.
pub(crate) fn spun_spheres(
    graph: &Graph,
    spun_surfaces: &[SpunSurface],
    curves_by_xmt: &BTreeMap<u32, CurveId>,
    ir: &CadIr,
) -> BTreeMap<u32, SpunSphere> {
    let profiles: BTreeSet<&CurveId> = spun_surfaces
        .iter()
        .filter(|spun| spun.degeneracies.is_some())
        .filter_map(|spun| curves_by_xmt.get(&spun.profile))
        .collect();
    if profiles.is_empty() {
        return BTreeMap::new();
    }
    let circles: BTreeMap<&CurveId, CircleCurve> = ir
        .geometry
        .curves
        .iter()
        .filter(|curve| profiles.contains(&curve.id))
        .filter_map(|curve| match &curve.geometry {
            CurveGeometry::Solved(SolvedCurveGeometry::Circle(circle)) => {
                Some((&curve.id, *circle))
            }
            _ => None,
        })
        .collect();
    let tolerance = ir.tolerances.linear.get();
    let mut spheres: BTreeMap<u32, SpunSphere> = spun_surfaces
        .iter()
        .filter_map(|spun| {
            let circle = circles.get(curves_by_xmt.get(&spun.profile)?)?;
            Some((spun.xmt, sphere_of(spun, circle, tolerance)?))
        })
        .collect();
    if spheres.is_empty() {
        return spheres;
    }
    let mut faced = BTreeSet::new();
    for face in graph.of_kind(NodeKind::Face) {
        let Some(surface) = face.face_fields().and_then(|fields| fields.surface) else {
            continue;
        };
        let xmt = u32::from(surface);
        if !spheres.contains_key(&xmt) {
            continue;
        }
        if graph.face_has_no_edge(face) {
            faced.insert(xmt);
        } else {
            spheres.remove(&xmt);
        }
    }
    spheres.retain(|xmt, _| faced.contains(xmt));
    for offset in graph.of_kind(NodeKind::OffsetSurface) {
        if let Some(support) = offset.offset_support() {
            spheres.remove(&support);
        }
    }
    spheres
}

/// The sphere of `spun` over the profile `circle`, where the circle is a
/// meridian centred on the axis and the degeneracies are its poles.
fn sphere_of(spun: &SpunSurface, circle: &CircleCurve, tolerance: f64) -> Option<SpunSphere> {
    let [start, end] = spun
        .degeneracies?
        .map(|point| Point3::new(point[0] * 1000.0, point[1] * 1000.0, point[2] * 1000.0));
    let axis = *spun.axis.as_raw();
    let normal = *circle.frame().axis().as_raw();
    let center = circle.center().get();
    let radius = circle.radius().get();
    let base = Point3::new(
        spun.base[0] * 1000.0,
        spun.base[1] * 1000.0,
        spun.base[2] * 1000.0,
    );
    let on_axis = base.translated(axis, center.vector_from(base).dot(axis));
    if normal.dot(axis).abs() > MERIDIAN_COSINE || center.distance(on_axis) > tolerance {
        return None;
    }
    let [above, below] = [radius, -radius].map(|height| center.translated(axis, height));
    // The normal of profile then angle points away from the axis where the
    // profile runs against the axis direction.
    let inward = if start.distance(above) <= tolerance && end.distance(below) <= tolerance {
        false
    } else if start.distance(below) <= tolerance && end.distance(above) <= tolerance {
        true
    } else {
        return None;
    };
    Some(SpunSphere {
        surface: SphereSurface::new(
            FinitePoint3::new(center)?,
            OrthonormalFrame3::new(axis, normal)?,
            NonZeroLength::from(PositiveLength::new(radius)?),
        ),
        inward,
    })
}
