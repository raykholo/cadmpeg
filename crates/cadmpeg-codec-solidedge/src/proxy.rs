// SPDX-License-Identifier: Apache-2.0
//! Topology proxies (`docs/formats/solidedge.md` §7.6): the geometry record of
//! a `CLSID_JMTopologyProxy` object, read from the byte after its geometry
//! class identifier. A straight edge is stated as a pick whose witness holds
//! the edge end points.
//!
//! Stored lengths are metres; the design states millimetres.

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::selection::{
    Anchor, MemberOrder, Members, NativeOwner, PickTarget, Picked, Picks, Selection, Witness,
};
use cadmpeg_ir::geometry::{analytic::PlaneSurface, InlineSurface};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::units::{FinitePoint3, UnitVector3};
use std::collections::BTreeSet;

use crate::extents::MM_PER_M;
use crate::features::feature_id;
use crate::layout::{
    feature_reference, line_cache_header, line_cache_record, proxy_line, proxy_plane,
    straight_edge_proxy,
};
use crate::psm::Object;
use cadmpeg_ir::geometry::{analytic::PlaneSurface, InlineSurface};

/// Bytes of one `f64`.
const REAL: usize = 8;
/// The last ten bytes of the geometry class identifier of a topology proxy
/// (§7.6).
const GEOMETRY_TAIL: [u8; 10] = [0xce, 0x11, 0x9a, 0x5e, 0x08, 0x00, 0x36, 0x9b, 0x41, 0x02];
/// The geometry kind byte of a straight edge (§7.6).
const GEOMETRY_LINE: u8 = proxy_line::KIND_VALUE;
const GEOMETRY_LINE_PREFIX: [u8; 6] = [0x74, 0x0c, 0x54, 0x25, 0x15, 0x3a];
/// Bytes from the geometry kind byte of a straight edge to its start, its
/// direction and its length (§7.6).
const LINE_START: usize = proxy_line::START;
const LINE_DIRECTION: usize = proxy_line::DIRECTION;
const LINE_LENGTH: usize = proxy_line::LENGTH;
/// A stored edge direction has unit length within this distance.
const EPS_DIRECTION_UNIT: f64 = 1e-6;

/// The straight edge a proxy stores, in millimetres.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct EdgeLine {
    pub(crate) start: Vector3,
    pub(crate) direction: Vector3,
    pub(crate) length: f64,
}

impl EdgeLine {
    /// The end point: the start advanced by the length along the direction.
    pub(crate) fn end(&self) -> Vector3 {
        Vector3::new(
            self.start.x + self.direction.x * self.length,
            self.start.y + self.direction.y * self.length,
            self.start.z + self.direction.z * self.length,
        )
    }
}

/// The offset of the geometry record of a proxy: the byte after the geometry
/// class identifier (§7.6).
fn geometry_at(bytes: &[u8]) -> Option<usize> {
    bytes
        .windows(GEOMETRY_TAIL.len())
        .position(|window| window == GEOMETRY_TAIL)
        .map(|at| at + GEOMETRY_TAIL.len())
}

pub(crate) fn has_geometry(bytes: &[u8]) -> bool {
    geometry_at(bytes).is_some()
}

/// Three consecutive finite `f64` at `at`, in metres.
fn vector(bytes: &[u8], at: usize) -> Option<Vector3> {
    let real = |index: usize| {
        index
            .checked_mul(REAL)
            .and_then(|offset| at.checked_add(offset))
            .and_then(|offset| View::f64_le_at(bytes, offset))
            .filter(|value| value.is_finite())
    };
    Some(Vector3::new(real(0)?, real(1)?, real(2)?))
}

/// The edge line of the bytes of a topology proxy. `None` where the proxy
/// holds no straight edge, a value is not finite, the direction is not a unit
/// vector, or the length is not positive.
pub(crate) fn edge_line(bytes: &[u8]) -> Option<EdgeLine> {
    line_at(bytes, geometry_at(bytes)?)
}

fn line_at(bytes: &[u8], at: usize) -> Option<EdgeLine> {
    if bytes.get(at) != Some(&GEOMETRY_LINE) {
        return None;
    }
    let start = vector(bytes, at.checked_add(LINE_START)?)?;
    let direction = vector(bytes, at.checked_add(LINE_DIRECTION)?)?;
    let length = View::f64_le_at(bytes, at.checked_add(LINE_LENGTH)?)?;
    if (direction.norm() - 1.0).abs() > EPS_DIRECTION_UNIT || !length.is_finite() || length <= 0.0 {
        return None;
    }
    Some(EdgeLine {
        start: Vector3::new(start.x * MM_PER_M, start.y * MM_PER_M, start.z * MM_PER_M),
        direction,
        length: length * MM_PER_M,
    })
}

pub(crate) fn cached_lines(bytes: &[u8], at: usize) -> Option<Vec<(EdgeLine, [u8; 6])>> {
    let count = usize::try_from(View::u32_le_at(
        bytes,
        at.checked_add(line_cache_header::COUNT)?,
    )?)
    .ok()?;
    let first = at.checked_add(line_cache_header::LEN)?;
    let end = first.checked_add(count.checked_mul(line_cache_record::LEN)?)?;
    if count == 0 || end > bytes.len() {
        return None;
    }
    let mut lines = Vec::new();
    for record in bytes.get(first..end)?.chunks_exact(line_cache_record::LEN) {
        let prefix = record.get(..line_cache_record::GEOMETRY)?.try_into().ok()?;
        lines.push((line_at(record, line_cache_record::GEOMETRY)?, prefix));
    }
    Some(lines)
}

pub(crate) fn edge_lines(bytes: &[u8]) -> Option<Vec<EdgeLine>> {
    let mut lines = Vec::new();
    for (at, window) in bytes.windows(GEOMETRY_TAIL.len()).enumerate() {
        if window == GEOMETRY_TAIL {
            if bytes.get(at.checked_sub(GEOMETRY_LINE_PREFIX.len())?..at)? != GEOMETRY_LINE_PREFIX {
                return None;
            }
            lines.push(line_at(bytes, at.checked_add(GEOMETRY_TAIL.len())?)?);
        }
    }
    (!lines.is_empty()).then_some(lines)
}

pub(crate) fn source_feature(bytes: &[u8], allowed: &BTreeSet<u32>) -> Option<u32> {
    let mut source = None;
    for triple in bytes.windows(feature_reference::LEN) {
        if View::u32_le_at(triple, feature_reference::MARKER)? != feature_reference::MARKER_VALUE
            || View::u32_le_at(triple, feature_reference::FLAGS)? != feature_reference::FLAGS_VALUE
        {
            continue;
        }
        let id = View::u32_le_at(triple, feature_reference::OBJECT)?;
        if allowed.contains(&id) {
            if source.is_some_and(|previous| previous != id) {
                return None;
            }
            source = Some(id);
        }
    }
    source
}

pub(crate) fn edge_selections<O: MemberOrder>(
    bytes: &[u8],
    source: Option<u32>,
) -> Result<Selection<O>, String> {
    let lines = edge_lines(bytes)
        .ok_or_else(|| "the proxy does not contain only straight edges".to_owned())?;
    let mut picks = Vec::new();
    for line in lines {
        let endpoints = [point(line.start), point(line.end())];
        let [Some(start), Some(end)] = endpoints else {
            return Err("the proxy endpoints are not finite".to_owned());
        };
        picks.push(Picked {
            target: PickTarget::Native {
                within: source.map(|id| NativeOwner::Feature(crate::features::feature_id(id))),
            },
            context: None,
            native: None,
            domain: None,
            resolved: None,
            witness: Some(Witness {
                point: None,
                direction: UnitVector3::normalized(line.direction),
                endpoints: Some([start, end]),
                frame: None,
                curves: Vec::new(),
                surface: None,
                body: None,
            }),
        });
    }
    Ok(Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(picks).map_err(|_| "the proxy repeats an edge".to_owned())?,
        ),
        native: None,
    })
}

fn plane_surface(bytes: &[u8], at: usize) -> Option<(PlaneSurface, UnitVector3)> {
    let bytes = bytes.get(at..at.checked_add(proxy_plane::LEN)?)?;
    if bytes.get(proxy_plane::KIND) != Some(&proxy_plane::KIND_VALUE) {
        return None;
    }
    let origin = vector(bytes, proxy_plane::POINT)? * MM_PER_M;
    let normal = vector(bytes, proxy_plane::NORMAL)?;
    let u_axis = vector(bytes, proxy_plane::U_AXIS)?;
    Some((
        PlaneSurface::try_new(Point3::new(origin.x, origin.y, origin.z), normal, u_axis).ok()?,
        UnitVector3::normalized(normal)?,
    ))
}

pub(crate) fn face_selections<O: MemberOrder>(
    bytes: &[u8],
    source: u32,
) -> Result<Selection<O>, String> {
    let mut picks = Vec::new();
    for (at, window) in bytes.windows(GEOMETRY_TAIL.len()).enumerate() {
        if window != GEOMETRY_TAIL {
            continue;
        }
        let at = at
            .checked_add(GEOMETRY_TAIL.len())
            .ok_or_else(|| "the plane offset overflows".to_owned())?;
        let (plane, _) = plane_surface(bytes, at)
            .ok_or_else(|| "a selected plane is incomplete or invalid".to_owned())?;
        picks.push(Picked {
            target: PickTarget::Native {
                within: Some(NativeOwner::Feature(crate::features::feature_id(source))),
            },
            context: None,
            native: None,
            domain: None,
            resolved: None,
            witness: Some(Witness {
                point: None,
                direction: None,
                endpoints: None,
                frame: None,
                curves: Vec::new(),
                surface: Some(InlineSurface::Plane(plane)),
                body: None,
            }),
        });
    }
    if picks.is_empty() {
        return Err("the face proxy stores no planes".to_owned());
    }
    Ok(Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(picks)
                .map_err(|_| "the face proxy has repeated planar witnesses".to_owned())?,
        ),
        native: None,
    })
}

/// The point a vertex proxy stores, in millimetres. `None` where the proxy
/// holds no geometry record or a value is not finite.
pub(crate) fn vertex_point(bytes: &[u8]) -> Option<Vector3> {
    let point = vector(bytes, geometry_at(bytes)?)?;
    Some(Vector3::new(
        point.x * MM_PER_M,
        point.y * MM_PER_M,
        point.z * MM_PER_M,
    ))
}

/// The planar face selected by a topology proxy (§7.6).
pub(crate) fn face_selection<O: MemberOrder>(proxy: &Object<'_>) -> (Selection<O>, bool) {
    let read = planar_pick(proxy.bytes).and_then(|pick| Members::new(vec![pick]).ok());
    let stated = read.is_some();
    (
        Selection {
            at: Anchor::Input,
            picks: read.map_or(Picks::Unread, Picks::Named),
            native: None,
        },
        stated,
    )
}

pub(crate) fn creating_feature(bytes: &[u8]) -> Option<u32> {
    (bytes.len() == straight_edge_proxy::LEN
        && View::u32_le_at(bytes, straight_edge_proxy::MARKER) == Some(16)
        && View::u32_le_at(bytes, straight_edge_proxy::FLAGS) == Some(0x80000000))
    .then(|| View::u32_le_at(bytes, straight_edge_proxy::CREATING_FEATURE))
    .flatten()
}

pub(crate) fn planar_pick(bytes: &[u8]) -> Option<Picked> {
    let at = geometry_at(bytes)?;
    let (surface, normal) = plane_surface(bytes, at)?;
    Some(Picked {
        target: PickTarget::Native { within: None },
        context: None,
        native: None,
        domain: None,
        resolved: None,
        witness: Some(Witness {
            direction: Some(normal),
            surface: Some(InlineSurface::Plane(surface)),
            ..Witness::default()
        }),
    })
}

fn point(at: Vector3) -> Option<FinitePoint3> {
    FinitePoint3::new(Point3::new(at.x, at.y, at.z))
}

/// The selection of the edge a proxy object stores: one
/// native pick whose witness holds the edge end points and direction.
/// `Picks::Unread` where the object does not store a straight edge.
pub(crate) fn edge_selection<O: MemberOrder>(
    proxy: &Object<'_>,
    creating: Option<u32>,
) -> (Selection<O>, bool) {
    let read = edge_line(proxy.bytes).and_then(|line| {
        let pick = Picked {
            target: PickTarget::Native {
                within: creating.map(|id| NativeOwner::Feature(feature_id(id))),
            },
            context: None,
            native: None,
            domain: None,
            witness: Some(Witness {
                point: None,
                direction: UnitVector3::normalized(line.direction),
                endpoints: Some([point(line.start)?, point(line.end())?]),
                frame: None,
                curves: Vec::new(),
                surface: None,
                body: None,
            }),
            resolved: None,
        };
        Members::new(vec![pick]).ok()
    });
    let stated = read.is_some();
    let picks = read.map_or(Picks::Unread, Picks::Named);
    (
        Selection {
            at: Anchor::Input,
            picks,
            native: None,
        },
        stated,
    )
}

#[cfg(test)]
mod tests;
