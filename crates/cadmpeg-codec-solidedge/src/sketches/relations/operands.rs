// SPDX-License-Identifier: Apache-2.0
//! The operands of relations and dimensions (`docs/formats/solidedge.md`
//! §5.5): the stated curves of a profile and the projections of model curves.

use std::borrow::Cow;
use std::collections::BTreeMap;

use cadmpeg_ir::design::ops::sketch::PlanarCurve;

use super::super::{
    arc, arc_direction, circle, clockwise_member, line, ARC_CLASS, CIRCLE_CLASS, CLOCKWISE,
    ELLIPTICAL_ARC_CLASS, HOLE_2D_CLASS, LINE_CLASS, SPLINE_CLASS,
};
use super::{Place, PointOf};
use crate::layout::line_2d;
use crate::proxy::PROXY_CLASS;
use crate::psm::{Cluster, TypeTable};

/// The class of a reference to geometry of another document.
const EXTERNAL_CLASS: &str = "CLSID_JExtRefObject";
/// The bytes of a curve class identifier.
const CLASS_BYTES: usize = 16;
/// The last bytes that the curve class identifiers in a proxy share.
const CURVE_TAIL: [u8; 8] = [0x8a, 0xea, 0x08, 0x00, 0x36, 0x01, 0xb4, 0x4a];
/// The first bytes of the class identifiers of a line, a circle and an arc.
const LINE_ID: [u8; 8] = [0xc0, 0x13, 0x4e, 0x2d, 0xd1, 0xd3, 0xcd, 0x11];
const CIRCLE_ID: [u8; 8] = [0x80, 0xd2, 0x2a, 0x90, 0xe1, 0xd3, 0xcd, 0x11];
const ARC_ID: [u8; 8] = [0x00, 0x0a, 0x65, 0x9d, 0xe1, 0xd3, 0xcd, 0x11];
/// Bytes from the end of the class identifier in a proxy to the fields that a
/// curve object holds from its first coordinate.
const FIELDS_AFTER_CLASS: usize = 2;

/// Why a profile member is not stated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Unread {
    /// This curve object is not in the profile.
    Outside(u32),
    /// An operand is model geometry that the relation cannot name.
    Model,
    /// The value is the size of a hole position.
    HoleSize,
    Other,
}

/// What a stored point index names on its curve (§5.5).
pub(super) enum Index {
    Point(PointOf),
    /// The middle of a line.
    Middle(u32),
}

/// The curves that the relations of one profile can name.
#[derive(Clone, Copy)]
pub(crate) struct Scope<'a> {
    pub(crate) cluster: &'a Cluster<'a>,
    pub(crate) types: &'a TypeTable,
    /// The stated curves of the profile by member identifier.
    pub(crate) curves: &'a BTreeMap<u32, &'a PlanarCurve>,
    /// The stated identifier of a curve by its other identifier (§5.1).
    pub(crate) aliases: &'a BTreeMap<u32, u32>,
}

impl<'a> Scope<'a> {
    pub(super) fn class(&self, id: u32) -> Option<&'a str> {
        let object = self.cluster.object(id)?;
        self.types.class_name(object.form, object.flags)
    }

    /// Whether `id` is a stated curve of the profile.
    pub(super) fn own(&self, id: u32) -> bool {
        self.curves.contains_key(&id)
    }

    /// Whether `id` names an object that can be an operand.
    pub(super) fn names_operand(&self, id: u32) -> bool {
        self.class(id)
            .is_some_and(|class| is_curve(class) || class == PROXY_CLASS || class == EXTERNAL_CLASS)
    }

    /// The identifier of the curve that the stored operand `id` names.
    pub(super) fn resolve(&self, id: u32) -> Result<u32, Unread> {
        if self.own(id) {
            return Ok(id);
        }
        let id = self.aliases.get(&id).copied().unwrap_or(id);
        if self.own(id) {
            return Ok(id);
        }
        match self.class(id) {
            Some(class) if is_curve(class) => Err(Unread::Outside(id)),
            Some(PROXY_CLASS) if self.projection(id).is_some() => Ok(id),
            Some(PROXY_CLASS | EXTERNAL_CLASS) => Err(Unread::Model),
            _ => Err(Unread::Other),
        }
    }

    /// The curve `id` in the coordinates of the profile.
    pub(super) fn curve(&self, id: u32) -> Option<Cow<'a, PlanarCurve>> {
        match self.curves.get(&id) {
            Some(curve) => Some(Cow::Borrowed(*curve)),
            None => self.projection(id).map(|(curve, _)| Cow::Owned(curve)),
        }
    }

    /// The projection that the proxy `id` stores, and whether it is an arc
    /// that runs clockwise.
    fn projection(&self, id: u32) -> Option<(PlanarCurve, bool)> {
        if self.class(id)? != PROXY_CLASS {
            return None;
        }
        projection(self.cluster.object(id)?.bytes)
    }

    fn clockwise(&self, id: u32) -> bool {
        if self.own(id) {
            clockwise_member(self.cluster, self.types, id)
        } else {
            self.projection(id).is_some_and(|(_, clockwise)| clockwise)
        }
    }

    /// The point that the stored index `stored` names on the curve `curve`.
    pub(super) fn index(&self, curve: u32, stored: u32) -> Result<Index, Unread> {
        let shape = self.curve(curve).ok_or(Unread::Other)?;
        let place = match (shape.as_ref(), stored) {
            (PlanarCurve::Point(_), 0) => None,
            (PlanarCurve::Line { .. }, 2) => return Ok(Index::Middle(curve)),
            (PlanarCurve::Line { .. } | PlanarCurve::Nurbs(_), 0) => Some(Place::Start),
            (PlanarCurve::Line { .. } | PlanarCurve::Nurbs(_), 1) => Some(Place::End),
            (PlanarCurve::Circle { .. } | PlanarCurve::Arc { .. }, 0) => Some(Place::Center),
            // A clockwise arc states its two ends in exchanged order.
            (PlanarCurve::Arc { .. }, 1 | 2) => {
                if (stored == 1) == self.clockwise(curve) {
                    Some(Place::End)
                } else {
                    Some(Place::Start)
                }
            }
            _ => return Err(Unread::Other),
        };
        Ok(Index::Point(PointOf {
            curve,
            place,
            index: stored,
        }))
    }
}

fn is_curve(class: &str) -> bool {
    matches!(
        class,
        LINE_CLASS | CIRCLE_CLASS | ARC_CLASS | ELLIPTICAL_ARC_CLASS | SPLINE_CLASS | HOLE_2D_CLASS
    )
}

/// The projected curve in the bytes of a proxy, and whether it is an arc that
/// runs clockwise. `None` where the bytes hold no curve class identifier, or
/// more than one.
fn projection(bytes: &[u8]) -> Option<(PlanarCurve, bool)> {
    let mut ends = bytes
        .windows(CURVE_TAIL.len())
        .enumerate()
        .filter(|(_, window)| *window == CURVE_TAIL)
        .map(|(at, _)| at + CURVE_TAIL.len());
    let end = ends.next()?;
    if ends.next().is_some() {
        return None;
    }
    let id = bytes.get(end.checked_sub(CLASS_BYTES)?..end.checked_sub(CURVE_TAIL.len())?)?;
    // The fields have the distances that they have in a curve object.
    let object = bytes.get(
        end.checked_add(FIELDS_AFTER_CLASS)?
            .checked_sub(line_2d::X0)?..,
    )?;
    if id == LINE_ID {
        Some((line(object)?, false))
    } else if id == CIRCLE_ID {
        Some((circle(object)?, false))
    } else if id == ARC_ID {
        Some((arc(object)?, arc_direction(object) == Some(CLOCKWISE)))
    } else {
        None
    }
}
