// SPDX-License-Identifier: Apache-2.0
//! The second member table of a profile-2d object (§5.1), which names the
//! curve of an entry whose first identifier names no profile item.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;

use super::{
    curve_direction, member, Member, ARC_CLASS, CIRCLE_CLASS, CONSTRUCTION_MEMBER,
    ELLIPTICAL_ARC_CLASS, LINE_CLASS, SPLINE_CLASS, WORD,
};
use crate::extents::DIMENSION_CLASS;
use crate::layout::{profile_2d, profile_2d_current_members as current};
use crate::psm::{Cluster, Object, TypeTable};

/// Distance in millimetres within which two curve ends are one point.
pub(crate) const EPS_ENDPOINT: f64 = 1e-6;
/// The last letters of the class name of every profile item but a dimension.
const PROFILE_ITEM_SUFFIX: &str = "2d";

/// The second member table of `list`, whose first table has `first` entries.
/// `None` where the marker does not match or the table does not fit.
fn table(list: &Object<'_>, first: usize) -> Option<Vec<u32>> {
    let base = profile_2d::FIRST_MEMBER.checked_add(first.checked_mul(WORD)?)?;
    let bytes = list.bytes.get(base..)?;
    let class = bytes.get(current::CLASS..current::COUNT)?;
    if bytes.get(current::MARKER).copied() != Some(current::MARKER_VALUE)
        || class != current::CLASS_VALUE
    {
        return None;
    }
    let count = usize::try_from(View::u32_le_at(bytes, current::COUNT)?).ok()?;
    if count > first || count > bytes.len().checked_sub(current::FIRST_MEMBER)? / WORD {
        return None;
    }
    let mut ids = Vec::new();
    for index in 0..count {
        ids.push(View::u32_le_at(
            bytes,
            current::FIRST_MEMBER.checked_add(index.checked_mul(WORD)?)?,
        )?);
    }
    Some(ids)
}

/// What the second table states about the entries of the first one, by entry
/// index. The tables pair by index up to the first entry of the second one that
/// repeats another entry of the first.
#[derive(Default)]
pub(super) struct Pairs {
    /// The curves at the entries that name no profile item.
    pub(super) replaced: BTreeMap<usize, u32>,
    /// The construction curves: those at the entries [`CONSTRUCTION_MEMBER`].
    pub(super) construction: BTreeMap<usize, u32>,
    /// The entries that are equal in both tables.
    pub(super) kept: BTreeSet<usize>,
    /// The stated identifier of a curve by the identifier that the second table
    /// gives to an equal curve.
    pub(super) aliases: BTreeMap<u32, u32>,
}

/// Whether two curve objects state one curve in one direction.
fn same_curve(cluster: &Cluster<'_>, types: &TypeTable, a: u32, b: u32) -> bool {
    match (member(cluster, types, a), member(cluster, types, b)) {
        (Member::Curve(first), Member::Curve(second)) => {
            first == second
                && curve_direction(cluster, types, a) == curve_direction(cluster, types, b)
        }
        _ => false,
    }
}

pub(super) fn pairs(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    list: &Object<'_>,
    first: &[u32],
) -> Pairs {
    let class_of = |id: u32| {
        cluster
            .object(id)
            .and_then(|object| types.class_name(object.form, object.flags))
    };
    let second = table(list, first.len()).unwrap_or_default();
    let listed: BTreeSet<u32> = first.iter().copied().collect();
    let mut found = Pairs::default();
    for (index, (&old, &new)) in first.iter().zip(&second).enumerate() {
        if old == new {
            found.kept.insert(index);
            continue;
        }
        if listed.contains(&new) {
            break;
        }
        let names_item = class_of(old)
            .is_some_and(|class| class == DIMENSION_CLASS || class.ends_with(PROFILE_ITEM_SUFFIX));
        let class = class_of(new);
        let names_curve = matches!(
            class,
            Some(LINE_CLASS | CIRCLE_CLASS | ARC_CLASS | SPLINE_CLASS)
        );
        if old == CONSTRUCTION_MEMBER {
            if names_curve || class == Some(ELLIPTICAL_ARC_CLASS) {
                found.construction.insert(index, new);
            }
        } else if !names_item && names_curve {
            found.replaced.insert(index, new);
        } else if names_curve && same_curve(cluster, types, old, new) {
            found.aliases.insert(new, old);
        }
    }
    found
}

/// The stored start and end of a curve that has them. `Ok(None)` is a curve
/// with no end, and an error a curve whose ends are not known.
pub(crate) fn curve_ends(curve: &PlanarCurve) -> Result<Option<[(f64, f64); 2]>, ()> {
    match curve {
        PlanarCurve::Point(_)
        | PlanarCurve::Circle { .. }
        | PlanarCurve::Ellipse { range: None, .. } => Ok(None),
        PlanarCurve::Line { start, end } => {
            let (a, b) = (start.get(), end.get());
            Ok(Some([(a.u, a.v), (b.u, b.v)]))
        }
        PlanarCurve::Arc {
            center,
            radius,
            start,
            end,
        } => {
            let (c, r) = (center.get(), radius.get());
            let at = |angle: f64| (c.u + r * angle.cos(), c.v + r * angle.sin());
            Ok(Some([at(start.get()), at(end.get())]))
        }
        PlanarCurve::Ellipse {
            center,
            major,
            radii: [first, second],
            range: Some(range),
        } => {
            let (c, [x, y]) = (center.get(), major.get());
            Ok(Some(range.map(|angle| {
                let along = first.get() * angle.get().cos();
                let across = second.get() * angle.get().sin();
                (c.u + along * x - across * y, c.v + along * y + across * x)
            })))
        }
        PlanarCurve::Nurbs(spline) => {
            // The reader takes the order from the first knot, so the start is
            // clamped. The end pole is the curve end only for a clamped end.
            let knots = spline.knots();
            let poles = spline.pole_rows().raw_points();
            let (Some(first), Some(last)) = (poles.first(), poles.last()) else {
                return Err(());
            };
            if knots.get(poles.len()) != knots.last() {
                return Err(());
            }
            Ok(Some([(first.u, first.v), (last.u, last.v)]))
        }
        _ => Err(()),
    }
}

/// Whether the line `curve` runs between two ends of `curves` that meet no
/// other end. A line of `curves` between the same ends encloses no region with
/// it.
pub(super) fn joins_free_ends(curves: &[(u32, PlanarCurve)], curve: &PlanarCurve) -> bool {
    let near = |a: (f64, f64), b: (f64, f64)| (a.0 - b.0).hypot(a.1 - b.1) <= EPS_ENDPOINT;
    let Ok(Some([start, end])) = curve_ends(curve) else {
        return false;
    };
    let mut others = Vec::new();
    for (_, other) in curves {
        let Ok(ends) = curve_ends(other) else {
            return false;
        };
        if let (PlanarCurve::Line { .. }, Some([a, b])) = (other, ends) {
            if (near(start, a) && near(end, b)) || (near(start, b) && near(end, a)) {
                return false;
            }
        }
        others.extend(ends.into_iter().flatten());
    }
    let free = |point| others.iter().filter(|other| near(point, **other)).count() == 1;
    !near(start, end) && free(start) && free(end)
}
