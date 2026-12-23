// SPDX-License-Identifier: Apache-2.0
//! The side of the profile on which the thickness of a contour flange lies
//! (`docs/formats/solidedge.md` §15.5).

use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::options::WallSide;
use cadmpeg_ir::document::CadIr;

use crate::psm::{Cluster, TypeTable};
use crate::sketches::current_members::{curve_ends, EPS_ENDPOINT};

type Point = (f64, f64);

/// The assumptions about the walk of a profile.
const ONLY_CURVE: &str = "the profile has one curve, and the walk is read in its stored direction";
const DRAWN_FIRST: &str = "the first profile member has a neighbour at each end, and the walk \
                           is read from the member with the lowest identifier";
const ELLIPTICAL: &str = "the profile holds an elliptical arc, and the walk is read as that of \
                          lines and arcs";
const ALONG_NORMAL: &str = "the side value is read for a projection along the profile normal as \
                            for one against it";

/// Where the walk of a profile starts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Start {
    /// At the stored start of the one curve.
    OnlyCurve,
    /// At the free end of the first member.
    FreeEnd,
    /// At the free end that the curve drawn first leads to.
    DrawnFirst,
}

/// The chain walk of a profile, relative to one of its curves.
#[derive(Debug, PartialEq, Eq)]
struct Walk {
    /// The walk runs against the stored direction of the curve.
    against: bool,
    start: Start,
}

/// The curves other than `index` that have an end at end `side` of it, each
/// with the end that joins.
fn neighbours(curves: &[[Point; 2]], index: usize, side: usize) -> Vec<(usize, usize)> {
    let at = curves[index][side];
    curves
        .iter()
        .enumerate()
        .filter(|(other, _)| *other != index)
        .flat_map(|(other, ends)| {
            ends.iter()
                .enumerate()
                .map(move |(end, p)| (other, end, *p))
        })
        .filter(|(_, _, p)| (at.0 - p.0).hypot(at.1 - p.1) <= EPS_ENDPOINT)
        .map(|(other, end, _)| (other, end))
        .collect()
}

/// The walk along the open chain `curves`, which are in member list order,
/// relative to the curve `target`. The walk starts at the free end of the
/// first curve. Where that curve has none, the walk leaves the curve
/// `drawn_first` at its start, or starts at a free end of it.
fn walk(curves: &[[Point; 2]], drawn_first: usize, target: usize) -> Result<Walk, String> {
    if curves.is_empty() {
        return Err("the profile has no line or arc".to_owned());
    }
    let next = |side| neighbours(curves, 0, side).first().map(|(other, _)| *other);
    let (first, start) = match (next(0), next(1)) {
        (None, None) => (false, Start::OnlyCurve),
        (None, Some(_)) => (false, Start::FreeEnd),
        (Some(_), None) => (true, Start::FreeEnd),
        (Some(_), Some(_)) => (false, Start::DrawnFirst),
    };
    let mut against = vec![None; curves.len()];
    against[0] = Some(first);
    let mut free_ends = 0_usize;
    let mut pending = vec![(0, first)];
    while let Some((index, flip)) = pending.pop() {
        for side in 0..2 {
            match neighbours(curves, index, side).as_slice() {
                [] => free_ends += 1,
                [(other, end)] => {
                    if against[*other].is_none() {
                        let turned = flip ^ (*end == side);
                        against[*other] = Some(turned);
                        pending.push((*other, turned));
                    }
                }
                _ => return Err("the profile branches at an end".to_owned()),
            }
        }
    }
    if against.iter().any(Option::is_none) {
        return Err("the profile has more than one chain".to_owned());
    }
    if free_ends != 2 {
        return Err("the profile is closed".to_owned());
    }
    // The walk runs against the curve drawn first where its start is joined.
    let turn = start == Start::DrawnFirst
        && against.get(drawn_first).copied().flatten()
            != Some(!neighbours(curves, drawn_first, 0).is_empty());
    against
        .get(target)
        .copied()
        .flatten()
        .map(|against| Walk {
            against: against ^ turn,
            start,
        })
        .ok_or_else(|| "the first curve of the sketch is not in the profile".to_owned())
}

/// The side of the first curve of the sketch of `profile` on which the
/// thickness lies, and the assumption of the reading where it has one.
/// `left` states that the thickness lies on the left of the walk, and
/// `along_normal` that the flange runs along the profile normal.
pub(super) fn thickness_side(
    ir: &CadIr,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
    left: bool,
    along_normal: bool,
) -> Result<(WallSide, Option<&'static str>), String> {
    let (curves, unread) = crate::sketches::profile_side_curves(cluster, types, profile)?;
    if unread {
        return Err("a profile member does not read".to_owned());
    }
    let chain = curves
        .iter()
        .map(|(_, curve)| match curve {
            PlanarCurve::Line { .. } | PlanarCurve::Arc { .. } | PlanarCurve::Ellipse { .. } => {
                curve_ends(curve).ok().flatten()
            }
            _ => None,
        })
        .collect::<Option<Vec<_>>>()
        .ok_or("the profile holds a curve that is not a line, an arc or an elliptical arc")?;
    let members = curves.iter().map(|(member, _)| *member);
    let (target, (member, curve)) = crate::sketches::written_members(ir, profile, members)
        .first()
        .and_then(|&first| {
            curves
                .iter()
                .enumerate()
                .find(|(_, (member, _))| *member == first)
        })
        .ok_or("the sketch of the profile states no curve")?;
    // The sketch states a clockwise arc in the counterclockwise direction.
    let turned = matches!(curve, PlanarCurve::Arc { .. } | PlanarCurve::Ellipse { .. })
        && crate::sketches::clockwise_member(cluster, types, *member);
    let drawn_first = curves
        .iter()
        .enumerate()
        .min_by_key(|(_, (member, _))| *member)
        .map_or(0, |(index, _)| index);
    let Walk { against, start } = walk(&chain, drawn_first, target)?;
    let lines_and_arcs = curves
        .iter()
        .all(|(_, curve)| matches!(curve, PlanarCurve::Line { .. } | PlanarCurve::Arc { .. }));
    let assumed = match start {
        Start::OnlyCurve => Some(ONLY_CURVE),
        Start::DrawnFirst => Some(DRAWN_FIRST),
        Start::FreeEnd if !lines_and_arcs => Some(ELLIPTICAL),
        Start::FreeEnd => along_normal.then_some(ALONG_NORMAL),
    };
    let side = if left ^ against ^ turned {
        WallSide::Left
    } else {
        WallSide::Right
    };
    Ok((side, assumed))
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use super::{walk, Start, Walk};

    const A: (f64, f64) = (0.0, 0.0);
    const B: (f64, f64) = (50.0, 0.0);
    const C: (f64, f64) = (50.0, 30.0);
    const D: (f64, f64) = (80.0, 30.0);

    #[test]
    fn a_single_curve_runs_in_its_stored_direction() {
        for curve in [[A, B], [B, A]] {
            assert_eq!(
                walk(&[curve], 0, 0).unwrap(),
                Walk {
                    against: false,
                    start: Start::OnlyCurve
                }
            );
        }
    }

    #[test]
    fn the_first_listed_curve_starts_the_walk() {
        for (curves, target, against) in [
            (vec![[A, B], [B, C]], 0, false),
            (vec![[A, B], [C, B]], 0, false),
            (vec![[A, B], [C, B]], 1, true),
            (vec![[B, A], [B, C]], 0, true),
            (vec![[B, C], [A, B]], 1, true),
            (vec![[B, C], [B, A]], 1, false),
            (vec![[C, D], [B, C], [A, B]], 2, true),
            (vec![[A, B], [C, D], [B, C]], 1, false),
        ] {
            for drawn_first in 0..curves.len() {
                assert_eq!(
                    walk(&curves, drawn_first, target).unwrap(),
                    Walk {
                        against,
                        start: Start::FreeEnd
                    },
                    "{curves:?} {target}"
                );
            }
        }
    }

    #[test]
    fn a_first_curve_inside_the_chain_takes_the_walk_of_the_curve_drawn_first() {
        // The first listed curve joins both others.
        let curves = [[B, C], [C, D], [A, B]];
        for (drawn_first, against) in [
            // Its start is joined, so the walk leaves it there.
            (0, true),
            // Its end `D` is free and its start is joined.
            (1, true),
            // Its start `A` is free.
            (2, false),
        ] {
            assert_eq!(
                walk(&curves, drawn_first, 0).unwrap(),
                Walk {
                    against,
                    start: Start::DrawnFirst
                },
                "{drawn_first}"
            );
        }
    }

    #[test]
    fn a_profile_that_is_not_one_open_chain_has_no_direction() {
        for (curves, reason) in [
            (vec![], "no line or arc"),
            (vec![[A, B], [C, D]], "more than one chain"),
            (vec![[A, B], [B, C], [B, D]], "branches"),
            (vec![[A, B], [B, C], [C, A]], "closed"),
        ] {
            let error = walk(&curves, 0, 0).unwrap_err();
            assert!(error.contains(reason), "{curves:?}: {error}");
        }
    }
}
