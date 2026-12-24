// SPDX-License-Identifier: Apache-2.0
//! The direction that the thickness side of a contour flange refers to
//! (`docs/formats/solidedge.md` §15.5).

use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::options::WallSide;
use cadmpeg_ir::document::CadIr;

use crate::psm::{Cluster, TypeTable};
use crate::sketches::current_members::{curve_ends, EPS_ENDPOINT};

type Point = (f64, f64);

/// The start and end of a line or an arc in its stored direction. `None` for
/// another curve.
fn ends(curve: &PlanarCurve) -> Option<[Point; 2]> {
    match curve {
        PlanarCurve::Line { .. } | PlanarCurve::Arc { .. } => curve_ends(curve).ok().flatten(),
        _ => None,
    }
}

/// The chain walk of a profile, relative to one of its curves.
#[derive(Debug, PartialEq, Eq)]
struct Walk {
    /// The walk runs against the stored direction of the curve.
    against: bool,
    /// The member order does not state where the walk starts.
    assumed: bool,
}

/// The walk along the open chain `curves`, which are in member list order,
/// relative to the curve `target`. The walk starts at the free end of the
/// first curve. A single curve is walked in its stored direction. A first
/// curve inside the chain is walked towards the neighbour that is listed
/// first.
fn walk(curves: &[[Point; 2]], target: usize) -> Result<Walk, String> {
    let joined = |a: Point, b: Point| (a.0 - b.0).hypot(a.1 - b.1) <= EPS_ENDPOINT;
    let neighbours = |index: usize, side: usize| {
        curves
            .iter()
            .enumerate()
            .filter(move |(other, _)| *other != index)
            .flat_map(|(other, ends)| ends.iter().enumerate().map(move |(at, p)| (other, at, *p)))
            .filter(move |(_, _, p)| joined(curves[index][side], *p))
            .map(|(other, at, _)| (other, at))
            .collect::<Vec<_>>()
    };
    if curves.is_empty() {
        return Err("the profile has no line or arc".to_owned());
    }
    let next = |side: usize| {
        neighbours(0, side)
            .into_iter()
            .map(|(other, _)| other)
            .min()
    };
    let (first, assumed) = match (next(0), next(1)) {
        (None, None) => (false, true),
        (None, Some(_)) => (false, false),
        (Some(_), None) => (true, false),
        (Some(start), Some(end)) => (start < end, true),
    };
    let mut against = vec![None; curves.len()];
    against[0] = Some(first);
    let mut free_ends = 0_usize;
    let mut pending = vec![0];
    while let Some(index) = pending.pop() {
        let flip = against[index].ok_or("the profile chain has no direction")?;
        for side in 0..2 {
            match neighbours(index, side).as_slice() {
                [] => free_ends += 1,
                [(other, at)] => {
                    if against[*other].is_none() {
                        against[*other] = Some(flip ^ (*at == side));
                        pending.push(*other);
                    }
                }
                _ => return Err("the profile branches at an end".to_owned()),
            }
        }
    }
    if free_ends != 2 {
        return Err("the profile is closed".to_owned());
    }
    if against.iter().any(Option::is_none) {
        return Err("the profile has more than one chain".to_owned());
    }
    against
        .get(target)
        .copied()
        .flatten()
        .map(|against| Walk { against, assumed })
        .ok_or_else(|| "the profile has no line or arc".to_owned())
}

/// The side of the first curve of the stated sketch of `profile` on which the
/// thickness lies, and whether the start of the chain walk is an assumption.
/// `stored` is the thickness side value `1` or `2`.
pub(super) fn thickness_side(
    ir: &CadIr,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
    stored: i64,
) -> Result<(WallSide, bool), String> {
    let left = match stored {
        1 => true,
        2 => false,
        other => return Err(format!("the thickness side {other} is not 1 or 2")),
    };
    let (curves, unread) = crate::sketches::profile_side_curves(cluster, types, profile)?;
    if unread {
        return Err("a profile member does not read".to_owned());
    }
    let chain = curves
        .iter()
        .map(|(_, curve)| {
            ends(curve).ok_or("the profile holds a curve that is not a line or an arc")
        })
        .collect::<Result<Vec<_>, _>>()?;
    let members = curves.iter().map(|(member, _)| *member);
    let first = crate::sketches::written_members(ir, profile, members)
        .first()
        .copied()
        .ok_or("the sketch states no line or arc of the profile")?;
    let (target, (key, curve)) = curves
        .iter()
        .enumerate()
        .find(|(_, (member, _))| *member == first)
        .ok_or("the profile has no line or arc")?;
    // The sketch states a clockwise arc in the counterclockwise direction.
    let clockwise = matches!(curve, PlanarCurve::Arc { .. })
        && crate::sketches::clockwise_member(cluster, types, *key);
    let Walk { against, assumed } = walk(&chain, target)?;
    let side = if left ^ against ^ clockwise {
        WallSide::Left
    } else {
        WallSide::Right
    };
    Ok((side, assumed))
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use super::{walk, Walk};

    const A: (f64, f64) = (0.0, 0.0);
    const B: (f64, f64) = (50.0, 0.0);
    const C: (f64, f64) = (50.0, 30.0);
    const D: (f64, f64) = (80.0, 30.0);

    #[test]
    fn a_single_curve_is_assumed_to_run_in_its_stored_direction() {
        for curve in [[A, B], [B, A]] {
            assert_eq!(
                walk(&[curve], 0).unwrap(),
                Walk {
                    against: false,
                    assumed: true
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
            assert_eq!(
                walk(&curves, target).unwrap(),
                Walk {
                    against,
                    assumed: false
                },
                "{curves:?} {target}"
            );
        }
    }

    #[test]
    fn a_first_curve_inside_the_chain_runs_towards_the_neighbour_listed_first() {
        for (curves, against) in [
            (vec![[B, C], [C, D], [A, B]], false),
            (vec![[B, C], [A, B], [C, D]], true),
        ] {
            assert_eq!(
                walk(&curves, 0).unwrap(),
                Walk {
                    against,
                    assumed: true
                },
                "{curves:?}"
            );
        }
    }

    #[test]
    fn a_profile_that_is_not_one_open_chain_has_no_direction() {
        for curves in [
            vec![],
            vec![[A, B], [C, D]],
            vec![[A, B], [B, C], [B, D]],
            vec![[A, B], [B, C], [C, A]],
        ] {
            assert!(walk(&curves, 0).is_err(), "{curves:?}");
        }
    }
}
