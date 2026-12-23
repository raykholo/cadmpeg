// SPDX-License-Identifier: Apache-2.0
//! The side of the profile on which the thickness of a contour flange lies
//! (`docs/formats/solidedge.md` §15.5).

use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::design::options::WallSide;
use cadmpeg_ir::document::CadIr;

use crate::psm::{Cluster, TypeTable};
use crate::sketches::current_members::{curve_ends, EPS_ENDPOINT};

type Point = (f64, f64);

const ONLY_CURVE: &str = "the profile has one curve, and the walk is read in its stored direction";
const FIRST_INSIDE: &str = "the first profile member has a neighbour at each end, and the walk is \
                            read towards its stored start";
const FIRST_CURVED: &str =
    "the first profile member is an arc, and the walk is read from its free end";
const ELLIPTICAL: &str =
    "the profile has an elliptical arc, and it is read as a line or a circular arc is";
const CURVED_SECTION: &str =
    "a section has an arc, and the walk is read as that of a section of lines";
const FIRST_AGAINST: &str = "the first member of a section is stored against the walk, and the \
                             walk is read from its free end";

/// Where the first listed curve of a profile lies in the chain.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum FirstCurve {
    /// It is the only curve.
    Only,
    /// It has one free end, where the walk starts.
    AtEnd,
    /// It has a neighbour at each end.
    Inside,
}

/// The chain walk of a profile, relative to one of its curves.
#[derive(Debug, PartialEq, Eq)]
struct Walk {
    /// The walk runs against the stored direction of the curve.
    against: bool,
    first: FirstCurve,
}

/// The curve kinds of a profile.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kinds {
    Lines,
    LinesAndArcs,
    Elliptical,
}

/// The side of a profile on which the thickness lies, with the properties of
/// the profile that decide whether the walk is an assumption.
pub(in crate::sheet_metal) struct ProfileSide {
    /// The side of the first curve of the sketch.
    pub(in crate::sheet_metal) side: WallSide,
    first: FirstCurve,
    first_line: bool,
    first_against: bool,
    kinds: Kinds,
}

impl ProfileSide {
    /// The assumption about the walk of a base contour flange (§15.5).
    pub(in crate::sheet_metal) fn contour_assumption(&self) -> Option<&'static str> {
        match self.first {
            _ if self.kinds == Kinds::Elliptical => Some(ELLIPTICAL),
            FirstCurve::Only => Some(ONLY_CURVE),
            FirstCurve::Inside => Some(FIRST_INSIDE),
            FirstCurve::AtEnd => (!self.first_line).then_some(FIRST_CURVED),
        }
    }

    /// The assumption about the walk of a lofted flange section (§15.8).
    pub(in crate::sheet_metal) fn section_assumption(&self) -> Option<&'static str> {
        self.contour_assumption().or(match self.kinds {
            Kinds::Lines => self.first_against.then_some(FIRST_AGAINST),
            Kinds::LinesAndArcs | Kinds::Elliptical => Some(CURVED_SECTION),
        })
    }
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
/// relative to the curve `target`. The walk goes towards the stored start of
/// the first curve when another curve joins that start, and otherwise towards
/// its stored end.
fn walk(curves: &[[Point; 2]], target: usize) -> Result<Walk, String> {
    if curves.is_empty() {
        return Err("the profile has no line or arc".to_owned());
    }
    let joined = |side| !neighbours(curves, 0, side).is_empty();
    let first = match (joined(0), joined(1)) {
        (false, false) => FirstCurve::Only,
        (true, true) => FirstCurve::Inside,
        _ => FirstCurve::AtEnd,
    };
    let mut against = vec![None; curves.len()];
    against[0] = Some(joined(0));
    let mut free_ends = 0_usize;
    let mut pending = vec![(0, joined(0))];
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
    against
        .get(target)
        .copied()
        .flatten()
        .map(|against| Walk { against, first })
        .ok_or_else(|| "the first curve of the sketch is not in the profile".to_owned())
}

/// The vector from the start to the end of the walk along the open chain
/// `curves`.
fn chord(curves: &[[Point; 2]]) -> Result<Point, String> {
    let (mut start, mut end) = (None, None);
    for (index, ends) in curves.iter().enumerate() {
        let against = walk(curves, index)?.against;
        for (side, &point) in ends.iter().enumerate() {
            if neighbours(curves, index, side).is_empty() {
                if side == usize::from(against) {
                    start = Some(point);
                } else {
                    end = Some(point);
                }
            }
        }
    }
    let (start, end) = start.zip(end).ok_or("the profile has no two free ends")?;
    Ok((end.0 - start.0, end.1 - start.1))
}

/// The ends of each curve of a profile in its stored direction.
fn chain(curves: &[(u32, PlanarCurve)]) -> Result<Vec<[Point; 2]>, String> {
    curves
        .iter()
        .map(|(_, curve)| match curve {
            PlanarCurve::Line { .. } | PlanarCurve::Arc { .. } | PlanarCurve::Ellipse { .. } => {
                curve_ends(curve).ok().flatten()
            }
            _ => None,
        })
        .collect::<Option<Vec<_>>>()
        .ok_or_else(|| {
            "the profile holds a curve that is not a line, an arc or an elliptical arc".to_owned()
        })
}

/// The vector from the start to the end of the walk of `profile`, in the
/// profile frame.
pub(in crate::sheet_metal) fn walk_chord(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
) -> Result<(f64, f64), String> {
    let (curves, _) = crate::sketches::profile_side_curves(cluster, types, profile)?;
    chord(&chain(&curves)?)
}

/// The side of the first curve of the sketch of `profile` on which the
/// thickness lies. `left` states that the thickness lies on the left of the
/// walk.
pub(in crate::sheet_metal) fn thickness_side(
    ir: &CadIr,
    cluster: &Cluster<'_>,
    types: &TypeTable,
    profile: u32,
    left: bool,
) -> Result<ProfileSide, String> {
    let (curves, unread) = crate::sketches::profile_side_curves(cluster, types, profile)?;
    if unread {
        return Err("a profile member does not read".to_owned());
    }
    let chain = chain(&curves)?;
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
    let Walk { against, first } = walk(&chain, target)?;
    let side = if left ^ against ^ turned {
        WallSide::Left
    } else {
        WallSide::Right
    };
    let kinds = curves
        .iter()
        .fold(Kinds::Lines, |kinds, (_, curve)| match (kinds, curve) {
            (Kinds::Elliptical, _) | (_, PlanarCurve::Ellipse { .. }) => Kinds::Elliptical,
            (_, PlanarCurve::Arc { .. }) => Kinds::LinesAndArcs,
            _ => kinds,
        });
    Ok(ProfileSide {
        side,
        first,
        first_line: matches!(curves.first(), Some((_, PlanarCurve::Line { .. }))),
        first_against: walk(&chain, 0)?.against,
        kinds,
    })
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use super::{chord, walk, FirstCurve, Walk};

    const A: (f64, f64) = (0.0, 0.0);
    const B: (f64, f64) = (50.0, 0.0);
    const C: (f64, f64) = (50.0, 30.0);
    const D: (f64, f64) = (80.0, 30.0);

    #[test]
    fn a_single_curve_runs_in_its_stored_direction() {
        for curve in [[A, B], [B, A]] {
            assert_eq!(
                walk(&[curve], 0).unwrap(),
                Walk {
                    against: false,
                    first: FirstCurve::Only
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
                    first: FirstCurve::AtEnd
                },
                "{curves:?} {target}"
            );
        }
    }

    #[test]
    fn a_first_curve_inside_the_chain_runs_towards_its_stored_start() {
        for (curves, target, against) in [
            (vec![[B, C], [C, D], [A, B]], 0, true),
            (vec![[B, C], [A, B], [C, D]], 0, true),
            (vec![[C, B], [C, D], [A, B]], 0, true),
            // The walk goes from A to D.
            (vec![[C, B], [C, D], [A, B]], 1, false),
        ] {
            assert_eq!(
                walk(&curves, target).unwrap(),
                Walk {
                    against,
                    first: FirstCurve::Inside
                },
                "{curves:?} {target}"
            );
        }
    }

    #[test]
    fn the_chord_runs_from_the_start_to_the_end_of_the_walk() {
        for (curves, expected) in [
            (vec![[A, B]], (50.0, 0.0)),
            (vec![[B, A]], (-50.0, 0.0)),
            (vec![[A, B], [B, C]], (50.0, 30.0)),
            (vec![[B, A], [C, B]], (50.0, 30.0)),
            (vec![[C, B], [B, A]], (-50.0, -30.0)),
            (vec![[B, C], [C, D], [A, B]], (-80.0, -30.0)),
            (vec![[C, B], [C, D], [A, B]], (80.0, 30.0)),
        ] {
            assert_eq!(chord(&curves).unwrap(), expected, "{curves:?}");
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
            let error = walk(&curves, 0).unwrap_err();
            assert!(error.contains(reason), "{curves:?}: {error}");
        }
    }
}
