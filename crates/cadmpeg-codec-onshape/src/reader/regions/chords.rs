// SPDX-License-Identifier: Apache-2.0
//! The chords that stand for a sketch spline in the arrangement of its sketch.

use std::ops::Range;

use serde_json::Value;

use super::{Edge, Mapping, BUDGET_LOSS};
use crate::reader::sketch::{SolvedEntity, SolvedGeometry};

/// How far a chord may leave its spline, in millimetres.
const SAG: f64 = 1e-4;
/// The most chords for one knot span.
const MOST: u32 = 256;

/// A spline of the sketch: its chords among the edges, and its parameter interval.
pub(super) struct Bent {
    pub(super) edges: Range<usize>,
    pub(super) domain: [f64; 2],
}

fn blend([a, b]: [f64; 2], [c, d]: [f64; 2], at: f64) -> [f64; 2] {
    [a + at * (c - a), b + at * (d - b)]
}

/// The point of the spline at `t`, which lies in the span from `knots[span]`.
fn point(
    degree: usize,
    knots: &[f64],
    poles: &[[f64; 2]],
    span: usize,
    t: f64,
) -> Option<[f64; 2]> {
    let first = span.checked_sub(degree)?;
    let mut row = poles.get(first..=span)?.to_vec();
    for level in 1..=degree {
        row = row
            .windows(2)
            .enumerate()
            .map(|(at, pair)| {
                let [from, to] = pair else { return None };
                let low = *knots.get(first.checked_add(level)?.checked_add(at)?)?;
                let high = *knots.get(span.checked_add(at)?.checked_add(1)?)?;
                Some(blend(*from, *to, (t - low) / (high - low)))
            })
            .collect::<Option<_>>()?;
    }
    row.first().copied()
}

/// The chords of the spline `entity` in its direction, and its parameter interval.
pub(super) fn chords(entity: &SolvedEntity) -> Mapping<(Vec<Edge>, [f64; 2])> {
    const UNREAD: &str = "the sketch has a spline that is not read";
    let SolvedGeometry::Nurbs {
        degree,
        knots,
        points,
    } = &entity.geometry
    else {
        return Err(BUDGET_LOSS.into());
    };
    let degree = degree
        .as_u64()
        .and_then(|degree| usize::try_from(degree).ok())
        .filter(|degree| (1..=25).contains(degree))
        .ok_or(UNREAD)?;
    let knots: Vec<f64> = knots
        .iter()
        .map(Value::as_f64)
        .collect::<Option<_>>()
        .ok_or(UNREAD)?;
    let poles: Vec<[f64; 2]> = points.iter().map(|at| [at.u, at.v]).collect();
    let expected = poles
        .len()
        .checked_add(degree)
        .and_then(|count| count.checked_add(1));
    if expected != Some(knots.len()) || !knots.is_sorted() {
        return Err(UNREAD.into());
    }
    let mut run: Vec<[f64; 2]> = Vec::new();
    for span in degree..poles.len() {
        let after = span.checked_add(1).and_then(|next| knots.get(next));
        let (Some(&from), Some(&to)) = (knots.get(span), after) else {
            return Err(UNREAD.into());
        };
        if to <= from {
            continue;
        }
        let at = |share: f64| {
            point(degree, &knots, &poles, span, from + share * (to - from)).ok_or(UNREAD)
        };
        let mut count = 8u32;
        let stops = loop {
            let share = |at: u32| f64::from(at) / f64::from(count);
            let stops = (0..=count)
                .map(|index| at(share(index)))
                .collect::<Result<Vec<_>, _>>()?;
            let mut sag = 0.0f64;
            for (index, pair) in (0..count).zip(stops.windows(2)) {
                if let [from, to] = pair {
                    let middle = at((f64::from(index) + 0.5) / f64::from(count))?;
                    let chord = blend(*from, *to, 0.5);
                    sag = sag.max((middle[0] - chord[0]).hypot(middle[1] - chord[1]));
                }
            }
            if sag <= SAG {
                break stops;
            }
            count = count
                .checked_mul(2)
                .filter(|count| *count <= MOST)
                .ok_or("the sketch has a spline that bends too sharply to divide")?;
        };
        run.extend(stops.into_iter().skip(usize::from(!run.is_empty())));
    }
    let chords = run
        .windows(2)
        .filter_map(|pair| match pair {
            [a, b] => Some(Edge::from_geometry(
                entity.id.clone(),
                &SolvedGeometry::Line {
                    start: cadmpeg_ir::math::Point2::new(a[0], a[1]),
                    end: cadmpeg_ir::math::Point2::new(b[0], b[1]),
                },
                None,
            )),
            _ => None,
        })
        .collect::<Mapping<Vec<_>>>()?;
    let domain = [knots.get(degree), knots.get(poles.len())].map(Option::<&f64>::copied);
    let [Some(from), Some(to)] = domain else {
        return Err(UNREAD.into());
    };
    Ok((chords, [from, to]))
}
