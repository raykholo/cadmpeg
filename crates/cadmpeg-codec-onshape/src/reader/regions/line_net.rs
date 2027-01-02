// SPDX-License-Identifier: Apache-2.0
//! The outside boundary of tied source loops that consist of lines.

use std::collections::BTreeMap;

use super::{cross, distance, dot, Budget, Edge, Mapping, RingUse, SolvedSketch, TrimmedRegion};
use super::{BUDGET_LOSS, ROUNDOFF};

/// The arrangement of the non-construction sketch lines. Lines split where another line crosses,
/// meets or overlaps them. The caller proves that each line piece bounds a face and that no face
/// has a hole.
pub(super) struct LineNet {
    lines: Vec<Edge>,
    vertices: Vec<[f64; 2]>,
    /// The lines that run along each piece of the net, by ascending line index. A piece is named
    /// by its two vertex indices, the lower first.
    pieces: BTreeMap<(usize, usize), Vec<usize>>,
    roundoff: f64,
}

/// The net of the sketch lines; none where the sketch has another kind of curve.
pub(super) fn net(solved: &SolvedSketch, budget: &mut Budget) -> Mapping<Option<LineNet>> {
    let mut lines: Vec<Edge> = Vec::new();
    budget.work(solved.entities.len())?;
    for entity in &solved.entities {
        match entity.geometry.kind() {
            _ if entity.construction => {}
            "point" => {}
            "line" => lines.push(Edge::from_solved(entity, None)?),
            _ => return Ok(None),
        }
    }
    let segments: Vec<([f64; 2], [f64; 2])> = lines.iter().map(|line| (line.a, line.b)).collect();
    let scale = segments
        .iter()
        .flat_map(|(start, end)| start.iter().chain(end))
        .map(|n| n.abs())
        .fold(1.0_f64, f64::max);
    let roundoff = ROUNDOFF * scale;
    let count = segments.len();
    budget.work(count.checked_mul(count).ok_or(BUDGET_LOSS)?)?;
    let sub = |p: [f64; 2], q: [f64; 2]| [p[0] - q[0], p[1] - q[1]];
    let mut cuts: Vec<Vec<[f64; 2]>> = segments
        .iter()
        .map(|(start, end)| vec![*start, *end])
        .collect();
    for (i, &(start, end)) in segments.iter().enumerate() {
        let along = sub(end, start);
        if along[0].hypot(along[1]) <= roundoff {
            return Err("a tied source loop has a line of zero length".into());
        }
        for (j, &(other_start, other_end)) in segments.iter().enumerate().skip(i).skip(1) {
            let across = sub(other_end, other_start);
            let (along_length, across_length) =
                (along[0].hypot(along[1]), across[0].hypot(across[1]));
            if across_length <= roundoff {
                return Err("a tied source loop has a line of zero length".into());
            }
            let det = cross(along, across);
            if det.abs() <= ROUNDOFF * along_length * across_length {
                if cross(along, sub(other_start, start)).abs() / along_length > roundoff {
                    continue;
                }
                let within =
                    |origin: [f64; 2], direction: [f64; 2], length: f64, point: [f64; 2]| {
                        let gap = sub(point, origin);
                        cross(direction, gap).abs() / length <= roundoff
                            && (-roundoff..=length + roundoff)
                                .contains(&(dot(gap, direction) / length))
                    };
                for p in [other_start, other_end] {
                    if within(start, along, along_length, p) {
                        push_cut(&mut cuts, i, p)?;
                    }
                }
                for p in [start, end] {
                    if within(other_start, across, across_length, p) {
                        push_cut(&mut cuts, j, p)?;
                    }
                }
                continue;
            }
            let offset = sub(other_start, start);
            let at = cross(offset, across) / det;
            let other_at = cross(offset, along) / det;
            let (slack_t, slack_s) = (roundoff / along_length, roundoff / across_length);
            if at < -slack_t
                || at > 1.0 + slack_t
                || other_at < -slack_s
                || other_at > 1.0 + slack_s
            {
                continue;
            }
            let point = if at.abs() <= slack_t {
                start
            } else if (at - 1.0).abs() <= slack_t {
                end
            } else if other_at.abs() <= slack_s {
                other_start
            } else if (other_at - 1.0).abs() <= slack_s {
                other_end
            } else {
                [start[0] + at * along[0], start[1] + at * along[1]]
            };
            push_cut(&mut cuts, i, point)?;
            push_cut(&mut cuts, j, point)?;
        }
    }
    let mut vertices: Vec<[f64; 2]> = Vec::new();
    let mut pieces: BTreeMap<(usize, usize), Vec<usize>> = BTreeMap::new();
    for (line, (&(start, end), points)) in segments.iter().zip(&mut cuts).enumerate() {
        let along = sub(end, start);
        points.sort_by(|p, q| dot(sub(*p, start), along).total_cmp(&dot(sub(*q, start), along)));
        let mut previous: Option<usize> = None;
        for &point in points.iter() {
            budget.work(vertices.len().max(1))?;
            let index = match vertices
                .iter()
                .position(|known| distance(*known, point) <= roundoff)
            {
                Some(index) => index,
                None => {
                    let index = vertices.len();
                    vertices.push(point);
                    index
                }
            };
            if let Some(from) = previous.filter(|from| *from != index) {
                let along = pieces
                    .entry((from.min(index), from.max(index)))
                    .or_default();
                if along.last() != Some(&line) {
                    along.push(line);
                }
            }
            previous = Some(index);
        }
    }
    Ok(Some(LineNet {
        lines,
        vertices,
        pieces,
        roundoff,
    }))
}

impl LineNet {
    /// Whether every piece is connected to every other one. The outside walk of
    /// [`Self::outline`] reaches one connected net only.
    pub(super) fn is_connected(&self, budget: &mut Budget) -> Mapping<bool> {
        let mut neighbors: BTreeMap<usize, Vec<usize>> = BTreeMap::new();
        budget.work(self.pieces.len())?;
        for &(a, b) in self.pieces.keys() {
            neighbors.entry(a).or_default().push(b);
            neighbors.entry(b).or_default().push(a);
        }
        let mut open: Vec<usize> = neighbors.keys().copied().take(1).collect();
        while let Some(vertex) = open.pop() {
            open.extend(neighbors.remove(&vertex).unwrap_or_default());
        }
        Ok(neighbors.is_empty())
    }

    /// The union of the bounded faces: one hole-free region inside each simple cycle of the walk
    /// around the net. Two cycles meet at most at a vertex.
    pub(super) fn outline(&self, budget: &mut Budget) -> Mapping<Vec<TrimmedRegion>> {
        self.cycles(budget)?
            .iter()
            .map(|cycle| {
                Ok(TrimmedRegion {
                    outer: self.ring(cycle, budget)?,
                    holes: Vec::new(),
                })
            })
            .collect()
    }

    fn point(&self, vertex: usize) -> Mapping<[f64; 2]> {
        Ok(*self.vertices.get(vertex).ok_or(BUDGET_LOSS)?)
    }

    fn heading(&self, from: usize, to: usize) -> Mapping<f64> {
        let ([x, y], [u, v]) = (self.point(from)?, self.point(to)?);
        Ok((v - y).atan2(u - x))
    }

    /// The simple cycles of the outside walk, each counterclockwise, as vertex indices.
    fn cycles(&self, budget: &mut Budget) -> Mapping<Vec<Vec<usize>>> {
        let open = "the tied source loop net has no outside boundary";
        let mut neighbors = vec![Vec::new(); self.vertices.len()];
        for &(a, b) in self.pieces.keys() {
            neighbors.get_mut(a).ok_or(BUDGET_LOSS)?.push(b);
            neighbors.get_mut(b).ok_or(BUDGET_LOSS)?.push(a);
        }
        // The leftmost vertex lies on the outside, and every line from it points right.
        let start = self
            .vertices
            .iter()
            .enumerate()
            .min_by(|(_, p), (_, q)| p[0].total_cmp(&q[0]).then(p[1].total_cmp(&q[1])))
            .map(|(index, _)| index)
            .ok_or(open)?;
        let mut first: Option<(f64, usize)> = None;
        for &next in neighbors.get(start).ok_or(open)? {
            let heading = self.heading(start, next)?;
            if first.is_none_or(|(least, _)| heading < least) {
                first = Some((heading, next));
            }
        }
        let first = first.ok_or(open)?.1;
        let mut cycles = Vec::new();
        let mut path: Vec<usize> = Vec::new();
        let (mut at, mut to) = (start, first);
        let steps = self.pieces.len().checked_mul(2).ok_or(BUDGET_LOSS)?;
        for _ in 0..=steps {
            budget.work(path.len().max(1))?;
            if let Some(seen) = path.iter().position(|&vertex| vertex == at) {
                cycles.push(path.split_off(seen));
            }
            path.push(at);
            // Take the first line counterclockwise from the one just walked.
            let back = self.heading(to, at)?;
            let mut turn: Option<(f64, usize)> = None;
            let links = neighbors.get(to).ok_or(open)?;
            budget.work(links.len())?;
            for &next in links {
                if next == at {
                    continue;
                }
                let angle = (self.heading(to, next)? - back).rem_euclid(std::f64::consts::TAU);
                if turn.is_none_or(|(least, _)| angle < least) {
                    turn = Some((angle, next));
                }
            }
            (at, to) = (to, turn.ok_or(open)?.1);
            if (at, to) == (start, first) {
                // The walk ends where it began, which closes the last cycle.
                cycles.push(path);
                return Ok(cycles);
            }
        }
        Err(open.into())
    }

    /// The lines that run along the piece from corner `at` of `cycle` to the next.
    fn stretch(&self, cycle: &[usize], at: usize) -> Mapping<&[usize]> {
        let open = "the tied source loop net has no outside boundary";
        let corner = |at: usize| {
            let at = at.checked_rem(cycle.len()).ok_or(open)?;
            cycle.get(at).copied().ok_or(open)
        };
        let (a, b) = (corner(at)?, corner(at.checked_add(1).ok_or(open)?)?);
        let lines = self.pieces.get(&(a.min(b), a.max(b))).ok_or(open)?;
        Ok(lines)
    }

    /// The boundary uses of one cycle. Each straight side takes the fewest lines that cover it,
    /// so no two uses run along one stretch.
    fn ring(&self, cycle: &[usize], budget: &mut Budget) -> Mapping<Vec<RingUse>> {
        let open = "the tied source loop net has no outside boundary";
        let count = cycle.len();
        let corner = |at: usize| {
            let at = at.checked_rem(count).ok_or(open)?;
            cycle.get(at).copied().ok_or(open)
        };
        let plus = |first: usize, second: usize| first.checked_add(second).ok_or(open);
        // Begin at a turn, so that no line's run is split between the two ends of the cycle.
        let mut begin = None;
        for at in 0..count {
            let before = self.stretch(
                cycle,
                at.checked_sub(1)
                    .or_else(|| count.checked_sub(1))
                    .ok_or(open)?,
            )?;
            if !self
                .stretch(cycle, at)?
                .iter()
                .any(|line| before.contains(line))
            {
                begin = Some(at);
                break;
            }
        }
        let begin = begin.ok_or(open)?;
        let mut uses = Vec::new();
        let mut done = 0;
        while done < count {
            let mut longest: Option<(usize, usize)> = None;
            for &line in self.stretch(cycle, plus(begin, done)?)? {
                let mut run = 1;
                while plus(done, run)? < count
                    && self
                        .stretch(cycle, plus(plus(begin, done)?, run)?)?
                        .contains(&line)
                {
                    budget.work(1)?;
                    run = plus(run, 1)?;
                }
                if longest.is_none_or(|(most, _)| run > most) {
                    longest = Some((run, line));
                }
            }
            let (run, line) = longest.ok_or(open)?;
            let edge = self.lines.get(line).ok_or(open)?;
            let along = [edge.b[0] - edge.a[0], edge.b[1] - edge.a[1]];
            let parameter = |vertex: usize| -> Mapping<f64> {
                let point = self.point(vertex)?;
                Ok(if distance(point, edge.a) <= self.roundoff {
                    0.0
                } else if distance(point, edge.b) <= self.roundoff {
                    1.0
                } else {
                    dot([point[0] - edge.a[0], point[1] - edge.a[1]], along) / dot(along, along)
                })
            };
            let from = parameter(corner(plus(begin, done)?)?)?;
            let to = parameter(corner(plus(plus(begin, done)?, run)?)?)?;
            budget.boundary(edge)?;
            uses.push(RingUse {
                entity: edge.id.clone(),
                interval: [from.min(to), from.max(to)],
                reversed: to < from,
            });
            done = plus(done, run)?;
        }
        Ok(uses)
    }
}

fn push_cut(cuts: &mut [Vec<[f64; 2]>], line: usize, point: [f64; 2]) -> Mapping<()> {
    cuts.get_mut(line).ok_or(BUDGET_LOSS)?.push(point);
    Ok(())
}
