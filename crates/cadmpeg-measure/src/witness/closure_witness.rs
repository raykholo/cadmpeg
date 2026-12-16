// SPDX-License-Identifier: Apache-2.0
//! Closed-shell normal assignments. The search keeps both signs of each
//! open face. A coordinate interval encloses every remaining signed sum;
//! a branch outside that interval cannot close. The true assignment is one
//! of the complete assignments that survive, so a face with the same sign in
//! all of them has that sign. A face whose sign differs between two of them
//! gets no verdict, and a cap gives none to any face. Large faces are
//! decided first, because they leave the narrowest intervals. A capped tree
//! search falls back to a bounded four-list sweep for up to 48 active faces.

use std::{
    cmp::Ordering,
    collections::{BinaryHeap, VecDeque},
};

use super::{
    closure, established, sign, BTreeSet, FaceResult, FastMap, PassAllowance, RegionRule, Verdict,
    Witness, WitnessInput, WitnessKind,
};

// resource-cap: MAX_CLOSURE_FACES = N
const MAX_CLOSURE_FACES: usize = 64;
// resource-cap: MAX_CLOSURE_NODES = N
const MAX_CLOSURE_NODES: usize = 1 << 16;
// resource-cap: MAX_MITM_STEPS = N
const MAX_MITM_STEPS: usize = 1 << 25;
// resource-cap: MAX_CLOSURE_WINDOW = N
const MAX_CLOSURE_WINDOW: usize = 1 << 16;
// resource-cap: MAX_QUARTER_FACES = N
const MAX_QUARTER_FACES: usize = 12;
const WORK_BATCH: usize = 64;

impl<'ir> WitnessInput<'_, 'ir> {
    pub(super) fn closure_readings(&self, faces: &mut FastMap<&'ir str, FaceResult<'ir>>) {
        let shells: BTreeSet<_> = faces
            .keys()
            .filter_map(|id| self.owners.face(id))
            .map(|face| face.shell.as_str())
            .collect();
        for shell_id in shells {
            let Some(shell) = self.owners.shell(shell_id) else {
                continue;
            };
            if !closure(self.owners, faces, self.edges, shell).closed() {
                continue;
            }
            let mut ids = Vec::new();
            let mut vectors = Vec::new();
            let mut fixed = [0.0; 6];
            let mut origin = None;
            let mut moments_available = true;
            let mut error = [0.0; 2];
            let mut magnitude = [0.0; 2];
            let mut count = 0.0;
            let mut complete = true;
            for face in self.owners.stated_shell_faces(&shell.id) {
                if !self.pass.charge_committed(1) {
                    complete = false;
                    break;
                }
                let Some(result) = faces.get(face.id.as_str()) else {
                    complete = false;
                    break;
                };
                let Some(Ok(flux)) = result.flux else {
                    complete = false;
                    break;
                };
                let vector = flux
                    .declared
                    .closure()
                    .map(|v| v * sign(result.row.orientation.declared_normal));
                error[0] += flux.declared.closure_error() + result.boundary_gap_area;
                let common_origin = *origin.get_or_insert(flux.origin);
                let shift = flux.origin.vector_from(common_origin);
                let mut combined = [0.0; 6];
                combined[..3].copy_from_slice(&vector);
                if let Some((moment, numeric)) = flux.declared.closure_moment() {
                    let area = flux.declared.closure();
                    let correction = [
                        shift.y * area[2] - shift.z * area[1],
                        shift.z * area[0] - shift.x * area[2],
                        shift.x * area[1] - shift.y * area[0],
                    ];
                    for axis in 0..3 {
                        combined[axis + 3] = (moment[axis] + correction[axis])
                            * sign(result.row.orientation.declared_normal);
                    }
                    error[1] += 16.0
                        * f64::EPSILON
                        * (moment.iter().map(|v| v.abs()).sum::<f64>()
                            + shift.norm() * area.iter().map(|v| v.abs()).sum::<f64>())
                        + numeric
                        + shift.norm() * flux.declared.closure_error()
                        + result.boundary_gap_area * (flux.reach + shift.norm());
                } else {
                    moments_available = false;
                }
                let vector = combined;
                for axis in 0..6 {
                    magnitude[axis / 3] += vector[axis].abs();
                }
                count += 1.0;
                let open = result.row.measures.region == Some(RegionRule::DeclaredOrientation)
                    && result
                        .row
                        .orientation
                        .witness
                        .as_ref()
                        .is_none_or(|w| w.kind == WitnessKind::TangentEdge);
                if open {
                    if ids.len() == MAX_CLOSURE_FACES {
                        complete = false;
                        break;
                    }
                    ids.push(face.id.as_str());
                    vectors.push(vector);
                } else if established(result) {
                    for axis in 0..6 {
                        fixed[axis] += vector[axis];
                    }
                } else {
                    complete = false;
                    break;
                }
            }
            // Cover rounding in accumulation, suffix intervals and search paths.
            for group in 0..2 {
                error[group] += 32.0 * f64::EPSILON * (count + 1.0) * magnitude[group];
            }
            if !moments_available {
                fixed[3..].fill(0.0);
                for vector in &mut vectors {
                    vector[3..].fill(0.0);
                }
                error[1] = 0.0;
            }
            if !complete || ids.is_empty() {
                continue;
            }
            let Some(readings) = shared_signs_dual(fixed, &vectors, error, self.pass) else {
                continue;
            };
            for (id, agrees) in ids.into_iter().zip(readings) {
                let Some(agrees) = agrees else {
                    continue;
                };
                if let Some(result) = faces.get_mut(id) {
                    result.settle_reading(
                        if agrees {
                            Verdict::Confirmed
                        } else {
                            Verdict::Contradicted
                        },
                        Some(Witness {
                            kind: WitnessKind::ShellClosure,
                            entity: shell_id.to_owned(),
                            agrees,
                        }),
                    );
                }
            }
        }
    }
}

/// Whether each group of three coordinates closes within its own error: the
/// vector area and, after it, the moment.
fn closes<const N: usize>(sum: &[f64; N], error: [f64; 2]) -> bool {
    sum.chunks(3)
        .enumerate()
        .all(|(group, v)| v[0].hypot(v[1]).hypot(v[2]) <= error[group])
}

#[cfg(test)]
fn shared_signs(
    fixed: [f64; 3],
    vectors: &[[f64; 3]],
    error: f64,
    pass: &PassAllowance,
) -> Option<Vec<Option<bool>>> {
    shared_signs_dual(fixed, vectors, [error; 2], pass)
}

#[cfg(test)]
fn four_list(
    fixed: [f64; 3],
    vectors: &[[f64; 3]],
    error: f64,
    pass: &PassAllowance,
    limit: usize,
) -> Option<Vec<Option<bool>>> {
    four_list_dual(fixed, vectors, [error; 2], pass, limit)
}

/// The sign of each vector that every closing assignment shares; `None` for a
/// vector whose sign differs between two of them. Absent when no assignment
/// closes or the search does not finish.
fn shared_signs_dual<const N: usize>(
    fixed: [f64; N],
    vectors: &[[f64; N]],
    error: [f64; 2],
    pass: &PassAllowance,
) -> Option<Vec<Option<bool>>> {
    if vectors.len() > MAX_CLOSURE_FACES
        || error.iter().any(|e| !e.is_finite())
        || error.iter().any(|e| *e < 0.0)
        || fixed
            .iter()
            .chain(vectors.iter().flatten())
            .any(|v| !v.is_finite())
    {
        return None;
    }
    let input_error = error;
    let size = |vector: &[f64; N]| {
        vector
            .iter()
            .enumerate()
            .map(|(k, v)| v.abs() / input_error[k / 3].max(f64::MIN_POSITIVE))
            .fold(0.0, f64::max)
    };
    let mut error = error;
    let mut order = Vec::new();
    for (index, vector) in vectors.iter().enumerate() {
        if vector
            .iter()
            .enumerate()
            .all(|(k, v)| v.abs() <= input_error[k / 3])
        {
            // Removed faces retain both signs; their norm bounds either contribution.
            for (group, triple) in vector.chunks(3).enumerate() {
                error[group] += triple[0].hypot(triple[1]).hypot(triple[2]);
            }
        } else {
            order.push(index);
        }
    }
    if error.iter().any(|e| !e.is_finite()) {
        return None;
    }
    let original_len = vectors.len();
    order.sort_by(|a, b| size(&vectors[*b]).total_cmp(&size(&vectors[*a])));
    let vectors: Vec<[f64; N]> = order.iter().map(|index| vectors[*index]).collect();
    let mut grouped = Vec::<[f64; N]>::new();
    let mut members = Vec::<Vec<(usize, bool)>>::new();
    for (index, vector) in vectors.iter().enumerate() {
        let negative = vector.iter().find(|v| **v != 0.0).is_some_and(|v| *v < 0.0);
        let canonical = vector.map(|v| if negative { -v } else { v });
        if let Some(group) = grouped.iter().position(|v| *v == canonical) {
            members[group].push((index, negative));
        } else {
            grouped.push(canonical);
            members.push(vec![(index, negative)]);
        }
    }
    let counts: Vec<usize> = members.iter().map(Vec::len).collect();
    let mut suffix = vec![[0.0; N]; grouped.len() + 1];
    for i in (0..grouped.len()).rev() {
        for axis in 0..N {
            suffix[i][axis] = suffix[i + 1][axis];
            for _ in 0..counts[i] {
                suffix[i][axis] += grouped[i][axis].abs();
            }
        }
    }
    let mut search = Search {
        vectors: &grouped,
        counts: &counts,
        suffix: &suffix,
        error,
        pass,
        nodes: 0,
        found: None,
    };
    let mut path = Vec::new();
    let found = if search.visit(fixed, &mut path) {
        let mut expanded = vec![None; vectors.len()];
        for (group, verdict) in members.iter().zip(search.found?) {
            for &(index, negative) in group {
                expanded[index] = verdict.map(|v| v != negative);
            }
        }
        expanded
    } else {
        four_list_dual(fixed, &vectors, error, pass, MAX_MITM_STEPS)?
    };
    let mut signs: Vec<Option<bool>> = (0..original_len).map(|_| None).collect();
    for (index, sign) in order.into_iter().zip(found) {
        signs[index] = sign;
    }
    Some(signs)
}

struct Search<'a, const N: usize> {
    vectors: &'a [[f64; N]],
    counts: &'a [usize],
    suffix: &'a [[f64; N]],
    error: [f64; 2],
    pass: &'a PassAllowance,
    nodes: usize,
    found: Option<Vec<Option<bool>>>,
}

impl<const N: usize> Search<'_, N> {
    fn visit(&mut self, sum: [f64; N], path: &mut Vec<Option<bool>>) -> bool {
        if self.nodes == MAX_CLOSURE_NODES
            || (self.nodes.is_multiple_of(WORK_BATCH) && !self.pass.charge_committed(WORK_BATCH))
        {
            return false;
        }
        self.nodes += 1;
        if sum.iter().any(|v| !v.is_finite()) {
            return false;
        }
        if self
            .found
            .as_ref()
            .is_some_and(|found| found.iter().all(Option::is_none))
        {
            return true;
        }
        let i = path.len();
        if (0..N).any(|axis| sum[axis].abs() > self.suffix[i][axis] + self.error[axis / 3]) {
            return true;
        }
        if i == self.vectors.len() {
            if closes(&sum, self.error) {
                match &mut self.found {
                    None => self.found = Some(path.clone()),
                    Some(found) => {
                        for (shared, sign) in found.iter_mut().zip(path.iter()) {
                            if *shared != *sign {
                                *shared = None;
                            }
                        }
                    }
                }
            }
            return true;
        }
        // A count enumerates all sums of identical vectors. At an interior
        // count, permutations put either sign on every member, so none is forced.
        for positive in 0..=self.counts[i] {
            path.push(if positive == 0 {
                Some(false)
            } else if positive == self.counts[i] {
                Some(true)
            } else {
                None
            });
            let mut next = sum;
            for member in 0..self.counts[i] {
                for (axis, value) in next.iter_mut().enumerate() {
                    *value += if member < positive {
                        self.vectors[i][axis]
                    } else {
                        -self.vectors[i][axis]
                    };
                }
            }
            if !self.visit(next, path) {
                return false;
            }
            path.pop();
        }
        true
    }
}

// A quarter list stores only the sweep value and the full assignment mask.
#[derive(Clone, Copy)]
struct PartialSum {
    value: f64,
    mask: u64,
}

#[derive(Clone, Copy)]
struct HeapSum {
    sum: PartialSum,
    row: usize,
    column: usize,
}

impl PartialEq for HeapSum {
    fn eq(&self, other: &Self) -> bool {
        self.cmp(other) == Ordering::Equal
    }
}
impl Eq for HeapSum {}
impl PartialOrd for HeapSum {
    fn partial_cmp(&self, other: &Self) -> Option<Ordering> {
        Some(self.cmp(other))
    }
}
impl Ord for HeapSum {
    fn cmp(&self, other: &Self) -> Ordering {
        other
            .sum
            .value
            .total_cmp(&self.sum.value)
            .then_with(|| self.row.cmp(&other.row))
            .then_with(|| self.column.cmp(&other.column))
    }
}

struct HalfStream {
    left: Vec<PartialSum>,
    right: Vec<PartialSum>,
    heap: BinaryHeap<HeapSum>,
}
impl HalfStream {
    fn new(left: Vec<PartialSum>, right: Vec<PartialSum>) -> Self {
        let mut stream = Self {
            left,
            right,
            heap: BinaryHeap::new(),
        };
        for row in 0..stream.left.len() {
            stream.push(row, 0);
        }
        stream
    }
    fn push(&mut self, row: usize, column: usize) {
        if let Some(right) = self.right.get(column) {
            let left = self.left[row];
            self.heap.push(HeapSum {
                sum: PartialSum {
                    value: left.value + right.value,
                    mask: left.mask | right.mask,
                },
                row,
                column,
            });
        }
    }
    fn next(&mut self) -> Option<PartialSum> {
        let item = self.heap.pop()?;
        self.push(item.row, item.column + 1);
        Some(item.sum)
    }
}

struct Work<'a> {
    steps: usize,
    limit: usize,
    pass: &'a PassAllowance,
}
impl Work<'_> {
    fn step(&mut self) -> Option<()> {
        if self.steps == self.limit
            || (self.steps.is_multiple_of(WORK_BATCH) && !self.pass.charge_committed(WORK_BATCH))
        {
            return None;
        }
        self.steps += 1;
        Some(())
    }
}

/// The weight of each coordinate in the sweep value. One coordinate alone ties
/// for the many sums that mirrored faces share; the square roots have no
/// rational relation, so a combination ties only where every coordinate does.
/// Each group counts in units of its error, or of its rounding when that is
/// larger.
fn sweep_weights<const N: usize>(spread: &[f64; N], error: [f64; 2]) -> [f64; N] {
    const SQUARES: [f64; 6] = [1.0, 2.0, 3.0, 5.0, 7.0, 11.0];
    let mut weights = [0.0; N];
    for (group, spread) in spread.chunks(3).enumerate() {
        let size: f64 = spread.iter().sum();
        if size > 0.0 {
            let unit = error[group].max(f64::EPSILON * size);
            for axis in 3 * group..3 * group + spread.len() {
                weights[axis] = 1.0 / (SQUARES[axis].sqrt() * unit);
            }
        }
    }
    weights
}

fn quarter(values: &[f64], start: usize, end: usize, direction: f64) -> Vec<PartialSum> {
    let mut list = vec![PartialSum {
        value: 0.0,
        mask: 0,
    }];
    for (index, vector) in values.iter().enumerate().take(end).skip(start) {
        let count = list.len();
        for item in 0..count {
            let old = list[item];
            list[item].value = old.value - direction * vector;
            list.push(PartialSum {
                value: old.value + direction * vector,
                mask: old.mask | (1_u64 << index),
            });
        }
    }
    list.sort_unstable_by(|a, b| a.value.total_cmp(&b.value));
    list
}

fn four_list_dual<const N: usize>(
    fixed: [f64; N],
    vectors: &[[f64; N]],
    error: [f64; 2],
    pass: &PassAllowance,
    limit: usize,
) -> Option<Vec<Option<bool>>> {
    let n = vectors.len();
    if n > 4 * MAX_QUARTER_FACES {
        return None;
    }
    let spread: [f64; N] = std::array::from_fn(|axis| vectors.iter().map(|v| v[axis].abs()).sum());
    let weights = sweep_weights(&spread, error);
    let sweep = |vector: &[f64; N]| -> f64 { (0..N).map(|k| weights[k] * vector[k]).sum() };
    let values: Vec<f64> = vectors.iter().map(sweep).collect();
    let fixed_value = sweep(&fixed);
    // A closing sum is within its error in each coordinate. Each sweep and
    // acceptance sum has at most 65 vectors of six terms. Their difference is
    // below 1,024 epsilon times the weighted absolute input sum (including
    // fixed). Include subnormal rounding separately. This expands retrieval only.
    let size: f64 = (0..N)
        .map(|k| weights[k] * (spread[k] + fixed[k].abs()))
        .sum();
    let rounding = 1024.0 * f64::EPSILON * size + 256.0 * f64::from_bits(1);
    let width = (0..N).map(|k| weights[k] * error[k / 3]).sum::<f64>() + rounding;
    if !width.is_finite() {
        return None;
    }
    let mut work = Work {
        steps: 0,
        limit,
        pass,
    };
    let mut lists = Vec::new();
    for part in 0..4 {
        let start = n * part / 4;
        let end = n * (part + 1) / 4;
        for _ in 0..(1_usize << (end - start)) {
            work.step()?;
        }
        lists.push(quarter(
            &values,
            start,
            end,
            if part < 2 { 1.0 } else { -1.0 },
        ));
    }
    let mut lists = lists.into_iter();
    let mut left = HalfStream::new(lists.next()?, lists.next()?);
    let mut right = HalfStream::new(lists.next()?, lists.next()?);
    let mut next = right.next();
    let mut window: VecDeque<PartialSum> = VecDeque::new();
    let mut found: Option<Vec<Option<bool>>> = None;
    while let Some(a) = left.next() {
        work.step()?;
        let target = a.value + fixed_value;
        if !target.is_finite() {
            return None;
        }
        // Comparisons subtract rather than form endpoints; the rounding bound
        // also covers target formation and these comparisons.
        while next.is_some_and(|b| b.value - target <= width) {
            work.step()?;
            let b = next.take()?;
            if b.value - target >= -width {
                if window.len() == MAX_CLOSURE_WINDOW {
                    return None;
                }
                window.push_back(b);
            }
            next = right.next();
        }
        while window.front().is_some_and(|b| b.value - target < -width) {
            window.pop_front();
        }
        for b in &window {
            work.step()?;
            let mask = a.mask | b.mask;
            let mut residual = fixed;
            for (index, vector) in vectors.iter().enumerate() {
                for coordinate in 0..N {
                    residual[coordinate] += if mask & (1_u64 << index) != 0 {
                        vector[coordinate]
                    } else {
                        -vector[coordinate]
                    };
                }
            }
            if closes(&residual, error) {
                let signs = (0..n).map(|index| Some(mask & (1_u64 << index) != 0));
                match &mut found {
                    None => found = Some(signs.collect()),
                    Some(shared) => {
                        for (old, new) in shared.iter_mut().zip(signs) {
                            if *old != new {
                                *old = None;
                            }
                        }
                    }
                }
                if found
                    .as_ref()
                    .is_some_and(|shared| shared.iter().all(Option::is_none))
                {
                    return found;
                }
            }
        }
    }
    found
}

#[cfg(test)]
mod tests {
    use super::{four_list, shared_signs, PassAllowance, MAX_MITM_STEPS};

    #[test]
    fn moments_separate_mirrored_pairs_and_preserve_translation() {
        let vectors = [
            [1.0, 0.0, 0.0, 0.0, 0.0, 1.0],
            [-1.0, 0.0, 0.0, 0.0, 0.0, 1.0],
            [0.0, 1.0, 0.0, 0.0, 0.0, 2.0],
            [0.0, -1.0, 0.0, 0.0, 0.0, 2.0],
        ];
        let fixed = [0.0, 0.0, 0.0, 0.0, 0.0, -6.0];
        let expected = Some(vec![Some(true); 4]);
        let pass = PassAllowance::new(MAX_MITM_STEPS);
        assert_eq!(
            super::shared_signs_dual(fixed, &vectors, [0.0; 2], &pass),
            expected
        );
        assert_eq!(
            super::four_list_dual(fixed, &vectors, [0.0; 2], &pass, MAX_MITM_STEPS),
            expected
        );
        let areas = vectors.map(|v| [v[0], v[1], v[2]]);
        assert_eq!(
            shared_signs([0.0; 3], &areas, 0.0, &pass),
            Some(vec![None; 4])
        );
        // Translation adds t cross vector-area to each moment.
        let shifted = vectors.map(|mut v| {
            v[3] += 3.0 * v[2] - 5.0 * v[1];
            v[4] += 5.0 * v[0] - 2.0 * v[2];
            v[5] += 2.0 * v[1] - 3.0 * v[0];
            v
        });
        assert_eq!(
            super::shared_signs_dual(fixed, &shifted, [0.0; 2], &pass),
            expected
        );
    }

    #[test]
    fn mirrored_pairs_do_not_tie_the_sweep() {
        // Sixteen pairs of equal and opposite areas at different places.
        let mut vectors = Vec::new();
        let mut fixed = [0.0; 6];
        for pair in 0..16_u32 {
            let place = f64::from(pair + 1).sqrt();
            for side in [1.0, -1.0] {
                let vector = [side, 2.0 * side, 0.0, 0.0, place, place * place + side];
                for axis in 0..6 {
                    fixed[axis] -= vector[axis];
                }
                vectors.push(vector);
            }
        }
        let pass = PassAllowance::new(1 << 30);
        assert_eq!(
            super::four_list_dual(fixed, &vectors, [1.0e-10; 2], &pass, MAX_MITM_STEPS),
            Some(vec![Some(true); 32])
        );
    }

    #[test]
    fn cancelling_areas_and_moments_keep_both_signs() {
        let vectors = [
            [1.0, 0.0, 0.0, 0.0, 2.0, 0.0],
            [-1.0, 0.0, 0.0, 0.0, -2.0, 0.0],
        ];
        assert_eq!(
            super::shared_signs_dual(
                [0.0; 6],
                &vectors,
                [0.0; 2],
                &PassAllowance::new(MAX_MITM_STEPS)
            ),
            Some(vec![None; 2])
        );
    }

    fn exhaustive(fixed: [f64; 3], vectors: &[[f64; 3]], error: f64) -> Option<Vec<Option<bool>>> {
        let mut found: Option<Vec<Option<bool>>> = None;
        for mask in 0..(1_u64 << vectors.len()) {
            let mut sum = fixed;
            for (index, vector) in vectors.iter().enumerate() {
                for axis in 0..3 {
                    sum[axis] += if mask & (1 << index) != 0 {
                        vector[axis]
                    } else {
                        -vector[axis]
                    };
                }
            }
            if sum[0].hypot(sum[1]).hypot(sum[2]) <= error {
                let signs = (0..vectors.len()).map(|index| Some(mask & (1 << index) != 0));
                match &mut found {
                    None => found = Some(signs.collect()),
                    Some(shared) => {
                        for (old, new) in shared.iter_mut().zip(signs) {
                            if *old != new {
                                *old = None;
                            }
                        }
                    }
                }
            }
        }
        found
    }

    #[test]
    fn repeated_and_mirrored_groups_preserve_forced_and_ambiguous_signs() {
        for mirrored in [false, true] {
            for magnitude in [10.0, 1.3] {
                let mut vectors: Vec<[f64; 3]> = (0..43)
                    .map(|i| {
                        [
                            if mirrored && i % 2 == 0 {
                                -magnitude
                            } else {
                                magnitude
                            },
                            0.0,
                            0.0,
                        ]
                    })
                    .collect();
                vectors.push([0.0, 100.0, 0.0]);
                for error in [0.01, 0.00001] {
                    let mut expected = vec![None; 43];
                    expected.push(Some(true));
                    assert_eq!(
                        shared_signs(
                            [-magnitude, -100.0, 0.0],
                            &vectors,
                            error,
                            &PassAllowance::new(MAX_MITM_STEPS),
                        ),
                        Some(expected),
                    );
                }
            }
        }
    }

    #[test]
    fn counted_groups_match_exhaustive_with_equal_and_opposite_vectors() {
        let mut seed = 17_u32;
        for count in 3..=10 {
            for _ in 0..20 {
                let mut vectors: Vec<[f64; 3]> = (0..count)
                    .map(|_| {
                        std::array::from_fn(|_| {
                            seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                            f64::from(seed % 9) - 4.0
                        })
                    })
                    .collect();
                vectors[1] = vectors[0];
                vectors[2] = vectors[0].map(|v| -v);
                let fixed = vectors.iter().enumerate().fold([0.0; 3], |sum, (i, v)| {
                    std::array::from_fn(|axis| {
                        sum[axis] + if i % 2 == 0 { v[axis] } else { -v[axis] }
                    })
                });
                assert_eq!(
                    shared_signs(fixed, &vectors, 0.0, &PassAllowance::new(MAX_MITM_STEPS)),
                    exhaustive(fixed, &vectors, 0.0),
                );
            }
        }
    }

    #[test]
    fn four_lists_match_exhaustive_assignments() {
        let mut seed = 17_u32;
        for count in 10..=14 {
            let mut vectors: Vec<[f64; 3]> = (0..count)
                .map(|_| {
                    std::array::from_fn(|_| {
                        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                        (f64::from(seed % 101) - 50.0) / 7.0
                    })
                })
                .collect();
            vectors[1] = vectors[0].map(|v| -v);
            let fixed = vectors.iter().enumerate().fold([0.0; 3], |sum, (i, v)| {
                std::array::from_fn(|axis| sum[axis] + if i % 2 == 0 { -v[axis] } else { v[axis] })
            });
            for error in [0.0, 0.25, 2.0] {
                assert_eq!(
                    four_list(
                        fixed,
                        &vectors,
                        error,
                        &PassAllowance::new(MAX_MITM_STEPS),
                        MAX_MITM_STEPS
                    ),
                    exhaustive(fixed, &vectors, error)
                );
            }
        }
        let vectors = [[1.0, 0.0, 0.0], [-1.0, 0.0, 0.0], [0.0, 3.0, 0.0]];
        assert_eq!(
            four_list(
                [0.0, -3.0, 0.0],
                &vectors,
                0.0,
                &PassAllowance::new(1000),
                1000
            ),
            Some(vec![None, None, Some(true)])
        );
    }

    #[test]
    fn four_lists_find_unique_assignment_of_forty_four_faces() {
        let vectors: Vec<[f64; 3]> = (0..44)
            .map(|i| {
                let mut vector = [0.0; 3];
                vector[0] = 2.0_f64.powi(i);
                vector
            })
            .collect();
        let fixed = vectors.iter().fold([0.0; 3], |sum, v| {
            std::array::from_fn(|axis| sum[axis] - v[axis])
        });
        assert_eq!(
            four_list(
                fixed,
                &vectors,
                0.0,
                &PassAllowance::new(MAX_MITM_STEPS),
                MAX_MITM_STEPS
            ),
            Some(vec![Some(true); 44])
        );
    }

    #[test]
    fn four_list_cap_discards_partial_verdicts() {
        let vectors = [[1.0, 0.0, 0.0]; 14];
        assert_eq!(
            four_list(
                [-14.0, 0.0, 0.0],
                &vectors,
                0.0,
                &PassAllowance::new(1000),
                1
            ),
            None
        );
    }

    #[test]
    fn removed_small_vector_expands_acceptance() {
        assert_eq!(
            shared_signs(
                [-1.15, 0.0, 0.0],
                &[[1.0, 0.0, 0.0], [0.09, 0.0, 0.0]],
                0.1,
                &PassAllowance::new(1000)
            ),
            Some(vec![Some(true), None])
        );
    }

    #[test]
    fn closure_overrides_cusp_vote_in_either_direction() {
        let pass = PassAllowance::new(1000);
        assert_eq!(
            shared_signs([-1.0, 0.0, 0.0], &[[1.0, 0.0, 0.0]], 0.0, &pass),
            Some(vec![Some(true)])
        );
        assert_eq!(
            shared_signs([-1.0, 0.0, 0.0], &[[-1.0, 0.0, 0.0]], 0.0, &pass),
            Some(vec![Some(false)])
        );
    }

    #[test]
    fn opposite_equal_faces_and_tiny_faces_are_ambiguous() {
        let pass = PassAllowance::new(1000);
        assert_eq!(
            shared_signs([0.0; 3], &[[1.0, 0.0, 0.0], [-1.0, 0.0, 0.0]], 0.0, &pass),
            Some(vec![None, None])
        );
        assert_eq!(
            shared_signs([0.0; 3], &[[0.01, 0.0, 0.0]], 0.1, &pass),
            Some(vec![None])
        );
    }

    #[test]
    fn an_ambiguous_pair_does_not_hide_the_sign_of_another_face() {
        let pass = PassAllowance::new(1000);
        let vectors = [[1.0, 0.0, 0.0], [-1.0, 0.0, 0.0], [0.0, 3.0, 0.0]];
        assert_eq!(
            shared_signs([0.0, -3.0, 0.0], &vectors, 1.0e-9, &pass),
            Some(vec![None, None, Some(true)])
        );
    }

    #[test]
    fn allowance_refusal_and_nonclosing_vectors_do_not_witness() {
        assert_eq!(
            shared_signs(
                [-1.0, 0.0, 0.0],
                &[[1.0, 0.0, 0.0]],
                0.0,
                &PassAllowance::new(0)
            ),
            None
        );
        assert_eq!(
            shared_signs(
                [0.0, 1.0, 0.0],
                &[[1.0, 0.0, 0.0]],
                0.0,
                &PassAllowance::new(1000)
            ),
            None
        );
    }
}
