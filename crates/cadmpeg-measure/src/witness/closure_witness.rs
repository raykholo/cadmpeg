// SPDX-License-Identifier: Apache-2.0
//! Closed-shell normal assignments. The search keeps both signs of each
//! open face. A coordinate interval encloses every remaining signed sum;
//! a branch outside that interval cannot close. The true assignment is one
//! of the complete assignments that survive, so a face with the same sign in
//! all of them has that sign. A face whose sign differs between two of them
//! gets no verdict, and a cap gives none to any face. Large faces are
//! decided first, because they leave the narrowest intervals. A capped tree
//! search falls back to a bounded four-list join for up to 48 active faces.

use super::{
    closure, established, sign, BTreeSet, FaceResult, FastMap, PassAllowance, RegionRule, Verdict,
    Witness, WitnessInput, WitnessKind,
};

// resource-cap: MAX_CLOSURE_FACES = N
const MAX_CLOSURE_FACES: usize = 64;
// resource-cap: MAX_CLOSURE_NODES = N
const MAX_CLOSURE_NODES: usize = 1 << 16;
// resource-cap: MAX_MITM_STEPS = N
const MAX_MITM_STEPS: usize = 1 << 26;
// resource-cap: MAX_CLOSURE_WINDOW = N
const MAX_CLOSURE_WINDOW: usize = 1 << 17;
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
    let mut suffix = vec![[0.0; N]; vectors.len() + 1];
    for i in (0..vectors.len()).rev() {
        for axis in 0..N {
            suffix[i][axis] = suffix[i + 1][axis] + vectors[i][axis].abs();
        }
    }
    let mut search = Search {
        vectors: &vectors,
        suffix: &suffix,
        error,
        pass,
        nodes: 0,
        found: None,
    };
    let mut path = Vec::new();
    let found = if search.visit(fixed, &mut path) {
        search.found?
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
    suffix: &'a [[f64; N]],
    error: [f64; 2],
    pass: &'a PassAllowance,
    nodes: usize,
    found: Option<Vec<Option<bool>>>,
}

impl<const N: usize> Search<'_, N> {
    fn visit(&mut self, sum: [f64; N], path: &mut Vec<bool>) -> bool {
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
                    None => self.found = Some(path.iter().copied().map(Some).collect()),
                    Some(found) => {
                        for (shared, sign) in found.iter_mut().zip(path.iter()) {
                            if *shared != Some(*sign) {
                                *shared = None;
                            }
                        }
                    }
                }
            }
            return true;
        }
        for agrees in [true, false] {
            path.push(agrees);
            let next = std::array::from_fn(|axis| {
                sum[axis]
                    + if agrees {
                        self.vectors[i][axis]
                    } else {
                        -self.vectors[i][axis]
                    }
            });
            if !self.visit(next, path) {
                return false;
            }
            path.pop();
        }
        true
    }
}

/// One signed sum: its slice, row and column values, and the faces it adds
/// with the positive sign.
#[derive(Clone, Copy)]
struct PartialSum {
    slice: f64,
    row: f64,
    column: f64,
    mask: u64,
}

impl PartialSum {
    fn plus(self, other: Self) -> Self {
        Self {
            slice: self.slice + other.slice,
            row: self.row + other.row,
            column: self.column + other.column,
            mask: self.mask | other.mask,
        }
    }
}

/// The sums of two quarters, read in ascending slices. `starts` and `ends`
/// hold the range of `second` that each sum of `first` pairs with.
struct Half {
    first: Vec<PartialSum>,
    second: Vec<PartialSum>,
    starts: Vec<usize>,
    ends: Vec<usize>,
}

impl Half {
    fn new(first: Vec<PartialSum>, mut second: Vec<PartialSum>) -> Self {
        second.sort_unstable_by(|a, b| a.slice.total_cmp(&b.slice).then(a.mask.cmp(&b.mask)));
        Self {
            starts: first.iter().map(|_| 0).collect(),
            ends: first.iter().map(|_| 0).collect(),
            first,
            second,
        }
    }

    /// The sums with a slice value in `low..high`. Neither bound decreases
    /// from one call to the next.
    fn between(&mut self, low: f64, high: f64, work: &mut Work<'_>) -> Option<Vec<PartialSum>> {
        let mut found = Vec::new();
        let ranges = self.starts.iter_mut().zip(&mut self.ends);
        for (a, (start, end)) in self.first.iter().zip(ranges) {
            work.step()?;
            // The row step pays the first comparison; each later probe of the
            // galloping search pays one step.
            let advance = |from: usize, bound: f64, work: &mut Work<'_>| -> Option<usize> {
                let below = |index: usize| {
                    self.second
                        .get(index)
                        .is_some_and(|b| a.slice + b.slice < bound)
                };
                if !below(from) {
                    return Some(from);
                }
                let mut low = from;
                let mut width = 1;
                loop {
                    work.step()?;
                    let probe = from + width;
                    if probe >= self.second.len() || !below(probe) {
                        break;
                    }
                    low = probe;
                    width *= 2;
                }
                let mut high = (from + width).min(self.second.len());
                while high - low > 1 {
                    work.step()?;
                    let middle = low + (high - low) / 2;
                    if below(middle) {
                        low = middle;
                    } else {
                        high = middle;
                    }
                }
                Some(high)
            };
            *start = advance(*start, low, work)?;
            *end = advance((*end).max(*start), high, work)?;
            for b in &self.second[*start..*end] {
                work.step()?;
                if found.len() == MAX_CLOSURE_WINDOW {
                    return None;
                }
                found.push(a.plus(*b));
            }
        }
        Some(found)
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

/// The weight of each coordinate in the column value. One coordinate alone ties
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

/// Every signed sum of `faces`, each added to `fixed`. The mask of a face holds
/// its own bit.
fn quarter(fixed: PartialSum, faces: &[PartialSum]) -> Vec<PartialSum> {
    let mut list = vec![fixed];
    for face in faces {
        for item in 0..list.len() {
            let sum = list[item];
            list[item] = PartialSum {
                slice: sum.slice - face.slice,
                row: sum.row - face.row,
                column: sum.column - face.column,
                mask: sum.mask,
            };
            list.push(sum.plus(*face));
        }
    }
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
    let half = n / 2;
    let sums = |faces: usize| 1_usize << faces;
    if sums(half) + sums(n - half) > limit {
        return None;
    }
    let weights = sweep_weights(&spread, error);
    let mut axes: [usize; N] = std::array::from_fn(|axis| axis);
    axes.sort_by(|&a, &b| (spread[b] * weights[b]).total_cmp(&(spread[a] * weights[a])));
    let project = |v: &[f64; N], sign: f64| PartialSum {
        slice: sign * weights[axes[0]] * v[axes[0]],
        row: sign * weights[axes[1]] * v[axes[1]],
        column: sign * (0..N).map(|k| weights[k] * v[k]).sum::<f64>(),
        mask: 0,
    };
    // A closing sum is within its error in each coordinate. Each sum has at
    // most 65 vectors of six terms, so its rounding is below 1,024 epsilon
    // times the weighted absolute input sum, with subnormal rounding apart.
    // The same margin covers the comparisons of the two halves.
    let bound = |k: usize| {
        weights[k] * error[k / 3]
            + 1024.0 * f64::EPSILON * weights[k] * (spread[k] + fixed[k].abs())
            + 256.0 * f64::from_bits(1)
    };
    let [slice_bound, row_bound] = [bound(axes[0]), bound(axes[1])];
    let column_bound: f64 = (0..N).map(bound).sum();
    if !(slice_bound.is_finite() && row_bound.is_finite() && column_bound.is_finite()) {
        return None;
    }
    let mut work = Work {
        steps: 0,
        limit,
        pass,
    };
    let zero = project(&[0.0; N], 1.0);
    // Each quarter takes every fourth face in descending size, so the sums of
    // both halves spread over the slices alike.
    let mut faces: Vec<PartialSum> = vectors
        .iter()
        .enumerate()
        .map(|(index, v)| PartialSum {
            mask: 1_u64 << index,
            ..project(v, 1.0)
        })
        .collect();
    faces.sort_by(|a, b| b.slice.abs().total_cmp(&a.slice.abs()));
    let part = |first: usize, fixed: PartialSum, sign: f64, work: &mut Work<'_>| {
        let dealt: Vec<PartialSum> = faces
            .iter()
            .skip(first)
            .step_by(4)
            .map(|face| PartialSum {
                slice: sign * face.slice,
                row: sign * face.row,
                column: sign * face.column,
                mask: face.mask,
            })
            .collect();
        for _ in 0..sums(dealt.len()) {
            work.step()?;
        }
        Some(quarter(fixed, &dealt))
    };
    let mut left = Half::new(
        part(0, project(&fixed, 1.0), 1.0, &mut work)?,
        part(2, zero, 1.0, &mut work)?,
    );
    let mut right = Half::new(
        part(1, zero, -1.0, &mut work)?,
        part(3, zero, -1.0, &mut work)?,
    );
    // The slices cover every sum of the right half, widened by the bound. A
    // closing pair has its left sum in one slice, and its right sum within the
    // bound of that slice.
    let reach: f64 = faces
        .iter()
        .skip(1)
        .step_by(2)
        .map(|face| face.slice.abs())
        .sum::<f64>()
        + 2.0 * slice_bound;
    let slices = 1_u32 << (n.div_ceil(4).max(1) - 1);
    let width = (2.0 * reach / f64::from(slices)).max(2.0 * slice_bound);
    let row_width = 2.0 * row_bound;
    let mut found: Option<Vec<Option<bool>>> = None;
    for slice in 0..=slices {
        let low = -reach + f64::from(slice) * width;
        let high = -reach + f64::from(slice + 1) * width;
        if low > reach {
            break;
        }
        let lefts = left.between(low, high, &mut work)?;
        let mut rights = right.between(low - slice_bound, high + slice_bound, &mut work)?;
        for sum in &mut rights {
            sum.row = (sum.row / row_width).floor();
        }
        rights.sort_unstable_by(|a, b| {
            a.row
                .total_cmp(&b.row)
                .then(a.column.total_cmp(&b.column))
                .then(a.mask.cmp(&b.mask))
        });
        for a in &lefts {
            let [first_row, last_row] =
                [-row_bound, row_bound].map(|side| ((a.row + side) / row_width).floor());
            let mut row = first_row;
            while row <= last_row {
                work.step()?;
                let start = rights.partition_point(|b| {
                    b.row < row || (b.row <= row && b.column - a.column < -column_bound)
                });
                for b in rights[start..]
                    .iter()
                    .take_while(|b| b.row <= row && b.column - a.column <= column_bound)
                {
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
                row += 1.0;
            }
        }
    }
    found
}

#[cfg(test)]
mod tests {
    use super::{four_list, shared_signs, PassAllowance, MAX_MITM_STEPS};

    /// A row advance is a galloping search of the sorted second half; each
    /// probe after the first comparison is a step, so a row of 4,096 sums below
    /// the window cannot advance within two steps.
    #[test]
    fn row_advances_charge_work() {
        let zero = super::PartialSum {
            slice: 0.0,
            row: 0.0,
            column: 0.0,
            mask: 0,
        };
        let mut half = super::Half::new(vec![zero], vec![zero; 4096]);
        let pass = PassAllowance::new(64);
        let mut work = super::Work {
            steps: 0,
            limit: 2,
            pass: &pass,
        };
        assert!(half.between(1.0, 2.0, &mut work).is_none());
    }

    #[test]
    fn four_lists_settle_large_errors_with_moments() {
        let mut seed = 93_u32;
        let vectors: Vec<[f64; 6]> = (0..44_u32)
            .map(|i| {
                let magnitude = 1.3 * (1000.0_f64 / 1.3).powf(f64::from(i) / 43.0);
                let mut v: [f64; 6] = std::array::from_fn(|_| {
                    seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                    f64::from(seed % 2001) / 1000.0 - 1.0
                });
                let norm = v[0].hypot(v[1]).hypot(v[2]);
                for x in &mut v {
                    *x *= magnitude / norm;
                }
                v
            })
            .collect();
        let mut fixed = vectors.iter().enumerate().fold([0.0; 6], |sum, (i, v)| {
            std::array::from_fn(|axis| sum[axis] + if i % 2 == 0 { -v[axis] } else { v[axis] })
        });
        fixed[0] += 0.01;
        assert_eq!(
            super::four_list_dual(
                fixed,
                &vectors,
                [1.0; 2],
                &PassAllowance::new(MAX_MITM_STEPS),
                MAX_MITM_STEPS
            ),
            Some((0..44).map(|i| Some(i % 2 == 0)).collect())
        );
    }

    #[test]
    fn four_lists_include_the_acceptance_edge() {
        let vectors = [[2.0, 0.0, 0.0], [0.0, 4.0, 0.0], [0.0, 0.0, 8.0]];
        let fixed = [-1.0, -4.0, -8.0];
        assert_eq!(
            four_list(
                fixed,
                &vectors,
                1.0,
                &PassAllowance::new(MAX_MITM_STEPS),
                MAX_MITM_STEPS
            ),
            exhaustive(fixed, &vectors, 1.0)
        );
        assert_eq!(exhaustive(fixed, &vectors, 1.0), Some(vec![Some(true); 3]));
    }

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
    fn mirrored_pairs_do_not_tie_the_join() {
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
