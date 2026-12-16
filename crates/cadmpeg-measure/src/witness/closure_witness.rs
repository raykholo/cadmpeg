// SPDX-License-Identifier: Apache-2.0
//! Closed-shell normal assignments. The search keeps both signs of each
//! open face. A coordinate interval encloses every remaining signed sum;
//! a branch outside that interval cannot close. The true assignment is one
//! of the complete assignments that survive, so a face with the same sign in
//! all of them has that sign. A face whose sign differs between two of them
//! gets no verdict, and a cap gives none to any face. Large faces are
//! decided first, because they leave the narrowest intervals.

use super::{
    closure, established, sign, BTreeSet, FaceResult, FastMap, PassAllowance, RegionRule, Verdict,
    Witness, WitnessInput, WitnessKind,
};

// resource-cap: MAX_CLOSURE_FACES = N
const MAX_CLOSURE_FACES: usize = 64;
// resource-cap: MAX_CLOSURE_NODES = N
const MAX_CLOSURE_NODES: usize = 1 << 16;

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
            let mut fixed = [0.0; 3];
            let mut error = 0.0;
            let mut magnitude = 0.0;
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
                error +=
                    flux.declared.closure_error() + result.boundary_length * result.boundary_gap;
                magnitude += vector.iter().map(|v| v.abs()).sum::<f64>();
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
                    for axis in 0..3 {
                        fixed[axis] += vector[axis];
                    }
                } else {
                    complete = false;
                    break;
                }
            }
            // Cover rounding in accumulation, suffix intervals and search paths.
            error += 32.0 * f64::EPSILON * (count + 1.0) * magnitude;
            if !complete || ids.is_empty() {
                continue;
            }
            let Some(readings) = shared_signs(fixed, &vectors, error, self.pass) else {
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

/// The sign of each vector that every closing assignment shares; `None` for a
/// vector whose sign differs between two of them. Absent when no assignment
/// closes or the search does not finish.
fn shared_signs(
    fixed: [f64; 3],
    vectors: &[[f64; 3]],
    error: f64,
    pass: &PassAllowance,
) -> Option<Vec<Option<bool>>> {
    if vectors.len() > MAX_CLOSURE_FACES
        || !error.is_finite()
        || error < 0.0
        || fixed
            .iter()
            .chain(vectors.iter().flatten())
            .any(|v| !v.is_finite())
    {
        return None;
    }
    let size = |vector: &[f64; 3]| vector[0].hypot(vector[1]).hypot(vector[2]);
    let mut order: Vec<usize> = (0..vectors.len()).collect();
    order.sort_by(|a, b| size(&vectors[*b]).total_cmp(&size(&vectors[*a])));
    let vectors: Vec<[f64; 3]> = order.iter().map(|index| vectors[*index]).collect();
    let mut suffix = vec![[0.0; 3]; vectors.len() + 1];
    for i in (0..vectors.len()).rev() {
        for axis in 0..3 {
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
    if !search.visit(fixed, &mut path) {
        return None;
    }
    let found = search.found?;
    let mut signs = vec![None; found.len()];
    for (index, sign) in order.into_iter().zip(found) {
        signs[index] = sign;
    }
    Some(signs)
}

struct Search<'a> {
    vectors: &'a [[f64; 3]],
    suffix: &'a [[f64; 3]],
    error: f64,
    pass: &'a PassAllowance,
    nodes: usize,
    found: Option<Vec<Option<bool>>>,
}

impl Search<'_> {
    fn visit(&mut self, sum: [f64; 3], path: &mut Vec<bool>) -> bool {
        if self.nodes == MAX_CLOSURE_NODES || !self.pass.charge_committed(1) {
            return false;
        }
        self.nodes += 1;
        if sum.iter().any(|v| !v.is_finite()) {
            return false;
        }
        let i = path.len();
        if (0..3).any(|axis| sum[axis].abs() > self.suffix[i][axis] + self.error) {
            return true;
        }
        if i == self.vectors.len() {
            let norm = sum[0].hypot(sum[1]).hypot(sum[2]);
            if norm <= self.error {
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

#[cfg(test)]
mod tests {
    use super::{shared_signs, PassAllowance};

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
