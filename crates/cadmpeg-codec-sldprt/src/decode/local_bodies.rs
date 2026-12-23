// SPDX-License-Identifier: Apache-2.0
//! Stored identities that relate imported bodies to the bodies of a partition (spec §3.3).

use std::collections::{BTreeMap, BTreeSet};

use crate::brep::site::Brep;

/// The whole `ATOM_ID_2001` and `FACE_ID_2001` lists of one body.
#[derive(Default)]
pub(super) struct StoredIdentity {
    atoms: BTreeSet<Vec<u32>>,
    faces: BTreeSet<Vec<u32>>,
}

impl StoredIdentity {
    /// The identity of an imported body stream, which holds one body.
    pub(super) fn of_stream(brep: &Brep) -> Self {
        Self {
            atoms: brep
                .native_body_identities
                .iter()
                .map(|identity| identity.values.clone())
                .collect(),
            faces: brep
                .native_face_identities
                .iter()
                .map(|identity| identity.values.clone())
                .collect(),
        }
    }

    /// The identity of each body of a partition.
    pub(super) fn of_bodies(brep: &Brep) -> Vec<Self> {
        let bodies = brep
            .bodies
            .iter()
            .enumerate()
            .map(|(index, body)| (&body.id, index))
            .collect::<BTreeMap<_, _>>();
        let regions = brep
            .regions
            .iter()
            .filter_map(|region| Some((&region.id, *bodies.get(&region.body)?)))
            .collect::<BTreeMap<_, _>>();
        let shells = brep
            .shells
            .iter()
            .filter_map(|shell| Some((&shell.id, *regions.get(&shell.region)?)))
            .collect::<BTreeMap<_, _>>();
        let faces = brep
            .faces
            .iter()
            .filter_map(|face| Some((&face.id, *shells.get(&face.shell)?)))
            .collect::<BTreeMap<_, _>>();
        let mut result = brep
            .bodies
            .iter()
            .map(|_| Self::default())
            .collect::<Vec<_>>();
        for identity in &brep.native_body_identities {
            if let Some(&body) = bodies.get(&identity.target) {
                result[body].atoms.insert(identity.values.clone());
            }
        }
        for identity in &brep.native_face_identities {
            if let Some(&body) = faces.get(&identity.target) {
                result[body].faces.insert(identity.values.clone());
            }
        }
        result
    }

    pub(super) fn shares_body(&self, other: &Self) -> bool {
        !self.atoms.is_disjoint(&other.atoms)
    }

    pub(super) fn shares_face(&self, other: &Self) -> bool {
        !self.faces.is_disjoint(&other.faces)
    }
}

/// What the stored identities state about one imported body.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Evidence {
    /// No partition body identifies the imported body.
    Silent,
    /// A partition body is the result of the imported body.
    Replaced,
    /// The body and face identities of a partition body name different imported bodies.
    Conflicting,
}

/// Relate each imported body of one configuration to the bodies of its partition. `None` is an
/// imported body whose stream does not decode.
///
/// Face identities are evidence only where every imported body is read and exactly one of them
/// shares a face identity with the partition body.
pub(super) fn evidence(
    partition: &[StoredIdentity],
    imported: &[Option<StoredIdentity>],
) -> Vec<Evidence> {
    let mut result = vec![Evidence::Silent; imported.len()];
    let all_read = imported.iter().all(Option::is_some);
    let sharing = |shares: &dyn Fn(&StoredIdentity) -> bool| {
        imported
            .iter()
            .enumerate()
            .filter(|(_, body)| body.as_ref().is_some_and(shares))
            .map(|(index, _)| index)
            .collect::<BTreeSet<_>>()
    };
    for current in partition {
        let by_body = sharing(&|body| current.shares_body(body));
        let by_face = sharing(&|body| current.shares_face(body));
        let by_face = if all_read && by_face.len() == 1 {
            by_face
        } else {
            BTreeSet::new()
        };
        let stated = if by_body.is_empty() || by_face.is_subset(&by_body) {
            Evidence::Replaced
        } else {
            Evidence::Conflicting
        };
        for &index in by_body.union(&by_face) {
            if result[index] != Evidence::Conflicting {
                result[index] = stated;
            }
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    fn body(atom: u32, faces: &[u32]) -> StoredIdentity {
        StoredIdentity {
            atoms: BTreeSet::from([vec![atom]]),
            faces: faces.iter().map(|id| vec![*id]).collect(),
        }
    }

    #[test]
    fn a_shared_body_identity_replaces_the_imported_body() {
        assert_eq!(
            evidence(&[body(1, &[])], &[Some(body(1, &[])), Some(body(2, &[]))]),
            [Evidence::Replaced, Evidence::Silent]
        );
    }

    #[test]
    fn a_face_identity_of_one_imported_body_replaces_it() {
        assert_eq!(
            evidence(
                &[body(3, &[10, 11])],
                &[Some(body(1, &[10])), Some(body(2, &[20]))]
            ),
            [Evidence::Replaced, Evidence::Silent]
        );
    }

    #[test]
    fn face_identities_of_two_imported_bodies_state_nothing() {
        assert_eq!(
            evidence(
                &[body(3, &[10])],
                &[Some(body(1, &[10])), Some(body(2, &[10]))]
            ),
            [Evidence::Silent; 2]
        );
    }

    #[test]
    fn an_unread_imported_body_leaves_face_identities_without_evidence() {
        assert_eq!(
            evidence(&[body(3, &[10])], &[Some(body(1, &[10])), None]),
            [Evidence::Silent; 2]
        );
    }

    #[test]
    fn body_and_face_identities_that_name_different_bodies_conflict() {
        assert_eq!(
            evidence(
                &[body(1, &[20])],
                &[Some(body(1, &[10])), Some(body(2, &[20]))]
            ),
            [Evidence::Conflicting; 2]
        );
    }
}
