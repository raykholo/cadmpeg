// SPDX-License-Identifier: Apache-2.0
//! Final-state membership of feature-local transmissions.

use std::collections::BTreeSet;

use cadmpeg_ir::attributes::{AttributeTarget, AttributeValue};
use cadmpeg_ir::ids::BodyId;

use crate::brep::site::Brep;

#[derive(Default, Clone)]
pub(super) struct Identity {
    atoms: BTreeSet<Vec<u32>>,
    guids: BTreeSet<String>,
    faces: BTreeSet<Vec<u32>>,
    owner: Option<String>,
}

impl Identity {
    pub(super) fn of(brep: &Brep, body: &BodyId) -> Self {
        let mut identity = Self::default();
        identity.atoms.extend(
            brep.native_body_identities
                .iter()
                .filter(|id| &id.target == body)
                .map(|id| id.values.clone()),
        );
        let regions = brep
            .regions
            .iter()
            .filter(|region| &region.body == body)
            .map(|region| &region.id)
            .collect::<BTreeSet<_>>();
        let shells = brep
            .shells
            .iter()
            .filter(|shell| regions.contains(&shell.region))
            .map(|shell| &shell.id)
            .collect::<BTreeSet<_>>();
        let faces = brep
            .faces
            .iter()
            .filter(|face| shells.contains(&face.shell))
            .map(|face| &face.id)
            .collect::<BTreeSet<_>>();
        identity.faces.extend(
            brep.native_face_identities
                .iter()
                .filter(|id| faces.contains(&id.target))
                .map(|id| id.values.clone()),
        );
        for attribute in &brep.attributes {
            let integers = || {
                attribute
                    .values
                    .iter()
                    .map(|value| match value {
                        Some(AttributeValue::Integer(value)) => u32::try_from(*value).ok(),
                        _ => None,
                    })
                    .collect::<Option<Vec<_>>>()
                    .filter(|values| !values.is_empty())
            };
            if attribute.name == "FACE_ID_2001.field2"
                && matches!(&attribute.target.entity, AttributeTarget::Face(face) if faces.contains(face))
            {
                identity.faces.extend(integers());
            }
            if attribute.target.entity != AttributeTarget::Body(body.clone()) {
                continue;
            }
            if attribute.name == "ATOM_ID_2001.field1" {
                identity.atoms.extend(integers());
            }
            if attribute.name.starts_with("SWIMPLICITBODYNAME_ID_U.") {
                for value in attribute.values.iter().flatten() {
                    if let AttributeValue::String(value) = value {
                        identity.owner = Some(value.clone());
                    }
                }
            }
            if attribute.name.starts_with("SW_INTERNAL_BODY_NAME.") {
                identity
                    .guids
                    .extend(
                        attribute
                            .values
                            .iter()
                            .flatten()
                            .filter_map(|value| match value {
                                AttributeValue::String(value) => stored_guid(value),
                                _ => None,
                            }),
                    );
            }
        }
        identity
    }

    pub(super) fn has_signals(&self) -> bool {
        !self.atoms.is_empty() || !self.guids.is_empty() || !self.faces.is_empty()
    }

    fn same(&self, other: &Self) -> bool {
        !self.atoms.is_disjoint(&other.atoms) || !self.guids.is_disjoint(&other.guids)
    }

    pub(super) fn selected_by(&self, ids: &[u32]) -> bool {
        self.atoms
            .iter()
            .any(|atom| matches!(atom.as_slice(), [id] if ids.contains(id)))
    }
}

fn stored_guid(value: &str) -> Option<String> {
    let value = value.trim_matches(|character| matches!(character, '{' | '}'));
    (value.len() == 36
        && value.bytes().enumerate().all(|(index, byte)| {
            if [8, 13, 18, 23].contains(&index) {
                byte == b'-'
            } else {
                byte.is_ascii_hexdigit()
            }
        }))
    .then(|| value.to_ascii_uppercase())
}

pub(super) fn consumed(
    identity: &Identity,
    histories: &[crate::records::FeatureHistory],
    lanes: &[crate::records::FeatureInputLane],
    configuration: usize,
) -> bool {
    let active_names = histories
        .iter()
        .flat_map(|history| &history.configurations)
        .filter(|config| {
            config
                .partition_index()
                .and_then(|index| usize::try_from(index).ok())
                == Some(configuration)
        })
        .map(|config| config.name.as_str())
        .collect::<BTreeSet<_>>();
    let owner = identity.owner.as_ref().and_then(|name| {
        let mut matches = histories
            .iter()
            .flat_map(|history| &history.features)
            .filter(|record| &record.name == name);
        let first = matches.next()?;
        matches.next().is_none().then_some(first)
    });
    let later = |record: &crate::records::Feature| {
        !record.suppressed && owner.is_none_or(|owner| record.ordinal > owner.ordinal)
    };
    for lane in lanes.iter().filter(|lane| {
        lane.configuration
            .as_deref()
            .is_none_or(|name| active_names.contains(name))
    }) {
        for selection in &lane.body_selections {
            let record = histories
                .iter()
                .flat_map(|history| &history.features)
                .find(|record| record.id == selection.feature_ref);
            let selected = identity.selected_by(&selection.local_body_ids);
            let consumed = match selection.mode {
                Some(crate::records::BodyRetention::KeepSelected) => !selected,
                _ => selected,
            };
            if record.is_some_and(later) && consumed {
                return true;
            }
        }
    }
    if let Some(owner) = owner {
        let features = crate::resolved_features::feature_sources::FeatureIndex::new(
            histories.iter().flat_map(|history| &history.features),
        );
        for record in histories
            .iter()
            .flat_map(|history| &history.features)
            .filter(|record| later(record))
        {
            for key in ["Target", "Tools"] {
                if record
                    .properties
                    .get(key)
                    .and_then(|path| {
                        crate::resolved_features::terminations::combine_path(
                            path, record, &features, lanes,
                        )
                    })
                    .is_some_and(|path| path.producer == owner.id)
                {
                    return true;
                }
            }
        }
    }
    false
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Membership {
    Final,
    Superseded,
    Unresolved,
}

pub(super) fn membership(partition: &[Identity], local: &[Identity]) -> Vec<Membership> {
    let mut result = local
        .iter()
        .map(|identity| {
            if partition.is_empty() || identity.has_signals() {
                Membership::Final
            } else {
                Membership::Unresolved
            }
        })
        .collect::<Vec<_>>();
    let mut decided = true;
    for current in partition {
        let stored = local
            .iter()
            .enumerate()
            .filter(|(_, body)| current.same(body))
            .map(|(index, _)| index)
            .collect::<BTreeSet<_>>();
        let faces = local
            .iter()
            .enumerate()
            .filter(|(_, body)| !current.faces.is_disjoint(&body.faces))
            .map(|(index, _)| index)
            .collect::<BTreeSet<_>>();
        let agreed = stored.len() <= 1
            && faces.len() <= 1
            && (stored.is_empty() || faces.is_empty() || stored == faces);
        let matches = stored.union(&faces).copied().collect::<Vec<_>>();
        if agreed && matches.len() == 1 {
            result[matches[0]] = Membership::Superseded;
        } else {
            decided = false;
            for index in matches {
                result[index] = Membership::Unresolved;
            }
        }
    }
    for a in 0..local.len() {
        for b in a + 1..local.len() {
            if local[a].same(&local[b]) {
                result[a] = Membership::Unresolved;
                result[b] = Membership::Unresolved;
            }
        }
    }
    if !decided {
        for state in &mut result {
            if *state == Membership::Final {
                *state = Membership::Unresolved;
            }
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    fn body(atom: u32, faces: &[u32]) -> Identity {
        Identity {
            atoms: BTreeSet::from([vec![atom]]),
            faces: faces.iter().map(|id| vec![*id]).collect(),
            ..Identity::default()
        }
    }

    #[test]
    fn superseded_by_identity() {
        assert_eq!(
            membership(&[body(1, &[])], &[body(1, &[]), body(2, &[])]),
            [Membership::Superseded, Membership::Final]
        );
    }

    #[test]
    fn superseded_by_unique_face_ids() {
        assert_eq!(
            membership(&[body(3, &[10, 11])], &[body(1, &[10]), body(2, &[20])]),
            [Membership::Superseded, Membership::Final]
        );
    }

    #[test]
    fn overlapping_candidates_and_disagreeing_signals_stay_unresolved() {
        for partition in [body(3, &[10]), body(1, &[20])] {
            let local = if partition.atoms.contains(&vec![3]) {
                [body(1, &[10]), body(2, &[10])]
            } else {
                [body(1, &[10]), body(2, &[20])]
            };
            assert_eq!(
                membership(&[partition], &local),
                [Membership::Unresolved; 2]
            );
        }
    }

    #[test]
    fn complete_partition_adds_nothing() {
        let bodies = [body(1, &[10]), body(2, &[20])];
        assert_eq!(membership(&bodies, &bodies), [Membership::Superseded; 2]);
    }

    #[test]
    fn duplicate_local_identity_is_unresolved() {
        assert_eq!(
            membership(&[], &[body(1, &[10]), body(1, &[20])]),
            [Membership::Unresolved; 2]
        );
    }

    #[test]
    fn consumed_body_selection_uses_the_whole_atom() {
        assert!(body(1, &[]).selected_by(&[1]));
        assert!(!body(2, &[]).selected_by(&[1]));
        let compound = Identity {
            atoms: BTreeSet::from([vec![1, 2]]),
            ..Identity::default()
        };
        assert!(!compound.selected_by(&[1, 2]));
    }

    #[test]
    fn later_body_selection_consumes_only_its_active_body() {
        use crate::records::{Feature, FeatureInputBodySelection, FeatureInputLane};
        use std::collections::BTreeMap;
        let feature = Feature {
            id: "consumer".into(),
            parent: "history".into(),
            xml_tag: "Feature".into(),
            tree_parent: None,
            source_id: None,
            ordinal: 1,
            name: "Delete".into(),
            kind: "DeleteBody".into(),
            input_class: None,
            suppressed: false,
            parameters: BTreeMap::new(),
            dimension_properties: BTreeMap::new(),
            properties: BTreeMap::new(),
            text: None,
            content: Vec::new(),
        };
        let histories = [crate::test_support::datums::history(vec![feature])];
        let mut lane = FeatureInputLane {
            id: "lane".into(),
            configuration: None,
            native_payload: Vec::new().into(),
            classes: Vec::new(),
            names: Vec::new(),
            scalars: Vec::new(),
            relation_bindings: Vec::new(),
            relation_instances: Vec::new(),
            body_selections: vec![FeatureInputBodySelection {
                id: "selection".into(),
                parent: "lane".into(),
                ordinal: 0,
                offset: 0,
                object_name_ref: "name".into(),
                feature_ref: "consumer".into(),
                local_body_ids: vec![1],
                body_state_ids: Vec::new(),
                mode: Some(crate::records::BodyRetention::DeleteSelected),
            }],
            edge_selections: Vec::new(),
            surface_selections: Vec::new(),
            generated_surface_identities: Vec::new(),
            references: Vec::new(),
            sketch_entities: Vec::new(),
        };
        assert!(consumed(
            &body(1, &[]),
            &histories,
            std::slice::from_ref(&lane),
            0
        ));
        assert!(!consumed(
            &body(2, &[]),
            &histories,
            std::slice::from_ref(&lane),
            0
        ));
        lane.configuration = Some("Other".into());
        assert!(!consumed(&body(1, &[]), &histories, &[lane], 0));
    }
}
