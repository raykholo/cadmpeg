// SPDX-License-Identifier: Apache-2.0
//! The source bodies that a paste of body copies names by their Design body
//! entity suffixes (§3.1).

use std::collections::{BTreeMap, HashMap};

use cadmpeg_ir::ids::BodyId;

use crate::design_v11::records::Records;
use crate::ids::native_stream;

/// The body that each stored source suffix of each paste binds.
#[derive(Default)]
pub(super) struct PastedSources<'a> {
    /// Keyed by the stream and the record of the paste and the source suffix.
    bodies: HashMap<(&'a str, u32, u64), &'a BodyId>,
}

impl<'a> PastedSources<'a> {
    /// `head_consumed` names the body of each history-only pair that a later
    /// item consumes, by the blob and the native key of the pair.
    pub(super) fn new(
        records: &'a Records,
        head_consumed: &'a BTreeMap<(String, u64), BodyId>,
    ) -> Self {
        let pastes = records
            .design_parameter_scopes
            .iter()
            .filter_map(|scope| {
                let stored = scope.base_feature_construction()?;
                (stored.copy_source_suffixes().len() != 0).then_some((
                    native_stream(&scope.id)?,
                    scope.record_index,
                    stored,
                ))
            })
            .collect::<Vec<_>>();
        if pastes.is_empty() {
            return Self::default();
        }
        let mut bindings = HashMap::<_, Option<&BodyId>>::new();
        for binding in &records.design_body_bindings {
            let Some(stream) = native_stream(binding.id()) else {
                continue;
            };
            let body = binding.body.as_ref().or_else(|| {
                binding
                    .history_only
                    .then(|| {
                        head_consumed.get(&(binding.blob_name().to_owned(), binding.asm_body_key))
                    })
                    .flatten()
            });
            bindings
                .entry((stream, binding.entity_suffix))
                .and_modify(|held| *held = held.filter(|held| body == Some(*held)))
                .or_insert(body);
        }
        let mut bodies = HashMap::new();
        for (stream, record, stored) in pastes {
            let mut named = BTreeMap::<&BodyId, Vec<u64>>::new();
            for suffix in stored.copy_source_suffixes() {
                if let Some(Some(body)) = bindings.get(&(stream, suffix)) {
                    named.entry(body).or_default().push(suffix);
                }
            }
            for (body, suffixes) in named {
                if let [suffix] = suffixes.as_slice() {
                    bodies.insert((stream, record, *suffix), body);
                }
            }
        }
        Self { bodies }
    }

    /// The body that the source `suffix` of the paste at `scope_record_index`
    /// binds. A body that two sources of one paste bind is none.
    pub(super) fn body(
        &self,
        stream: &str,
        scope_record_index: u32,
        suffix: i64,
    ) -> Option<&'a BodyId> {
        let suffix = u64::try_from(suffix).ok()?;
        self.bodies
            .get(&(stream, scope_record_index, suffix))
            .copied()
    }
}
