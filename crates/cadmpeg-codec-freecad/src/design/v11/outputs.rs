// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::{NameEntry, NameKind, NameTable, TopoName};
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::ids::BodyId;

pub(super) fn name(names: &mut NameTable, feature: &FeatureId, outputs: &[BodyId]) {
    let [body] = outputs else {
        return;
    };
    let mut entries = names.entries().clone();
    let entry = entries
        .entry(EntityRef::Body(body.clone()))
        .or_insert(NameEntry {
            name: None,
            native: None,
        });
    if entry.name.is_none() {
        entry.name = Some(TopoName::Generated {
            kind: NameKind::Body,
            feature: feature.clone(),
            role: None,
            generator: None,
            index: None,
        });
    }
    *names = entries.into();
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn single_output_names_its_feature_without_a_discriminator() {
        let feature = FeatureId::mint("fcstd:test:feature#sketch").unwrap();
        let body = BodyId::mint("fcstd:test:body#shape").unwrap();
        let mut names = NameTable::default();
        name(&mut names, &feature, &[body.clone()]);
        assert_eq!(
            names.entries()[&EntityRef::Body(body)].name,
            Some(TopoName::Generated {
                kind: NameKind::Body,
                feature,
                role: None,
                generator: None,
                index: None,
            })
        );
    }

    #[test]
    fn an_existing_producer_is_retained() {
        let first = FeatureId::mint("fcstd:test:feature#first").unwrap();
        let second = FeatureId::mint("fcstd:test:feature#second").unwrap();
        let body = BodyId::mint("fcstd:test:body#shape").unwrap();
        let mut names = NameTable::default();
        name(&mut names, &first, &[body.clone()]);
        let expected = names.clone();
        name(&mut names, &second, &[body]);
        assert_eq!(names, expected);
    }

    #[test]
    fn ambiguous_outputs_remain_unstated() {
        let mut names = NameTable::default();
        name(
            &mut names,
            &FeatureId::mint("fcstd:test:feature#sketch").unwrap(),
            &[
                BodyId::mint("fcstd:test:body#a").unwrap(),
                BodyId::mint("fcstd:test:body#b").unwrap(),
            ],
        );
        assert!(names.entries().is_empty());
    }
}
