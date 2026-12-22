// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;
use std::path::{Path, PathBuf};

fn corpus_parts(path: &Path, files: &mut Vec<PathBuf>) {
    for entry in std::fs::read_dir(path).expect("corpus directory") {
        let path = entry.unwrap().path();
        if path.is_dir() {
            corpus_parts(&path, files);
        } else if path
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case("sldprt"))
        {
            files.push(path);
        }
    }
}

#[test]
fn corpus_archive_headers_compare_with_keywords() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../corpus/sldprt");
    let mut files = Vec::new();
    corpus_parts(&root, &mut files);
    files.sort();
    let mut compared = 0;
    let mut scan_counts = BTreeMap::new();
    let mut unread_identifiers = 0_usize;
    let mut class_pairs = BTreeMap::new();
    let mut archive_only = BTreeMap::new();
    let mut xml_only = BTreeMap::new();
    for path in files {
        let bytes = std::fs::read(&path).unwrap();
        let ctx = cadmpeg_core::decode::test_support::service_decode_context();
        let scan = crate::container::scan(&ctx, cadmpeg_core::decode::View::over_retained(&bytes))
            .unwrap();
        if !scan.sections().any(|section| {
            section
                .name()
                .is_some_and(|name| name.to_ascii_lowercase().ends_with("/keywords"))
        }) {
            continue;
        }
        let histories = crate::history::histories(
            &ctx,
            &scan,
            &mut Default::default(),
            &mut Vec::new(),
            &mut Vec::new(),
        )
        .unwrap();
        if histories.is_empty() {
            continue;
        }
        for section in scan.sections() {
            let Some(name) = section.name() else {
                continue;
            };
            let Some(base) = name.strip_suffix("-ResolvedFeatures") else {
                continue;
            };
            let Some(config) = scan.sections().find(|other| other.name() == Some(base)) else {
                continue;
            };
            let resolved = section.payload();
            let version = crate::carchive::walk_version(
                crate::container::part_version(&scan),
                config.payload(),
            );
            if let Some(count) = crate::archive::resolved_count(resolved) {
                let reached =
                    match crate::archive::class_index_scan(config.payload(), count, resolved, &ctx)
                        .unwrap()
                    {
                        Ok(_) => i64::from(count),
                        Err(reached) => reached,
                    };
                *scan_counts.entry((reached, count)).or_insert(0_usize) += 1;
            }
            let Some(Ok((map, _))) =
                crate::carchive::configuration_map(&ctx, config.payload(), resolved, version)
                    .unwrap()
            else {
                continue;
            };
            let Some(walk) =
                crate::carchive::walk_configuration(&ctx, &map.classes, resolved, version, &[])
                    .unwrap()
            else {
                continue;
            };
            let flags = walk
                .block_flags
                .iter()
                .filter_map(|(id, at)| {
                    cadmpeg_core::decode::View::u16_le_at(resolved, *at).map(|flag| (*id, flag))
                })
                .collect::<BTreeMap<_, _>>();
            let states = flags
                .iter()
                .map(|(&id, &flag)| {
                    (
                        id,
                        match flag {
                            0 => crate::resolved_features::suppression::Flag::Built,
                            1 => crate::resolved_features::suppression::Flag::Suppressed,
                            _ => crate::resolved_features::suppression::Flag::Unread,
                        },
                    )
                })
                .collect();
            let projected = crate::resolved_features::archive_history::project(
                "audit",
                &states,
                &walk.named_objects,
            )
            .unwrap();
            let archive = projected
                .as_ref()
                .map_or(&[][..], |history| history.features.as_slice());
            let xml = histories
                .iter()
                .flat_map(|history| &history.features)
                .collect::<Vec<_>>();
            let mut suppression_compared = 0;
            let mut suppression_disagreed = 0;
            let mut common_archive = Vec::new();
            for archived in archive {
                let Some(id) = archived
                    .source_id
                    .and_then(crate::records::FeatureSource::value)
                else {
                    unread_identifiers += 1;
                    *archive_only.entry(archived.kind.clone()).or_insert(0_usize) += 1;
                    continue;
                };
                let name = &archived.name;
                let class = &archived.kind;
                let matches = xml
                    .iter()
                    .filter(|feature| {
                        feature
                            .source_id
                            .and_then(crate::records::FeatureSource::value)
                            == Some(id)
                    })
                    .collect::<Vec<_>>();
                if let [feature] = matches.as_slice() {
                    assert_eq!(
                        &feature.name,
                        name,
                        "{}: header identity and XML name",
                        path.strip_prefix(&root).unwrap().display()
                    );
                    *class_pairs
                        .entry((class.clone(), feature.kind.clone()))
                        .or_insert(0_usize) += 1;
                    common_archive.push(id);
                    if let Some(flag @ (0 | 1)) = flags.get(&id) {
                        suppression_compared += 1;
                        suppression_disagreed += usize::from((*flag == 1) != feature.suppressed);
                    }
                } else {
                    *archive_only.entry(class.clone()).or_insert(0_usize) += 1;
                }
            }
            let common_xml = xml
                .iter()
                .filter_map(|feature| {
                    feature
                        .source_id
                        .and_then(crate::records::FeatureSource::value)
                })
                .filter(|id| common_archive.contains(id))
                .collect::<Vec<_>>();
            for feature in xml {
                if !archive
                    .iter()
                    .any(|other| other.source_id == feature.source_id)
                {
                    *xml_only.entry(feature.kind.clone()).or_insert(0_usize) += 1;
                }
            }
            println!(
                "{}: common={} storage_equals_xml={}",
                path.strip_prefix(&root).unwrap().display(),
                common_archive.len(),
                common_archive == common_xml
            );
            println!(
                "suppression_compared={suppression_compared} suppression_disagreed={suppression_disagreed}"
            );
            compared += 1;
        }
    }
    println!(
        "unread_identifiers={unread_identifiers}; class_scan_reached_stated={scan_counts:?}; class_pairs={class_pairs:?}; archive_only_classes={archive_only:?}; xml_only_kinds={xml_only:?}"
    );
    assert!(
        compared > 0,
        "corpus must exercise both history representations"
    );
}
