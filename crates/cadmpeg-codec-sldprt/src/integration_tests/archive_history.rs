// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;
use std::io::Cursor;
use std::path::{Path, PathBuf};

use cadmpeg_ir::codec::write::{EncodeInput, Encoder};
use cadmpeg_ir::codec::{Codec, DecodeOptions, DecodeResult};
use cadmpeg_ir::design::feature::{FeatureOperation, StoredOrigin};

use crate::loss::SldprtLossCode;
use crate::records::FeatureHistory;
use crate::test_support::container::{make_block, outer_header, scan};

const RESOLVED: &str = "Contents/Config-0-ResolvedFeatures";

/// A written part whose only step is the imported body `Imported1`.
fn imported_part() -> Vec<u8> {
    let ir = cadmpeg_ir::examples::unit_cube().expect("unit cube fixture is admitted");
    let plan = crate::SldprtCodec
        .plan(EncodeInput::new(&ir, None))
        .expect("the cube plans");
    let mut bytes = Vec::new();
    plan.write_to(&mut bytes).expect("the cube writes");
    bytes
}

/// `part` without its `KeyWords` section and with `edit` applied to its feature-input stream.
fn without_keywords(part: &[u8], edit: impl Fn(&[u8]) -> Vec<u8>) -> Vec<u8> {
    let mut bytes = outer_header();
    for section in scan(part).sections() {
        match section.name() {
            Some("swXmlContents/KeyWords") | None => {}
            Some(RESOLVED) => bytes.extend(make_block(0x44, RESOLVED, &edit(section.payload()))),
            Some(name) => bytes.extend(make_block(0x44, name, section.payload())),
        }
    }
    bytes
}

/// The history that the feature-input streams of `part` give, and whether it is stated as
/// incomplete.
fn archive_history(part: &[u8]) -> (Vec<FeatureHistory>, bool) {
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let mut histories = Vec::new();
    let mut losses =
        vec![SldprtLossCode::HistoryKeywordsPayloadAbsent.note("Keywords payload absent")];
    crate::resolved_features::assembly::lanes(
        &ctx,
        &scan(part),
        &mut cadmpeg_ir::annotations::Annotations::default(),
        &mut losses,
        &mut histories,
    )
    .expect("the lanes read");
    let incomplete = losses
        .iter()
        .any(|loss| loss.code == SldprtLossCode::HistoryKeywordsPayloadAbsent.kind());
    (histories, incomplete)
}

fn names(histories: &[FeatureHistory]) -> Vec<&str> {
    histories
        .iter()
        .flat_map(|history| &history.features)
        .map(|feature| feature.name.as_str())
        .collect()
}

/// The offset of the first UTF-16 `text` in `stream`.
fn text_at(stream: &[u8], text: &str) -> usize {
    let text = text
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    stream
        .windows(text.len())
        .position(|window| window == text)
        .expect("the stream holds the text")
}

#[test]
fn an_imported_body_history_without_keywords_equals_the_keywords_history() {
    let part = imported_part();
    let decode = |bytes: Vec<u8>| -> DecodeResult {
        crate::SldprtCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("the part decodes")
    };
    let archive = decode(without_keywords(&part, <[u8]>::to_vec));
    let keywords = decode(part);
    let steps = |decoded: &DecodeResult| {
        decoded
            .ir()
            .design
            .features
            .iter()
            .map(|feature| {
                let datum = match &feature.definition.operation {
                    FeatureOperation::Datum(datum) => Some(datum.element.clone()),
                    _ => None,
                };
                (
                    feature.name.clone(),
                    std::mem::discriminant(&feature.definition.operation),
                    datum,
                )
            })
            .collect::<Vec<_>>()
    };
    let mut expected = steps(&keywords);
    let mut found = steps(&archive);
    expected.sort_by(|left, right| left.0.cmp(&right.0));
    found.sort_by(|left, right| left.0.cmp(&right.0));
    assert_eq!(found, expected);
    assert_eq!(found.len(), 5);
    let imported = archive
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.name.as_deref() == Some("Imported1"))
        .expect("the imported body decodes");
    assert!(matches!(
        imported.definition.operation,
        FeatureOperation::Stored {
            origin: StoredOrigin::Imported {},
            ..
        }
    ));
    assert!(archive
        .report()
        .losses
        .iter()
        .all(|loss| loss.code != SldprtLossCode::HistoryKeywordsPayloadAbsent.kind()));
}

#[test]
fn a_complete_archive_list_ends_with_its_imported_body() {
    let (histories, incomplete) =
        archive_history(&without_keywords(&imported_part(), <[u8]>::to_vec));
    assert_eq!(
        names(&histories),
        [
            "Front Plane",
            "Top Plane",
            "Right Plane",
            "Origin",
            "Imported1"
        ]
    );
    assert!(!incomplete);
}

#[test]
fn a_truncated_archive_list_is_not_stated_as_complete() {
    let part = without_keywords(&imported_part(), |stream| {
        stream[..text_at(stream, "Imported1")].to_vec()
    });
    let (histories, incomplete) = archive_history(&part);
    assert_eq!(
        names(&histories),
        ["Front Plane", "Top Plane", "Right Plane", "Origin"]
    );
    assert!(incomplete);
}

#[test]
fn an_archive_list_with_an_unknown_class_is_not_stated_as_complete() {
    const CLASS: &[u8] = b"moBaseBody_c";
    let part = without_keywords(&imported_part(), |stream| {
        let at = stream
            .windows(CLASS.len())
            .position(|window| window == CLASS)
            .expect("the class is declared");
        let mut stream = stream.to_vec();
        stream[at..at + CLASS.len()].copy_from_slice(b"moOtherBod_c");
        stream
    });
    let (histories, incomplete) = archive_history(&part);
    assert_eq!(
        names(&histories),
        ["Front Plane", "Top Plane", "Right Plane", "Origin"]
    );
    assert!(incomplete);
}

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
            &mut cadmpeg_ir::annotations::Annotations::default(),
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
