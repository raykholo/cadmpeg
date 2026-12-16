// SPDX-License-Identifier: Apache-2.0

use cadmpeg_container::compound::{CompoundEntry, CompoundSnapshot};
use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy, View};

use crate::test_support::*;

fn streams(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let arena = DecodeArena::new();
    let policy = DecodePolicy::default();
    let (ctx, root) = DecodeContext::from_root_bytes(bytes, &arena, &policy).unwrap();
    let snapshot = CompoundSnapshot::new(&ctx, root).unwrap();
    snapshot
        .entries()
        .iter()
        .filter_map(|entry| match entry {
            CompoundEntry::Stream(entry) => Some((
                entry.path().to_owned(),
                snapshot.open(&ctx, entry).unwrap().window().to_vec(),
            )),
            CompoundEntry::Storage(_) => None,
        })
        .collect()
}

fn check(streams: &[(String, Vec<u8>)], label: &str) {
    let borrowed: Vec<_> = streams
        .iter()
        .map(|(path, bytes)| (path.as_str(), bytes.clone()))
        .collect();
    let bytes = document(&borrowed);
    let arena = DecodeArena::new();
    let mut policy = DecodePolicy::default();
    policy.limits.max_retained_bytes = 8 * 1024 * 1024;
    policy.limits.max_entities = 4096;
    let (ctx, root) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
    let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        crate::decode::decode(&ctx, root)
    }));
    let decoded = result.unwrap_or_else(|_| panic!("panic: {label}"));
    if let Ok(decoded) = decoded {
        assert!(!decoded.body.losses.is_empty(), "no loss: {label}");
    }
    assert!(
        policy.limits.max_retained_bytes - ctx.retained_bytes_available() < 1024 * 1024,
        "retained allocation: {label}"
    );
    if ctx.resource_refusal().is_none() {
        ctx.finish_session().unwrap();
    }
}

fn damage(bytes: Vec<u8>, object_words: &[usize]) {
    let original = streams(&bytes);
    for (index, (path, data)) in original.iter().enumerate() {
        let mut words = Vec::new();
        if data.starts_with(b"PS") {
            words.push((2, 4));
            let description = usize::try_from(View::u32_be_at(data, 2).unwrap()).unwrap();
            words.push((6 + description, 4));
        } else if path.ends_with("PSMtypetable") {
            let mut section = 0;
            for named in [true, false] {
                words.extend([(section + 10, 2), (section + 14, 2)]);
                let count = usize::from(View::u16_le_at(data, section + 10).unwrap());
                let mut at = section + 20;
                for _ in 0..count {
                    if named {
                        words.extend([(at + 16, 4), (at + 22, 2), (at + 28, 2)]);
                        let n = usize::from(View::u16_le_at(data, at + 28).unwrap());
                        let second = at + 30 + n;
                        words.push((second, 2));
                        at = second + 2 + usize::from(View::u16_le_at(data, second).unwrap());
                    } else {
                        words.push((at + 18, 2));
                        at += 26;
                    }
                }
                section = at;
            }
        } else if path.contains("SpaceMap") || path.contains("spacemap") {
            words.extend([(4, 2), (6, 2), (8, 2), (10, 2)]);
            for at in (12..data.len()).step_by(18) {
                words.extend([(at, 2), (at + 2, 4), (at + 6, 4), (at + 10, 2)]);
            }
        } else if data.starts_with(&0x6c90_f544_u32.to_le_bytes()) {
            words.push((4, 4));
            // Object starts are supplied by the companion space map.
            for (_, map) in &original {
                if !map.starts_with(b"sseg") {
                    continue;
                }
                for at in (12..map.len()).step_by(18) {
                    if let Some(offset) =
                        View::u32_le_at(map, at + 2).and_then(|n| usize::try_from(n).ok())
                    {
                        words.extend([(offset + 2, 2), (offset + 4, 4)]);
                        words.extend(object_words.iter().map(|word| (offset + word, 4)));
                    }
                }
            }
        }
        words.retain(|(at, width)| at + width <= data.len());
        words.sort_unstable();
        words.dedup();
        let mut cuts = vec![0, 1, data.len() / 2, data.len().saturating_sub(1)];
        for (at, width) in &words {
            cuts.extend([*at, at + width - 1, at + width]);
        }
        cuts.sort_unstable();
        cuts.dedup();
        for cut in cuts.into_iter().filter(|cut| *cut < data.len()) {
            let mut changed = original.clone();
            changed[index].1.truncate(cut);
            check(&changed, &format!("{path} cut {cut}"));
        }
        for (at, width) in words {
            for value in [
                0_u32,
                1,
                if width == 2 {
                    u32::from(u16::MAX)
                } else {
                    u32::MAX
                },
            ] {
                let mut changed = original.clone();
                changed[index].1[at..at + width].copy_from_slice(
                    &if data.starts_with(b"PS") {
                        value.to_be_bytes()
                    } else {
                        value.to_le_bytes()
                    }[..width],
                );
                check(&changed, &format!("{path} word {at}/{width}={value}"));
            }
        }
    }
}

fn frame() -> ProfileFrame {
    ProfileFrame {
        origin: [0.0; 3],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    }
}

#[test]
fn damaged_partition_records() {
    damage(with_partitions(&[sphere_partition()]), &[]);
}

#[test]
fn damaged_psm_cluster_records() {
    damage(
        feature_document(&[Feature::Part("JMExtrudedProtrusionFunction")]),
        &[],
    );
}

#[test]
fn damaged_psm_type_table_records() {
    damage(
        feature_document(&[Feature::Part("JMExtrudedProtrusionFunction")]),
        &[],
    );
}

#[test]
fn damaged_navigator_records() {
    let count = navigator_body([1, 2, 3], &[10]).len() + 8 - 4 - 4 * 8 - 4;
    let mut words = vec![8, 28, 32, 36, 40, 44];
    words.extend((count - 8..count + 4 + 4 * 8).step_by(4));
    damage(
        feature_document(&[Feature::Part("JMExtrudedProtrusionFunction")]),
        &words,
    );
}

#[test]
fn damaged_sketch_profile_records() {
    damage(
        sketch_document(
            "JMExtrudedProtrusionFunction",
            72,
            101,
            vec![profile_group(100, &frame(), 1, 200, &[])],
        ),
        &[8, 12, 127, 300],
    );
}

#[test]
fn damaged_extent_records() {
    damage(
        extent_document(
            "JMExtrudedProtrusionFunction",
            &frame(),
            &[],
            Slots {
                kind: Slot::Double(0.0),
                side: Slot::Double(0.0),
                third: Slot::Double(0.01),
                angle: Slot::Empty,
            },
        ),
        &[132, 144, 148, 198],
    );
}

#[test]
fn damaged_pattern_records() {
    damage(
        pattern_document(&PatternSpec {
            frame: &frame(),
            seed: 10,
            kind: 0,
            counts: [2, 2],
            steps: [0.01, 0.01],
            geometry: &[],
            guid: true,
        }),
        &[58, 70, 74, 106, 337],
    );
}

#[test]
fn damaged_hole_records() {
    damage(
        dressup_document(
            "JMHoleFunction",
            None,
            &[(
                100,
                Dress::Props(HoleProps {
                    kind: 0,
                    diameter: 0.01,
                    head_diameter: 0.02,
                    head_depth: 0.005,
                    sink_degrees: 90.0,
                    depth: 0.03,
                }),
            )],
        ),
        &[8, 132],
    );
}

#[test]
fn damaged_loft_records() {
    damage(
        feature_document(&[Feature::Part("JMLoftedProtrusionFunction")]),
        &[8, 132],
    );
}

#[test]
fn damaged_sweep_records() {
    damage(
        feature_document(&[Feature::Part("JMMultiSweepProtrusionFunction")]),
        &[8, 132],
    );
}

#[test]
fn damaged_assembly_records() {
    damage(
        assembly_document(&[10], &[OccurrenceSpec::at_identity(10, 20)], &[]),
        &[16, 113],
    );
}

#[test]
fn damaged_drawing_records() {
    let (cluster, map) = cluster_and_map(&[drawing_sheet(1, 0, 0, "Sheet"), drawing_group(&[1])]);
    damage(
        document(&[
            ("JDraftViewerInfo/JDraftDocumentInfo", Vec::new()),
            ("PSMcluster0", cluster),
            ("PSMspacemap/0x00000000", map),
            (
                "PSMtypetable",
                type_table(
                    &["JSheets Object", "JSheet Object", "CLSID_JSheetGroup"],
                    &[],
                ),
            ),
        ]),
        &[8, 89],
    );
}
