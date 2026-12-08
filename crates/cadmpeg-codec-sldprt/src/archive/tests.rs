// SPDX-License-Identifier: Apache-2.0

use crate::test_support::container::{make_block, outer_header, scan};

use super::*;

fn declaration(name: &str) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xff, 0x01, 0x00];
    bytes.extend_from_slice(&u16::try_from(name.len()).unwrap().to_le_bytes());
    bytes.extend_from_slice(name.as_bytes());
    bytes
}

fn tag(index: u16) -> [u8; 2] {
    (0x8000 | index).to_le_bytes()
}

fn test_context() -> cadmpeg_core::decode::DecodeContext<'static> {
    cadmpeg_core::decode::test_support::service_decode_context()
}

fn end_count(payload: &[u8], resolved_count: Option<u32>) -> i64 {
    walk(payload, resolved_count, &[], &test_context())
        .unwrap()
        .end
}

/// `moPart_c` and `moNodeName_c` declared, then one more name object. The
/// name tag `04 80 ff fe ff` puts the name class at 4 and the map's first
/// index at 2: the part takes 2 and 3, the name class 4 and 5, the object 6.
fn named_part() -> Vec<u8> {
    let mut stream = declaration("moPart_c");
    stream.extend_from_slice(&[0, 0]);
    stream.extend(declaration("moNodeName_c"));
    stream.extend_from_slice(&[0xff, 0xfe, 0xff, 0x01, b'A', 0]);
    stream.extend_from_slice(&tag(4));
    stream.extend_from_slice(&[0xff, 0xfe, 0xff, 0x01, b'B', 0]);
    stream
}

#[test]
fn declarations_need_a_class_name() {
    let mut stream = declaration("moPart_c");
    stream.extend(declaration("9bad"));
    stream.extend(declaration("ab"));
    stream.extend(declaration("sgLineHandle"));
    let found = declarations(&stream);
    let names = found.iter().map(|found| found.name).collect::<Vec<_>>();
    assert_eq!(names, ["moPart_c", "sgLineHandle"]);
    assert_eq!(found[0].body, 6 + "moPart_c".len());
}

#[test]
fn first_index_is_two_below_the_name_class() {
    assert_eq!(name_tag_first_index(&named_part()), Some(2));
    let mut five = vec![0x05, 0x80, 0xff, 0xfe, 0xff, 0x00];
    five.extend_from_slice(&[0x05, 0x80, 0xff, 0xfe, 0xff, 0x00]);
    five.extend_from_slice(&[0x04, 0x80, 0xff, 0xfe, 0xff, 0x00]);
    assert_eq!(name_tag_first_index(&five), Some(3));
    assert_eq!(name_tag_first_index(&[0; 16]), None);
}

#[test]
fn words_are_classified_by_their_first_bytes() {
    assert_eq!(word_at(&[0xff, 0xff], 0), Word::Declaration);
    assert_eq!(word_at(&[0xff, 0xfe, 0xff], 0), Word::String);
    assert_eq!(word_at(&[0x04, 0x80], 0), Word::Tag);
    assert_eq!(word_at(&[0xff, 0x0f], 0), Word::Small);
    assert_eq!(word_at(&[0x34, 0x12], 0), Word::Data);
    assert_eq!(word_at(&[0x34], 0), Word::End);
}

#[test]
fn a_tag_opens_an_object_that_takes_the_next_index() {
    assert_eq!(end_count(&named_part(), None), 7);
}

#[test]
fn a_root_class_tag_opens_no_object() {
    let mut stream = named_part();
    stream.extend_from_slice(&tag(2));
    stream.extend_from_slice(&[0x01, 0x00]);
    assert_eq!(end_count(&stream, None), 7);
}

/// `moColour_c`'s body opens with a small word and has a `CString` at body
/// offset 4, its anchor. A tag whose next word is data opens an object only
/// when a `CString` lies at that anchor.
#[test]
fn a_data_led_body_opens_an_object_at_its_anchor() {
    let mut stream = declaration("moPart_c");
    stream.extend_from_slice(&[0, 0]);
    stream.extend(declaration("moColour_c"));
    stream.extend_from_slice(&[0x01, 0x00, 0x00, 0x00, 0xff, 0xfe, 0xff, 0x00]);
    stream.extend_from_slice(&tag(4));
    stream.extend_from_slice(&[0x22, 0x33, 0x00, 0x00, 0xff, 0xfe, 0xff, 0x00]);
    stream.extend_from_slice(&tag(4));
    stream.extend_from_slice(&[0x22, 0x33, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00]);
    // moPart_c 2, 3; moColour_c 4, 5; the anchored object 6.
    assert_eq!(end_count(&stream, None), 7);
}

#[test]
fn an_extended_handle_cell_opens_an_object() {
    let mut stream = declaration("moPart_c");
    stream.extend_from_slice(&[0, 0]);
    stream.extend(declaration("sgLineHandle"));
    stream.extend_from_slice(&[0x00, 0x00, 0xff, 0xff, 0xff, 0xff, 0x00, 0x00, 0x00, 0x00]);
    stream.extend_from_slice(&tag(4));
    stream.extend_from_slice(&[0x7f, 0x77, 0xfe, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff]);
    stream.extend_from_slice(&[0x00, 0x00, 0x00, 0x00]);
    // moPart_c 2, 3; sgLineHandle 4, 5; the cell 6.
    assert_eq!(end_count(&stream, None), 7);
}

#[test]
fn coverage_counts_reconciled_configurations() {
    let mut file = outer_header();
    file.extend(make_block(0x20, "Contents/Config-0", &named_part()));
    let mut resolved = 7_u32.to_le_bytes().to_vec();
    resolved.extend_from_slice(&[0, 0]);
    file.extend(make_block(
        0x21,
        "Contents/Config-0-ResolvedFeatures",
        &resolved,
    ));
    let mut wrong = 9_u32.to_le_bytes().to_vec();
    wrong.extend_from_slice(&[0, 0]);
    file.extend(make_block(0x22, "Contents/Config-1", &named_part()));
    file.extend(make_block(
        0x23,
        "Contents/Config-1-ResolvedFeatures",
        &wrong,
    ));
    let scan = scan(&file);
    let coverage = coverage(&scan, &test_context()).unwrap();
    assert_eq!(coverage.get(WALKED_CONFIGURATION_COUNT.as_str()), Some(&2));
    assert_eq!(
        coverage.get(RECONCILED_CONFIGURATION_COUNT.as_str()),
        Some(&1)
    );
    assert_eq!(coverage.get(CLASS_DECLARATION_COUNT.as_str()), Some(&4));
}

#[test]
fn a_resolved_features_stream_that_opens_with_a_declaration_carries_no_count() {
    let mut compound = vec![0x0d, 0x00];
    compound.extend(declaration("moSensorFolder_c"));
    assert_eq!(resolved_count(&compound), None);
    assert_eq!(resolved_count(&declaration("moSensorFolder_c")), None);
    let mut block = 7_u32.to_le_bytes().to_vec();
    block.extend_from_slice(&[0, 0]);
    block.extend(declaration("moSensorFolder_c"));
    assert_eq!(resolved_count(&block), Some(7));
}

/// `moPart_c` and `moNodeName_c` declared, then one more name object whose
/// tag names `name_index`.
fn part_named_at(name_index: u16) -> Vec<u8> {
    let mut stream = declaration("moPart_c");
    stream.extend_from_slice(&[0, 0]);
    stream.extend(declaration("moNodeName_c"));
    stream.extend_from_slice(&[0xff, 0xfe, 0xff, 0x01, b'A', 0]);
    stream.extend_from_slice(&tag(name_index));
    stream.extend_from_slice(&[0xff, 0xfe, 0xff, 0x01, b'B', 0]);
    stream
}

#[test]
fn a_name_tag_above_the_name_tag_range_starts_the_map_from_its_declaration() {
    // The name tag `14 80` puts the name class at 0x14 and the map's first
    // index at 0x12: the part takes 0x12 and 0x13, the name class 0x14 and
    // 0x15, the object 0x16.
    assert_eq!(end_count(&part_named_at(0x14), Some(0x17)), 0x17);
}

#[test]
fn the_walk_keeps_the_first_index_that_reaches_the_resolved_count() {
    // From the declaration the map starts at 0x2e and the tag `30 80` opens a
    // name object; from the fallback index the tag names no class.
    let stream = part_named_at(0x30);
    assert_eq!(end_count(&stream, Some(0x33)), 0x33);
    assert_eq!(end_count(&stream, Some(6)), 6);
}

#[test]
fn a_reference_site_counts_the_objects_its_class_opened_before_it() {
    // `moThing_c` takes 7 at its declaration; its tags name 9. The tag
    // before the two reference sites opens an object the walk passed.
    let mut stream = named_part();
    stream.extend(declaration("moThing_c"));
    let opening = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66];
    stream.extend_from_slice(&opening);
    stream.extend_from_slice(&tag(9));
    stream.extend_from_slice(&[1, 0]);
    for _ in 0..2 {
        stream.extend_from_slice(&tag(9));
        stream.extend_from_slice(&opening);
    }
    assert_eq!(end_count(&stream, None), 14);
}

#[test]
fn a_map_with_two_classes_one_index_apart_does_not_reconcile() {
    // `moFirst_c` takes 7 and `moThing_c` 9. The reference sites move
    // `moThing_c` down to 8, one above `moFirst_c`: no declaration takes a
    // single index, so the map is wrong although its count reaches 12.
    let mut stream = named_part();
    stream.extend(declaration("moFirst_c"));
    stream.extend(declaration("moThing_c"));
    let opening = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66];
    stream.extend_from_slice(&opening);
    for _ in 0..2 {
        stream.extend_from_slice(&tag(8));
        stream.extend_from_slice(&opening);
    }
    assert_eq!(end_count(&stream, Some(12)), 12);
    assert_eq!(
        class_index_map(&stream, 12, &[], &test_context()).unwrap(),
        None
    );
    assert!(!walk(&stream, Some(12), &[], &test_context())
        .unwrap()
        .reconciles(12));
}

/// A `ResolvedFeatures` stream: a map count, a u16, and one object for each entry, a class
/// tag and the object's opening.
fn features_with(objects: &[(u16, [u8; 6])]) -> Vec<u8> {
    let mut stream = 0_u32.to_le_bytes().to_vec();
    stream.extend_from_slice(&[0, 0]);
    for (index, opening) in objects {
        stream.extend_from_slice(&tag(*index));
        stream.extend_from_slice(opening);
    }
    stream
}

fn end_with_features(payload: &[u8], features: &[u8]) -> i64 {
    walk(payload, None, features, &test_context()).unwrap().end
}

#[test]
fn a_feature_object_of_the_declared_index_keeps_the_declaration_there() {
    // `moThing_c` takes 7 at its declaration. Three tags of 12 follow the opening in the
    // object stream, which moves the class to 12 and opens three objects. A tag of 7
    // before the opening in the feature stream shows that the class holds 7: the tags of
    // 12 name no class.
    let opening = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66];
    let mut stream = named_part();
    stream.extend(declaration("moThing_c"));
    stream.extend_from_slice(&opening);
    for _ in 0..3 {
        stream.extend_from_slice(&tag(12));
        stream.extend_from_slice(&opening);
    }
    assert_eq!(end_with_features(&stream, &[]), 17);
    assert_eq!(
        end_with_features(&stream, &features_with(&[(7, opening)])),
        9
    );
}

#[test]
fn a_reference_site_does_not_move_a_class_the_feature_stream_holds_at_its_index() {
    // The tags of 9 move `moThing_c` from 7 to 9 and open four objects. Two tags of 13
    // follow the opening: without feature evidence they move the class again. The
    // feature stream holds five objects of the class at 9 and one at 13.
    let opening = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66];
    let mut stream = named_part();
    stream.extend(declaration("moThing_c"));
    stream.extend_from_slice(&opening);
    for index in [9, 9, 9, 9, 13, 13] {
        stream.extend_from_slice(&tag(index));
        stream.extend_from_slice(&opening);
    }
    assert_eq!(end_with_features(&stream, &[]), 17);
    let mut held = vec![(9, opening); 5];
    held.push((13, opening));
    assert_eq!(end_with_features(&stream, &features_with(&held)), 15);
}

fn map_of(entries: &[(u32, &str)]) -> std::collections::BTreeMap<u32, String> {
    entries
        .iter()
        .map(|&(index, name)| (index, name.to_owned()))
        .collect()
}

fn class_map(
    payload: &[u8],
    count: u32,
    features: &[u8],
) -> Option<std::collections::BTreeMap<u32, String>> {
    class_index_map(payload, count, features, &test_context()).unwrap()
}

const OPENING: [u8; 6] = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66];

/// `named_part` and `moThing_c`, declared at 7 with the opening `OPENING`.
fn thing_declared() -> Vec<u8> {
    let mut stream = named_part();
    stream.extend(declaration("moThing_c"));
    stream.extend_from_slice(&OPENING);
    stream
}

#[test]
fn the_map_holds_each_declared_class_at_its_first_index() {
    let expected = [(2, "moPart_c"), (4, "moNodeName_c")];
    assert_eq!(class_map(&named_part(), 7, &[]), map_of(&expected));
    assert_eq!(class_map(&named_part(), 6, &[]), None);
    assert_eq!(class_map(&named_part(), 8, &[]), None);
    let walked = walk(&named_part(), Some(7), &[], &test_context()).unwrap();
    assert_eq!(walked.declarations, 2);
    assert!(walked.consistent);
    assert!(walked.reconciles(7));
}

#[test]
fn a_declaration_without_name_tags_or_name_class_starts_at_the_fallback_index() {
    let stream = declaration("moPart_c");
    assert_eq!(end_count(&stream, None), 4);
    assert_eq!(class_map(&stream, 4, &[]), Some(map_of(&[(2, "moPart_c")])));
}

#[test]
fn recurrences_that_name_a_higher_index_move_the_declaration() {
    // Three tags of 10 follow the opening of `moThing_c`: the declaration, which the
    // counter puts at 7, lies at 10, and each tag opens an object.
    let mut stream = thing_declared();
    for _ in 0..3 {
        stream.extend_from_slice(&tag(10));
        stream.extend_from_slice(&OPENING);
    }
    assert_eq!(end_count(&stream, None), 15);
    assert_eq!(
        class_map(&stream, 15, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (10, "moThing_c")
        ]))
    );
}

#[test]
fn recurrences_that_name_the_counter_confirm_the_declaration() {
    let mut stream = thing_declared();
    for _ in 0..3 {
        stream.extend_from_slice(&tag(7));
        stream.extend_from_slice(&OPENING);
    }
    assert_eq!(
        class_map(&stream, 12, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (7, "moThing_c")
        ]))
    );
}

#[test]
fn a_shift_needs_support_and_a_clear_lead() {
    let shifts = |pairs: &[(i64, usize)]| dominant_shift(&pairs.iter().copied().collect());
    assert_eq!(shifts(&[]), None);
    assert_eq!(shifts(&[(3, 2)]), None);
    assert_eq!(shifts(&[(3, 3)]), Some(3));
    assert_eq!(shifts(&[(3, 3), (5, 2)]), None);
    assert_eq!(shifts(&[(3, 4), (5, 2)]), Some(3));
    assert_eq!(shifts(&[(-2, 6), (0, 1)]), Some(-2));
}

#[test]
fn a_held_class_tag_followed_by_data_opens_no_object_without_an_anchor() {
    // `moSmall_c` opens with a small word. Its first tag is followed by data and no event
    // lies at an anchor: no object. Its second tag is followed by a small word: an object.
    let mut stream = named_part();
    stream.extend(declaration("moSmall_c"));
    stream.extend_from_slice(&[0x01, 0, 0, 0, 0, 0]);
    stream.extend_from_slice(&tag(7));
    stream.extend_from_slice(&[0x22, 0x33, 0, 0, 0, 0, 0, 0, 0, 0]);
    assert_eq!(end_count(&stream, None), 9);
    stream.extend_from_slice(&tag(7));
    stream.extend_from_slice(&[0x01, 0, 0, 0, 0, 0]);
    assert_eq!(end_count(&stream, None), 10);
    assert_eq!(
        class_map(&stream, 10, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (7, "moSmall_c")
        ]))
    );
}

#[test]
fn a_reference_site_moves_the_class_to_the_index_it_names() {
    // The tag of 9 before the first site opens an object the walk passed.
    let mut stream = thing_declared();
    stream.extend_from_slice(&tag(9));
    stream.extend_from_slice(&[1, 0]);
    for _ in 0..2 {
        stream.extend_from_slice(&tag(9));
        stream.extend_from_slice(&OPENING);
    }
    assert_eq!(
        class_map(&stream, 14, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (9, "moThing_c")
        ]))
    );
}

#[test]
fn a_tag_at_or_above_the_resolved_count_is_no_reference_site() {
    let mut stream = thing_declared();
    for _ in 0..2 {
        stream.extend_from_slice(&tag(9));
        stream.extend_from_slice(&OPENING);
    }
    assert_eq!(
        class_map(&stream, 9, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (7, "moThing_c")
        ]))
    );
    assert_eq!(
        class_map(&stream, 13, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (9, "moThing_c")
        ]))
    );
}

#[test]
fn one_occurrence_is_no_reference_site() {
    let mut stream = thing_declared();
    stream.extend_from_slice(&tag(9));
    stream.extend_from_slice(&OPENING);
    assert_eq!(end_count(&stream, None), 9);
    assert_eq!(
        class_map(&stream, 9, &[]),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (7, "moThing_c")
        ]))
    );
}

#[test]
fn feature_objects_at_the_declared_index_refuse_a_reference_site() {
    let mut stream = thing_declared();
    for _ in 0..2 {
        stream.extend_from_slice(&tag(9));
        stream.extend_from_slice(&OPENING);
    }
    let held = features_with(&[(7, OPENING)]);
    assert_eq!(
        class_map(&stream, 9, &held),
        Some(map_of(&[
            (2, "moPart_c"),
            (4, "moNodeName_c"),
            (7, "moThing_c")
        ]))
    );
    assert_eq!(class_map(&stream, 13, &held), None);
}

#[test]
fn a_site_that_moves_a_class_below_the_declaration_order_leaves_the_map_inconsistent() {
    // `moFirst_c` takes 7 and `moThing_c` 9; the sites move `moThing_c` to 8.
    let mut stream = named_part();
    stream.extend(declaration("moFirst_c"));
    stream.extend(declaration("moThing_c"));
    stream.extend_from_slice(&OPENING);
    for _ in 0..2 {
        stream.extend_from_slice(&tag(8));
        stream.extend_from_slice(&OPENING);
    }
    let walked = walk(&stream, Some(12), &[], &test_context()).unwrap();
    assert_eq!(walked.end, 12);
    assert_eq!(walked.declarations, 4);
    assert!(!walked.consistent);
    assert!(!walked.reconciles(12));
}

#[test]
fn the_fallback_first_index_replaces_a_walk_that_misses_the_count() {
    // The name tag `30 80` is above the name tag range, so the map starts from the
    // name class's declaration at 0x2e. That walk ends at 0x33; the fallback index 2
    // ends at 6.
    let stream = part_named_at(0x30);
    assert_eq!(
        class_map(&stream, 0x33, &[]),
        Some(map_of(&[(0x2e, "moPart_c"), (0x30, "moNodeName_c")]))
    );
    assert_eq!(
        class_map(&stream, 6, &[]),
        Some(map_of(&[(2, "moPart_c"), (4, "moNodeName_c")]))
    );
    assert_eq!(class_map(&stream, 9, &[]), None);
    assert_eq!(
        walk(&stream, Some(9), &[], &test_context()).unwrap().end,
        0x33
    );
}

/// Every corpus part whose class map does not reconcile with its stream's count:
/// the part, the configuration stream, the counter the walk reaches, and the count that
/// the `ResolvedFeatures` stream states.
const UNRECONCILED: [(&str, &str, i64, u32); 1] = [(
    "nist-pmi/sldprt/nist_ftc_08_asme1_rc_sw1802.SLDPRT",
    "contents/config-0",
    256,
    257,
)];

fn corpus_parts(dir: &std::path::Path, found: &mut Vec<std::path::PathBuf>) {
    let mut entries = std::fs::read_dir(dir)
        .unwrap()
        .map(|entry| entry.unwrap().path())
        .collect::<Vec<_>>();
    entries.sort();
    for path in entries {
        if path.is_dir() {
            corpus_parts(&path, found);
        } else if path
            .extension()
            .is_some_and(|extension| extension.eq_ignore_ascii_case("sldprt"))
        {
            found.push(path);
        }
    }
}

#[test]
fn corpus_class_maps_reconcile_except_the_listed() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../corpus");
    let mut parts = Vec::new();
    corpus_parts(&root, &mut parts);
    assert!(!parts.is_empty());
    let mut unreconciled = Vec::new();
    let mut walked = 0;
    for part in &parts {
        let bytes = std::fs::read(part).unwrap();
        let container = scan(&bytes);
        let streams = container
            .sections()
            .filter_map(|section| {
                let name = section.name()?.replace('\\', "/").to_ascii_lowercase();
                Some((name, section.payload()))
            })
            .collect::<std::collections::BTreeMap<_, _>>();
        for (name, payload) in &streams {
            if !is_configuration_object_stream(name) {
                continue;
            }
            let Some(features) = streams.get(&format!("{name}-resolvedfeatures")).copied() else {
                continue;
            };
            let Some(count) = resolved_count(features) else {
                continue;
            };
            walked += 1;
            let map = walk(payload, Some(count), features, &test_context()).unwrap();
            if !map.reconciles(count) {
                let label = part
                    .strip_prefix(&root)
                    .unwrap()
                    .to_string_lossy()
                    .into_owned();
                unreconciled.push((label, name.clone(), map.end, count));
            }
        }
    }
    assert!(walked > 0);
    let listed = UNRECONCILED
        .iter()
        .map(|&(part, name, end, count)| (part.to_owned(), name.to_owned(), end, count))
        .collect::<Vec<_>>();
    assert_eq!(unreconciled, listed, "walked {walked} configurations");
}
