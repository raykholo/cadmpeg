//! Synthetic streams for the folder rules: `favfolder`, `matfolder`, `nonefolder`
//! and the folder tail that `feature` reads.

use super::{name_body, stream, walk_version, NODE_NAME};
use crate::carchive::Status;
use crate::test_support::carchive::{named_feature_object, AFTER_NAMED_OBJECT};

const NEW: u32 = 17000;
const OLD: u32 = 9000;

/// The inline declaration of `class`.
fn declaration(class: &str) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xff, 0, 0];
    bytes.extend_from_slice(&u16::try_from(class.len()).unwrap().to_le_bytes());
    bytes.extend_from_slice(class.as_bytes());
    bytes
}

/// The UTF-16 `CString` body of a `moNodeName_c` object named `name`.
fn name_body_of(name: &str) -> Vec<u8> {
    let mut bytes = vec![0xff, 0xfe, 0xff, u8::try_from(name.len()).unwrap()];
    for unit in name.encode_utf16() {
        bytes.extend_from_slice(&unit.to_le_bytes());
    }
    bytes
}

/// A next object: a `moNodeName_c` pointer and its body.
fn next_object() -> Vec<u8> {
    let mut bytes = vec![0x01, 0x80];
    bytes.extend(name_body());
    bytes
}

/// A folder of `class` named `name`, up to the end of its block, in the
/// layout of a file from `swVersion` 10000 (`new`) or before it.
fn folder_head(class: &str, name: &str, new: bool) -> Vec<u8> {
    let mut bytes = declaration(class);
    let mut named = named_feature_object(new, new);
    named.truncate(named.len() - AFTER_NAMED_OBJECT.len());
    if name != "A" {
        named.splice(5..8, name_body_of(name)[3..].iter().copied());
    }
    bytes.extend(named);
    bytes
}

/// The stop description of the walk of `object` as a file of `version`.
fn refusal(object: &[u8], version: u32) -> String {
    let walk = walk_version(&stream(2, object), version);
    walk.stop_description()
        .unwrap_or_else(|| panic!("the walk did not stop: {:?}", walk.status))
}

fn walks_to_end(object: &[u8], version: u32) {
    let walk = walk_version(&stream(2, object), version);
    assert_eq!(walk.status, Status::End, "{:?}", walk.stop_description());
    assert_eq!(walk.tops, 2);
}

fn classes(object: &[u8], version: u32) -> Vec<String> {
    walk_version(&stream(2, object), version)
        .trace
        .iter()
        .map(|trace| trace.class.to_string())
        .collect()
}

/// `head`, `tail` and a next object, as the object bytes of a stream.
fn with_tail(head: &[u8], tail: &[u8]) -> Vec<u8> {
    let mut object = head.to_vec();
    object.extend_from_slice(tail);
    object.extend(next_object());
    object
}

const FAVOURITE: &str = "moFavoriteFolder_c";
const MATERIAL: &str = "moMaterialFolder_c";
const DOCS: &str = "moDocsFolder_c";
const DETAIL: &str = "moDetailFolder_c";

/// The block tail's own u32 of a file from `swVersion` 11000, which a folder's
/// u32 0 follows.
const BLOCK_U32: [u8; 4] = [0; 4];

mod folder_tail {
    use super::*;

    fn after_block_u32(tail: &[u8]) -> Vec<u8> {
        let mut bytes = BLOCK_U32.to_vec();
        bytes.extend_from_slice(tail);
        bytes
    }

    #[test]
    fn a_folder_u32_zero_after_the_block_u32_is_read() {
        let object = with_tail(&folder_head(DOCS, "A", true), &after_block_u32(&[0; 4]));
        walks_to_end(&object, NEW);
        assert_eq!(classes(&object, NEW), [DOCS, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn a_folder_with_the_next_object_at_once_reads_no_u32() {
        let object = with_tail(&folder_head(DOCS, "A", true), &[]);
        walks_to_end(&object, NEW);
    }

    #[test]
    fn a_file_before_11000_reads_no_folder_u32() {
        let object = with_tail(
            &folder_head(DOCS, "A", true),
            &after_block_u32(&[7, 0, 0, 0]),
        );
        let description = walk_version(&stream(2, &object), 10500).stop_description();
        assert!(
            description
                .as_ref()
                .is_none_or(|text| !text.contains("folder u32 0")),
            "{description:?}"
        );
    }

    #[test]
    fn a_folder_u32_that_is_not_zero_is_refused() {
        let object = with_tail(
            &folder_head(DOCS, "A", true),
            &after_block_u32(&[7, 0, 0, 0]),
        );
        let description = refusal(&object, NEW);
        assert!(
            description.contains("moDocsFolder_c: folder u32 0"),
            "{description}"
        );
    }

    #[test]
    fn a_favourite_folder_takes_a_u32_one_before_the_next_object() {
        let object = with_tail(
            &folder_head(FAVOURITE, "A", true),
            &after_block_u32(&[1, 0, 0, 0]),
        );
        walks_to_end(&object, NEW);
        assert_eq!(classes(&object, NEW), [FAVOURITE, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn a_folder_other_than_the_favourite_folder_refuses_a_u32_one() {
        let object = with_tail(
            &folder_head(DOCS, "A", true),
            &after_block_u32(&[1, 0, 0, 0]),
        );
        let description = refusal(&object, NEW);
        assert!(
            description.contains("moDocsFolder_c: folder u32 0"),
            "{description}"
        );
    }

    #[test]
    fn a_favourite_folder_refuses_a_u32_one_that_no_object_follows() {
        let mut object = folder_head(FAVOURITE, "A", true);
        object.extend(after_block_u32(&[1, 0, 0, 0]));
        let description = refusal(&object, NEW);
        assert!(
            description.contains("moFavoriteFolder_c: folder u32 0"),
            "{description}"
        );
    }
}

mod own_bytes {
    use crate::carchive::reader::Reader;
    use crate::carchive::rules::feature::{backlink, ownnext};
    use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
    use std::collections::HashMap;

    const OBJECT: [u8; 4] = [0xff, 0xff, 1, 0];

    fn with_reader<T>(bytes: &[u8], body: impl FnOnce(&Reader<'_>) -> T) -> T {
        let arena = DecodeArena::new();
        let (ctx, _root) = DecodeContext::from_root_bytes(bytes, &arena, &DecodePolicy::desktop())
            .expect("context");
        let reader = Reader::new(&ctx, bytes, 0, HashMap::new(), 0, None);
        body(&reader)
    }

    fn joined(parts: &[&[u8]]) -> Vec<u8> {
        parts.concat()
    }

    #[test]
    fn a_history_folder_owns_two_zero_bytes_before_an_object() {
        let bytes = joined(&[&[0, 0], &OBJECT]);
        assert!(with_reader(&bytes, |r| ownnext(r, "moHistoryFolder_c")));
    }

    #[test]
    fn a_selection_set_folder_owns_six_bytes_before_an_object() {
        let bytes = joined(&[&[0, 0, 1, 0, 0, 0], &OBJECT]);
        assert!(with_reader(&bytes, |r| ownnext(
            r,
            "moSelectionSetFolder_c"
        )));
        assert!(!with_reader(&bytes, |r| ownnext(r, "moHistoryFolder_c")));
    }

    #[test]
    fn own_bytes_without_an_object_after_them_are_not_owned() {
        let bytes = joined(&[&[0, 0], &[7, 0, 0, 0]]);
        assert!(!with_reader(&bytes, |r| ownnext(r, "moHistoryFolder_c")));
    }

    #[test]
    fn a_class_with_no_own_bytes_owns_none() {
        let bytes = joined(&[&[0, 0], &OBJECT]);
        assert!(!with_reader(&bytes, |r| ownnext(r, "moDocsFolder_c")));
    }

    #[test]
    fn a_back_reference_and_eight_zero_bytes_are_a_back_link() {
        let mut bytes = vec![3, 0];
        bytes.extend_from_slice(&[0; 8]);
        assert!(with_reader(&bytes, |r| backlink(r, 0)));
        assert!(with_reader(&joined(&[&[9], &bytes]), |r| backlink(r, 1)));
    }

    #[test]
    fn a_null_or_class_tag_reference_is_no_back_link() {
        for word in [0_u16, 0x8000, 0xffff] {
            let mut bytes = word.to_le_bytes().to_vec();
            bytes.extend_from_slice(&[0; 8]);
            assert!(!with_reader(&bytes, |r| backlink(r, 0)), "{word:#06x}");
        }
    }

    #[test]
    fn a_back_link_needs_eight_zero_bytes_in_the_stream() {
        let mut bytes = vec![3, 0];
        bytes.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0, 1]);
        assert!(!with_reader(&bytes, |r| backlink(r, 0)));
        assert!(!with_reader(&[3, 0, 0, 0, 0, 0, 0, 0, 0], |r| backlink(
            r, 0
        )));
    }
}

mod favourite {
    use super::*;

    #[test]
    fn nothing_follows_when_the_next_object_starts_at_once() {
        let object = with_tail(&folder_head(FAVOURITE, "A", false), &[]);
        walks_to_end(&object, OLD);
        assert_eq!(classes(&object, OLD), [FAVOURITE, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn a_u32_one_alone_precedes_an_object() {
        let object = with_tail(&folder_head(FAVOURITE, "A", false), &[1, 0, 0, 0]);
        walks_to_end(&object, OLD);
        assert_eq!(classes(&object, OLD), [FAVOURITE, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn a_u32_zero_and_a_u32_one_end_the_stream() {
        let mut object = folder_head(FAVOURITE, "A", false);
        object.extend_from_slice(&[0, 0, 0, 0, 1, 0, 0, 0]);
        let walk = walk_version(&stream(2, &object), OLD);
        assert_eq!(walk.status, Status::End, "{:?}", walk.stop_description());
        assert_eq!(walk.tops, 1);
        assert_eq!(classes(&object, OLD), [FAVOURITE, NODE_NAME]);
    }

    #[test]
    fn a_u32_one_alone_at_the_end_of_the_stream_is_refused() {
        let mut object = folder_head(FAVOURITE, "A", false);
        object.extend_from_slice(&[1, 0, 0, 0]);
        let description = refusal(&object, OLD);
        assert!(
            description.contains("expected 4 zero bytes"),
            "{description}"
        );
    }

    #[test]
    fn a_u32_zero_without_a_u32_one_is_refused() {
        let mut object = folder_head(FAVOURITE, "A", false);
        object.extend_from_slice(&[0, 0, 0, 0, 2, 0, 0, 0]);
        let description = refusal(&object, OLD);
        assert!(description.contains("expected 01000000"), "{description}");
    }
}

mod material {
    use super::*;

    #[test]
    fn nothing_follows_when_the_next_object_starts_at_once() {
        let object = with_tail(&folder_head(MATERIAL, "A", false), &[]);
        walks_to_end(&object, OLD);
        assert_eq!(classes(&object, OLD), [MATERIAL, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn a_string_and_a_u32_precede_the_next_object() {
        let mut tail = name_body_of("steel");
        tail.extend_from_slice(&5_u32.to_le_bytes());
        let object = with_tail(&folder_head(MATERIAL, "A", false), &tail);
        walks_to_end(&object, OLD);
        assert_eq!(classes(&object, OLD), [MATERIAL, NODE_NAME, NODE_NAME]);
    }

    #[test]
    fn bytes_that_are_not_a_string_are_refused() {
        let object = with_tail(&folder_head(MATERIAL, "A", false), &[9; 12]);
        let description = refusal(&object, OLD);
        assert!(description.contains("no CString at"), "{description}");
    }

    #[test]
    fn a_string_without_its_u32_runs_past_the_end() {
        let mut object = folder_head(MATERIAL, "A", false);
        object.extend(name_body_of("steel"));
        let description = refusal(&object, OLD);
        assert!(description.contains("ran past the end"), "{description}");
    }
}

mod end_tag {
    use super::*;

    const END_TAG: &str = "___EndTag___";

    fn link() -> Vec<u8> {
        let mut tail = vec![3, 0];
        tail.extend_from_slice(&[0; 8]);
        tail
    }

    #[test]
    fn an_end_tag_folder_reads_a_back_reference_and_eight_zero_bytes() {
        let object = with_tail(&folder_head(DOCS, END_TAG, true), &link());
        let walk = walk_version(&stream(2, &object), NEW);
        assert_eq!(walk.status, Status::End, "{:?}", walk.stop_description());
        assert_eq!(walk.trace[0].class.as_ref(), DOCS);
    }

    #[test]
    fn the_name_of_a_folder_decides_the_end_tag_path() {
        let mut tail = BLOCK_U32.to_vec();
        tail.extend(link());
        let object = with_tail(&folder_head(DOCS, "A", true), &tail);
        let description = refusal(&object, NEW);
        assert!(
            description.contains("moDocsFolder_c: folder u32 0"),
            "{description}"
        );
    }
}

mod detail {
    use super::*;

    fn view(scale: f64, zeros_after: usize, next: bool) -> Vec<u8> {
        let mut tail = vec![0; 24];
        tail.push(1);
        tail.extend(std::iter::repeat_n(0_u8, 8 * 12));
        tail.extend_from_slice(&scale.to_le_bytes());
        tail.extend(std::iter::repeat_n(0_u8, zeros_after));
        let mut object = folder_head(DETAIL, "A", false);
        object.extend(tail);
        if next {
            object.extend(next_object());
        }
        object
    }

    #[test]
    fn a_view_of_three_numbers_and_scale_one_is_read() {
        let object = view(1.0, 4, true);
        walks_to_end(&object, OLD);
    }

    #[test]
    fn a_view_scale_other_than_one_is_refused() {
        let description = refusal(&view(2.0, 4, true), OLD);
        assert!(
            description.contains("detail folder view scale"),
            "{description}"
        );
    }

    #[test]
    fn a_view_that_no_object_follows_is_refused() {
        let description = refusal(&view(1.0, 4, false), OLD);
        assert!(
            description.contains("detail folder view end"),
            "{description}"
        );
    }

    #[test]
    fn a_zero_run_shorter_than_24_bytes_is_no_view() {
        let mut object = folder_head(DETAIL, "A", false);
        object.extend_from_slice(&[0; 23]);
        object.push(1);
        let description = walk_version(&stream(2, &object), OLD).stop_description();
        assert!(
            description
                .as_ref()
                .is_none_or(|text| !text.contains("detail folder view")),
            "{description:?}"
        );
    }
}
