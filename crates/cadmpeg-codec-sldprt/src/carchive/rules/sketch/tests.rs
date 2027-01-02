//! Byte-level tests of the sketch rules.

mod groups;
mod handle_cells;
mod long_tags;
mod record_ends;
mod region_tail;
mod settings_lead;
mod zero_runs;

/// A u16 `0` can stand between two faces of a list that is kept. It is no member. Before the
/// first face, and in the list of another feature, it is a null member.
#[test]
fn a_kept_list_reads_a_face_after_a_face_and_two_zero_bytes() {
    let face = crate::test_support::carchive::inline_declaration("moCompFace_c");
    // The two members of the list: whether the read of the second one is that of the face, which
    // this stream does not hold whole, and how many members were kept.
    let read = |owner: &str, members: [&[u8]; 2]| {
        let bytes = [&2_u16.to_le_bytes()[..], members[0], members[1], &face].concat();
        crate::test_support::carchive::read_with(&bytes, None, |reader| {
            reader.objs.insert(5, "moCompFace_c".into());
            reader.open.push((owner.into(), 0));
            reader.open.push(("suObList".into(), 0));
            let failed = super::oblist(reader).is_err();
            let kept = reader.fillet_lists.iter().map(|list| list.members.len());
            (failed, kept.sum::<usize>())
        })
    };
    let (earlier, zeros) = (&[5, 0][..], &[0, 0][..]);
    assert_eq!(read("moShell_c", [earlier, zeros]), (true, 1));
    assert_eq!(read("Fillet_c", [earlier, zeros]), (true, 1));
    assert_eq!(read("moShell_c", [zeros, &[]]), (true, 1));
    assert_eq!(read("moChamfer_c", [earlier, zeros]), (false, 0));
}

fn axis_bytes(prefix_zeros: usize, values: [f64; 7], suffix: &[u8]) -> Vec<u8> {
    let mut bytes = vec![0; prefix_zeros];
    for value in values {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes.extend_from_slice(suffix);
    bytes
}

#[test]
fn axis_tail_follows_rejects_non_positive_and_negative_zero_length() {
    use std::collections::HashMap;
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let valid = axis_bytes(8, [0.25, 1.0, 2.0, 3.0, 0.6, 0.0, -0.8], &[0]);
    let reader = super::Reader::new(&ctx, &valid, 0, HashMap::new(), 0, Some(15_000));
    assert!(super::axis_tail_follows(&reader));

    for length in [0.0, -0.0, -0.5, f64::NAN] {
        let bytes = axis_bytes(8, [length, 1.0, 2.0, 3.0, 0.6, 0.0, -0.8], &[0]);
        let reader = super::Reader::new(&ctx, &bytes, 0, HashMap::new(), 0, Some(15_000));
        assert!(!super::axis_tail_follows(&reader), "length {length:?}");
    }
}

#[test]
fn temp_axis_values_at_uses_one_billionth_unit_direction_tolerance() {
    use std::collections::HashMap;
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let mut suffix = vec![0; super::TEMP_AXIS_NAME_ZEROS_BEFORE_15000];
    suffix.extend_from_slice(&super::STRING_MARKER);
    let valid = axis_bytes(0, [-0.5, 1.0, 2.0, 3.0, 0.6, 0.0, -0.8], &suffix);
    let reader = super::Reader::new(&ctx, &valid, 0, HashMap::new(), 0, Some(8_000));
    assert!(super::temp_axis_values_at(&reader, 0));

    let loose_x = (1.0_f64 + 5.0e-7).sqrt();
    let loose = axis_bytes(0, [-0.5, 1.0, 2.0, 3.0, loose_x, 0.0, 0.0], &suffix);
    let reader = super::Reader::new(&ctx, &loose, 0, HashMap::new(), 0, Some(8_000));
    assert!(!super::temp_axis_values_at(&reader, 0));
}

/// `docs/formats/sldprt.md` §2.3: the bytes behind the values of a temporary axis without a name.
#[test]
fn an_unnamed_temporary_axis_writes_a_shorter_block_before_15000() {
    let end = |version, lead: usize, block: usize| {
        let mut bytes = vec![0; block];
        bytes[lead..lead + 8].copy_from_slice(&0.5_f64.to_le_bytes());
        bytes[lead + 8..lead + 16].copy_from_slice(&0.5_f64.to_le_bytes());
        cadmpeg_test_support::bytes::push_fields(&mut bytes, "01 80 00*8");
        crate::test_support::carchive::read_with_classes(
            &bytes,
            std::collections::HashMap::from([(1, "moFR_c".into())]),
            2,
            Some(version),
            |reader| super::temp_axis_halves_end(reader, 0),
        )
    };
    assert_eq!(end(8000, 1, 41), Some(41));
    assert_eq!(end(14_000, 0, 41), Some(41));
    assert_eq!(end(15_000, 53, 93), Some(93));
    assert_eq!(end(15_000, 1, 41), None);
    assert_eq!(end(8000, 53, 93), None);
    assert_eq!(end(8000, 2, 41), None);
}

/// `docs/formats/sldprt.md` §2.3: a box-form plane at the end of the stream.
#[test]
fn a_small_word_and_a_value_can_end_the_stream_behind_a_plane() {
    let end = |fields: &str| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        crate::test_support::carchive::read_with(&bytes, Some(8000), |reader| {
            super::plane_count_value_tail(reader, 0).expect("the bytes are there")
        })
    };
    assert_eq!(end("u32:1 f64:0"), Some(12));
    assert_eq!(end("u32:1 f64:0.25 00*6"), Some(18));
    assert_eq!(end("u32:1 f64:0 00*4 11 22 33"), None);
    assert_eq!(end("u32:0 f64:0"), None);
}

/// `docs/formats/sldprt.md` §2.3: the byte `1` behind the two values that can follow a plane.
#[test]
fn a_byte_one_can_stand_behind_the_two_values_of_a_plane() {
    let end = |fields: &str| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        crate::test_support::carchive::read_with_classes(
            &bytes,
            std::collections::HashMap::from([(3, "moPlaneRef_w".into())]),
            4,
            Some(8000),
            |reader| super::plane_value_pair_tail(reader, 0),
        )
    };
    let values = "00*25 f64:0.5 f64:0.5 00*24";
    assert_eq!(end(&format!("{values} 03 80 00*4")), Some(65));
    assert_eq!(end(&format!("{values} 01 03 80 00*4")), Some(66));
    assert_eq!(end(&format!("{values} 02 03 80 00*4")), None);
    assert_eq!(end(&format!("{values} 01 11 22 00*4")), None);
}

/// `docs/formats/sldprt.md` §2.3: a reference plane of an early file that states its name.
#[test]
fn an_early_reference_plane_can_write_its_name_in_place_of_its_box() {
    let left = |version: u32, fields: &str| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, "01 80 02 00*42 u32:7 u32:9 00*30");
        cadmpeg_test_support::bytes::push_fields(&mut bytes, "i32:-12345 i32:-12345 00*4");
        bytes.extend(version.to_le_bytes());
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        crate::test_support::carchive::read_with_classes(
            &bytes,
            std::collections::HashMap::from([(1, "moUnitComponent_c".into())]),
            2,
            Some(version),
            |reader| super::comprefplane(reader).map(|_| reader.len() - reader.p),
        )
    };
    let name = "ff fe ff 02 41 00 42 00 04 00 00 00";
    let early = left(8000, &format!("00*10 {name}"));
    assert!(matches!(early, Ok(4)), "{early:?}");
    assert!(left(9000, &format!("00*10 {name}")).is_err());
    assert!(left(8000, &format!("00*11 {name}")).is_err());
}

/// `docs/formats/sldprt.md` §2.3: the five f64 behind the box of a loft's guide. The words that end
/// the loft can stand there, and the next feature behind them.
#[test]
fn small_words_behind_the_box_of_a_loft_guide_are_no_values() {
    use cadmpeg_test_support::bytes::push_fields;
    let lead = |fields: &str| {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, fields);
        crate::test_support::carchive::read_with(&bytes, None, |reader| {
            super::loft_values_lead(reader, 0)
        })
    };
    let values = "00*56 f64:0.5 f64:-0.25 f64:3 f64:-7e-18 f64:0.125 00*16";
    assert_eq!(lead(values), Some(56));
    let words = "00*56 u32:1 u32:1 u32:1 u32:1 u32:2 01 01 01 01 01";
    let feature = "05 80 04 80 ff fe ff 03 41 00 42 00 43 00 00*64";
    assert_eq!(lead(&format!("{words} {feature}")), None);
}

#[test]
fn the_chains_of_a_sketch_can_follow_a_lead_of_three_words() {
    let found = |words: [u32; 5], class: u16| {
        let mut bytes = words.map(u32::to_le_bytes).concat();
        bytes.extend((0x8000 | class).to_le_bytes());
        bytes.extend([0; 32]);
        let classes = std::collections::HashMap::from([
            (1, std::sync::Arc::from("moSketchChain_c")),
            (2, std::sync::Arc::from("sgSlot_c")),
        ]);
        crate::test_support::carchive::read_with_classes(&bytes, classes, 5, None, |reader| {
            super::chains_behind_lead(reader, 0).expect("the bytes are there")
        })
    };
    assert_eq!(found([1, 0, 0, 3, 3], 1), Some((20, 3)));
    assert_eq!(found([1, 0, 0, 2, 1], 1), Some((20, 1)));
    // Chains can share a group number, so there can be more of them than the next free number.
    assert_eq!(found([1, 0, 0, 2, 3], 1), Some((20, 3)));
    for (words, class) in [
        ([1, 0, 0, 3, 3], 2),
        ([1, 0, 0, 0, 3], 1),
        ([1, 0, 0, 3, 4096], 1),
        ([1, 0, 0, 3, 0], 1),
        ([1, 0, 7, 3, 3], 1),
        ([2, 0, 0, 3, 3], 1),
    ] {
        assert_eq!(found(words, class), None, "{words:?}");
    }
}

#[test]
fn a_sketch_handle_can_end_four_zero_bytes_after_its_version() {
    let read_in = |file: u32, gap: usize, next: &[u8]| {
        // u16 0 and no context, then the block: u32 0, an identifier and the -12345 pair.
        let mut bytes = vec![0; 8];
        bytes.extend(77_u32.to_le_bytes());
        bytes.extend([0; 12]);
        bytes.extend([(-12345_i32).to_le_bytes(); 2].concat());
        bytes.extend([0; 4]);
        bytes.extend(8000_u32.to_le_bytes());
        bytes.extend(vec![0; gap]);
        bytes.extend(next);
        bytes.extend([0x31; 64]);
        let classes = std::collections::HashMap::from([
            (1, "moSketchExtRef_w".into()),
            (2, "sgPGMProfileData_c".into()),
        ]);
        crate::test_support::carchive::read_with_classes(&bytes, classes, 3, Some(file), |reader| {
            super::cseh_tail(reader, true).map(|_| reader.p)
        })
    };
    let read = |gap: usize, next: &[u8]| read_in(8000, gap, next);
    assert_eq!(read(4, &[1, 0x80]), Ok(44));
    assert_eq!(read(4, &[1, 0, 0, 0, 2, 0, 0, 0, 3, 0, 0, 0]), Ok(44));
    assert!(read(4, &[7, 0x80]).is_err());
    assert!(read(4, &[1, 0, 0, 0, 3, 0, 0, 0]).is_err());
    // Ascending numbers, u16 1 and the next object, in an early file only.
    let counted = [5, 0, 0, 0, 1, 0, 1, 0x80];
    assert_eq!(read(4, &counted), Ok(44));
    assert!(read_in(9000, 4, &counted).is_err());
    assert!(read(4, &[5, 0, 0, 0, 2, 0, 1, 0x80]).is_err());
    let several = |last: u8| [8, 0, 0, 0, 9, 0, 0, 0, last, 0, 0, 0, 1, 0, 1, 0x80];
    assert_eq!(read(4, &several(10)), Ok(44));
    assert!(read(4, &several(12)).is_err());
    // A chain whose own first word, the count of its identifiers, is zero. A counted list follows
    // its values.
    let chain = |count: u16, rest: &[u8]| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(
            &mut bytes,
            "u32:0 u32:1 u32:1 u32:2 f64:0.5 f64:0.25 f64:0 f64:0.5 f64:0.25 f64:0",
        );
        bytes.extend(count.to_le_bytes());
        bytes.extend(rest);
        bytes
    };
    let object = [1, 0x80];
    assert_eq!(read(4, &chain(1, &object)), Ok(44));
    assert_eq!(read(4, &chain(5, &object)), Ok(44));
    assert_ne!(read(4, &chain(0, &object)), Ok(44));
    assert_ne!(read_in(9000, 4, &chain(1, &object)), Ok(44));
    // u16 1, then a chain with identifiers and a profile's data.
    let offset = |count: u32| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(
            &mut bytes,
            "u32:2 u32:13 u32:14 u32:6 u32:0 f64:0.5 f64:1 f64:2 f64:0 f64:3 f64:4 f64:0 02 00 02 80",
        );
        bytes[..4].copy_from_slice(&count.to_le_bytes());
        bytes
    };
    assert_eq!(read(4, &chain(1, &offset(2))), Ok(44));
    assert_ne!(read(4, &chain(2, &offset(2))), Ok(44));
    assert_ne!(read(4, &chain(1, &offset(3))), Ok(44));
    // The last chain of a group can hold no handles.
    assert_eq!(read(4, &chain(0, &[0, 0, 0, 0, 2, 0, 1, 0])), Ok(44));
    assert_ne!(read(4, &chain(0, &[0, 0, 0, 0, 3, 0, 1, 0])), Ok(44));
}

/// `docs/formats/sldprt.md`, "Sketch objects": the zero bytes between the version word of a named
/// edge's handle block and the name, ten below `swVersion` 9000 and eighteen from there.
#[test]
fn the_name_of_an_edge_stands_nearer_to_a_zero_version_before_9000() {
    use cadmpeg_test_support::bytes::push_fields;

    let named = |file: u32, zeros: usize| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "00*4 u32:105 u32:0 u32:2435 u32:0 i32:-12345 i32:-12345 u32:0 u32:0",
        );
        bytes.extend(vec![0; zeros]);
        bytes.extend(cadmpeg_core::mfc_string::MARKER);
        bytes.extend([4, b'E', 0, b'd', 0, b'g', 0, b'e', 0]);
        crate::test_support::carchive::read_with(&bytes, Some(file), |reader| {
            super::named_zero_version_block(reader, 0)
        })
    };
    for (file, zeros, expected) in [
        (5000, 10, true),
        (5000, 18, false),
        (9000, 18, true),
        (9000, 10, false),
    ] {
        assert_eq!(named(file, zeros), expected, "{file} {zeros}");
    }
}

/// `docs/formats/sldprt.md` §2.3: the i32 between the u32 of the two-sentinel face form and its
/// first `-12345`.
#[test]
fn a_face_support_names_a_configuration_before_its_sentinels() {
    use super::two_sentinel_support_len;
    let len = |narrow: bool, frame: &str| {
        let lead = if narrow { "00*4" } else { "00*8" };
        let fields = format!(
            "{lead} u32:77 {frame} i32:-12345 i32:-12345 u32:0 u32:8000 00*8 \
             f64:-0.25 f64:0.5 f64:0.25 f64:-0.5 00*8"
        );
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, &fields);
        crate::test_support::carchive::read_with(&bytes, Some(8000), |reader| {
            two_sentinel_support_len(reader, narrow)
        })
    };
    for number in ["0", "-1", "2976"] {
        let frame = format!("00*4 i32:{number} 00*4");
        assert_eq!(len(true, &frame), Some(44), "{number}");
        assert_eq!(len(false, &frame), Some(48), "{number}");
    }
    for frame in ["i32:1 i32:2976 00*4", "00*4 i32:2976 i32:1"] {
        assert_eq!(len(true, frame), None, "{frame}");
        assert_eq!(len(false, frame), None, "{frame}");
    }
}

#[test]
fn the_box_of_a_face_support_can_follow_the_version_at_once_before_9000() {
    let len = |file: u32, zeros: usize, first: f64| {
        // u32 0, a word, twelve zero bytes, the -12345 pair, u32 0 and the version.
        let mut bytes = vec![0; 4];
        bytes.extend(77_u32.to_le_bytes());
        bytes.extend([0; 12]);
        bytes.extend([(-12345_i32).to_le_bytes(); 2].concat());
        bytes.extend([0; 4]);
        bytes.extend(8000_u32.to_le_bytes());
        bytes.extend(vec![0; zeros]);
        bytes.extend([first, 0.5, 0.25, -0.5].map(f64::to_le_bytes).concat());
        bytes.extend([0; 8]);
        crate::test_support::carchive::read_with(&bytes, Some(file), |reader| {
            super::two_sentinel_support_len(reader, true)
        })
    };
    assert_eq!(len(8000, 0, -0.25), Some(36));
    assert_eq!(len(8000, 8, -0.25), Some(44));
    assert_eq!(len(9500, 0, -0.25), None);
    assert_eq!(len(8000, 0, f64::NAN), None);
}

/// `docs/formats/sldprt.md` §2.3: the u32 in place of a contour chooser's hop lists, before the
/// handle block of its profile.
#[test]
fn the_word_of_a_contour_chooser_stands_before_two_or_three_handles() {
    use super::chooser_word_before_handle_block_at;
    const BLOCK: &str = "00*10 u32:101 u32:0 ff*4 u32:0";
    for (fields, expected) in [
        (
            format!("u32:13 {BLOCK} i32:-12345 i32:-12345 u32:0 u32:9000"),
            true,
        ),
        (
            format!("u32:13 {BLOCK} i32:-12345 i32:-12345 i32:-12345 u32:0"),
            true,
        ),
        (
            format!("u32:13 {BLOCK} i32:-12345 u32:0 u32:9000 00*8"),
            false,
        ),
        (
            format!("u32:65 {BLOCK} i32:-12345 i32:-12345 u32:0 u32:9000"),
            false,
        ),
    ] {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, &fields);
        let read = crate::test_support::carchive::read_with(&bytes, Some(9_000), |reader| {
            chooser_word_before_handle_block_at(reader)
        });
        assert_eq!(read, expected, "{fields}");
    }
}

/// `docs/formats/sldprt.md` §2.3: the zero bytes between the version of a reference plane's handle
/// block and its box.
#[test]
fn a_reference_plane_writes_six_eight_or_twelve_zero_bytes_before_its_box() {
    use super::two_sentinel_box_lead;
    const PLANE: &str = "f64:-1 f64:1 f64:1 f64:-1 f64:0.5 f64:0 f64:0.25 f64:1 f64:0 f64:0";
    for zeros in [6, 8, 12] {
        let mut bytes = vec![0; 46 + zeros];
        cadmpeg_test_support::bytes::push_fields(&mut bytes, PLANE);
        cadmpeg_test_support::bytes::push_fields(&mut bytes, "00 f64:0 f64:0 f64:0 f64:1 00*64");
        let read = crate::test_support::carchive::read_with(&bytes, Some(12_000), |reader| {
            two_sentinel_box_lead(reader)
        });
        assert_eq!(read, Some(46 + zeros));
    }
}

#[test]
fn a_contour_chooser_of_a_profile_can_follow_eight_ff_bytes() {
    use super::{comp_profile_chooser_head, ChooserHead};
    for (fields, head) in [
        ("ff*8 01 80 01 00", Some(ChooserHead::Bare)),
        ("ff*8 02 80 01 00", None),
        ("ff*8 00*6 01 80", None),
        (
            "u32:3 ff*4 u32:0 01 80 01 00",
            Some(ChooserHead::Numbered(3)),
        ),
        ("u32:0 ff*4 u32:0 01 80 01 00", None),
    ] {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        bytes.extend([0; 16]);
        let read = crate::test_support::carchive::read_with_classes(
            &bytes,
            std::collections::HashMap::from([
                (1, "moContourChooser_c".into()),
                (2, "moWireContact_c".into()),
            ]),
            3,
            Some(9000),
            |reader| comp_profile_chooser_head(reader),
        );
        assert_eq!(read, head, "{fields}");
    }
}

/// `docs/formats/sldprt.md` §2.3: an offset profile ends with three words, or with u32 `0` before the
/// head of the sketch's settings.
#[test]
fn an_offset_profile_ends_before_the_settings_of_its_sketch() {
    let read = |rest: &str| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, "00 00 45 02 f64:0.5");
        let end = bytes.len();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, rest);
        bytes.extend([0x31; 64]);
        crate::test_support::carchive::read_with(&bytes, Some(4400), |reader| {
            super::pgmprofile(reader).ok().map(|_| reader.p - end)
        })
    };
    assert_eq!(read("u32:0 u32:2 u32:1"), Some(12));
    assert_eq!(read("u32:0 02 00 01 00 u32:39"), Some(4));
    assert_eq!(read("u32:0 03 00 01 00 u32:39"), None);
}

/// `docs/formats/sldprt.md` §2.3: a plane trailer whose two lists are empty can end the stream.
#[test]
fn a_plane_trailer_with_empty_lists_ends_the_stream() {
    let read = |rest: &str| {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(
            &mut bytes,
            "00*3 u32:4 i32:-1 u32:0 u32:102 u32:0",
        );
        cadmpeg_test_support::bytes::push_fields(&mut bytes, rest);
        crate::test_support::carchive::read_with(&bytes, Some(4400), |reader| {
            super::planetrailer(reader, false).is_ok() && reader.p == reader.len()
        })
    };
    assert!(read("00*4"));
    assert!(read("00*8"));
    assert!(!read("00*4 11 22 33"));
}
