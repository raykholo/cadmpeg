//! Byte-level tests of the reference rules.

use super::{derivedfeatref, handle_only, handle_only_at, ref_, refblock, vertexref};
use crate::carchive::reader::Stop;
use crate::layout::identity_reference_header as header;
use crate::test_support::carchive::read_with_classes;
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;

/// The version of a reference is that of its data, which can be older than the file's.
#[test]
fn a_reference_trailer_holds_a_version_from_3000_up() {
    for version in [3000, 5800, 14_000] {
        for trailer in ["00*2", "00*4", "00*8 00*2", "00*8 00*6", "00*8"] {
            let mut bytes = vec![0; 38];
            bytes[..4].copy_from_slice(&1_u32.to_le_bytes());
            bytes[header::MARKER..][..header::MARKER_VALUE.len()]
                .copy_from_slice(&header::MARKER_VALUE);
            push_fields(
                &mut bytes,
                &format!("{trailer} u32:{version} 00*4 01 80 00*8"),
            );
            let classes = HashMap::from([(1, "suObList".into())]);
            let left = read_with_classes(&bytes, classes, 2, Some(14_000), |reader| {
                reader.open.push(("moEdgeRef_c".into(), 0));
                ref_(reader).map(|_| bytes.len() - reader.p)
            });
            assert_eq!(left.expect("the reference"), 10, "{version} {trailer}");
        }
    }
}

/// A number from `1` to `6` can stand between two zero words before the handle run.
#[test]
fn a_handle_only_reference_can_hold_a_number_before_its_run() {
    let end = |gap: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00 00 01 00*7 00 00 {gap} i32:-12345 i32:-12345 i32:-12345 00*4 u32:16000 00*12 \
                 ff*4 f64:0.5"
            ),
        );
        read_with_classes(&bytes, HashMap::new(), 2, Some(16_000), |reader| {
            assert!(handle_only_at(reader));
            handle_only(reader).map(|()| bytes.len() - reader.p)
        })
    };
    assert_eq!(end("00*14"), Ok(8));
    for number in 1..=6 {
        let gap = format!("00*2 00*4 u32:{number} 00*4");
        assert_eq!(end(&gap), Ok(8), "{number}");
    }
    for gap in ["00*4 u32:1 00*6", "00*4 u32:2 00*6", "00*2 00*4 u32:7 00*4"] {
        assert!(matches!(end(gap), Err(Stop::Bad(_))), "{gap}");
    }
}

/// A handle block after u32 `1`, u32 `0` and an identifier holds the same number.
#[test]
fn a_handle_block_can_hold_a_number_before_its_run() {
    let end = |gap: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00 00 01 00*7 u32:491 {gap} i32:-12345 i32:-12345 i32:-12345 00*4 u32:16000 \
                 00*12 ff*4 f64:0.5"
            ),
        );
        read_with_classes(&bytes, HashMap::new(), 2, Some(16_000), |reader| {
            refblock(reader).map(|()| bytes.len() - reader.p)
        })
    };
    for gap in [
        "00*12",
        "00*4 u32:1 00*4",
        "00*4 u32:2 00*4",
        "00*4 u32:6 00*4",
    ] {
        assert_eq!(end(gap), Ok(8), "{gap}");
    }
    for gap in ["u32:2 00*8", "00*4 u32:7 00*4"] {
        assert!(matches!(end(gap), Err(Stop::Bad(_))), "{gap}");
    }
}

/// A face reference takes four zero bytes of its handle block, and the box of the face follows the
/// version at once in an early file.
#[test]
fn a_face_handle_block_starts_in_the_padding_of_its_reference() {
    let end = |version: u32, gap: &str, side: f64| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00*10 u32:101 00*4 ff*4 00*4 i32:-12345 i32:-12345 00*4 u32:{version} {gap} \
                 f64:{side} f64:1 f64:1 f64:-1"
            ),
        );
        read_with_classes(&bytes, HashMap::new(), 2, Some(version), |reader| {
            reader.p = 4;
            super::face_handle_start(reader);
            refblock(reader).map(|()| bytes.len() - reader.p)
        })
    };
    assert_eq!(end(6000, "", -1.0), Ok(32));
    assert_eq!(end(9000, "00*8", -1.0), Ok(32));
    for (version, side) in [(9000, -1.0), (6000, 1e9)] {
        assert!(matches!(end(version, "", side), Err(Stop::Bad(_))));
    }
}

/// A hop that a circular pattern repeats writes one word where the edge ends behind it in an early
/// file: the four zero bytes before the next edge are the end of this one.
#[test]
fn a_repeated_hop_leaves_the_end_of_an_early_edge() {
    let left = |version: u32| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            "01 80 00 00 02 80 00 00 u32:67 u32:99 00 00 u32:2 00*4 03 80 11*8",
        );
        let classes = HashMap::from([
            (1, "moCirPatternSurfIdRep_c".into()),
            (2, "moFR_c".into()),
            (3, "moEdgeRef_c".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            reader.obj(None).map(|_| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(7000), Ok(14));
    assert_eq!(left(12_000), Ok(10));
}

/// The handle block of an early edge's external reference stands at a fixed distance behind the
/// eight zero bytes that end the edge, which tells them from a second word of the hop.
#[test]
fn a_repeated_hop_leaves_the_end_of_an_early_external_edge() {
    let left = |zeros: usize| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "01 80 00 00 02 80 00 00 u32:67 u32:99 00 00 u32:2 00*{zeros} 00*8 00*66 u32:733 \
                 00*12 i32:-12345 i32:-12345 00*4 u32:6000 00*6 03 80 11*8"
            ),
        );
        let classes = HashMap::from([
            (1, "moCirPatternSurfIdRep_c".into()),
            (2, "moFR_c".into()),
            (3, "moSketchExtRef_w".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(6000), |reader| {
            reader.obj(None).map(|_| bytes.len() - reader.p)
        })
    };
    let behind = 8 + 82 + 8 + 4 + 4 + 6 + 2 + 8;
    assert_eq!(left(0), Ok(behind));
    assert_eq!(left(4), Ok(behind));
}

/// The identifier of a face's handle block stands twenty bytes behind the last hop in an early file.
#[test]
fn a_repeated_hop_leaves_the_end_of_an_early_face() {
    let left = |zeros: usize, between: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "01 80 00 00 02 80 00 00 u32:67 u32:99 00 00 u32:2 00*{zeros} u32:733 {between} \
                 i32:-12345 i32:-12345 00*4 u32:6000 11*8"
            ),
        );
        let classes = HashMap::from([(1, "moCirPatternSurfIdRep_c".into()), (2, "moFR_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(6000), |reader| {
            reader.obj(None).map(|_| bytes.len() - reader.p)
        })
    };
    let behind = 4 + 12 + 8 + 4 + 4 + 8;
    for between in ["00*12", "00*4 ff*4 00*4"] {
        assert_eq!(left(20, between), Ok(behind + 20), "{between}");
        // A vertex has two bytes less.
        assert_eq!(left(18, between), Ok(behind + 18), "{between}");
        assert_eq!(left(24, between), Ok(behind + 20), "{between}");
    }
    assert_eq!(left(20, "00*4 fe*4 00*4"), Ok(behind + 16));
}

/// The values of a cylinder follow the version at once in an early file.
#[test]
fn an_early_cylinder_reference_writes_its_values_behind_the_version() {
    let left = |version: u32, gap: &str, first: f64| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00*10 u32:101 00*4 ff*4 00*4 i32:-12345 i32:-12345 00*4 u32:{version} {gap} \
                 f64:{first} f64:0.25 f64:1 f64:-1 00*8 f64:0.25 00*16 f64:-1 00*8 f64:0.5 00*2 \
                 03 80 11*8"
            ),
        );
        let classes = HashMap::from([(3, "moPointRef_w".into())]);
        read_with_classes(&bytes, classes, 9, Some(version), |reader| {
            super::super::feature::refgeo(reader, "moCylinderRef_w")
                .map(|()| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(6000, "", 0.0), Ok(10));
    assert_eq!(left(6000, "", 0.125), Ok(10));
    assert_eq!(left(9000, "00*8", 0.0), Ok(10));
    assert_eq!(left(9000, "00*12", 0.125), Ok(10));
}

/// A reference to a sketch of the source part ends after the closing words of the sketch's plane.
#[test]
fn a_derived_feature_reference_reads_the_words_after_a_fixed_plane() {
    let end = |close: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "00 00 ff*4 01 80 00 00 u32:7 u32:8 u32:9 02 80 00*129 u32:1 00*12 {close} 11*8"
            ),
        );
        let classes = HashMap::from([(1, "moFR_c".into()), (2, "moFixedRefPlnData_c".into())]);
        read_with_classes(&bytes, classes, 9, Some(17_000), |reader| {
            derivedfeatref(reader).map(|_| bytes.len() - reader.p)
        })
    };
    for kind in [2, 3] {
        assert_eq!(end(&format!("00*6 u32:{kind} ff*4 00*4")), Ok(8), "{kind}");
    }
    for close in [
        "00*4 u32:3 ff*4 00*4",
        "00*6 u32:3 ff*4 u32:1",
        "00*6 u32:3 00*8",
    ] {
        assert!(matches!(end(close), Err(Stop::Bad(_))), "{close}");
    }
}

/// A hop with a feature object in place of its owner word.
const HOP: &str = "01 80 02 80 00*6";

/// Reads a vertex reference of one hop, then `tail`, which stands in an edge reference of
/// `edge_hops` hops. Returns where the vertex reference ends.
fn vertex_end(version: u32, edge_hops: u32, tail: &str) -> Result<usize, Stop> {
    held_vertex_end("moEdgeRef_c", version, edge_hops, tail)
}

/// [`vertex_end`] in a reference of class `outer` and of `hops` hops.
fn held_vertex_end(
    outer: &'static str,
    version: u32,
    hops: u32,
    tail: &str,
) -> Result<usize, Stop> {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        &format!("00*8 u32:{hops} 00*24 03 80 ff*8 u32:1 00*26 {HOP} {tail}"),
    );
    let classes = HashMap::from([
        (1, "moSurfaceIdRep_c".into()),
        (2, "sgPGMSectionHandles_c".into()),
        (3, "moVertexRef_c".into()),
    ]);
    read_with_classes(&bytes, classes, 9, Some(version), |reader| {
        reader.open.push((outer.into(), 0));
        reader.open.push(("moVertexRef_c".into(), 36));
        reader.p = 38;
        vertexref(reader).map(|_| reader.p)
    })
}

/// The bytes before the tail of [`vertex_end`].
const VERTEX_LEAD: usize = 38 + 38 + 10;

/// The hops of an edge follow those of the vertex that it holds.
#[test]
fn a_vertex_ends_before_the_hops_that_its_edge_counts() {
    let hops = format!("00*8 {HOP} {HOP} 00*4 07*8");
    assert_eq!(vertex_end(8000, 2, &hops), Ok(VERTEX_LEAD + 8));
    for (version, count) in [(8000, 3), (12_000, 2)] {
        assert!(matches!(
            vertex_end(version, count, &hops),
            Err(Stop::Bad(_))
        ));
    }
}

/// A word can stand in place of the first four zero bytes of that end.
#[test]
fn a_vertex_with_a_word_before_its_count_ends_before_the_hops_of_its_edge() {
    let end = |outer, version, counted, word: u32, count: u32| {
        let hops = format!("u32:{word} u32:{count} {HOP} {HOP} 00*4 07*8");
        held_vertex_end(outer, version, counted, &hops)
    };
    for word in [1, 2, 3] {
        assert_eq!(end("moEdgeRef_c", 9000, 2, word, 0), Ok(VERTEX_LEAD + 8));
    }
    for (version, counted, word, count) in [
        (12_000, 2, 2, 0),
        (9000, 0, 2, 0),
        (9000, 2, 9, 0),
        (9000, 2, 2, 7),
    ] {
        let end = end("moEdgeRef_c", version, counted, word, count);
        assert!(
            matches!(end, Err(Stop::Bad(_))),
            "{version} {counted} {word} {count}"
        );
    }
}

/// The last hop that a face counts can be a null pointer.
#[test]
fn a_vertex_ends_before_the_hops_that_its_face_counts() {
    let hops = format!("00*8 {HOP} {HOP} 00*2 00*8 07*8");
    for counted in [2, 3] {
        let end = held_vertex_end("moFaceRef_c", 9000, counted, &hops);
        assert_eq!(end, Ok(VERTEX_LEAD + 8), "{counted}");
    }
    for (version, counted) in [(9000, 1), (9000, 4), (12_000, 3)] {
        let end = held_vertex_end("moFaceRef_c", version, counted, &hops);
        assert!(matches!(end, Err(Stop::Bad(_))), "{version} {counted}");
    }
    // Another number of zero bytes before those hops is not that end.
    for lead in ["00*6", "00*10"] {
        let hops = format!("{lead} {HOP} {HOP} 00*2 00*8 07*8");
        let end = held_vertex_end("moFaceRef_c", 9000, 3, &hops);
        assert!(matches!(end, Err(Stop::Bad(_))), "{lead}");
    }
}

/// The face reads the hops that it counts after the vertex, then its trailer.
#[test]
fn a_face_reads_its_hops_after_the_vertex_in_its_header() {
    const MARKER: &str = "7d c3 94 25 ad 49 b2 54";
    let left = |counted: u32| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "03 80 00*8 u32:{counted} 00*8 {MARKER} {MARKER} 04 80 ff*8 u32:1 00*26 {HOP} \
                 00*8 {HOP} {HOP} 00*2 00*12 07*8"
            ),
        );
        let classes = HashMap::from([
            (1, "moSurfaceIdRep_c".into()),
            (2, "sgPGMSectionHandles_c".into()),
            (3, "moFaceRef_c".into()),
            (4, "moVertexRef_c".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(9000), |reader| {
            reader.ptr(None).map(|_| bytes.len() - reader.p)
        })
    };
    assert_eq!(left(3), Ok(8));
    assert_ne!(left(4), Ok(8));
}

/// One or two u16 `0` can stand before a face that the count of a body chooser leaves out.
#[test]
fn a_further_face_of_a_body_chooser_can_follow_zero_words() {
    const MARKER: &str = "7d c3 94 25 ad 49 b2 54";
    let left = |gap: &str| {
        let mut bytes = Vec::new();
        push_fields(
            &mut bytes,
            &format!(
                "u16:0 {gap} 03 80 00*8 u32:3 00*8 {MARKER} {MARKER} 04 80 ff*8 u32:1 00*26 \
                 {HOP} 00*8 {HOP} {HOP} 00*2 00*12 u16:0 u16:1 07*8"
            ),
        );
        let classes = HashMap::from([
            (1, "moSurfaceIdRep_c".into()),
            (2, "sgPGMSectionHandles_c".into()),
            (3, "moFaceRef_c".into()),
            (4, "moVertexRef_c".into()),
        ]);
        read_with_classes(&bytes, classes, 9, Some(9000), |reader| {
            crate::carchive::rules::feature::perbody(reader).map(|_| bytes.len() - reader.p)
        })
    };
    for gap in ["", "u16:0", "u16:0 u16:0"] {
        assert_eq!(left(gap), Ok(8), "{gap}");
    }
    assert!(matches!(left("00*6"), Err(Stop::Bad(_))));
}

#[test]
fn a_vertex_trailer_can_hold_the_word_4_or_5_before_its_point() {
    let point = "f64:1 f64:2 f64:3";
    for word in [0, 3, 4, 5] {
        let tail = format!("u32:{word} 00*4 u32:17000 00*4 u32:1 {point}");
        assert_eq!(vertex_end(17_000, 0, &tail), Ok(VERTEX_LEAD + 20 + 24));
    }
    for tail in [
        format!("u32:4 00*4 u32:1 {point}"),
        format!("u32:5 00*4 u32:1 {point}"),
        format!("u32:6 00*4 u32:17000 00*4 u32:1 {point}"),
    ] {
        assert!(matches!(vertex_end(17_000, 0, &tail), Err(Stop::Bad(_))));
    }
}

/// Below 10000 a vertex reference ends with four zero bytes and its point count `0`. The structure
/// after it starts with u16 `0` and u32 `1`.
#[test]
fn a_vertex_before_version_10000_ends_after_four_zero_bytes_and_its_count() {
    for next in ["00", "00*4 u32:1690 00*12", "00*3 03 80"] {
        let tail = format!("00*4 u32:0 00 00 u32:1 {next}");
        assert_eq!(vertex_end(9000, 0, &tail), Ok(VERTEX_LEAD + 8), "{next}");
    }
    // The later file has the eight-byte trailer before the count.
    let tail = "00*8 u32:0 00 00 u32:1 00*4";
    assert_eq!(vertex_end(10_000, 0, tail), Ok(VERTEX_LEAD + 12));
    // More zero bytes after the count end where they did.
    let tail = "00*18 u32:1690 00*12";
    assert_eq!(vertex_end(9000, 0, tail), Ok(VERTEX_LEAD + 12));
}

/// A count of points that the stream cannot hold is a count of other bytes.
#[test]
fn a_vertex_point_count_past_the_end_is_refused() {
    let point = "f64:1 f64:2 f64:3";
    for (version, tail) in [
        (10_000, "00*8 00 00 u32:1 00*32".to_owned()),
        (9000, "00*8 00 00 u32:2 00*32".to_owned()),
        (17_000, format!("00*8 u32:2 {point} 00*23")),
    ] {
        assert!(
            matches!(vertex_end(version, 0, &tail), Err(Stop::Bad(_))),
            "{version}"
        );
    }
    let tail = format!("00*8 u32:2 {point} {point}");
    assert_eq!(vertex_end(17_000, 0, &tail), Ok(VERTEX_LEAD + 12 + 48));
}
