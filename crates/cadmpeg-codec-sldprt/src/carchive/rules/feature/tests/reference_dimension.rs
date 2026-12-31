//! Reference dimensions that write their parameter in place, and the handles that hold them
//! (`docs/formats/sldprt.md`, "Dimension display objects").

use crate::carchive::reader::{Res, Stop, V};
use crate::carchive::rules::feature::dimension::{edge_entity_tail, refdimhandle};
use crate::carchive::rules::refdim::{plane_entity, refdim};
use crate::layout::identity_reference_header as header;
use crate::test_support::carchive::{read_with, read_with_classes};
use cadmpeg_test_support::bytes::push_fields;
use std::collections::HashMap;
use std::sync::Arc;

const VALUE: f64 = 0.009;

fn classes() -> HashMap<u32, Arc<str>> {
    HashMap::from([
        (1, "moPointBackedUpData_c".into()),
        (2, "moRefDim2E_c".into()),
        (3, "moLengthParameter_c".into()),
        (4, "moNodeName_c".into()),
    ])
}

/// A reference dimension of `kind` with its own parameter, `zeros` zero bytes before its frame and
/// `directions` after it.
fn dimension(version: u32, kind: u32, zeros: usize, directions: &str) -> Vec<u8> {
    let string = if version < 10_000 { "" } else { "ff fe ff 00" };
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        &format!(
            "u32:{kind} 03 80 04 80 ff fe ff 01 41 00 00*7 40 ff*4 00*4 {string} 00 00 \
             f64:{VALUE} 00 00 00 u32:180 00*{zeros}"
        ),
    );
    push_fields(
        &mut bytes,
        "01 f64:1 f64:0 f64:0 f64:0 f64:1 f64:0 f64:0 f64:0 f64:1",
    );
    push_fields(&mut bytes, "f64:0 f64:0 f64:2 f64:1 00");
    push_fields(&mut bytes, directions);
    push_fields(&mut bytes, "u32:1 00*6");
    bytes
}

fn dimension_end(version: u32, bytes: &[u8]) -> Res<usize> {
    read_with_classes(bytes, classes(), 5, Some(version), |reader| {
        refdim(reader).map(|_| reader.p)
    })
}

const NO_DIRECTION: &str = "00 00";
const ONE_DIRECTION: &str = "01 f64:0 f64:0 f64:1 00";
const TWO_DIRECTIONS: &str = "01 f64:0 f64:0 f64:1 01 f64:1 f64:0 f64:0";

#[test]
fn a_reference_dimension_can_write_its_parameter_in_place() {
    for (version, zeros) in [(9_000, 14), (11_000, 16)] {
        for directions in [NO_DIRECTION, ONE_DIRECTION, TWO_DIRECTIONS] {
            let bytes = dimension(version, 1, zeros, directions);
            read_with_classes(&bytes, classes(), 5, Some(version), |reader| {
                let read = refdim(reader).expect("the dimension");
                assert_eq!(reader.p, bytes.len(), "{version}: {directions}");
                assert_eq!(read.get("id"), &V::from(180_u32));
                assert!(!reader.st.dimension.value_parameter);
                let [parameter] = reader.parameters.as_slice() else {
                    panic!("one parameter");
                };
                assert_eq!(&*parameter.class, "moLengthParameter_c");
                assert!((parameter.value - VALUE).abs() < f64::EPSILON);
            });
        }
    }
}

#[test]
fn a_reference_dimension_with_its_own_parameter_refuses_other_fields() {
    let not_a_unit = "01 f64:0 f64:0 f64:3 00";
    for (version, kind, zeros, directions) in [
        (9_000, 1, 16, NO_DIRECTION),
        (11_000, 1, 14, NO_DIRECTION),
        (9_000, 2, 14, NO_DIRECTION),
        (9_000, 1, 14, not_a_unit),
        (9_000, 1, 14, "02 00"),
    ] {
        let end = dimension_end(version, &dimension(version, kind, zeros, directions));
        assert!(
            matches!(end, Err(Stop::Bad(_))),
            "{version} {kind} {zeros} {directions}: {end:?}"
        );
    }
}

#[test]
fn a_shared_parameter_dimension_writes_fourteen_zero_bytes_below_10000() {
    for (version, zeros) in [(6_000, 14), (9_000, 14), (17_000, 16), (19_000, 17)] {
        let mut bytes = Vec::new();
        push_fields(&mut bytes, &format!("u32:2 u32:747 u32:65 00*{zeros}"));
        push_fields(
            &mut bytes,
            "00 f64:1 f64:2 f64:3 f64:1 00 01 f64:0 f64:0 f64:1",
        );
        push_fields(&mut bytes, "00 01 00*9");
        assert_eq!(dimension_end(version, &bytes), Ok(bytes.len()), "{version}");
    }
}

/// The handle of a reference dimension with its own parameter in a file of `swVersion` 9000, whose
/// flag is `flag`, up to and with the 310 bytes of its end.
fn handle(flag: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    push_fields(&mut bytes, "00*57 ff*4 00*6 02 80");
    bytes.extend(dimension(9_000, 1, 14, ONE_DIRECTION));
    push_fields(&mut bytes, &format!("00 00 u32:{flag} 00 00 00*6"));
    push_fields(&mut bytes, "u16:14 01 80 00*24 u16:13 01 80 00*24");
    push_fields(&mut bytes, "u16:0 u16:1 u16:1 u16:1 00*10");
    push_fields(
        &mut bytes,
        "ff fe ff 00 ff fe ff 00 ff fe ff 00 ff fe ff 00 00*310",
    );
    bytes
}

fn handle_end(bytes: &[u8]) -> Res<(usize, bool)> {
    read_with_classes(bytes, classes(), 5, Some(9_000), |reader| {
        refdimhandle(reader).map(|read| (reader.p, read.as_list().is_some()))
    })
}

#[test]
fn the_handle_of_an_own_parameter_dimension_holds_its_entity_handles() {
    for flag in [0, 1] {
        let bytes = handle(flag);
        assert_eq!(handle_end(&bytes), Ok((bytes.len(), true)), "{flag}");
    }
    assert!(matches!(handle_end(&handle(2)), Err(Stop::Bad(_))));
}

#[test]
fn the_handle_of_a_shared_parameter_dimension_ends_with_the_dimension() {
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "00*57 ff*4 00*6 02 80 u32:2 u32:747 u32:65 00*14",
    );
    push_fields(
        &mut bytes,
        "00 f64:1 f64:2 f64:3 f64:1 00 01 f64:0 f64:0 f64:1",
    );
    push_fields(&mut bytes, "00 01 00*9");
    let end = bytes.len();
    push_fields(&mut bytes, "01 80 00*24");
    assert_eq!(handle_end(&bytes), Ok((end, false)));
}

#[test]
fn an_edge_in_an_entity_list_ends_with_its_empty_handle_block() {
    for (version, tail) in [(9_000, 58), (11_000, 62)] {
        for follower in ["u16:14 01 80", "u16:1 00*6 ff fe ff 00"] {
            for (zeros, expected) in [(tail, Some(tail)), (tail - 1, None)] {
                let mut bytes = Vec::new();
                push_fields(&mut bytes, &format!("00*{zeros} {follower}"));
                read_with_classes(&bytes, classes(), 5, Some(version), |reader| {
                    assert_eq!(edge_entity_tail(reader), expected, "{version}: {follower}");
                });
            }
        }
    }
}

/// A display dimension of a length whose handle is that of an own-parameter dimension.
#[test]
fn the_value_of_a_reference_dimension_is_no_displayed_length() {
    let mut held = handle(0);
    held.truncate(held.len() - 28);
    push_fields(
        &mut held,
        &format!("u32:8 u32:16 u32:1 u32:1 f64:{VALUE} ff fe ff 00"),
    );
    read_with_classes(&held, classes(), 5, Some(9_000), |reader| {
        refdimhandle(reader).expect("the handle");
        assert_eq!(reader.handle_value, Some(VALUE));
    });

    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        "06 80 00*151 u32:0 00*105 ff fe ff 00 00*132 07 80",
    );
    bytes.extend(held);
    push_fields(&mut bytes, "00 00");
    let mut known = classes();
    known.insert(6, "moDisplayDistanceDim_c".into());
    known.insert(7, "moRefDimHandle_c".into());
    read_with_classes(&bytes, known, 8, Some(9_000), |reader| {
        let read = reader.ptr(None).expect("the display dimension");
        assert_eq!(read.class(), Some("moDisplayDistanceDim_c"));
        assert_eq!(reader.p, bytes.len());
        assert_eq!(reader.displayed, [(2, None)]);
    });
}

/// A plane entity whose face component names an earlier face, up to and with `zeros` zero bytes.
fn plane(version: u32, zeros: usize) -> Vec<u8> {
    let mut bytes = plane_component(version);
    push_fields(&mut bytes, &format!("05 00 00*{zeros}"));
    bytes
}

/// A plane entity up to its face reference.
fn plane_component(version: u32) -> Vec<u8> {
    let component = match version {
        ..11_000 => "",
        11_000..12_000 => "ff*16 00*8",
        _ => "ff*16 00*20",
    };
    let mut bytes = Vec::new();
    push_fields(
        &mut bytes,
        &format!("01 00 06 80 07 80 02 00 67 00 00*39 {component} 00"),
    );
    bytes
}

/// A plane entity whose face reference has one written hop and, with `null`, a null hop, then
/// `zeros` zero bytes and u32 `1`.
fn plane_with_face(version: u32, null: bool, zeros: usize) -> Vec<u8> {
    let mut bytes = plane_component(version);
    push_fields(&mut bytes, "08 80");
    let body = bytes.len();
    let hops = if null { 2 } else { 1 };
    push_fields(&mut bytes, &format!("u32:1 00*4 u32:{hops} 00*26"));
    bytes[body + header::MARKER..][..header::MARKER_VALUE.len()]
        .copy_from_slice(&header::MARKER_VALUE);
    push_fields(&mut bytes, "09 80 0a 80 00*6");
    if null {
        push_fields(&mut bytes, "00 00");
    }
    push_fields(&mut bytes, &format!("00*{zeros} u32:1"));
    bytes
}

#[test]
fn a_null_last_hop_of_a_plane_entity_is_part_of_its_zero_bytes() {
    let left = |version, null, zeros| {
        let bytes = plane_with_face(version, null, zeros);
        let mut known = classes();
        known.insert(6, "moCompFace_c".into());
        known.insert(7, "moUnitComponent_c".into());
        known.insert(8, "moFaceRef_c".into());
        known.insert(9, "moSurfaceIdRep_c".into());
        known.insert(10, "sgPGMSectionHandles_c".into());
        read_with_classes(&bytes, known, 11, Some(version), |reader| {
            plane_entity(reader).map(|_| bytes.len() - reader.p)
        })
    };
    for (version, zeros) in [(9_000, 12), (11_000, 16)] {
        assert_eq!(left(version, false, zeros), Ok(4), "{version}");
        assert_eq!(left(version, true, zeros - 2), Ok(4), "{version}");
        let short = left(version, true, zeros - 3);
        assert!(matches!(short, Err(Stop::Bad(_))), "{version}: {short:?}");
    }
    assert_eq!(left(14_000, false, 16), Ok(4));
    let unknown = left(14_000, true, 10);
    assert!(matches!(unknown, Err(Stop::Bad(_))), "{unknown:?}");
}

#[test]
fn a_plane_entity_ends_with_the_zero_bytes_that_its_face_reference_leaves() {
    let read = |version, bytes: &[u8]| {
        let mut known = classes();
        known.insert(6, "moCompFace_c".into());
        known.insert(7, "moUnitComponent_c".into());
        read_with_classes(bytes, known, 8, Some(version), |reader| {
            plane_entity(reader).map(|_| reader.p)
        })
    };
    for (version, zeros) in [(9_000, 0), (11_000, 4), (14_000, 8)] {
        let bytes = plane(version, zeros);
        assert_eq!(read(version, &bytes), Ok(bytes.len()), "{version}");
        if let Some(fewer) = zeros.checked_sub(1) {
            let mut short = plane(version, fewer);
            push_fields(&mut short, "u32:1");
            let end = read(version, &short);
            assert!(matches!(end, Err(Stop::Bad(_))), "{version}: {end:?}");
        }
    }
}

#[test]
fn a_plane_entity_opens_with_the_word_1() {
    let end = read_with(&[2, 0, 0, 0], Some(9_000), |reader| {
        plane_entity(reader).map(|_| reader.p)
    });
    assert!(matches!(end, Err(Stop::Bad(_))), "{end:?}");
}
