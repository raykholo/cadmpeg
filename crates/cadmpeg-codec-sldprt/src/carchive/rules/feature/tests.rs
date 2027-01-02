//! Byte-level tests of the feature rules.

mod bend_table;
mod fillet_entries;
mod long_strings;
mod loop_components;
mod modeled_thread;
mod passed_bytes;
mod plane_geometry;
mod point_references;
mod reference_dimension;
mod shell;
mod stated_counts;
mod surface_extension;

mod bounding_box_bodies;
mod cut_list;
mod display_objects;
mod entity_groups;
mod table_pattern;

#[test]
fn a_temporary_axis_reference_names_the_feature_of_its_component() {
    use super::pattern;
    use crate::carchive::reader::{Ptr, V};

    let object = |class: &str, value| Ptr::Obj {
        class: class.into(),
        value,
    };
    let feature = || object("moCompBodyFeature_c", V::map([("fid", V::from(33_u32))]));
    let axis = |value| pattern::turned_axis(&object("moTempAxisRef_w", value));
    let named = Some(crate::carchive::reader::WalkedEntity::Axis(33));
    assert_eq!(axis(V::from(feature())), named);
    let placed = V::List(vec![V::from(feature()), V::None]);
    assert_eq!(axis(placed), named);
    let face = object("moCompFace_c", V::None);
    assert_eq!(axis(V::from(face)), None);
    assert_eq!(pattern::turned_axis(&feature()), None);
}

/// A component in a context names a feature of another part.
#[test]
fn a_temporary_axis_in_a_context_names_no_feature_of_the_part() {
    use super::pattern;
    use crate::carchive::reader::{Ptr, Trace, V};

    let feature = Ptr::Obj {
        class: "moCompBodyFeature_c".into(),
        value: V::map([("fid", V::from(8_u32))]),
    };
    let axis = Ptr::Obj {
        class: "moTempAxisRef_w".into(),
        value: V::from(feature),
    };
    crate::test_support::carchive::read_with(&[0; 64], None, |reader| {
        for (class, at, known) in [
            ("moContextChainComponent_c", 4, true),
            ("moUnitComponent_c", 12, true),
            ("moContextChainComponent_c", 14, false),
        ] {
            reader.trace.push(Trace {
                class: class.into(),
                body: at + 2,
                at,
            });
            let named = pattern::own_turned_axis(reader, 10, &axis);
            assert_eq!(named.is_some(), known);
        }
    });
}

#[test]
fn an_imported_graphics_feature_holds_its_mesh() {
    use super::note_imported_mesh;
    use crate::carchive::reader::{MeshSource, V};

    crate::test_support::carchive::read_with(&[0; 8], None, |reader| {
        note_imported_mesh(reader, &V::map([("oid", V::from(26_u32))]));
        note_imported_mesh(reader, &V::None);
        assert_eq!(reader.mesh_sources, [(26, MeshSource::Held)]);
    });
}

#[test]
fn the_seeds_of_a_fill_pattern_are_its_first_list() {
    use super::{is_empty_list, seed_list};
    use crate::carchive::reader::{Ptr, V};

    let object = |class: &str, entries: usize| Ptr::Obj {
        class: class.into(),
        value: V::List(vec![V::None; entries]),
    };
    let parts = [
        object("moPMarkRecord_c", 7),
        object("suObList", 1),
        object("suObList", 0),
    ];
    assert_eq!(seed_list(&parts), Some(&parts[1]));
    assert_eq!(seed_list(&parts[..1]), None);
    assert!(!is_empty_list(&parts[1]));
    assert!(is_empty_list(&parts[2]));
}

/// The dimensions after the reference that gives the direction are those of the layout.
#[test]
fn the_size_of_a_seed_stands_before_the_references_of_a_fill_pattern() {
    use super::before_references;
    use crate::carchive::reader::{Ptr, V};

    let list = Ptr::Obj {
        class: "suObList".into(),
        value: V::List(Vec::new()),
    };
    let line = Ptr::Ref {
        index: 7,
        class: Some("moLineRef_w".into()),
    };
    assert!(before_references(std::slice::from_ref(&list)));
    assert!(!before_references(&[list, line]));
}

#[test]
fn class_declaration_queries_reject_invalid_schema_words() {
    use super::{class_bytes_at, class_name_at, isclass};
    use crate::carchive::rules::refs::hop_at;
    use crate::test_support::carchive::read_with;

    let invalid = b"\xff\xff\xff\xff\x0c\x00moCompEdge_c";
    read_with(invalid, None, |reader| {
        assert_eq!(class_bytes_at(reader, 0), Ok(None));
        assert_eq!(class_name_at(reader, 0), Ok(None));
        assert_eq!(isclass(reader, 0, &["moCompEdge_c"]), Ok(false));
        assert!(!hop_at(reader, 0));
    });
}

#[test]
fn detailcabinet_short_tail_keeps_stream_version_and_records_assumption() {
    use super::detailcabinet;
    use crate::test_support::carchive::{
        named_feature_object, read_with_classes, AFTER_NAMED_OBJECT,
    };
    use std::collections::HashMap;

    for extra_zeros in [0_usize, 4] {
        let mut bytes = named_feature_object(true, true);
        bytes.truncate(bytes.len() - AFTER_NAMED_OBJECT.len());
        bytes.extend(vec![0; extra_zeros]);
        bytes.extend_from_slice(&1_u16.to_le_bytes());
        bytes.extend_from_slice(&0_u16.to_le_bytes());
        bytes.extend_from_slice(&0.5_f64.to_le_bytes());
        bytes.extend_from_slice(&1.5_f64.to_le_bytes());
        bytes.extend_from_slice(&[0; 10]);
        let classes = HashMap::from([(1, "moNodeName_c".into())]);
        read_with_classes(&bytes, classes, 2, Some(17_000), |reader| {
            detailcabinet(reader).expect("detailcabinet succeeds");
            assert_eq!(reader.ver, Some(17_000));
            if extra_zeros == 0 {
                assert!(
                    reader
                        .layout_assumptions
                        .iter()
                        .any(|note| note.contains("assume feature block tail length 64")),
                    "{:?}",
                    reader.layout_assumptions
                );
            } else {
                assert!(
                    reader.layout_assumptions.is_empty(),
                    "{:?}",
                    reader.layout_assumptions
                );
            }
        });
    }
}

#[test]
fn scale_tail_records_scaled_body_ids() {
    use super::scale_tail;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    let mut bytes = Vec::new();
    bytes.extend_from_slice(&1_u32.to_le_bytes());
    for factor in [2.0_f64, 2.0, 2.0] {
        bytes.extend_from_slice(&factor.to_le_bytes());
    }
    bytes.extend_from_slice(&0_u32.to_le_bytes()); // Centroid
    bytes.extend_from_slice(&0_u16.to_le_bytes()); // zero
    bytes.extend_from_slice(&1_u16.to_le_bytes()); // 1 body
    push_fields(&mut bytes, "00 00 u32:1 u32:42");
    read_with_classes(&bytes, HashMap::new(), 2, Some(17_000), |reader| {
        scale_tail(reader, Some("Scale1")).expect("scale tail");
        assert_eq!(reader.scale_tails.len(), 1);
        assert_eq!(reader.scale_tails[0].scale.bodies, Some(vec![42]));
    });
}

#[test]
fn a_scale_with_no_body_can_end_at_its_body_count() {
    use super::scale_tail;
    use crate::test_support::carchive::read_with_classes;
    use std::collections::HashMap;

    let tail = |after: &[u8]| {
        let mut bytes = 1_u32.to_le_bytes().to_vec();
        for factor in [2.0_f64, 2.0, 2.0] {
            bytes.extend_from_slice(&factor.to_le_bytes());
        }
        bytes.extend([0; 8]); // the centroid, zero and no body
        bytes.extend_from_slice(after);
        bytes
    };
    let classes = || HashMap::from([(1, "moScale_c".into())]);
    // The next object, the end of the stream, and an empty list of identifiers that ends it.
    for (after, left) in [(&[1, 0x80][..], 2), (&[][..], 0), (&[0; 4][..], 0)] {
        let bytes = tail(after);
        read_with_classes(&bytes, classes(), 2, None, |reader| {
            scale_tail(reader, Some("Scale1")).expect("scale tail");
            assert_eq!(reader.len() - reader.p, left, "{after:?}");
            assert_eq!(reader.scale_tails.len(), 1);
            assert_eq!(reader.scale_tails[0].scale.bodies, None);
        });
    }
    // Neither an object nor a list.
    let bytes = tail(&[0xff; 4]);
    read_with_classes(&bytes, classes(), 2, None, |reader| {
        assert!(scale_tail(reader, Some("Scale1")).is_err());
    });
}

#[test]
fn a_thin_specification_keeps_its_wall_type_and_whether_it_displays_its_caps() {
    use super::thinspec;
    use crate::test_support::carchive::read_with_classes;
    use std::collections::HashMap;

    for wall in 0..4_u32 {
        for (thickness, caps) in [(0.0_f64, true), (0.0, false), (0.007, true)] {
            let mut bytes = vec![0; 4];
            bytes.extend_from_slice(&6_u32.to_le_bytes());
            bytes.extend_from_slice(&thickness.to_le_bytes());
            bytes.extend_from_slice(&0.0_f64.to_le_bytes());
            bytes.extend_from_slice(&wall.to_le_bytes());
            bytes.extend_from_slice(&0_u32.to_le_bytes());
            let display: u16 = if caps { 5 } else { 0 };
            bytes.extend_from_slice(&display.to_le_bytes());
            bytes.extend_from_slice(&[0; 12]);
            read_with_classes(&bytes, HashMap::new(), 9, None, |reader| {
                thinspec(reader).expect("a thin specification");
                assert_eq!(reader.p, bytes.len());
                assert_eq!(reader.thin_walls, [(0, wall)]);
                assert_eq!(reader.wall_caps, if caps { vec![0] } else { Vec::new() });
            });
        }
    }
}

#[test]
fn scale_tail_records_nothing_for_an_unstated_factor() {
    use super::scale_tail;
    use crate::test_support::carchive::read_with_classes;
    use cadmpeg_test_support::bytes::push_fields;
    use std::collections::HashMap;

    for unstated in [0.0_f64, f64::NAN] {
        let mut bytes = Vec::new();
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        for factor in [2.0, unstated, 2.0] {
            bytes.extend_from_slice(&factor.to_le_bytes());
        }
        bytes.extend_from_slice(&0_u32.to_le_bytes());
        bytes.extend_from_slice(&0_u16.to_le_bytes());
        bytes.extend_from_slice(&1_u16.to_le_bytes());
        push_fields(&mut bytes, "00 00 u32:1 u32:42");
        read_with_classes(&bytes, HashMap::new(), 2, Some(17_000), |reader| {
            scale_tail(reader, Some("Scale1")).expect("scale tail");
            assert!(reader.scale_tails.is_empty());
        });
    }
}

#[test]
fn a_radius_between_the_ends_of_an_edge_is_kept_with_its_edge_and_its_point() {
    use crate::carchive::reader::RadiusForm;

    let read = |gap: usize, point: u8, value: f64| {
        // The dimension (null), the edge (object 7), zero bytes, the point (object 8), u32 0 and
        // two f64.
        let mut bytes = vec![0, 0, 7, 0];
        bytes.extend(vec![0; gap]);
        bytes.extend([point, 0, 0, 0, 0, 0]);
        bytes.extend([value, 0.25].map(f64::to_le_bytes).concat());
        crate::test_support::carchive::read_with(&bytes, None, |reader| {
            reader.open.push(("pointRadiusObject_c".into(), 0));
            reader.objs.insert(7, "moCompEdge_c".into());
            reader.objs.insert(8, "moPointRef_w".into());
            let read = super::fillet_tail::pointradius(reader).is_ok();
            let forms: Vec<_> = reader.edge_radii.iter().map(|size| size.form).collect();
            (read, reader.p, forms)
        })
    };
    let between = vec![RadiusForm::Between];
    assert_eq!(read(66, 8, 0.5), (true, 92, between));
    assert!(!read(64, 8, 0.5).0);
    assert!(!read(66, 8, f64::NAN).0);
}

/// `docs/formats/sldprt.md` §2.3: the objects between the lists and the `ff` block of a fillet. The
/// class tag of the face has `81` as its first byte; with the zero byte before it, it reads as the
/// tag of another class.
#[test]
fn a_zero_byte_before_the_face_of_a_fillet_is_no_part_of_its_class_tag() {
    use super::fillet_tail::next_fillet_object;
    use std::collections::HashMap;
    let next = |tag: [u8; 2]| {
        let bytes = [&[0; 12][..], &tag, &[0; 20][..], &[0xff; 8][..]].concat();
        let known = HashMap::from([(0x181, "moCompFace_c".into()), (0x100, "moFR_c".into())]);
        crate::test_support::carchive::read_with_classes(&bytes, known, 0x200, None, |reader| {
            next_fillet_object(reader, 1..bytes.len())
        })
    };
    assert_eq!(next([0x81, 0x81]), Some(12));
    assert_eq!(next([0x00, 0x81]), Some(12));
    assert_eq!(next([0x00, 0x00]), Some(34));
}

/// `docs/formats/sldprt.md` §2.3: an empty mark record before the data header of a hole, with and
/// without its range. The range is taken only where the data header follows it.
#[test]
fn the_data_header_of_a_hole_can_follow_the_range_of_an_empty_mark() {
    use super::hole_data::skip_empty_mark_range;
    const HEADER: &str = "u32:2 00 00 f64:0 u32:1 ff fe ff 00";
    for (fields, end) in [
        (format!("00*62 {HEADER}"), 62),
        (format!("00*28 u32:17000 00*30 {HEADER}"), 62),
        (HEADER.to_owned(), 0),
        (format!("00*61 01 {HEADER}"), 0),
        (format!("00*58 {HEADER} 00*8"), 0),
    ] {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, &fields);
        let read = crate::test_support::carchive::read_with(&bytes, Some(12_000), |reader| {
            skip_empty_mark_range(reader);
            reader.p
        });
        assert_eq!(read, end, "{fields}");
    }
}

/// `docs/formats/sldprt.md` §2.3: the face form of a hole's data record after an empty mark record.
#[test]
fn the_face_form_of_a_hole_can_follow_the_range_of_an_empty_mark() {
    use super::hole_data::skip_empty_mark_range;
    let classes = [(1, "moSingleFaceRef_w".into()), (2, "moCompEdge_c".into())];
    for (fields, end) in [
        ("00*62 u32:0 01 80 00*40", 62),
        ("00*62 u32:0 02 80 00*40", 0),
        ("00*62 u32:12 01 80 00*40", 0),
        ("00*60 u32:0 01 80 00*40", 0),
    ] {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        let read = crate::test_support::carchive::read_with_classes(
            &bytes,
            classes.clone().into(),
            3,
            Some(19_000),
            |reader| {
                skip_empty_mark_range(reader);
                reader.p
            },
        );
        assert_eq!(read, end, "{fields}");
    }
}

/// `docs/formats/sldprt.md` §2.3: the u32 `0` of a face form behind the ten zero bytes that close a
/// mark record below `swVersion` 7000.
#[test]
fn the_face_form_of_an_early_hole_keeps_its_zero_behind_a_mark_record() {
    use super::hole_data::face_form_start;
    let classes = [(1, "moSingleFaceRef_w".into()), (2, "moCompEdge_c".into())];
    for (version, fields, at, start) in [
        (6_000, "00*14 01 80 00*40", 14, Some(10)),
        (6_000, "00*14 01 80 00*40", 10, Some(10)),
        (7_000, "00*14 01 80 00*40", 14, None),
        (7_000, "00*14 01 80 00*40", 10, Some(10)),
        (6_000, "00*14 02 80 00*40", 14, None),
        (6_000, "00*10 u32:3 01 80 00*40", 14, None),
    ] {
        let mut bytes = Vec::new();
        cadmpeg_test_support::bytes::push_fields(&mut bytes, fields);
        let read = crate::test_support::carchive::read_with_classes(
            &bytes,
            classes.clone().into(),
            3,
            Some(version),
            |reader| {
                reader.p = at;
                face_form_start(reader)
            },
        );
        assert_eq!(read, start, "{version}: {fields} at {at}");
    }
}

/// `docs/formats/sldprt.md` §2.3: the next object behind the values of a framed feature. The zero
/// byte before a face component is no part of its class tag.
#[test]
fn a_zero_byte_before_a_component_is_no_part_of_its_class_tag() {
    use super::next_object_within;
    use std::collections::HashMap;
    let known = HashMap::from([
        (0x181, "moCompFace_c".into()),
        (0x100, "moDirectionLight_c".into()),
        (0xba, "moUnitComponent_c".into()),
    ]);
    let bytes = [&[0; 12][..], &[0x81, 0x81, 0xba, 0x80], &[0; 20][..]].concat();
    crate::test_support::carchive::read_with_classes(&bytes, known, 0x200, None, |reader| {
        assert_eq!(next_object_within(reader, 0, 30), Ok(Some(12)));
    });
}

/// The values of a cylinder reference can follow twelve zero bytes behind the version of a
/// two-handle block, of which the block's own reading takes eight.
#[test]
fn a_reference_steps_over_four_more_zero_bytes_only_before_its_whole_values() {
    const VALUES: usize = 11;
    let stepped = |lead: usize, values: usize, first: f64| {
        let mut bytes = vec![0; lead];
        bytes.extend(first.to_le_bytes());
        bytes.extend((1..values).flat_map(|_| 0.25_f64.to_le_bytes()));
        bytes.extend([0, 0]);
        bytes.extend(b"\xff\xff\x01\x00\x06\x00moFR_c");
        bytes.extend([0; 8]);
        crate::test_support::carchive::read_with(&bytes, None, |reader| {
            super::find_reference_values(reader, VALUES);
            reader.p
        })
    };
    assert_eq!(stepped(4, VALUES, 0.5), 4);
    assert_eq!(stepped(0, VALUES, 0.5), 0);
    // A first value of zero is no gap, and neither are four zero bytes before other values.
    assert_eq!(stepped(0, VALUES, 0.0), 0);
    assert_eq!(stepped(4, VALUES - 1, 0.5), 0);
}

/// An early file writes no zero bytes behind the version of a two-handle block. A first value of
/// zero is then no part of the block.
#[test]
fn an_early_reference_starts_at_a_first_value_of_zero() {
    const VALUES: usize = 11;
    let mut bytes = vec![0; 8];
    bytes.extend((1..VALUES).flat_map(|_| 0.25_f64.to_le_bytes()));
    bytes.extend([0, 0]);
    bytes.extend(b"\xff\xff\x01\x00\x06\x00moFR_c");
    bytes.extend([0; 8]);
    for (version, start) in [(Some(6000), 0), (None, 8)] {
        let found = crate::test_support::carchive::read_with(&bytes, version, |reader| {
            reader.p = 8;
            super::find_reference_values(reader, VALUES);
            reader.p
        });
        assert_eq!(found, start);
    }
}
