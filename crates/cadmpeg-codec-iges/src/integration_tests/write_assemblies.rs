// SPDX-License-Identifier: Apache-2.0
//! Assembly membership and placement through the public writer and reader.

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::examples::unit_cube;
use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::products::{ExternalDocument, Occurrence, ProductDefinition, Storage};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::unknown::part::record_unreadable_kind;
use cadmpeg_ir::CadIr;
use cadmpeg_measure::report::RowPlacement;
use cadmpeg_measure::test_support::round_trip::measured;
use cadmpeg_measure::value::Quantity;
use serde_json::Value;

use crate::loss::IgesLossCode;
use crate::test_support::{assert_valid_model, decode, plan_at};
use crate::IgesVersion;

fn definition_id(key: &str) -> ProductDefinitionId {
    format!("test:model:product-definition#{key}")
        .try_into()
        .unwrap()
}

fn occurrence_id(key: &str) -> OccurrenceId {
    format!("test:model:occurrence#{key}").try_into().unwrap()
}

fn occurrence(key: &str, prototype: &str, rows: [[f64; 4]; 3]) -> Occurrence {
    Occurrence::new(
        occurrence_id(key),
        definition_id(prototype),
        Transform::affine(rows),
    )
}

fn assembly() -> CadIr {
    let mut ir = unit_cube().unwrap();
    let mut part = ProductDefinition::new(definition_id("part"), Storage::Embedded);
    part.source_name = Some("shared part".into());
    part.bodies = vec![ir.geometry.bodies[0].id.clone()];
    let mut parent = ProductDefinition::new(definition_id("parent"), Storage::Embedded);
    parent.source_name = Some("parent".into());
    parent.occurrences = vec![occurrence_id("turned"), occurrence_id("shifted")];
    let mut root = ProductDefinition::root(definition_id("root"), ExternalDocument::default());
    root.occurrences = vec![occurrence_id("parent"), occurrence_id("mirrored")];
    ir.model.product_definitions = vec![root, parent, part];
    ir.model.occurrences = vec![
        occurrence(
            "parent",
            "parent",
            [[0., -1., 0., 10.], [1., 0., 0., 20.], [0., 0., 1., 0.]],
        ),
        occurrence(
            "turned",
            "part",
            [[0., -2., 0., 2.], [2., 0., 0., 3.], [0., 0., 2., 0.]],
        ),
        occurrence(
            "shifted",
            "part",
            [[1., 0., 0., 5.], [0., 1., 0., 0.], [0., 0., 1., 0.]],
        ),
        occurrence(
            "mirrored",
            "part",
            [[-1., 0., 0., -30.], [0., 1., 0., 40.], [0., 0., 1., 0.]],
        ),
    ];
    ir
}

fn written(ir: &CadIr, version: IgesVersion) -> (Vec<u8>, Vec<LossNote>, DecodeResult) {
    let plan = plan_at(version, ir, None).unwrap();
    let mut bytes = Vec::new();
    let report = plan.write_to(&mut bytes).unwrap();
    let read = decode(bytes.clone());
    (bytes, report.losses, read)
}

fn arena(read: &DecodeResult, name: &str) -> Vec<Value> {
    read.ir().native.namespace_any("iges").unwrap().arenas()[name]
        .iter()
        .map(|record| {
            let mut fields = record.fields().unwrap();
            fields.insert("id".into(), record.id().into());
            Value::Object(fields)
        })
        .collect()
}

fn rows(value: &Value) -> [[f64; 4]; 3] {
    std::array::from_fn(|i| std::array::from_fn(|j| value[i][j].as_f64().unwrap()))
}

fn close(actual: f64, expected: f64) {
    assert!((actual - expected).abs() < 1.0e-8, "{actual} != {expected}");
}

#[test]
fn two_levels_three_uses_and_a_mirror_keep_world_places_and_volumes() {
    let ir = assembly();
    let (_, losses, read) = written(&ir, IgesVersion::V5_3);
    assert_valid_model(read.ir());
    assert_eq!(
        losses
            .iter()
            .filter(|l| l.code == IgesLossCode::WriterOccurrenceFlattened.kind())
            .count(),
        1
    );
    assert_eq!(arena(&read, "subfigure_definitions").len(), 2);
    assert_eq!(arena(&read, "subfigure_instances").len(), 3);
    let leaves = arena(&read, "product_occurrences")
        .into_iter()
        .filter(|record| !record["member"].is_null())
        .collect::<Vec<_>>();
    assert_eq!(leaves.len(), 2);
    let mut frames = leaves
        .iter()
        .map(|leaf| rows(&leaf["world_transform"]))
        .collect::<Vec<_>>();
    frames.sort_by(|a, b| a[0][3].total_cmp(&b[0][3]));
    let expected = [
        [[-2., 0., 0., 7.], [0., -2., 0., 22.], [0., 0., 2., 0.]],
        [[0., -1., 0., 10.], [1., 0., 0., 25.], [0., 0., 1., 0.]],
    ];
    for (actual, expected) in frames.iter().zip(expected) {
        for (actual, expected) in actual.iter().flatten().zip(expected.iter().flatten()) {
            close(*actual, *expected);
        }
    }
    let transformed = Transform::affine(frames[0])
        .unwrap()
        .apply_point(Point3::new(10., 0., 0.))
        .unwrap();
    close(transformed.get().x, -13.);
    close(transformed.get().y, 22.);
    let mirror = read
        .ir()
        .geometry
        .bodies
        .iter()
        .filter_map(|body| body.transform)
        .find(|transform| transform.orientation().is_some_and(|d| d < 0.))
        .unwrap();
    let origin = mirror.apply_point(Point3::new(0., 0., 0.)).unwrap();
    close(origin.get().x, -30.);
    close(origin.get().y, 40.);
    let measures = measured("assembly bodies", read.ir()).unwrap();
    assert_eq!(measures.bodies().len(), 2);
    for body in measures.bodies() {
        let volume = body.volume().as_ref().and_then(Quantity::measured).unwrap();
        close(volume.value().value.get(), 1000.);
    }
    let reused_volume = frames
        .iter()
        .map(|frame| {
            (frame[0][0] * (frame[1][1] * frame[2][2] - frame[1][2] * frame[2][1])
                - frame[0][1] * (frame[1][0] * frame[2][2] - frame[1][2] * frame[2][0])
                + frame[0][2] * (frame[1][0] * frame[2][1] - frame[1][1] * frame[2][0]))
                .abs()
                * 1000.
        })
        .sum::<f64>();
    close(reused_volume + 1000., 10_000.);
}

#[test]
fn subfigures_have_canonical_status_depth_and_member_ownership_at_every_target() {
    for version in IgesVersion::ALL {
        let mut ir = assembly();
        ir.model
            .occurrences
            .retain(|item| item.id != occurrence_id("mirrored"));
        ir.model.product_definitions[0].occurrences.pop();
        let (_, _, read) = written(&ir, version);
        assert_valid_model(read.ir());
        let refused = [
            IgesLossCode::DirectoryMetadataNoncanonical.kind(),
            IgesLossCode::EntityOutsideEnvelope.kind(),
            record_unreadable_kind(),
        ];
        assert!(!read
            .report()
            .losses
            .iter()
            .any(|loss| refused.contains(&loss.code)));
        let definitions = arena(&read, "subfigure_definitions");
        assert_eq!(definitions.len(), 2);
        // A version without Type 186 states the cube as its six faces.
        let cube = match version {
            IgesVersion::V4_0 | IgesVersion::V5_0 => 6,
            _ => 1,
        };
        for (name, depth, members) in [(b"shared part".as_slice(), 0, cube), (b"parent", 1, 2)] {
            let name = cadmpeg_ir::native::bytes::NativeBytes::from(name).to_string();
            let definition = definitions
                .iter()
                .find(|definition| definition["name"] == name)
                .unwrap();
            assert_eq!(definition["depth"], depth);
            assert_eq!(definition["members"].as_array().unwrap().len(), members);
        }
        let entities = arena(&read, "entities");
        for definition in &definitions {
            let entry = entities
                .iter()
                .find(|e| e["id"] == definition["source_entity"])
                .unwrap();
            assert_eq!(entry["use_flag"], 2);
            assert_eq!(entry["subordinate_status"], 0);
            assert_eq!(entry["hierarchy_status"], 0);
            if version == IgesVersion::V4_0 {
                assert_eq!(entry["line_font"], 1);
            }
            for member in definition["members"].as_array().unwrap() {
                let entry = entities
                    .iter()
                    .find(|entry| entry["id"] == *member)
                    .unwrap();
                assert_eq!(entry["subordinate_status"], 1);
            }
        }
        assert_eq!(arena(&read, "subfigure_instances").len(), 3);
    }
}

#[test]
fn hidden_occurrences_are_blank_and_ascii_names_are_kept() {
    let mut ir = assembly();
    ir.model.occurrences[0].visible = Some(false);
    ir.model.occurrences[0].name = Some("parent placement".into());
    ir.model.occurrences[1].excluded_from_bom = Some(true);
    ir.model.product_definitions[2].source_name = Some("pi=\u{3c0}".into());
    let (_, losses, read) = written(&ir, IgesVersion::V5_3);
    assert!(losses
        .iter()
        .any(|l| l.code == IgesLossCode::WriterAssemblyNameNotRepresented.kind()));
    assert!(losses
        .iter()
        .any(|l| l.code == IgesLossCode::WriterProductMetadataNotRepresented.kind()));
    let instances = arena(&read, "entities")
        .into_iter()
        .filter(|e| e["entity_type"] == 408)
        .collect::<Vec<_>>();
    assert_eq!(
        instances.iter().filter(|e| e["blank_status"] == 1).count(),
        1
    );
    assert!(arena(&read, "properties")
        .iter()
        .any(|p| p["property_kind"] == "name"
            && p["value"]
                == cadmpeg_ir::native::bytes::NativeBytes::<&[u8]>::from(b"parent placement")
                    .to_string()));
}

type Change = Box<dyn Fn(&mut CadIr)>;

#[test]
fn suppressed_occurrences_and_what_only_they_place_are_omitted() {
    // The occurrences that the file holds, and the definitions, where one
    // occurrence of the assembly is suppressed or one definition is inactive.
    fn suppress(key: &'static str) -> Change {
        Box::new(move |ir| {
            let id = occurrence_id(key);
            let mut occurrences = ir.model.occurrences.iter_mut();
            let occurrence = occurrences.find(|item| item.id == id).unwrap();
            occurrence.suppressed = Some(true);
        })
    }
    let cases: [(Change, usize, usize, usize); 4] = [
        (suppress("turned"), 2, 2, 1),
        (suppress("mirrored"), 3, 2, 1),
        (suppress("parent"), 0, 0, 1),
        (
            Box::new(|ir| ir.model.product_definitions[2].active = Some(false)),
            1,
            1,
            3,
        ),
    ];
    for (index, (change, instances, definitions, omitted)) in cases.iter().enumerate() {
        let mut ir = assembly();
        change(&mut ir);
        let (_, losses, read) = written(&ir, IgesVersion::V5_3);
        assert_valid_model(read.ir());
        assert_eq!(
            arena(&read, "subfigure_instances").len(),
            *instances,
            "{index}"
        );
        assert_eq!(
            arena(&read, "subfigure_definitions").len(),
            *definitions,
            "{index}"
        );
        let count = losses
            .iter()
            .filter(|loss| loss.code == IgesLossCode::WriterSuppressedOccurrenceOmitted.kind())
            .count();
        assert_eq!(count, *omitted, "{index}: {losses:#?}");
    }
}

#[test]
fn nonuniform_scale_and_shear_are_written_in_place_and_overflow_is_charged() {
    for transform in [
        [[2., 0., 0., 10.], [0., 3., 0., 20.], [0., 0., 4., 30.]],
        [[1., 1., 0., 10.], [0., 1., 0., 20.], [0., 0., 1., 30.]],
        [[f64::MAX, 0., 0., 0.], [0., 1., 0., 0.], [0., 0., 1., 0.]],
    ] {
        let mut ir = assembly();
        ir.model.occurrences[3].transform = Transform::affine(transform);
        let (_, losses, read) = written(&ir, IgesVersion::V5_3);
        assert_valid_model(read.ir());
        assert!(losses
            .iter()
            .any(|l| l.code == IgesLossCode::WriterOccurrenceFlattened.kind()));
        if transform[0][0] == f64::MAX {
            assert!(losses
                .iter()
                .any(|l| l.code == IgesLossCode::WriterBodyOmitted.kind()
                    || l.code == IgesLossCode::WriterFaceOmitted.kind()));
        } else {
            let measures = measured("placed bodies", read.ir()).unwrap();
            let expected = if transform[0][0] == 2. {
                24_000.
            } else {
                1000.
            };
            assert!(measures.bodies().iter().any(|body| body
                .volume()
                .as_ref()
                .and_then(Quantity::measured)
                .is_some_and(|v| (v.value().value.get() - expected).abs() < 1.0e-7)));
        }
    }
}

#[test]
fn a_single_definition_without_occurrences_has_identical_geometry_cards() {
    let ir = unit_cube().unwrap();
    let (before, _, read) = written(&ir, IgesVersion::V5_3);
    assert!(arena(&read, "subfigure_definitions").is_empty());
    let mut without_definition = ir.clone();
    without_definition.model.product_definitions.clear();
    let (after, _, _) = written(&without_definition, IgesVersion::V5_3);
    let geometry_cards = |bytes: &[u8]| {
        bytes
            .split(|b| *b == b'\n')
            .filter(|line| {
                line.get(72)
                    .is_some_and(|section| matches!(section, b'D' | b'P'))
            })
            .map(<[u8]>::to_vec)
            .collect::<Vec<_>>()
    };
    assert_eq!(geometry_cards(&before), geometry_cards(&after));
}

#[test]
fn finite_transforms_whose_composition_overflows_omit_the_occurrence_body() {
    let mut ir = assembly();
    ir.geometry.bodies[0].transform =
        Transform::affine([[1., 0., 0., f64::MAX], [0., 1., 0., 0.], [0., 0., 1., 0.]]);
    ir.model.occurrences[3].transform =
        Transform::affine([[2., 0., 0., f64::MAX], [0., 1., 0., 0.], [0., 0., 1., 0.]]);
    let (_, losses, _) = written(&ir, IgesVersion::V5_3);
    assert!(losses
        .iter()
        .any(|loss| loss.code == IgesLossCode::WriterOccurrenceOmitted.kind()));
}

#[test]
fn root_bodies_stay_independent_beside_instances() {
    let mut ir = unit_cube().unwrap();
    ir.model.product_definitions[0]
        .occurrences
        .push(occurrence_id("empty"));
    ir.model.product_definitions.push(ProductDefinition::new(
        definition_id("empty"),
        Storage::Embedded,
    ));
    ir.model.occurrences.push(Occurrence::new(
        occurrence_id("empty"),
        definition_id("empty"),
        None,
    ));
    let (_, _, read) = written(&ir, IgesVersion::V5_3);
    assert_valid_model(read.ir());
    assert_eq!(arena(&read, "subfigure_definitions").len(), 1);
    let entities = arena(&read, "entities");
    let body = entities
        .iter()
        .find(|entity| entity["entity_type"] == 186)
        .unwrap();
    assert_eq!(body["subordinate_status"], 0);
    let instance = entities
        .iter()
        .find(|entity| entity["entity_type"] == 408)
        .unwrap();
    assert_eq!(instance["subordinate_status"], 0);
}

#[test]
fn definition_hollerith_names_keep_spaces_delimiters_and_pointer_like_text() {
    let mut ir = assembly();
    let name = "  ,;@R999999@ part  ";
    ir.model.product_definitions[2].source_name = Some(name.into());
    let (_, _, read) = written(&ir, IgesVersion::V5_3);
    assert_eq!(
        arena(&read, "subfigure_definitions")[0]["name"],
        cadmpeg_ir::native::bytes::NativeBytes::<&[u8]>::from(name.as_bytes()).to_string()
    );
}

#[test]
fn flattened_children_reduce_the_emitted_definition_depth() {
    let mut ir = assembly();
    ir.model.product_definitions[1].occurrences = vec![occurrence_id("turned")];
    ir.model
        .occurrences
        .retain(|item| item.id != occurrence_id("shifted"));
    let turned = ir
        .model
        .occurrences
        .iter_mut()
        .find(|item| item.id == occurrence_id("turned"))
        .unwrap();
    turned.transform = Transform::affine([[-1., 0., 0., 2.], [0., 1., 0., 3.], [0., 0., 1., 0.]]);
    let (_, _, read) = written(&ir, IgesVersion::V5_3);
    let definitions = arena(&read, "subfigure_definitions");
    // The part has no instance left, thus no definition.
    assert_eq!(definitions.len(), 1);
    assert!(definitions
        .iter()
        .all(|definition| definition["depth"] == 0));
}

#[test]
fn read_subfigures_own_one_block_and_measure_both_placed_volumes() {
    use cadmpeg_measure::test_support::round_trip::measured_selection;
    use cadmpeg_measure::Selection;

    let mut ir = unit_cube().unwrap();
    let mut block = ProductDefinition::new(definition_id("block"), Storage::Embedded);
    block.source_name = Some("Block".into());
    block.bodies = vec![ir.geometry.bodies[0].id.clone()];
    let mut root = ProductDefinition::root(definition_id("root"), ExternalDocument::default());
    root.occurrences = vec![occurrence_id("first"), occurrence_id("second")];
    ir.model.product_definitions = vec![root, block];
    ir.model.occurrences = vec![
        occurrence(
            "first",
            "block",
            [[1., 0., 0., 0.], [0., 1., 0., 0.], [0., 0., 1., 0.]],
        ),
        occurrence(
            "second",
            "block",
            [[2., 0., 0., 25.], [0., 2., 0., 0.], [0., 0., 2., 0.]],
        ),
    ];
    ir.model.occurrences[0].name = Some("first use".into());
    ir.model.occurrences[1].name = Some("second use".into());
    let (_, _, read) = written(&ir, IgesVersion::V5_3);
    assert_valid_model(read.ir());
    let model = &read.ir().model;
    assert_eq!(model.product_definitions.len(), 2);
    assert_eq!(model.occurrences.len(), 2);
    assert_eq!(read.ir().geometry.bodies.len(), 1);
    let root = model
        .product_definitions
        .iter()
        .find(|d| d.is_root())
        .unwrap();
    assert!(root.bodies.is_empty());
    assert_eq!(root.occurrences.len(), 2);
    let block = model
        .product_definitions
        .iter()
        .find(|d| !d.is_root())
        .unwrap();
    assert_eq!(block.source_name.as_deref(), Some("Block"));
    assert_eq!(block.label.as_deref(), Some("Block"));
    assert_eq!(block.bodies, vec![read.ir().geometry.bodies[0].id.clone()]);
    assert!(block.occurrences.is_empty());
    let (_, losses, _) = written(read.ir(), IgesVersion::V5_3);
    assert!(!losses
        .iter()
        .any(|loss| loss.code == IgesLossCode::WriterProductMetadataNotRepresented.kind()));
    let prototype = measured("definition block", read.ir()).unwrap();
    close(
        prototype.bodies()[0]
            .volume()
            .as_ref()
            .and_then(Quantity::measured)
            .unwrap()
            .value()
            .value
            .get(),
        1000.,
    );
    let report = measured_selection(
        "placed blocks",
        read.ir(),
        &Selection {
            instances: true,
            ..Selection::default()
        },
    )
    .unwrap();
    assert_eq!(report.bodies().len(), 2);
    for (index, expected_volume) in [1000., 8000.].into_iter().enumerate() {
        let actual = &model.occurrences[index];
        let expected = &ir.model.occurrences[index];
        assert_eq!(actual.prototype, block.id);
        assert_eq!(actual.name, expected.name);
        assert_eq!(actual.visible, Some(true));
        assert_eq!(
            actual.transform.unwrap().affine_rows(),
            expected.transform.unwrap().affine_rows()
        );
        let bodies = report
            .bodies()
            .iter()
            .filter(|body| {
                matches!(body.placement(), RowPlacement::Instance { chain }
                if chain == &[actual.id.as_str().to_owned()])
            })
            .collect::<Vec<_>>();
        assert_eq!(bodies.len(), 1);
        close(
            bodies[0]
                .volume()
                .as_ref()
                .and_then(Quantity::measured)
                .unwrap()
                .value()
                .value
                .get(),
            expected_volume,
        );
    }
}

#[test]
fn read_existing_writer_assembly_preserves_local_graph_and_hidden_names() {
    let mut ir = assembly();
    ir.model.occurrences.pop();
    ir.model.product_definitions[0].occurrences.pop();
    ir.model.occurrences[0].visible = Some(false);
    ir.model.occurrences[0].name = Some("parent placement".into());
    ir.model.occurrences[1].name = Some("turned placement".into());
    ir.model.occurrences[2].name = Some("shifted placement".into());
    let (_, _, read) = written(&ir, IgesVersion::V5_3);
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.product_definitions.len(), 3);
    assert_eq!(read.ir().model.occurrences.len(), 3);
    let definitions = &read.ir().model.product_definitions;
    let parent = definitions
        .iter()
        .find(|d| d.source_name.as_deref() == Some("parent"))
        .unwrap();
    let part = definitions
        .iter()
        .find(|d| d.source_name.as_deref() == Some("shared part"))
        .unwrap();
    let root = definitions.iter().find(|d| d.is_root()).unwrap();
    assert!(root.bodies.is_empty());
    assert!(parent.bodies.is_empty());
    assert_eq!(part.bodies.len(), 1);
    assert_eq!(root.occurrences.len(), 1);
    assert_eq!(parent.occurrences.len(), 2);
    for (owner, originals) in [
        (root, &ir.model.occurrences[..1]),
        (parent, &ir.model.occurrences[1..]),
    ] {
        for (id, original) in owner.occurrences.iter().zip(originals) {
            let actual = read
                .ir()
                .model
                .occurrences
                .iter()
                .find(|o| &o.id == id)
                .unwrap();
            assert_eq!(actual.name, original.name);
            assert_eq!(actual.visible, Some(original.visible.unwrap_or(true)));
            for (a, e) in actual
                .transform
                .unwrap()
                .affine_rows()
                .iter()
                .flatten()
                .zip(original.transform.unwrap().affine_rows().iter().flatten())
            {
                close(*a, *e);
            }
        }
    }
    let report = cadmpeg_measure::test_support::round_trip::measured_selection(
        "nested placed bodies",
        read.ir(),
        &cadmpeg_measure::Selection {
            instances: true,
            ..Default::default()
        },
    )
    .unwrap();
    assert_eq!(report.bodies().len(), 2);
    for (id, expected_volume) in parent.occurrences.iter().zip([8000., 1000.]) {
        let bodies = report
            .bodies()
            .iter()
            .filter(|body| {
                matches!(body.placement(), RowPlacement::Instance { chain }
                if chain == &[root.occurrences[0].as_str().to_owned(), id.as_str().to_owned()])
            })
            .collect::<Vec<_>>();
        assert_eq!(bodies.len(), 1);
        assert_eq!(*bodies[0].visible(), Some(false));
        close(
            bodies[0]
                .volume()
                .as_ref()
                .and_then(Quantity::measured)
                .unwrap()
                .value()
                .value
                .get(),
            expected_volume,
        );
    }
}

#[test]
fn read_two_level_file_composes_definition_and_instance_transforms_once() {
    use crate::test_support::test_owned::{
        owned_spec_with_fields, DirectoryFields, FIXTURE_GLOBAL,
    };
    let read = decode(owned_spec_with_fields(
        "POINT@00010000 116,0,0,0;\nLEAF@00000200 308,0,4HLeaf,1,1;\nCHILD@00010000 408,3,1,2,3,2;\nPARENT@00000200 308,1,6HParent,1,5;\nROOT 408,7,10,20,30,3;\nFRAME 124,0,-1,0,4,1,0,0,5,0,0,1,6;",
        FIXTURE_GLOBAL,
        DirectoryFields { transforms: &[(3, 11)], ..DirectoryFields::default() },
    ));
    assert_valid_model(read.ir());
    let model = &read.ir().model;
    assert_eq!(model.product_definitions.len(), 3);
    assert_eq!(model.occurrences.len(), 2);
    let parent = model
        .product_definitions
        .iter()
        .find(|d| d.source_name.as_deref() == Some("Parent"))
        .unwrap();
    let root = model
        .product_definitions
        .iter()
        .find(|d| d.is_root())
        .unwrap();
    let lookup = |id: &OccurrenceId| model.occurrences.iter().find(|o| &o.id == id).unwrap();
    let child = lookup(&parent.occurrences[0]);
    let top = lookup(&root.occurrences[0]);
    let placed = top
        .transform
        .unwrap()
        .compose(child.transform.unwrap())
        .unwrap();
    let origin = placed.apply_point(Point3::new(0., 0., 0.)).unwrap().get();
    close(origin.x, 37.);
    close(origin.y, 56.);
    close(origin.z, 75.);
    let point = placed.apply_point(Point3::new(1., 0., 0.)).unwrap().get();
    close(point.x, 37.);
    close(point.y, 62.);
    close(point.z, 75.);
}

#[test]
fn read_cycle_and_missing_definition_keep_other_roots() {
    use crate::test_support::test_owned::owned_spec;
    let read = decode(owned_spec(
        "LOOP@00000200 308,0,4HLoop,1,3;\nRECURSE 408,1;\nGOOD@00000200 308,0,4HGood,1,11;\nGOODUSE 408,5;\nMISSING 408,99;\nPOINT@00010000 116,0,0,0;",
    ));
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.occurrences.len(), 1);
    let good = read
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|d| !d.is_root())
        .unwrap();
    assert_eq!(good.source_name.as_deref(), Some("Good"));
    assert_eq!(read.ir().model.occurrences[0].prototype, good.id);
    assert!(read
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == record_unreadable_kind()));
    assert!(read
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == IgesLossCode::OccurrencePlacementMalformed.kind()));
}

#[test]
fn read_invalid_scale_preserves_valid_instance() {
    use crate::test_support::test_owned::owned_spec;
    for scale in ["0", "-1", "1.E309"] {
        let read = decode(owned_spec(&format!(
            "PART@00000200 308,0,4HPart,1,7;\nGOOD 408,1,0,0,0,1;\nBAD 408,1,0,0,0,{scale};\nPOINT@00010000 116,0,0,0;"
        )));
        assert_valid_model(read.ir());
        assert_eq!(read.ir().model.occurrences.len(), 1);
        assert!(read
            .report()
            .losses
            .iter()
            .any(|l| l.code == IgesLossCode::OccurrencePlacementMalformed.kind()));
    }
}

#[test]
fn read_without_instances_keeps_all_bodies_at_the_document_root() {
    let (_, _, read) = written(&unit_cube().unwrap(), IgesVersion::V5_3);
    assert_valid_model(read.ir());
    assert!(read.ir().model.occurrences.is_empty());
    assert_eq!(read.ir().model.product_definitions.len(), 1);
    assert_eq!(
        read.ir().model.product_definitions[0].bodies,
        vec![read.ir().geometry.bodies[0].id.clone()]
    );
    assert!(!read
        .report()
        .losses
        .iter()
        .any(|l| l.code == IgesLossCode::ProductMemberNotRepresented.kind()));
}

#[test]
fn read_non_body_members_remain_in_their_existing_projection_without_loss() {
    use crate::test_support::test_drawing_and_trimming::nested_subfigure_file;
    let read = decode(nested_subfigure_file());
    assert_valid_model(read.ir());
    assert_eq!(read.ir().geometry.curves.len(), 1);
    assert!(read.ir().geometry.bodies.is_empty());
    let root = read
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|d| d.is_root())
        .unwrap();
    assert!(root.bodies.is_empty());
    assert_eq!(read.ir().model.occurrences.len(), 2);
    assert!(read.report().losses.is_empty());
}

#[test]
fn read_deep_definitions_keep_the_graph_beyond_native_world_expansion() {
    use crate::test_support::test_owned::{owned_test_file, OwnedTestEntity};
    let mut entities = vec![OwnedTestEntity::new(
        116,
        0,
        "POINT",
        "00010000",
        "116,0,0,0;",
    )];
    for depth in 0..70 {
        let name = format!("Level{depth}");
        let members = if depth == 0 {
            "1,1".into()
        } else {
            format!("1,{}", 4 * depth + 1)
        };
        entities.push(OwnedTestEntity::new(
            308,
            0,
            "",
            "00000200",
            format!("308,{depth},{}H{name},{members};", name.len()),
        ));
        let status = if depth == 69 { "00000000" } else { "00010000" };
        entities.push(OwnedTestEntity::new(
            408,
            0,
            "",
            status,
            format!("408,{},1,0,0,1;", 4 * depth + 3),
        ));
    }
    let read = decode(owned_test_file(&entities));
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.product_definitions.len(), 71);
    assert_eq!(read.ir().model.occurrences.len(), 70);
    assert_eq!(
        read.ir()
            .model
            .product_definitions
            .iter()
            .filter(|d| d.is_root())
            .count(),
        1
    );
    assert!(read
        .report()
        .losses
        .iter()
        .any(|l| l.code == IgesLossCode::OccurrenceExpansionDepthTruncated.kind()));
}

#[test]
fn read_network_placements_keep_connection_metadata_native_without_loss() {
    use crate::test_support::test_drawing_and_trimming::network_subfigure_file;
    let read = decode(network_subfigure_file());
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.occurrences.len(), 1);
    assert_eq!(read.ir().model.product_definitions.len(), 2);
    assert_eq!(arena(&read, "network_definitions").len(), 1);
    assert_eq!(arena(&read, "network_instances").len(), 1);
    assert!(read.report().losses.is_empty());
}

#[test]
fn read_product_names_do_not_select_conflicts_or_guess_a_character_set() {
    use crate::test_support::test_owned::owned_spec;
    let mut file = owned_spec(
        "PART@00000200 308,0,4HPart,1,9;\nUSE 408,1,0,0,0,1,0,2,5,7;\nNAME1/15@00010200 406,1,3Hone;\nNAME2/15@00010200 406,1,3Htwo;\nPOINT@00010000 116,0,0,0;\nLATIN1LB 408,1,0,0,0,1;",
    );
    let label = file
        .windows(8)
        .position(|bytes| bytes == b"LATIN1LB")
        .unwrap();
    file[label] = 0xb5;
    let read = decode(file);
    assert_valid_model(read.ir());
    let part = read
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|d| !d.is_root())
        .unwrap();
    assert_eq!(part.source_name.as_deref(), Some("Part"));
    assert_eq!(part.label.as_deref(), Some("Part"));
    assert_eq!(read.ir().model.occurrences.len(), 2);
    for occurrence in &read.ir().model.occurrences {
        assert_eq!(occurrence.name, None);
    }
    for code in [
        IgesLossCode::ProductNameNotRepresented,
        IgesLossCode::ProductNameAmbiguous,
    ] {
        assert!(read.report().losses.iter().any(|l| l.code == code.kind()));
    }
}

#[test]
fn read_unit_scaling_overflow_has_a_placement_loss_and_keeps_other_instances() {
    use crate::test_support::test_owned::{owned_spec_with_global, FIXTURE_GLOBAL};
    let global = String::from_utf8(FIXTURE_GLOBAL.to_vec())
        .unwrap()
        .replace("2,2HMM", "1,2HIN");
    let read = decode(owned_spec_with_global(
        "PART@00000200 308,0,4HPart,1,7;\nGOOD 408,1,1,2,3,1;\nOVERFLOW 408,1,1.D308,0,0,1;\nPOINT@00010000 116,0,0,0;",
        global.as_bytes(),
    ));
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.occurrences.len(), 1);
    let rows = read.ir().model.occurrences[0]
        .transform
        .unwrap()
        .affine_rows();
    for (actual, expected) in [rows[0][3], rows[1][3], rows[2][3]]
        .into_iter()
        .zip([25.4, 50.8, 76.2])
    {
        close(actual, expected);
    }
    assert!(read
        .report()
        .losses
        .iter()
        .any(|l| l.code == IgesLossCode::OccurrencePlacementMalformed.kind()));
}

#[test]
fn read_malformed_members_suppress_root_inference() {
    use crate::test_support::test_owned::owned_spec;
    let read = decode(owned_spec(
        "BAD@00000200 308,0,3HBad,1,99;\nGOOD@00000200 308,0,4HGood,1,7;\nUSE 408,3;\nPOINT@00010000 116,0,0,0;",
    ));
    assert_valid_model(read.ir());
    assert!(read.ir().model.occurrences.is_empty());
    assert_eq!(read.ir().model.product_definitions.len(), 1);
    assert!(read
        .report()
        .losses
        .iter()
        .any(|l| l.code == IgesLossCode::OccurrenceRootInferenceBlocked.kind()));
}

#[test]
fn read_arrays_remain_native_with_an_explicit_product_loss() {
    use crate::test_support::test_owned::owned_spec;
    for (parameters, arena_name) in [
        ("412,1,1,0,0,0,2,2,10,10,0,0,0;", "rectangular_arrays"),
        (
            "414,1,3,0,0,0,5,0,1.5707963267948966,0,0;",
            "circular_arrays",
        ),
    ] {
        let read = decode(owned_spec(&format!(
            "LINE 110,0,0,0,1,0,0;\nARRAY {parameters}\nPART@00000200 308,0,4HPart,1,3;\nUSE 408,5;"
        )));
        assert_valid_model(read.ir());
        assert_eq!(arena(&read, arena_name).len(), 1);
        assert_eq!(read.ir().model.occurrences.len(), 1);
        assert!(read
            .report()
            .losses
            .iter()
            .any(|l| l.code == IgesLossCode::ProductMemberNotRepresented.kind()));
    }
}

#[test]
fn read_definition_composition_overflow_preserves_a_finite_placement() {
    use crate::test_support::test_owned::{
        owned_spec_with_fields, DirectoryFields, FIXTURE_GLOBAL,
    };
    let read = decode(owned_spec_with_fields(
        "PART@00000200 308,0,4HPart,1,9;\nGOOD 408,1,-1.D308,0,0,1;\nBAD 408,1,1.D308,0,0,1;\nFRAME 124,1,0,0,1.D308,0,1,0,0,0,0,1,0;\nPOINT@00010000 116,0,0,0;",
        FIXTURE_GLOBAL,
        DirectoryFields { transforms: &[(1, 7)], ..DirectoryFields::default() },
    ));
    assert_valid_model(read.ir());
    assert_eq!(read.ir().model.occurrences.len(), 1);
    close(
        read.ir().model.occurrences[0]
            .transform
            .unwrap()
            .affine_rows()[0][3],
        0.,
    );
    assert!(read
        .report()
        .losses
        .iter()
        .any(|l| l.code == IgesLossCode::OccurrencePlacementMalformed.kind()));
}

#[test]
fn read_geometry_depth_keeps_the_product_graph() {
    use cadmpeg_core::decode::DecodeDepth;
    use cadmpeg_ir::codec::{Codec, DecodeOptions};

    use crate::test_support::test_drawing_and_trimming::{
        connected_network_subfigure_file, nested_subfigure_file,
    };

    for (bytes, definitions, occurrences) in [
        (nested_subfigure_file(), 3, 2),
        (connected_network_subfigure_file(), 2, 1),
    ] {
        for depth in [DecodeDepth::Geometry, DecodeDepth::Design] {
            let read = crate::IgesCodec
                .decode(
                    &mut std::io::Cursor::new(&bytes),
                    &DecodeOptions {
                        demand: depth.into(),
                        ..DecodeOptions::default()
                    },
                )
                .unwrap();
            assert_valid_model(read.ir());
            let model = &read.ir().model;
            assert_eq!(model.product_definitions.len(), definitions);
            assert_eq!(model.occurrences.len(), occurrences);
            assert!(!read
                .report()
                .losses
                .iter()
                .any(|loss| loss.code == IgesLossCode::ProjectionInvalid.kind()));
        }
    }
}

#[test]
fn read_unreferenced_array_does_not_charge_product_member_loss() {
    use crate::test_support::test_owned::owned_spec;

    let read = decode(owned_spec(
        "LINE 110,0,0,0,1,0,0;\nARRAY 412,1,1,0,0,0,2,2,10,10,0,0,0;\nPART@00000200 308,0,4HPart,1,1;\nUSE 408,5;",
    ));
    assert_valid_model(read.ir());
    assert_eq!(arena(&read, "rectangular_arrays").len(), 1);
    assert_eq!(read.ir().model.occurrences.len(), 1);
    assert!(!read
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == IgesLossCode::ProductMemberNotRepresented.kind()));
}
