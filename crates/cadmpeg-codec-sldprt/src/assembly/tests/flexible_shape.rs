// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::decode::WorkBudget;
use cadmpeg_ir::ids::OccurrenceId;

use super::flexible::two_instances_of_one_part;
use super::{ctx, named_block, synthetic_scan};
use crate::assembly::flexible_shape::{FlexiblePart, Sections};
use crate::resolved_features::stored_face::tests::stored;
use crate::test_support::parasolid::tilted_triangle_body_at;
use crate::test_support::tessellation::descriptor;

const DECLARED: &[u8] = b"\xff\xff\x01\x00\x1a\x00moFlexiblePartExtRefData_c";
/// A reference to a class that the stream has declared.
const DECLARED_BEFORE: &[u8] = &[0x35, 0x80];

fn text(value: &str) -> Vec<u8> {
    let units = value.encode_utf16().collect::<Vec<_>>();
    let mut bytes = vec![0xff, 0xfe, 0xff, u8::try_from(units.len()).unwrap()];
    bytes.extend(units.into_iter().flat_map(u16::to_le_bytes));
    bytes
}

/// The circle block of an edge: its values are in metres.
fn circle(center: [f64; 3], radius: f64) -> Vec<u8> {
    let mut bytes = vec![0; 5];
    bytes.extend([0xff; 8]);
    bytes.extend([0; 6]);
    let [x, y, z] = center;
    for value in [x, y, z, 0.0, 0.0, 1.0, radius] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend([1, 0, 0, 0, 0, 0]);
    bytes
}

/// The block of a straight edge: its values are in metres.
fn line(range: [f64; 2], point: [f64; 3], direction: [f64; 3]) -> Vec<u8> {
    let mut bytes = vec![0; 5];
    bytes.extend([0xff; 4]);
    for value in range.iter().chain(&point).chain(&direction) {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend([0; 8]);
    bytes
}

fn reference(tag: &[u8], feature: &str, entity: &str, geometry: &[u8]) -> Vec<u8> {
    [
        tag,
        &41_u32.to_le_bytes(),
        &text(feature),
        &text(entity),
        &text("Edge of Axle<1>"),
        &text("Axle-1"),
        geometry,
    ]
    .concat()
}

/// The configuration manager's record of a component.
fn component(name: &str, shape: &str, count: u16, references: &[Vec<u8>]) -> Vec<u8> {
    [
        text(name),
        vec![0; 4],
        text(""),
        text("Default"),
        vec![0; 8],
        text(shape),
        vec![0; 12],
        count.to_le_bytes().to_vec(),
        references.concat(),
        text("<Default>_Display State 1"),
    ]
    .concat()
}

/// A triangle table with the corners given, in metres.
fn face(corners: [f32; 9]) -> Vec<u8> {
    let corners = corners.map(f32::to_le_bytes).concat();
    [
        descriptor(4, 8, 1, &3_u32.to_le_bytes()),
        descriptor(12, 100, 3, &corners),
        descriptor(12, 100, 0, &[]),
        descriptor(4, 8, 0, &[]),
        descriptor(4, 8, 1, &4_u32.to_le_bytes()),
        descriptor(1, 8, 0, &[]),
    ]
    .concat()
}

/// A mesh section with one block for each item, and its directory.
fn meshes(blocks: &[(&str, u32, Vec<Vec<u8>>)]) -> (Vec<u8>, Vec<u8>) {
    let words = |values: &[u32]| {
        values
            .iter()
            .flat_map(|value| value.to_le_bytes())
            .collect::<Vec<_>>()
    };
    let count = u32::try_from(blocks.len()).unwrap();
    let mut directory = words(&[2, 1, count]);
    let mut section = Vec::new();
    for (ordinal, (path, stated, faces)) in (0_u32..).zip(blocks) {
        let stamp = [
            0x5a,
            0x11,
            0x47,
            0x90,
            0x22,
            0xbf,
            0xbe,
            0x18 + u8::try_from(ordinal).unwrap(),
        ];
        directory.extend(words(&[ordinal + 1]));
        directory.extend(text(path));
        directory.extend(words(&[200, 0, 0, 0, 0]));
        directory.extend(stamp);
        directory.extend(text("000-000-001"));
        directory.extend(words(&[ordinal, 1, 101, 80, 6]));
        section.extend(words(&[ordinal]));
        section.extend(stamp);
        section.extend(words(&[*stated]));
        for face in faces {
            section.extend([0; 24]);
            section.extend(face);
        }
    }
    (directory, section)
}

fn read(manager: Vec<u8>, directory: Vec<u8>, section: Vec<u8>) -> Vec<FlexiblePart> {
    let tree = two_instances_of_one_part("1", "");
    let scan = synthetic_scan(
        vec![
            named_block(crate::assembly::TREE_SECTION, tree.into_bytes()),
            named_block("Contents/CMgr", manager),
            named_block("FaceTessellations/Directory", directory),
            named_block("FaceTessellations/000-000-001", section),
        ],
        Vec::new(),
    );
    crate::assembly::read(&ctx(), &scan)
        .expect("read")
        .expect("an assembly document")
        .flexible_parts
}

/// The component tree gives the first instance of a part the id of its model,
/// also when that instance is flexible.
#[test]
fn the_first_instance_of_a_part_is_flexible_when_its_record_names_a_shape() {
    let edge = |x| reference(DECLARED, "Rim", "Edge", &circle([x, 0.0, 0.0], 0.0625));
    let first = component("Pin-1", "Default-_flexible1", 1, &[edge(0.25)]);
    let second = component("Pin-2", "Default-_flexible2", 1, &[edge(0.5)]);
    let named = |manager: Vec<u8>, second: &str| {
        let tree = two_instances_of_one_part(second, "");
        let scan = synthetic_scan(
            vec![
                named_block(crate::assembly::TREE_SECTION, tree.into_bytes()),
                named_block("Contents/CMgr", manager),
            ],
            Vec::new(),
        );
        crate::assembly::read(&ctx(), &scan)
            .expect("read")
            .expect("an assembly document")
            .flexible_parts
            .iter()
            .map(|part| (part.occurrence.to_string(), part.shape.clone()))
            .collect::<Vec<_>>()
    };
    let part = |id: u32, shape: &str| {
        (
            format!("sldprt:assembly:occurrence#{id}"),
            Some(shape.to_owned()),
        )
    };
    let one = part(4, "Default-_flexible1");
    let two = part(7, "Default-_flexible2");
    assert_eq!(
        named([first.clone(), second].concat(), "1"),
        [one.clone(), two]
    );
    // Only the first is flexible: no instance has another id than its model.
    assert_eq!(named(first.clone(), "0"), [one]);
    // The record that declares the class of the document object names the
    // document after the instance.
    let name = text("Pin-1");
    let document = [
        &b"\xff\xff\x01\x00\x0d\x00moExtObject_c\x17\x80"[..],
        &text("Assem1"),
    ]
    .concat();
    let (head, rest) = first.split_at(name.len());
    let declaring = [head, &document, rest].concat();
    assert_eq!(named(declaring, "0"), [part(4, "Default-_flexible1")]);
    // Two records of one name: the instance is flexible, and which shape it has
    // is not known.
    let unknown = ("sldprt:assembly:occurrence#4".to_owned(), None::<String>);
    assert_eq!(named([first.clone(), first].concat(), "0"), [unknown]);
}

/// A shape in the configuration manager that no instance is found for leaves a
/// flexible part unknown, also when another one is recognized.
#[test]
fn a_shape_without_its_instance_is_reported_beside_a_recognized_one() {
    let edge = reference(DECLARED, "Rim", "Edge", &circle([0.25, 0.0, 0.0], 0.0625));
    let first = component(
        "Pin-1",
        "Default-_flexible1",
        1,
        std::slice::from_ref(&edge),
    );
    let tags_in = |tree: String, managers: &[Vec<u8>]| {
        let mut blocks = vec![named_block(
            crate::assembly::TREE_SECTION,
            tree.into_bytes(),
        )];
        blocks.extend(
            managers
                .iter()
                .map(|manager| named_block("Contents/CMgr", manager.clone())),
        );
        let scan = synthetic_scan(blocks, Vec::new());
        let code = crate::loss::SldprtLossCode::AssemblyFlexiblePartShapeNotTransferred.kind();
        crate::assembly::read(&ctx(), &scan)
            .expect("read")
            .expect("an assembly document")
            .losses()
            .iter()
            .filter(|loss| loss.code == code)
            .map(|loss| loss.provenance.as_ref().and_then(|at| at.tag.clone()))
            .collect::<Vec<_>>()
    };
    let tags = |managers: &[Vec<u8>]| tags_in(two_instances_of_one_part("0", ""), managers);
    let named = Some("sldprt:assembly:occurrence#4".to_owned());
    let only = std::slice::from_ref(&named);
    assert_eq!(tags(std::slice::from_ref(&first)), only);
    // No instance has the name.
    let other = component(
        "Pin-9",
        "Default-_flexible2",
        1,
        std::slice::from_ref(&edge),
    );
    assert_eq!(
        tags(&[[first.clone(), other].concat()]),
        [None, named.clone()]
    );
    // The name of the configuration does not come before the shape.
    let unread = [text("Pin-2"), text("Long"), text("Default-_flexible2")].concat();
    assert_eq!(
        tags(&[[first.clone(), unread].concat()]),
        [None, named.clone()]
    );
    // The instance is in a sub-assembly.
    let nested = two_instances_of_one_part("0", "")
        .replace(r#"id="14" swName="Pin""#, r#"id="14" swName="Bolt""#);
    let bolt = component(
        "Bolt-1",
        "Default-_flexible2",
        1,
        std::slice::from_ref(&edge),
    );
    assert_eq!(
        tags_in(nested, &[[first.clone(), bolt].concat()]),
        [None, named.clone()]
    );
    // A suppressed instance places nothing.
    let second = component(
        "Pin-2",
        "Default-_flexible2",
        1,
        std::slice::from_ref(&edge),
    );
    assert_eq!(
        tags_in(
            two_instances_of_one_part("0", r#" swSuppressed="YES""#),
            &[[first.clone(), second].concat()]
        ),
        only
    );
    // Two sections that differ.
    assert_eq!(tags(&[first, b"moMate".to_vec()]), only);
}

const FLAT: [f32; 9] = [0.0, 0.0, 0.0, 0.5, 0.0, 0.0, 0.0, 0.25, 0.0];
const RAISED: [f32; 9] = [0.0, 0.0, 0.125, 0.5, 0.0, 0.125, 0.0, 0.25, 0.125];

#[test]
fn a_flexible_part_states_its_new_edge_and_its_own_mesh() {
    let edge = circle([0.25, -0.5, 0.125], 0.0625);
    let manager = [
        text("Pin-1"),
        text("Default"),
        component(
            "Pin-2",
            "Default-_flexible1",
            1,
            &[reference(DECLARED, "Rim", "Edge", &edge)],
        ),
    ]
    .concat();
    let (directory, section) = meshes(&[
        ("Pin-1@Top", 1, vec![face(FLAT)]),
        ("Pin-2@Top", 2, vec![face(FLAT), face(RAISED)]),
    ]);
    let parts = read(manager, directory, section);
    let [part] = parts.as_slice() else {
        panic!("one flexible part: {parts:#?}")
    };
    assert_eq!(
        cadmpeg_core::serde_erase::json::to_value(part).unwrap(),
        cadmpeg_core::json!({
            "id": "sldprt:assembly:flexible-part#7",
            "occurrence": "sldprt:assembly:occurrence#7",
            "shape": "Default-_flexible1",
            "references": [{
                "feature_source_id": 41,
                "feature": "Rim",
                "entity": "Edge",
                "circle": {
                    "center": {"x": 250.0, "y": -500.0, "z": 125.0},
                    "axis": {"x": 0.0, "y": 0.0, "z": 1.0},
                    "radius": 62.5,
                },
            }],
            "mesh": [
                {
                    "vertices": [
                        {"x": 0.0, "y": 0.0, "z": 0.0},
                        {"x": 500.0, "y": 0.0, "z": 0.0},
                        {"x": 0.0, "y": 250.0, "z": 0.0},
                    ],
                    "triangles": [[0, 1, 2]],
                },
                {
                    "vertices": [
                        {"x": 0.0, "y": 0.0, "z": 125.0},
                        {"x": 500.0, "y": 0.0, "z": 125.0},
                        {"x": 0.0, "y": 250.0, "z": 125.0},
                    ],
                    "triangles": [[0, 1, 2]],
                },
            ],
        })
    );
}

#[test]
fn each_reference_of_a_flexible_part_keeps_its_own_edge() {
    let references = [
        reference(DECLARED, "Rim", "Edge", &circle([0.0; 3], 0.5)),
        reference(DECLARED_BEFORE, "Bore", "Edge", &circle([0.0; 3], 0.25)),
        reference(DECLARED_BEFORE, "Side", "Face", &[0; 40]),
    ];
    let radii = |count| {
        let manager = component("Pin-2", "Default-_flexible1", count, &references);
        let parts = read(manager, Vec::new(), Vec::new());
        parts[0].references.as_ref().map(|references| {
            references
                .iter()
                .map(|reference| {
                    let radius = reference.circle.as_ref().map(|circle| circle.radius.get());
                    (reference.feature.clone(), radius)
                })
                .collect::<Vec<_>>()
        })
    };
    assert_eq!(
        radii(3),
        Some(vec![
            ("Rim".to_owned(), Some(500.0)),
            ("Bore".to_owned(), Some(250.0)),
            ("Side".to_owned(), None),
        ])
    );
    // A record that states another number of references than it holds is not
    // read in part.
    assert_eq!(radii(2), None);
    assert_eq!(radii(4), None);
}

#[test]
fn a_straight_edge_of_a_flexible_part_is_read_with_its_two_ends() {
    let edge_before = |zeros: usize, range, direction| {
        let geometry = line(range, [0.25, -0.5, 0.125], direction);
        // The other reference follows the first one after `zeros` zero bytes.
        let short = &geometry[..geometry.len() - 8 + zeros];
        let references = [
            reference(DECLARED, "Rail", "Edge", short),
            // The source stands an edge for a face that a sketch point lies on.
            reference(DECLARED_BEFORE, "Stop", "Face", &geometry),
        ];
        let manager = component("Pin-2", "Default-_flexible1", 2, &references);
        let parts = read(manager, Vec::new(), Vec::new());
        cadmpeg_core::serde_erase::json::to_value(
            parts[0].references.as_ref().expect("both references"),
        )
        .unwrap()
    };
    let edge = |range, direction| edge_before(8, range, direction);
    let read_line = cadmpeg_core::json!({
        "start": {"x": 250.0, "y": -500.0, "z": 125.0},
        "end": {"x": 250.0, "y": -375.0, "z": 125.0},
    });
    let along_y = edge([0.0, 0.125], [0.0, 1.0, 0.0]);
    assert_eq!(along_y[0]["line"], read_line);
    assert_eq!(along_y[1]["line"], read_line);
    assert!(along_y[0].get("circle").is_none());
    let read_before = |zeros| {
        let both = edge_before(zeros, [0.0, 0.125], [0.0, 1.0, 0.0]);
        both[0].get("line").cloned()
    };
    assert_eq!(read_before(1), Some(read_line));
    assert_eq!(read_before(2), None);
    // A range without length and a direction that is no unit vector are no edge.
    assert!(edge([0.125, 0.125], [0.0, 1.0, 0.0])[0]
        .get("line")
        .is_none());
    assert!(edge([0.0, 0.125], [0.0, 0.5, 0.0])[0].get("line").is_none());
}

#[test]
fn a_flat_face_of_a_flexible_part_is_read_as_its_plane() {
    let face = stored(&tilted_triangle_body_at([0.25, 0.125, -0.5]));
    let references = [reference(DECLARED, "Post", "Face", &face)];
    let manager = component("Pin-2", "Default-_flexible1", 1, &references);
    let parts = read(manager, Vec::new(), Vec::new());
    let [reference] = parts[0].references.as_deref().expect("the reference") else {
        panic!("one reference")
    };
    let plane = reference.plane.expect("a plane");
    let normal = plane.frame().axis().as_raw();
    assert_eq!([normal.x, normal.y, normal.z], [0.0, 1.0, 0.0]);
    // The stored face is in metres.
    let origin = plane.origin().get();
    assert_eq!([origin.x, origin.y, origin.z], [250.0, 125.0, -500.0]);
    assert_eq!((&reference.circle, &reference.line), (&None, &None));
}

#[test]
fn the_last_component_needs_no_display_state_after_its_references() {
    let edge = reference(DECLARED, "Rim", "Edge", &circle([0.0; 3], 0.5));
    let mut manager = component("Pin-2", "Default-_flexible1", 1, &[edge]);
    manager.truncate(manager.len() - text("<Default>_Display State 1").len());
    // The section goes on with strings of its own.
    manager.extend([vec![0; 6], text("Default"), vec![0; 9]].concat());
    let parts = read(manager, Vec::new(), Vec::new());
    let references = parts[0].references.as_ref().expect("the reference");
    assert_eq!(references.len(), 1);
    assert!(references[0].circle.is_some());
}

#[test]
fn a_record_of_another_instance_gives_a_flexible_part_no_references() {
    let edge = reference(DECLARED, "Rim", "Edge", &circle([0.0; 3], 0.5));
    let manager = component("Pin-3", "Default-_flexible1", 1, &[edge]);
    let parts = read(manager, Vec::new(), Vec::new());
    assert_eq!(parts.len(), 1);
    assert_eq!(parts[0].shape, None);
    assert_eq!(parts[0].references, None);
}

#[test]
fn a_mesh_with_another_number_of_faces_than_it_states_is_not_read() {
    let mesh = |stated, faces: Vec<Vec<u8>>| {
        let (directory, section) = meshes(&[("Pin-2@Top", stated, faces)]);
        read(Vec::new(), directory, section)[0].mesh.is_some()
    };
    assert!(mesh(1, vec![face(FLAT)]));
    assert!(!mesh(2, vec![face(FLAT)]));
    assert!(!mesh(1, vec![face(FLAT), face(RAISED)]));
    assert!(!mesh(0, Vec::new()));
}

#[test]
fn the_search_for_the_meshes_grows_with_the_section_and_not_with_its_square() {
    let paths = |count: usize| {
        (1..=count)
            .map(|number| format!("Pin-{number}@Top"))
            .collect::<Vec<_>>()
    };
    let read_parts = |count: usize, limit: usize| {
        let paths = paths(count);
        let blocks = paths
            .iter()
            .map(|path| (path.as_str(), 1, vec![face(FLAT)]))
            .collect::<Vec<_>>();
        let (directory, section) = meshes(&blocks);
        let mut sections = Sections::default();
        sections.push_mesh("Directory", &directory);
        sections.push_mesh("000-000-001", &section);
        let ids = (1..=count)
            .map(|number| OccurrenceId::mint(format!("test:model:occurrence#{number}")).unwrap())
            .collect::<Vec<_>>();
        let names = (1..=count)
            .map(|number| format!("Pin-{number}"))
            .collect::<Vec<_>>();
        let instances = ids
            .iter()
            .zip(names.iter().map(String::as_str))
            .collect::<Vec<_>>();
        let work = WorkBudget::new(limit);
        let parts = sections
            .read_within(&ctx(), &instances, &work)
            .expect("read");
        assert_eq!(parts.len(), count);
        let meshes = parts.iter().filter(|part| part.mesh.is_some()).count();
        (meshes, section.len())
    };
    let count = 100;
    let (found, length) = read_parts(count, usize::MAX);
    assert_eq!(found, count);
    // One pass over the section, one over the blocks, and the directory once
    // for each part.
    let enough = 2 * length + count * count;
    assert_eq!(read_parts(count, enough).0, count);
    // A part that is not reached has no mesh.
    assert_eq!(read_parts(count, length / 2).0, 0);
}
