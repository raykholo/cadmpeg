// SPDX-License-Identifier: Apache-2.0
//! A Body of many Pads, each of which stores its whole result shape.

use std::fmt::Write;

use cadmpeg_ir::design::evaluation::StateBase;
use cadmpeg_ir::design::refs::Evaluated;

use crate::test_support::link_list_property;
use crate::test_support::test_archive::{assert_valid_document, decode_entries};

/// The side of the square profile that every Pad extrudes.
const SIDE: f64 = 10.0;
/// The length of every Pad.
const LENGTH: f64 = 5.0;

/// The text shape of the box over the square profile between the heights
/// `low` and `high`, with a curve on each of the two planes of an edge.
fn block(low: f64, high: f64) -> String {
    let ends = [[0.0, SIDE], [0.0, SIDE], [low, high]];
    let vertex = |bits: [usize; 3]| bits[0] + 2 * bits[1] + 4 * bits[2];
    // Along each axis, one edge for each pair of sides of the next two axes.
    let edge = |axis: usize, next: usize, last: usize| 4 * axis + next + 2 * last;
    // A child names its shape by its place from the end of the table: 8
    // vertices, 12 edges, 6 wires, 6 faces, a shell, and a solid.
    let number = |position: usize| 34 - position;
    let mut curves = String::new();
    let mut planes = String::new();
    let mut parameter_curves = String::new();
    let mut vertices = String::new();
    let mut edges = String::new();
    let mut wires = String::new();
    let mut faces = String::new();
    let mut shell = String::from("Sh 1001000");
    for bits in 0..8 {
        writeln!(
            vertices,
            "Ve 0.0000001 {} {} {} 0 0 1001000 *",
            ends[0][bits & 1],
            ends[1][(bits >> 1) & 1],
            ends[2][bits >> 2]
        )
        .unwrap();
    }
    let mut parameter_curve = 0;
    for axis in 0..3 {
        let (u, v) = ((axis + 1) % 3, (axis + 2) % 3);
        for last in 0..2 {
            for next in 0..2 {
                let mut origin = [0.0; 3];
                origin[u] = ends[u][next];
                origin[v] = ends[v][last];
                let mut direction = [0; 3];
                direction[axis] = 1;
                writeln!(
                    curves,
                    "1 {} {} {} {} {} {}",
                    origin[0], origin[1], origin[2], direction[0], direction[1], direction[2]
                )
                .unwrap();
                // The plane across `u` has the axes (v, axis); the plane
                // across `v` has the axes (axis, u).
                writeln!(parameter_curves, "1 {} 0 0 1", origin[v]).unwrap();
                writeln!(parameter_curves, "1 0 {} 1 0", origin[u]).unwrap();
                let [start, end] = ends[axis];
                let mut corner = [0; 3];
                corner[u] = next;
                corner[v] = last;
                let first = number(vertex(corner));
                corner[axis] = 1;
                let second = number(vertex(corner));
                writeln!(
                    edges,
                    "Ed 0.0000001 1 1 0 1 {} 0 {start} {end} 2 {} {} 0 {start} {end} 2 {} {} 0 {start} {end} 0 1001000 +{first} 0 -{second} 0 *",
                    edge(axis, next, last) + 1,
                    parameter_curve + 1,
                    2 * u + next + 1,
                    parameter_curve + 2,
                    2 * v + last + 1,
                )
                .unwrap();
                parameter_curve += 2;
            }
        }
    }
    for axis in 0..3 {
        let (u, v) = ((axis + 1) % 3, (axis + 2) % 3);
        let unit = |along: usize| {
            let mut direction = ["0"; 3];
            direction[along] = "1";
            direction.join(" ")
        };
        for (side, end) in ends[axis].into_iter().enumerate() {
            let mut origin = [0.0; 3];
            origin[axis] = end;
            writeln!(
                planes,
                "1 {} {} {} {} {} {}",
                origin[0],
                origin[1],
                origin[2],
                unit(axis),
                unit(u),
                unit(v)
            )
            .unwrap();
            // An edge along `u` is indexed by its sides of (v, axis), one
            // along `v` by its sides of (axis, u).
            writeln!(
                wires,
                "Wi 1001000 +{} 0 +{} 0 -{} 0 -{} 0 *",
                number(8 + edge(u, 0, side)),
                number(8 + edge(v, side, 1)),
                number(8 + edge(u, 1, side)),
                number(8 + edge(v, side, 0))
            )
            .unwrap();
            let face = 2 * axis + side;
            writeln!(
                faces,
                "Fa 0 0.0000001 {} 0 1001000 +{} 0 *",
                face + 1,
                number(20 + face)
            )
            .unwrap();
            let sign = if side == 1 { '+' } else { '-' };
            write!(shell, " {sign}{} 0", number(26 + face)).unwrap();
        }
    }
    format!(
        "CASCADE Topology V1, (c) Matra-Datavision\nLocations 0\nCurve2ds 24\n{parameter_curves}Curves 12\n{curves}Polygon3D 0\nPolygonOnTriangulations 0\nSurfaces 6\n{planes}Triangulations 0\nTShapes 34\n{vertices}{edges}{wires}{faces}{shell} *\nSo 1001000 +2 0 *\n+1 0 *"
    )
}

fn property(name: &str, kind: &str, value: &str) -> String {
    format!(r#"<Property name="{name}" type="{kind}">{value}</Property>"#)
}

/// The archive entries of a Body of `count` Pads, each upon the one before.
/// Each Pad stores its result and its tool body, and the Body repeats the
/// result of the last.
fn pads(count: usize) -> Vec<(String, Vec<u8>)> {
    let shape = |entry: &str| format!(r#"<Part file="{entry}"/>"#);
    let link = |target: &str| format!(r#"<Link value="{target}"/>"#);
    let names = (1..=count)
        .map(|index| format!("Pad{index:04}"))
        .collect::<Vec<_>>();
    let mut members = vec!["Sketch"];
    members.extend(names.iter().map(String::as_str));
    let mut objects = vec![
        (
            "PartDesign::Body",
            "Body",
            vec![
                link_list_property("Group", &members),
                property("Tip", "App::PropertyLink", &link(&names[count - 1])),
                property("Shape", "Part::PropertyPartShape", &shape("Body.Shape.brp")),
            ],
        ),
        ("Sketcher::SketchObject", "Sketch", Vec::new()),
    ];
    let mut entries = Vec::new();
    let mut top = 0.0;
    for (index, name) in names.iter().enumerate() {
        let before = top;
        top += LENGTH;
        let result = format!("{name}.Shape.brp");
        let tool = format!("{name}.AddSubShape.brp");
        let base = index.checked_sub(1).map_or("", |index| &names[index]);
        objects.push((
            "PartDesign::Pad",
            name,
            vec![
                property("Profile", "App::PropertyLink", &link("Sketch")),
                property("BaseFeature", "App::PropertyLink", &link(base)),
                property("Shape", "Part::PropertyPartShape", &shape(&result)),
                property("AddSubShape", "Part::PropertyPartShape", &shape(&tool)),
            ],
        ));
        entries.push((result, block(0.0, top).into_bytes()));
        entries.push((tool, block(before, top).into_bytes()));
    }
    entries.push(("Body.Shape.brp".to_owned(), block(0.0, top).into_bytes()));
    let mut declarations = String::new();
    let mut data = String::new();
    for (kind, name, properties) in &objects {
        write!(declarations, r#"<Object type="{kind}" name="{name}"/>"#).unwrap();
        write!(
            data,
            r#"<Object name="{name}"><Properties Count="{}">{}</Properties></Object>"#,
            properties.len(),
            properties.concat()
        )
        .unwrap();
    }
    let document = format!(
        r#"<Document SchemaVersion="4" FileVersion="1"><Objects Count="{count}">{declarations}</Objects><ObjectData Count="{count}">{data}</ObjectData></Document>"#,
        count = objects.len()
    );
    entries.insert(0, ("Document.xml".to_owned(), document.into_bytes()));
    entries
}

/// A Pad upon another leaves the bottom plane, the four side planes, the
/// lines of the bottom and of the upright edges, and the bottom corners as
/// they were (§5.4, Full snapshots). A tool body shares nothing.
#[test]
fn each_stored_state_of_many_pads_holds_only_the_carriers_its_base_lacks() {
    const PADS: usize = 60;
    let entries = pads(PADS);
    let entries = entries
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect::<Vec<_>>();
    let decoded = decode_entries(&entries).expect("a Body of many Pads");
    let ir = decoded.ir();
    assert_eq!(ir.geometry.bodies.len(), 1);
    assert_eq!(ir.geometry.faces.len(), 6);
    let mut based = 0;
    let mut whole = 0;
    for evaluation in &ir.design.evaluations {
        let content = evaluation.content.as_ref().expect("a stored state");
        let records = &content.delta.records;
        let carriers = (
            records.surfaces.len(),
            records.curves.len(),
            records.points.len(),
        );
        if content.base == StateBase::Empty {
            assert_eq!(carriers, (6, 12, 8), "{}", evaluation.id.as_str());
            whole += 1;
        } else {
            assert!(matches!(evaluation.of, Evaluated::State(_)));
            assert_eq!(carriers, (1, 4, 4), "{}", evaluation.id.as_str());
            based += 1;
        }
    }
    // The state after the last Pad is the current state. Each Pad has a tool
    // body, and the state after the first has no base.
    assert_eq!((based, whole), (PADS - 2, PADS + 1));
}

#[test]
fn a_design_of_many_pads_is_valid() {
    let entries = pads(4);
    let entries = entries
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect::<Vec<_>>();
    assert_valid_document(decode_entries(&entries).expect("a Body of Pads").ir());
}
