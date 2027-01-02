// SPDX-License-Identifier: Apache-2.0
//! SAT text of a body of triangles.

use std::collections::BTreeMap;
use std::fmt::Write as _;

#[cfg(test)]
use crate::brep::{decode_with_purpose, AsmBrep, DecodePurpose};

/// The body of `faces`, triangles over `points`, as SAT text. `sides` gives the
/// sidedness words of each face.
pub fn sat_text(
    points: &[[i32; 3]],
    faces: &[[usize; 3]],
    sides: impl Fn(usize) -> &'static str,
) -> String {
    let mut edges = Vec::<(usize, usize)>::new();
    let mut uses = BTreeMap::<usize, Vec<usize>>::new();
    let mut coedges = Vec::new();
    for (face, corners) in faces.iter().enumerate() {
        for slot in 0..3 {
            let (from, to) = (corners[slot], corners[(slot + 1) % 3]);
            let known = edges
                .iter()
                .position(|&(start, end)| (start, end) == (from, to) || (start, end) == (to, from));
            let edge = known.unwrap_or_else(|| {
                edges.push((from, to));
                edges.len() - 1
            });
            uses.entry(edge).or_default().push(coedges.len());
            coedges.push((face, slot, edge, edges[edge] == (from, to)));
        }
    }
    let (first_face, loops) = (3, 3 + faces.len());
    let first_coedge = loops + faces.len();
    let first_edge = first_coedge + coedges.len();
    let first_vertex = first_edge + edges.len();
    let first_point = first_vertex + points.len();
    let first_plane = first_point + points.len();
    let first_line = first_plane + faces.len();
    let head = "$-1 -1 $-1";
    let mut text = String::from("23200 0 1 0 \n14 cadmpeg-tests 4 ACIS 0 \n1 1e-06 1e-10 \n");
    writeln!(text, "body {head} $1 $-1 $-1 #").unwrap();
    writeln!(text, "lump {head} $-1 $2 $0 #").unwrap();
    writeln!(text, "shell {head} $-1 $-1 ${first_face} $-1 $1 #").unwrap();
    for face in 0..faces.len() {
        let next = if face + 1 < faces.len() {
            format!("${}", first_face + face + 1)
        } else {
            "$-1".to_owned()
        };
        let sides = sides(face);
        writeln!(
            text,
            "face {head} {next} ${} $2 $-1 ${} forward {sides} #",
            loops + face,
            first_plane + face
        )
        .unwrap();
    }
    for face in 0..faces.len() {
        writeln!(
            text,
            "loop {head} $-1 ${} ${} #",
            first_coedge + 3 * face,
            first_face + face
        )
        .unwrap();
    }
    for (index, &(face, slot, edge, forward)) in coedges.iter().enumerate() {
        let ring = &uses[&edge];
        let place = ring.iter().position(|&at| at == index).unwrap();
        let partner = if ring.len() == 1 {
            "$-1".to_owned()
        } else {
            format!("${}", first_coedge + ring[(place + 1) % ring.len()])
        };
        writeln!(
            text,
            "coedge {head} ${} ${} {partner} ${} {} ${} 0 $-1 #",
            first_coedge + 3 * face + (slot + 1) % 3,
            first_coedge + 3 * face + (slot + 2) % 3,
            first_edge + edge,
            if forward { "forward" } else { "reversed" },
            loops + face
        )
        .unwrap();
    }
    for (index, &(start, end)) in edges.iter().enumerate() {
        writeln!(
            text,
            "edge {head} ${} 0 ${} 1 ${} ${} forward @7 unknown #",
            first_vertex + start,
            first_vertex + end,
            first_coedge + uses[&index][0],
            first_line + index
        )
        .unwrap();
    }
    for point in 0..points.len() {
        let edge = edges
            .iter()
            .position(|&(start, end)| start == point || end == point);
        writeln!(
            text,
            "vertex {head} ${} 0 ${} #",
            first_edge + edge.unwrap(),
            first_point + point
        )
        .unwrap();
    }
    for [x, y, z] in points {
        writeln!(text, "point {head} {x} {y} {z} #").unwrap();
    }
    for corners in faces {
        let [origin, second, third] = corners.map(|corner| points[corner].map(f64::from));
        let along = sub(second, origin);
        let across = sub(third, origin);
        let normal = unit([
            along[1] * across[2] - along[2] * across[1],
            along[2] * across[0] - along[0] * across[2],
            along[0] * across[1] - along[1] * across[0],
        ]);
        let axis = unit(along);
        writeln!(
            text,
            "plane-surface {head} {} {} {} {} {} {} {} {} {} forward_v I I I I #",
            origin[0],
            origin[1],
            origin[2],
            normal[0],
            normal[1],
            normal[2],
            axis[0],
            axis[1],
            axis[2]
        )
        .unwrap();
    }
    for &(start, end) in &edges {
        let (from, to) = (points[start].map(f64::from), points[end].map(f64::from));
        let along = sub(to, from);
        writeln!(
            text,
            "straight-curve {head} {} {} {} {} {} {} I I #",
            from[0], from[1], from[2], along[0], along[1], along[2]
        )
        .unwrap();
    }
    text.push_str("End-of-ASM-data \n");
    text
}

fn sub(a: [f64; 3], b: [f64; 3]) -> [f64; 3] {
    [a[0] - b[0], a[1] - b[1], a[2] - b[2]]
}

fn unit(v: [f64; 3]) -> [f64; 3] {
    let length = (v[0] * v[0] + v[1] * v[1] + v[2] * v[2]).sqrt();
    v.map(|value| value / length)
}

/// `text` with the token `token` of record `record` replaced by `value`.
pub fn with_token(text: &str, record: usize, token: usize, value: &str) -> String {
    let mut lines = text.lines().map(str::to_owned).collect::<Vec<_>>();
    let line = &mut lines[3 + record];
    let mut tokens = line.split(' ').collect::<Vec<_>>();
    tokens[token] = value;
    *line = tokens.join(" ");
    lines.push(String::new());
    lines.join("\n")
}

/// Decodes the SAT text of a body.
#[cfg(test)]
pub(crate) fn decode_text(text: &str, purpose: DecodePurpose) -> AsmBrep {
    super::with_service_context(text.as_bytes(), |ctx| {
        let parsed = crate::sat::parse(ctx, text.as_bytes()).expect("SAT parses");
        decode_with_purpose(
            ctx,
            &parsed.records,
            text.as_bytes(),
            "stream",
            crate::asm_format!("f3d"),
            purpose,
        )
        .expect("the solid decodes")
    })
    .expect("fixture is within the service input limit")
}
