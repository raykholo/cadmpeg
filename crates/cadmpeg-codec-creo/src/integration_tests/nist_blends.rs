// SPDX-License-Identifier: Apache-2.0
//! The edges that the rounds and the chamfer of NIST CTC-01 replace, and the
//! body that its joining and cutting extrusions change.
//!
//! A face is named by its extrusion and the section entity that swept it, or
//! by the end of the extrusion it caps. The names come from the stored contour
//! records and generated-entity tables of the part.

use std::collections::BTreeSet;

use cadmpeg_test_support::EditableDecodeResult;
use serde_json::Value;

use crate::test_support::test_design as design;

const EPS_SIZE_MM: f64 = 1.0e-9;

type Edge = (BTreeSet<String>, BTreeSet<String>);

fn face_name(face: &Value) -> String {
    let face = &face["value"];
    let feature = face["feature"]
        .as_str()
        .and_then(|id| id.strip_prefix("creo:model:feature#"))
        .expect("producing feature");
    match face["role"]["kind"].as_str() {
        Some("side") => {
            let entity = face["generator"]["value"]
                .as_str()
                .and_then(|id| id.rsplit(':').next())
                .expect("section entity");
            format!("{feature}:{entity}")
        }
        Some(cap @ ("start" | "end")) => format!("{feature} {cap}"),
        role => panic!("a side face or a cap: {role:?}"),
    }
}

fn picked_edges(set: &Value) -> Vec<Edge> {
    let names = |faces: &Value| {
        faces
            .as_array()
            .expect("faces")
            .iter()
            .map(face_name)
            .collect()
    };
    set["edges"]["picks"]["value"]
        .as_array()
        .unwrap_or_else(|| panic!("named edges: {set:#}"))
        .iter()
        .map(|pick| {
            let target = &pick["target"]["value"];
            assert_eq!(target["kind"], "bounded", "{pick:#}");
            (
                names(&target["value"]["faces"]),
                names(&target["value"]["ends"]),
            )
        })
        .collect()
}

fn edge(faces: [&str; 2], ends: &[&str]) -> Edge {
    let owned = |names: &[&str]| names.iter().map(|name| (*name).to_owned()).collect();
    (owned(&faces), owned(ends))
}

fn between(pairs: &[[&str; 2]]) -> Vec<Edge> {
    pairs.iter().map(|pair| edge(*pair, &[])).collect()
}

pub(super) fn nist_ctc_01_blends_name_the_edges_they_round(result: &EditableDecodeResult) {
    let mut radius_10 = between(&[
        ["103:39", "103:40"],
        ["103:40", "103:41"],
        ["103:34", "103:35"],
        ["103:33", "103:34"],
        ["103:77", "103:78"],
        ["103:78", "103:79"],
        ["103:76", "103:79"],
        ["103:76", "103:77"],
        ["103:19", "618 end"],
        ["103:17", "618 end"],
        ["103:11", "618 end"],
        ["103:13", "618 end"],
    ]);
    // Each wall of the cut meets its floor in two edges.
    radius_10.extend([
        edge(["618 end", "618:6"], &["103:5", "103:11"]),
        edge(["618 end", "618:6"], &["103:7", "103:13"]),
        edge(["618 end", "618:4"], &["103:7", "103:19"]),
        edge(["618 end", "618:4"], &["103:5", "103:17"]),
    ]);
    let boss_walls = ["2233:4", "2233:5", "2233:6", "2233:7", "2233:8", "2233:9"];
    for (feature_id, kind, size_mm, edges) in [
        (
            857,
            "radius",
            50.0,
            between(&[
                ["103:7", "103:21"],
                ["103:7", "103:4"],
                ["103:21", "103:19"],
                ["103:17", "103:6"],
                ["103:6", "103:5"],
                ["103:20", "103:11"],
                ["103:13", "103:4"],
            ]),
        ),
        (
            1042,
            "radius",
            25.0,
            between(&[
                ["103:19", "103:16"],
                ["103:129", "103:17"],
                ["103:11", "103:12"],
                ["103:42", "103:13"],
            ]),
        ),
        (1216, "radius", 10.0, radius_10),
        (
            2282,
            "radius",
            5.0,
            between(&boss_walls.map(|wall| ["103 start", wall])),
        ),
        (
            2456,
            "distance",
            5.0,
            between(&boss_walls.map(|wall| ["2233 end", wall])),
        ),
    ] {
        let operation = &design::feature(result.ir(), feature_id)
            .definition
            .operation;
        let text = serde_json::to_string(operation).expect("operation");
        let wire = serde_json::from_str::<Value>(&text).expect("wire form");
        let set = &wire["value"]["sets"][0];
        let size = if kind == "radius" {
            &set["section"]["size"]
        } else {
            &set["size"]
        };
        assert_eq!(size["kind"], kind, "feature {feature_id}: {set:#}");
        let stated = size["value"]["value"].as_f64().expect("literal size");
        assert!(
            (stated - size_mm).abs() <= EPS_SIZE_MM,
            "feature {feature_id}: {stated}"
        );
        if kind == "distance" {
            // The dimension rows of the chamfer store this number.
            assert_eq!(stated.to_bits(), size_mm.to_bits());
        }
        let picked = picked_edges(set);
        assert_eq!(picked.len(), edges.len(), "feature {feature_id}");
        assert_eq!(
            picked.into_iter().collect::<BTreeSet<_>>(),
            edges.into_iter().collect::<BTreeSet<_>>(),
            "feature {feature_id}"
        );
    }
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code
            == crate::loss::CreoLossCode::FeatureBlendEdgeInferred.kind()
            || loss.code == crate::loss::CreoLossCode::FeatureRecognizedIncomplete.kind()
            || loss.code == crate::loss::CreoLossCode::FeatureBlendEdgesContradicted.kind()
            || loss.code == crate::loss::CreoLossCode::FeatureBlendEdgesUnnamed.kind()));
    affected_lists_of_the_blends(result);
}

/// The row of each extrusion after 103 states one body, whose first geometry
/// extrusion 103 generated.
pub(super) fn nist_ctc_01_extrusions_change_the_first_solid(result: &EditableDecodeResult) {
    for feature_id in [2233, 618, 3646] {
        let operation = &design::feature(result.ir(), feature_id)
            .definition
            .operation;
        let text = serde_json::to_string(operation).expect("operation");
        let wire = serde_json::from_str::<Value>(&text).expect("wire form");
        let targets = &wire["value"]["output"]["boolean"]["targets"];
        assert_eq!(targets["at"]["kind"], "input", "{feature_id}");
        let picks = targets["picks"]["value"]
            .as_array()
            .unwrap_or_else(|| panic!("named targets: {targets:#}"));
        assert_eq!(picks.len(), 1, "{feature_id}");
        assert_eq!(picks[0]["target"]["kind"], "feature_result");
        assert_eq!(picks[0]["target"]["value"], "creo:model:feature#103");
    }
    let kind = crate::loss::CreoLossCode::FeatureBooleanTargetInferred.kind();
    let notes = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == kind)
        .collect::<Vec<_>>();
    assert_eq!(notes.len(), 1);
    for feature_id in [2233, 618, 3646] {
        let id = format!("creo:model:feature#{feature_id}");
        assert!(notes[0].message.contains(&id), "{}", notes[0].message);
    }
}

/// The counts, and the first and last identifier of each list, as the rows of
/// the part state them. The chamfer inherits both counts from round 2282.
fn affected_lists_of_the_blends(result: &EditableDecodeResult) {
    let native = result.ir().native.namespace_any("creo").expect("native");
    let records = &native.arenas()["feature_replay_affected_ids"];
    let ends = |ids: &Value| {
        let ids = ids.as_array().expect("identifiers");
        let id = |id: Option<&Value>| id.and_then(Value::as_u64).expect("identifier");
        (ids.len(), id(ids.first()), id(ids.last()))
    };
    for (feature_id, faces, edges, extent) in [
        (857, (12, 106, 282), (35, 115, 1917), ["explicit"; 2]),
        (
            1042,
            (12, 106, 637),
            (40, 118, 2055),
            ["inherited", "explicit"],
        ),
        (1216, (24, 106, 1058), (62, 134, 2059), ["explicit"; 2]),
        (2282, (7, 106, 2260), (12, 2244, 2273), ["explicit"; 2]),
        (2456, (7, 2243, 2260), (12, 2428, 2444), ["inherited"; 2]),
    ] {
        let fields = records
            .iter()
            .map(|record| record.fields().expect("fields"))
            .find(|fields| fields["owner_feature_id"] == feature_id)
            .unwrap_or_else(|| panic!("affected lists of feature {feature_id}"));
        assert_eq!(ends(&fields["geometry_ids"]), faces, "{feature_id}");
        assert_eq!(ends(&fields["edge_ids"]), edges, "{feature_id}");
        assert_eq!(fields["geometry_extent"], extent[0], "{feature_id}");
        assert_eq!(fields["edge_extent"], extent[1], "{feature_id}");
    }
}
