// SPDX-License-Identifier: Apache-2.0
use crate::test_support::{
    fixture,
    review::{decode, members},
};
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

fn bundle(states: &[serde_json::Value]) -> Vec<u8> {
    bundle_of("hole", states)
}

fn bundle_of(name: &str, states: &[serde_json::Value]) -> Vec<u8> {
    members(&fixture(name), |members| {
        members.insert(
            "partstudios/studio/bodydetails/index.json".into(),
            json::to_vec(&(0..states.len()).collect::<Vec<_>>()).unwrap(),
        );
        for (index, state) in states.iter().enumerate() {
            members.insert(
                format!("partstudios/studio/bodydetails/{index}.json"),
                json::to_vec(
                    &json!({"microversionId":{"theId":"synthetic-microversion"},"bodies":state}),
                )
                .unwrap(),
            );
        }
    })
}

fn body(z: f64) -> serde_json::Value {
    json!([{"id":"plate","faces":[{"id":"entry","orientation":true,"surface":{"type":"PLANE","origin":[0.0,0.0,z],"normal":[0.0,0.0,1.0]}}],"vertices":[{"id":"a","point":[0.0,0.0,z]},{"id":"b","point":[0.01,0.0,z]}],"edges":[{"id":"side","vertices":["a","b"],"curve":{"type":"LINE","origin":[0.0,0.0,z],"direction":[1.0,0.0,0.0]}}]}])
}

#[test]
fn hole_input_evaluation_holds_extrude_body_and_carriers() {
    let result = decode(&bundle(&[json!([]), json!([]), body(0.002), body(0.002)]));
    let evaluations = &result.ir().design.evaluations;
    let state = &evaluations
        .iter()
        .map(|evaluation| &evaluation.content.as_ref().unwrap().delta)
        .find(|state| !state.records.bodies.is_empty())
        .unwrap();
    assert_eq!(state.records.bodies.len(), 1);
    assert_eq!(state.records.faces.len(), 1);
    assert_eq!(state.records.edges.len(), 1);
    assert!(state.records.edges[0].ends.is_some());
    assert_eq!(state.records.vertices.len(), 2);
    assert_eq!(state.records.surfaces.len(), 1);
    assert_eq!(state.records.curves.len(), 1);
    assert_eq!(state.owners.len(), 1);
    assert_eq!(state.records.faces[0].shell, state.records.shells[0].id);
    assert_eq!(state.records.regions[0].body, state.records.bodies[0].id);
    let positions: Vec<_> = evaluations
        .iter()
        .map(|evaluation| json::to_value(&evaluation.of).unwrap())
        .collect();
    for (i, position) in positions.iter().enumerate() {
        assert!(!positions[..i].contains(position), "{position}");
    }
}

#[test]
fn rollback_evaluations_are_deterministic_and_distinct() {
    let bytes = bundle(&[json!([]), json!([]), body(0.002), body(0.004)]);
    let first = decode(&bytes);
    let states = &first.ir().design.evaluations;
    for (i, state) in states.iter().enumerate() {
        assert!(states[..i].iter().all(|earlier| earlier.id != state.id));
    }
    assert_eq!(states, &decode(&bytes).ir().design.evaluations);
}

#[test]
fn later_rollback_state_shares_unchanged_records_with_its_base() {
    let result = decode(&bundle_of(
        "hole-forms",
        &[
            json!([]),
            json!([]),
            body(0.002),
            body(0.002),
            body(0.002),
            body(0.004),
        ],
    ));
    let states = &result.ir().design.evaluations;
    let content = |i: usize| states[i].content.as_ref().unwrap();
    let base = |i: usize| json::to_value(&content(i).base).unwrap();
    assert_eq!(states.len(), 4);
    assert_eq!(base(0), json!({"kind":"empty"}));
    for i in 1..states.len() {
        assert_eq!(
            base(i),
            json!({"kind":"evaluation","value":states[i - 1].id.as_str()})
        );
    }
    let first = &content(1).delta.records;
    assert_eq!(first.bodies.len(), 1);
    assert_eq!(first.faces.len(), 1);
    let unchanged = &content(2).delta;
    assert!(unchanged.records.bodies.is_empty());
    assert!(unchanged.records.faces.is_empty());
    assert!(unchanged.records.surfaces.is_empty());
    assert!(unchanged.removed.is_empty());
    assert!(unchanged.owners.is_empty());
    let moved = &content(3).delta.records;
    assert!(moved.bodies.is_empty());
    assert!(moved.faces.is_empty());
    assert_eq!(moved.surfaces.len(), 1);
    assert_eq!(moved.points.len(), 2);
    assert!(content(3).delta.removed.is_empty());
}

#[test]
fn rollback_edge_without_vertices_takes_its_stated_end_points() {
    let state = json!([{"id":"plate","faces":[],"vertices":[],"edges":[{"id":"upright","vertices":[],
        "curve":{"type":"LINE","origin":[0.0,0.0,0.0],"direction":[0.0,0.0,1.0]},
        "geometry":{"startPoint":{"x":0.0,"y":0.0,"z":0.0},"endPoint":{"x":0.0,"y":0.0,"z":0.002}}}]}]);
    let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
    let records = &result
        .ir()
        .design
        .evaluations
        .iter()
        .map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records)
        .find(|records| !records.edges.is_empty())
        .unwrap();
    assert_eq!(records.edges.len(), 1);
    let rows = json::to_value(records).unwrap();
    let find = |arena: &str, id: &serde_json::Value| {
        rows[arena]
            .as_array()
            .unwrap()
            .iter()
            .find(|row| &row["id"] == id)
            .unwrap()
            .clone()
    };
    let z = |role: &str| {
        let vertex = find("vertices", &rows["edges"][0]["ends"][role]);
        find("points", &vertex["point"])["position"]["z"]
            .as_f64()
            .unwrap()
    };
    assert!(z("start").abs() < 1e-9);
    assert!((z("end") - 2.0).abs() < 1e-9);
}

#[test]
fn rollback_records_carry_their_onshape_ids_as_native_names() {
    let result = decode(&bundle_of(
        "hole-forms",
        &[
            json!([]),
            json!([]),
            body(0.002),
            body(0.002),
            body(0.002),
            body(0.004),
        ],
    ));
    let states = &result.ir().design.evaluations;
    let names = |i: usize| &states[i].content.as_ref().unwrap().delta.names;
    let natives: std::collections::BTreeSet<(String, String)> = names(1)
        .iter()
        .map(|(entity, entry)| {
            let entity = json::to_value(entity).unwrap();
            let entry = json::to_value(entry.as_ref().unwrap()).unwrap();
            assert_eq!(entry["native"]["codec"], "onshape");
            (
                entity["kind"].as_str().unwrap().to_owned(),
                entry["native"]["value"]["value"]
                    .as_str()
                    .unwrap()
                    .to_owned(),
            )
        })
        .collect();
    let expected: std::collections::BTreeSet<(String, String)> = [
        ("body", "plate"),
        ("face", "entry"),
        ("edge", "side"),
        ("vertex", "a"),
        ("vertex", "b"),
    ]
    .into_iter()
    .map(|(kind, native)| (kind.to_owned(), native.to_owned()))
    .collect();
    assert_eq!(natives, expected);
    assert!(names(2).is_empty());
    assert!(names(3).is_empty());
}

#[test]
fn rollback_carriers_report_each_assumption_once() {
    let mut state = body(0.002);
    state[0]["faces"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"bore","surface":{"type":"CYLINDER","origin":[0.0,0.0,0.0],"axis":[0.0,0.0,1.0],"radius":0.001}}));
    let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
    let codes: Vec<String> = result
        .report()
        .losses
        .iter()
        .map(|loss| loss.code.to_string())
        .filter(|code| code.ends_with("-assumed") && code.contains("evaluation"))
        .collect();
    for code in [
        "onshape/history.evaluation-face-sense-assumed",
        "onshape/history.evaluation-reference-direction-assumed",
        "onshape/history.evaluation-cylinder-axis-assumed",
    ] {
        assert_eq!(codes.iter().filter(|c| *c == code).count(), 1, "{codes:?}");
    }
}

#[test]
fn rollback_cone_and_torus_each_charge_their_own_axis_assumption() {
    let cone = json!({"type":"CONE","origin":[0.0,0.0,0.0],"axis":[0.0,0.0,1.0],
        "radius":0.001,"halfAngle":0.5});
    let torus = json!({"type":"TORUS","origin":[0.0,0.0,0.0],"axis":[0.0,0.0,1.0],
        "majorRadius":0.004,"minorRadius":0.001});
    for (surface, kind) in [(cone, "cone"), (torus, "torus")] {
        let mut state = body(0.002);
        state[0]["faces"][0]["surface"] = surface;
        let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
        let carriers: Vec<_> = result
            .ir()
            .design
            .evaluations
            .iter()
            .flat_map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records.surfaces)
            .map(|surface| json::to_value(&surface.geometry).unwrap()["value"]["kind"].clone())
            .collect();
        assert_eq!(carriers, [json!(kind)]);
        let axis: Vec<String> = result
            .report()
            .losses
            .iter()
            .map(|loss| loss.code.to_string())
            .filter(|code| code.contains("evaluation") && code.contains("axis"))
            .collect();
        assert_eq!(
            axis,
            [format!("onshape/history.evaluation-{kind}-axis-assumed")]
        );
    }
}

#[test]
fn rollback_stored_loops_keep_order_roles_and_repeated_edge_uses() {
    let mut state = body(0.002);
    state[0]["faces"][0]["loops"] = json!([{"isOuter":true,"coedges":[
        {"edgeId":"side","orientation":true},
        {"edgeId":"side","orientation":false}]}]);
    let result = decode(&bundle(&[json!([]), json!([]), state]));
    let records = result
        .ir()
        .design
        .evaluations
        .iter()
        .map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records)
        .find(|records| !records.faces.is_empty())
        .unwrap();
    let rows = json::to_value(records).unwrap();
    assert_eq!(rows["faces"][0]["loops"]["kind"], "classified");
    assert_eq!(records.loops.len(), 1);
    assert_eq!(records.coedges.len(), 2);
    assert_eq!(rows["coedges"][0]["sense"], "forward");
    assert_eq!(rows["coedges"][1]["sense"], "reversed");
    assert_eq!(records.coedges[0].radial_next, records.coedges[1].id);
    assert_eq!(records.coedges[1].radial_next, records.coedges[0].id);
    assert!(records.shells[0].members.is_empty());
}

#[test]
fn rollback_missing_edge_keeps_only_the_proven_loops() {
    let mut state = body(0.002);
    state[0]["faces"][0]["loops"] = json!([
        {"isOuter":true,"coedges":[{"edgeId":"side","orientation":true}]},
        {"isOuter":false,"coedges":[{"edgeId":"absent","orientation":false}]}]);
    let result = decode(&bundle(&[json!([]), json!([]), state]));
    let records = result
        .ir()
        .design
        .evaluations
        .iter()
        .map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records)
        .find(|records| !records.faces.is_empty())
        .unwrap();
    assert!(records.faces[0].loops.is_partial());
    assert_eq!(records.loops.len(), 1);
    assert_eq!(records.coedges.len(), 1);
    assert!(result.report().losses.iter().any(|loss| loss
        .message
        .contains("rollback face boundary is incomplete")
        && loss.message.contains("subject: entry")));
}

#[test]
fn a_loop_without_edges_on_a_plane_is_the_vertex_that_lies_on_it() {
    let touched = |vertices: Value| {
        json!([{"id":"block","type":"SOLID","vertices":vertices,
            "edges":[{"id":"rim","curve":{"type":"CIRCLE","origin":[0.0,0.0,0.002],
                "normal":[0.0,0.0,1.0],"radius":0.002},"vertices":[]}],
            "faces":[{"id":"top","orientation":true,
                "surface":{"type":"PLANE","origin":[0.005,0.0,0.002],"normal":[0.0,0.0,1.0]},
                "loops":[{"isOuter":false,"coedges":[]},
                    {"isOuter":true,"coedges":[{"edgeId":"rim","orientation":true}]}]}]}])
    };
    for (vertices, whole) in [
        (json!([{"id":"touch","point":[0.001,0.0,0.002]}]), true),
        (json!([{"id":"touch","point":[0.001,0.0,0.003]}]), false),
        (
            json!([{"id":"touch","point":[0.001,0.0,0.002]},
                {"id":"second","point":[0.0,0.001,0.002]}]),
            false,
        ),
    ] {
        let result = decode(&bundle(&[touched(vertices.clone())]));
        let records = &result.ir().design.evaluations[0]
            .content
            .as_ref()
            .unwrap()
            .delta
            .records;
        assert_eq!(records.faces[0].loops.is_partial(), !whole, "{vertices}");
        let lone = records
            .loops
            .iter()
            .filter(|row| json::to_value(row).unwrap()["boundary"]["kind"] == "vertex")
            .count();
        assert_eq!(lone, usize::from(whole), "{vertices}");
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_loop_without_edges_on_an_unstated_surface_is_the_one_vertex_left() {
    let dome = |kind: &str, vertices: Value, bare: usize| {
        let mut loops = vec![json!({"isOuter":true,"coedges":[
            {"edgeId":"rim","orientation":true}]})];
        loops.extend(vec![json!({"isOuter":false,"coedges":[]}); bare]);
        json!([{"id":"dome","type":"SOLID","vertices":vertices,
            "edges":[{"id":"rim","curve":{"type":"CIRCLE","origin":[0.0,0.0,0.0],
                "normal":[0.0,0.0,1.0],"radius":0.002},"vertices":[]}],
            "faces":[{"id":"cap","orientation":true,"surface":{"type":kind},"loops":loops}]}])
    };
    let one = json!([{"id":"pole","point":[0.0,0.0,0.001]}]);
    let two = json!([{"id":"pole","point":[0.0,0.0,0.001]},
        {"id":"second","point":[0.0,0.0,0.002]}]);
    for (kind, vertices, bare, whole) in [
        ("OTHER", one.clone(), 1, true),
        ("OTHER", two, 1, false),
        ("OTHER", one.clone(), 2, false),
        ("OTHER", json!([]), 1, false),
        ("CONE", one, 1, false),
    ] {
        let result = decode(&bundle(&[dome(kind, vertices.clone(), bare)]));
        let records = &result.ir().design.evaluations[0]
            .content
            .as_ref()
            .unwrap()
            .delta
            .records;
        let case = format!("{kind} {vertices} {bare}");
        assert_eq!(records.faces[0].loops.is_partial(), !whole, "{case}");
        let lone = records
            .loops
            .iter()
            .filter(|row| json::to_value(row).unwrap()["boundary"]["kind"] == "vertex")
            .count();
        assert_eq!(lone, usize::from(whole), "{case}");
        let assumed = result.report().losses.iter().any(|loss| {
            crate::loss::OnshapeLossCode::EvaluationBoundaryVertexAssumed.matches(loss)
        });
        assert_eq!(assumed, whole, "{case}");
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_loop_without_edges_on_a_cone_is_its_tip() {
    // The cone has radius 2 mm at height 2 mm and a half angle of 45 degrees.
    let cone = |vertices: Value| {
        json!([{"id":"spike","type":"SOLID","vertices":vertices,
            "edges":[{"id":"rim","curve":{"type":"CIRCLE","origin":[0.0,0.0,0.002],
                "normal":[0.0,0.0,1.0],"radius":0.002},"vertices":[]}],
            "faces":[{"id":"side","orientation":true,
                "surface":{"type":"CONE","origin":[0.0,0.0,0.002],"axis":[0.0,0.0,1.0],
                    "radius":0.002,"halfAngle":std::f64::consts::FRAC_PI_4},
                "loops":[{"isOuter":false,"coedges":[]},
                    {"isOuter":true,"coedges":[{"edgeId":"rim","orientation":true}]}]}]}])
    };
    for (vertices, whole) in [
        (json!([{"id":"tip","point":[0.0,0.0,0.0]}]), true),
        (json!([{"id":"tip","point":[0.0,0.0,0.001]}]), false),
        (json!([]), false),
    ] {
        let result = decode(&bundle(&[cone(vertices.clone())]));
        let records = &result.ir().design.evaluations[0]
            .content
            .as_ref()
            .unwrap()
            .delta
            .records;
        assert_eq!(records.faces[0].loops.is_partial(), !whole, "{vertices}");
        let loops: Vec<Value> = records
            .loops
            .iter()
            .map(|row| json::to_value(row).unwrap()["boundary"]["kind"].clone())
            .collect();
        assert_eq!(loops.contains(&json!("vertex")), whole, "{vertices}");
        assert_eq!(loops.len(), 1 + usize::from(whole), "{vertices}");
        let shell = json::to_value(&records.shells[0]).unwrap();
        let free = shell["members"]
            .as_array()
            .into_iter()
            .flatten()
            .any(|member| member["kind"] == "free_vertex");
        assert_eq!(free, vertices.as_array().unwrap().len() == 1 && !whole);
        crate::test_support::review::validate(result);
    }
}

#[test]
fn rollback_point_body_has_a_free_vertex_shell() {
    let state =
        json!([{"id":"point-body","type":"POINT","vertices":[{"id":"tip","point":[0.0,0.0,0.0]}]}]);
    let result = decode(&bundle(&[state]));
    let records = &result.ir().design.evaluations[0]
        .content
        .as_ref()
        .unwrap()
        .delta
        .records;
    assert_eq!(records.bodies.len(), 1);
    assert_eq!(records.vertices.len(), 1);
    let shell = json::to_value(&records.shells[0]).unwrap();
    assert_eq!(shell["members"][0]["kind"], "free_vertex");
    assert_eq!(
        shell["members"][0]["id"],
        json::to_value(&records.vertices[0].id).unwrap()
    );
}

#[test]
fn rollback_leftover_vertex_is_kept_as_a_free_vertex() {
    let state = json!([{"id":"filtered","type":"SOLID","vertices":[{"id":"unused","point":[0.001,0.002,0.003]}]}]);
    let result = decode(&bundle(&[state]));
    let records = &result.ir().design.evaluations[0]
        .content
        .as_ref()
        .unwrap()
        .delta
        .records;
    assert_eq!(records.vertices.len(), 1);
    let position = json::to_value(&records.points[0]).unwrap()["position"].clone();
    for (axis, expected) in [("x", 1.0), ("y", 2.0), ("z", 3.0)] {
        assert!((position[axis].as_f64().unwrap() - expected).abs() < 1e-9);
    }
    let shell = json::to_value(&records.shells[0]).unwrap();
    assert_eq!(
        shell["members"],
        json!([{"kind": "free_vertex", "id": records.vertices[0].id}])
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| { loss.code.to_string() == "onshape/history.evaluation-vertex-unowned" }));
    crate::test_support::review::validate(result);
}

#[test]
fn rollback_point_vertex_is_shared_between_states() {
    let state =
        json!([{"id":"point-body","type":"POINT","vertices":[{"id":"tip","point":[0.0,0.0,0.0]}]}]);
    let result = decode(&bundle_of(
        "hole-forms",
        &[json!([]), json!([]), state.clone(), state.clone(), state],
    ));
    let states = &result.ir().design.evaluations;
    assert_eq!(states.len(), 3);
    let first = &states[1].content.as_ref().unwrap().delta;
    assert_eq!(first.records.vertices.len(), 1);
    let next = &states[2].content.as_ref().unwrap().delta;
    assert!(next.records.vertices.is_empty());
    assert!(next.removed.is_empty());
}

#[test]
fn rollback_loss_is_stated_once_for_a_body_in_several_states() {
    let result = decode(&bundle_of(
        "hole-forms",
        &[json!([]), json!([]), body(0.002), body(0.002), body(0.002)],
    ));
    assert_eq!(result.ir().design.evaluations.len(), 3);
    let grouping = result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.message.contains("one general region and shell"))
        .count();
    assert_eq!(grouping, 1);
}

#[test]
fn rollback_evaluation_resolves_fillet_edge_picks() {
    let result = decode(&fixture("plate-fillet"));
    let op = crate::test_support::review::design_operation(result.ir(), "Corner round");
    assert_eq!(
        op["value"]["sets"][0]["edges"]["picks"]["value"][0]["resolved"],
        json!([{"kind": "edge", "value": "onshape:model:edge#upright"}]),
        "{op}"
    );
}

#[test]
fn rollback_evaluation_resolves_fillet_edge_picks_with_tangent_propagation() {
    let bytes = crate::test_support::review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            value["features"][2]["parameters"]
                .as_array_mut()
                .unwrap()
                .push(json!({"parameterId": "tangentPropagation", "value": true}));
        }
    });
    let result = decode(&bytes);
    let op = crate::test_support::review::design_operation(result.ir(), "Corner round");
    let picks = &op["value"]["sets"][0]["edges"]["picks"];
    assert_eq!(picks["kind"], "rule", "{op}");
    assert_eq!(
        picks["value"]["terms"][0]["seeds"][0]["resolved"],
        json!([{"kind": "edge", "value": "onshape:model:edge#upright"}]),
        "{op}"
    );
    crate::test_support::review::validate(result);
}

#[test]
fn rollback_open_arcs_without_a_range_charge_their_body_once() {
    let arc = |ends: serde_json::Value| {
        json!({"id":ends[0],"vertices":ends,"curve":{"type":"CIRCLE","origin":[0.0,0.0,0.002],
            "normal":[0.0,0.0,1.0],"radius":0.01}})
    };
    for (edges, charged) in [
        (vec![arc(json!(["a", "b"])), arc(json!(["b", "a"]))], 1),
        (vec![arc(json!(["a"]))], 0),
    ] {
        let mut state = body(0.002);
        state[0]["edges"] = json!(edges);
        let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
        let records: Vec<_> = result
            .ir()
            .design
            .evaluations
            .iter()
            .flat_map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records.edges)
            .collect();
        assert_eq!(records.len(), edges.len(), "{:?}", result.report().losses);
        assert!(records.iter().all(|edge| edge.param_range().is_none()));
        let losses = result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code.to_string() == "onshape/history.evaluation-arc-range-unstated")
            .count();
        assert_eq!(losses, charged, "{:?}", result.report().losses);
    }
}

#[test]
fn rollback_evaluation_resolves_combine_and_extrude_body_picks() {
    let combine_result = decode(&fixture("derived"));
    let combine = crate::test_support::review::design_operation(combine_result.ir(), "Cut");
    assert_eq!(
        combine["value"]["target"]["picks"]["value"][0]["resolved"],
        json!([{"kind": "body", "value": "onshape:model:body#base"}]),
        "{combine}"
    );
    assert_eq!(
        combine["value"]["tools"]["picks"]["value"][0]["resolved"],
        json!([{"kind": "body", "value": "onshape:model:body#inserted"}]),
        "{combine}"
    );
    let pocket_bytes = crate::test_support::review::edit(
        &fixture("plate-fillet"),
        |path, value| {
            if path.ends_with("/features.json") {
                value["features"][2] = json!({
                    "featureId": "Pocket",
                    "featureType": "extrude",
                    "name": "Pocket",
                    "parameters": [
                        {"parameterId": "bodyType", "value": "SOLID"},
                        {"parameterId": "operationType", "value": "REMOVE"},
                        {"parameterId": "entities", "queries": [{"btType": "BTMIndividualSketchRegionQuery-140", "featureId": "Base sketch"}]},
                        {"parameterId": "endBound", "value": "BLIND"},
                        {"parameterId": "depth", "expression": "1 mm"},
                        {"parameterId": "defaultScope", "value": false},
                        {"parameterId": "booleanScope", "queries": [{"deterministicIds": ["body"]}]}
                    ]
                });
            }
        },
    );
    let pocket_result = decode(&pocket_bytes);
    let pocket = crate::test_support::review::design_operation(pocket_result.ir(), "Pocket");
    assert_eq!(
        pocket["value"]["output"]["boolean"]["targets"]["picks"]["value"][0]["resolved"],
        json!([{"kind": "body", "value": "onshape:model:body#body"}]),
        "{pocket}"
    );
}

/// The middle point selects one of the two arcs between the vertices. The parameter increases from
/// the first vertex to the second one, about the reversed normal for a clockwise edge.
#[test]
fn rollback_arcs_take_their_range_from_the_stored_points() {
    let quarter = std::f64::consts::FRAC_PI_2;
    let point = |angle: f64, major: f64, minor: f64| {
        json!([major * angle.cos(), minor * angle.sin(), 0.002])
    };
    for (kind, minor) in [("CIRCLE", 0.01), ("ELLIPSE", 0.004)] {
        for (sweep, moved, stated) in [
            (quarter, 0.0, true),
            (-3.0 * quarter, 0.0, true),
            (3.0 * quarter, 0.0, true),
            (-quarter, 0.0, true),
            (quarter, 1e-5, false),
        ] {
            let at = |angle: f64| point(angle, 0.01, minor);
            let (first, last) = (0.3, 0.3 + sweep);
            let mut state = body(0.002);
            state[0]["vertices"] = json!([
                {"id":"a","point":at(first)},{"id":"b","point":at(last)}]);
            state[0]["edges"] = json!([{"id":"arc","vertices":["a","b"],
                "curve":{"type":kind,"origin":[0.0,0.0,0.002],"normal":[0.0,0.0,1.0],
                    "radius":0.01,"majorAxis":[1.0,0.0,0.0],"majorRadius":0.01,"minorRadius":minor},
                "geometry":{"startPoint":at(first),"endPoint":at(last),
                    "midPoint":point(first + sweep / 2.0, 0.01 + moved, minor + moved)}}]);
            let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
            let evaluations = &result.ir().design.evaluations;
            let records = evaluations
                .iter()
                .map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records)
                .find(|records| !records.edges.is_empty())
                .unwrap();
            let range = records.edges[0].param_range();
            assert_eq!(range.is_some(), stated, "{kind} {sweep} {moved}");
            let charged = result.report().losses.iter().any(|loss| {
                loss.code.to_string() == "onshape/history.evaluation-arc-range-unstated"
            });
            assert_eq!(charged, !stated, "{kind} {sweep} {moved}");
            if let Some(range) = range {
                let [from, to] = range.get();
                assert!((to - from - sweep.abs()).abs() < 1e-9, "{kind} {sweep}");
                let curve = json::to_value(&records.curves[0]).unwrap();
                let axis = curve["geometry"]["value"]["axis"]["z"].as_f64().unwrap();
                assert_eq!(axis, sweep.signum(), "{kind} {sweep}");
            }
            crate::test_support::review::validate(result);
        }
    }
}

#[test]
fn a_whole_circle_of_a_rollback_state_starts_at_its_stored_start_point() {
    let at = |angle: f64| json!([0.01 * angle.cos(), 0.01 * angle.sin(), 0.002]);
    let (start, half) = (2.1_f64, std::f64::consts::PI);
    for (vertices, middle, turned) in [
        (json!([]), start + half, true),
        (json!(["a"]), start + half, true),
        (json!([]), start + 1.0, false),
        (json!(["b"]), start + half, false),
    ] {
        let mut state = body(0.002);
        state[0]["vertices"] = json!([
            {"id":"a","point":at(start)},{"id":"b","point":at(start + 1.0)}]);
        state[0]["edges"] = json!([{"id":"rim","vertices":vertices,
            "curve":{"type":"CIRCLE","origin":[0.0,0.0,0.002],"normal":[0.0,0.0,1.0],"radius":0.01},
            "geometry":{"startPoint":at(start),"endPoint":at(start),"midPoint":at(middle)}}]);
        let result = decode(&bundle(&[json!([]), json!([]), state.clone(), state]));
        let evaluations = &result.ir().design.evaluations;
        let records = evaluations
            .iter()
            .map(|evaluation| &evaluation.content.as_ref().unwrap().delta.records)
            .find(|records| !records.edges.is_empty())
            .unwrap();
        let curve = json::to_value(&records.curves[0]).unwrap();
        let zero = &curve["geometry"]["value"]["ref_direction"];
        let gap = (zero["x"].as_f64().unwrap() - start.cos())
            .hypot(zero["y"].as_f64().unwrap() - start.sin());
        assert_eq!(gap < 1e-12, turned, "{vertices} {middle}");
        let range = records.edges[0]
            .param_range()
            .map(cadmpeg_ir::scalar::FiniteVector::get);
        let whole = turned && vertices != json!([]);
        assert_eq!(
            range,
            whole.then_some([0.0, 2.0 * half]),
            "{vertices} {middle}"
        );
        crate::test_support::review::validate(result);
    }
}

#[test]
fn a_stored_state_states_the_area_of_its_solids_and_sheets() {
    use cadmpeg_ir::declared_measures::{DeclaredQuantity, DeclaredTarget};
    let areas = |kind: &str, area: &Value| {
        let mut state = body(0.002);
        state[0]["type"] = json!(kind);
        state[0]["faces"][0]["area"] = area.clone();
        decode(&bundle(&[json!([]), json!([]), state]))
            .ir()
            .model
            .declared_measures
            .iter()
            .map(|measure| {
                assert!(matches!(&measure.target, DeclaredTarget::State(_)));
                match &measure.quantity {
                    DeclaredQuantity::SolidArea { value } => ("solid", value.get().round()),
                    DeclaredQuantity::SheetArea { value } => ("sheet", value.get().round()),
                    _ => ("another", 0.0),
                }
            })
            .collect::<Vec<_>>()
    };
    // 240 square millimetres, stated in square metres.
    let stated = json!(240.0e-6);
    assert_eq!(areas("SOLID", &stated), [("solid", 240.0)]);
    assert_eq!(areas("SHEET", &stated), [("sheet", 240.0)]);
    assert_eq!(areas("SOLID", &Value::Null), []);
}
