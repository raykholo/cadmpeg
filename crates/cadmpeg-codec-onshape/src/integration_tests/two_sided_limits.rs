// SPDX-License-Identifier: Apache-2.0
//! The second side of a two-sided extrude and the `UP_TO_BODY` end.
#![allow(clippy::indexing_slicing)]

use cadmpeg_core::json;
use serde_json::Value;

use crate::test_support::fixture;
use crate::test_support::review::{decode, design_operation, edit, parameter, validate};

/// The plate bundle with an extrude in place of the fillet, whose rows follow
/// the profile. A `datum` feature replaces the first extrude.
fn two_sided(datum: bool, rows: &[Value]) -> Vec<u8> {
    edit(&fixture("plate-fillet"), |path, document| {
        if path != "partstudios/studio/features.json" {
            return;
        }
        if datum {
            document["features"][1] = json!({"btType":"BTMFeature-134","featureId":"offset",
                "name":"Offset","featureType":"cPlane","parameters":[
                    {"parameterId":"cplaneType","value":"OFFSET"},
                    {"parameterId":"entities","queries":[{"featureId":"Top"}]},
                    {"parameterId":"offset","expression":"7 mm"},
                    {"parameterId":"oppositeDirection","value":false}]});
        }
        let mut parameters = vec![
            json!({"parameterId":"bodyType","value":"SOLID"}),
            json!({"parameterId":"operationType","value":"NEW"}),
            json!({"parameterId":"entities","queries":[
                {"btType":"BTMIndividualSketchRegionQuery-140","featureId":"Base sketch"}]}),
        ];
        parameters.extend_from_slice(rows);
        document["features"][2] = json!({"btType":"BTMFeature-134","featureId":"Sides",
            "name":"Sides","featureType":"extrude"});
        document["features"][2]["parameters"] = json!(parameters);
    })
}

fn selected(key: &str, id: &str) -> Value {
    json!({"parameterId":key,"queries":[{"deterministicIds":[id]}]})
}

fn second_direction_charged(result: &cadmpeg_ir::codec::DecodeResult) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.local_code() == "extrude.second-direction-assumed")
}

#[test]
fn a_blind_second_side_takes_its_sign_from_the_two_direction_flags() {
    for reversed in [false, true] {
        for second in [false, true] {
            let result = decode(&two_sided(
                false,
                &[
                    json!({"parameterId":"endBound","value":"BLIND"}),
                    json!({"parameterId":"depth","expression":"5 mm"}),
                    json!({"parameterId":"oppositeDirection","value":reversed}),
                    json!({"parameterId":"hasSecondDirection","value":true}),
                    json!({"parameterId":"secondDirectionBound","value":"BLIND"}),
                    json!({"parameterId":"secondDirectionDepth","expression":"3 mm"}),
                    json!({"parameterId":"secondDirectionOppositeDirection","value":second}),
                ],
            ));
            let start = &design_operation(result.ir(), "Sides")["value"]["span"]["start"];
            assert_eq!(start["kind"], "amount");
            // Unlike flags put the second side against the first.
            let signed = if reversed == second { -3.0 } else { 3.0 };
            assert_eq!(
                start["value"],
                json!({"kind":"literal","value":signed}),
                "{reversed} {second}"
            );
            assert_eq!(
                second_direction_charged(&result),
                !second,
                "{reversed} {second}"
            );
            validate(result);
        }
    }
}

#[test]
fn direction_rows_that_disagree_about_the_second_side_are_refused() {
    // An absent `secondDirectionOppositeDirection` reads as true.
    for (stated, extrude, agree) in [
        (Some(true), true, true),
        (Some(false), false, true),
        (None, true, true),
        (Some(true), false, false),
        (Some(false), true, false),
        (None, false, false),
    ] {
        let mut rows = vec![
            json!({"parameterId":"endBound","value":"BLIND"}),
            json!({"parameterId":"depth","expression":"5 mm"}),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"BLIND"}),
            json!({"parameterId":"secondDirectionDepth","expression":"3 mm"}),
            json!({"parameterId":"secondDirectionOppositeExtrudeDirection","value":extrude}),
        ];
        rows.extend(
            stated.map(
                |value| json!({"parameterId":"secondDirectionOppositeDirection","value":value}),
            ),
        );
        let result = decode(&two_sided(false, &rows));
        assert_eq!(
            design_operation(result.ir(), "Sides")["kind"] == "extrude",
            agree,
            "{stated:?} {extrude}"
        );
        validate(result);
    }
}

#[test]
fn an_absent_second_direction_flag_reads_as_opposite() {
    for reversed in [false, true] {
        let result = decode(&two_sided(
            false,
            &[
                json!({"parameterId":"endBound","value":"BLIND"}),
                json!({"parameterId":"depth","expression":"5 mm"}),
                json!({"parameterId":"oppositeDirection","value":reversed}),
                json!({"parameterId":"hasSecondDirection","value":true}),
                json!({"parameterId":"secondDirectionBound","value":"BLIND"}),
                json!({"parameterId":"secondDirectionDepth","expression":"3 mm"}),
            ],
        ));
        let start = &design_operation(result.ir(), "Sides")["value"]["span"]["start"];
        let signed = if reversed { -3.0 } else { 3.0 };
        assert_eq!(
            start["value"],
            json!({"kind":"literal","value":signed}),
            "{reversed}"
        );
        assert_eq!(second_direction_charged(&result), reversed);
        validate(result);
    }
}

#[test]
fn a_second_side_ends_at_its_selected_faces_or_body() {
    for (bound, key, id) in [
        (
            "UP_TO_SURFACE",
            "secondDirectionBoundEntityFace",
            "far-face",
        ),
        ("UP_TO_BODY", "secondDirectionBoundEntityBody", "body"),
    ] {
        let result = decode(&two_sided(
            false,
            &[
                json!({"parameterId":"endBound","value":"THROUGH_ALL"}),
                json!({"parameterId":"hasSecondDirection","value":true}),
                json!({"parameterId":"secondDirectionBound","value":bound}),
                json!({"parameterId":"secondDirectionOppositeDirection","value":true}),
                selected(key, id),
            ],
        ));
        let span = &design_operation(result.ir(), "Sides")["value"]["span"];
        assert_eq!(span["kind"], "between", "{bound}");
        assert_eq!(span["end"]["kind"], "through_all", "{bound}");
        let start = &span["start"];
        assert_eq!(start["kind"], "to_geometry", "{bound}");
        assert_eq!(
            start["value"]["target"]["picks"]["value"][0]["native"]["value"]["value"], id,
            "{bound}"
        );
        assert_eq!(start["value"]["offset"], Value::Null, "{bound}");
        // A face that no rollback state shows as a plane states both choices.
        let surface = bound == "UP_TO_SURFACE";
        for code in [
            "extrude.face-extension-assumed",
            "extrude.first-intersection-assumed",
        ] {
            assert_eq!(
                result
                    .report()
                    .losses
                    .iter()
                    .any(|loss| loss.code.local_code() == code),
                surface,
                "{bound} {code}: {:?}",
                result.report().losses
            );
        }
        validate(result);
    }
}

#[test]
fn a_second_side_offset_is_past_the_target_along_its_own_travel() {
    for second in [false, true] {
        for past in [false, true] {
            let result = decode(&two_sided(
                false,
                &[
                    json!({"parameterId":"endBound","value":"THROUGH_ALL"}),
                    json!({"parameterId":"oppositeDirection","value":false}),
                    json!({"parameterId":"hasSecondDirection","value":true}),
                    json!({"parameterId":"secondDirectionBound","value":"UP_TO_SURFACE"}),
                    json!({"parameterId":"secondDirectionOppositeDirection","value":second}),
                    selected("secondDirectionBoundEntityFace", "far-face"),
                    json!({"parameterId":"hasSecondDirectionOffset","value":true}),
                    json!({"parameterId":"secondDirectionOffsetDistance","expression":"2 mm"}),
                    json!({"parameterId":"secondDirectionOffsetOppositeDirection","value":past}),
                ],
            ));
            let offset = &design_operation(result.ir(), "Sides")["value"]["span"]["start"]["value"]
                ["offset"];
            assert_eq!(offset["kind"], "translated");
            // A start offset is positive against the span direction, which is
            // the second travel only where the two flags differ.
            let signed = if past == second { 2.0 } else { -2.0 };
            assert_eq!(
                offset["value"],
                json!({"kind":"literal","value":signed}),
                "{second} {past}"
            );
            validate(result);
        }
    }
}

#[test]
fn a_second_side_ends_on_a_construction_plane() {
    let result = decode(&two_sided(
        true,
        &[
            json!({"parameterId":"endBound","value":"THROUGH_ALL"}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"UP_TO_SURFACE"}),
            json!({"parameterId":"secondDirectionBoundEntityFace","queries":[{
                "queryString":"query=dummyQuery(id+\"offset.planeOp\",EntityType.FACE);",
                "deterministicIds":["synthetic-plane"]}]}),
        ],
    ));
    let start = &design_operation(result.ir(), "Sides")["value"]["span"]["start"];
    assert_eq!(start["kind"], "to_plane", "{:?}", result.report().losses);
    validate(result);
}

#[test]
fn an_up_to_body_end_is_read_without_a_history_loss() {
    let result = decode(&two_sided(
        false,
        &[
            json!({"parameterId":"endBound","value":"UP_TO_BODY"}),
            selected("endBoundEntityBody", "body"),
        ],
    ));
    let end = &design_operation(result.ir(), "Sides")["value"]["span"]["end"];
    assert_eq!(end["kind"], "to_geometry");
    assert!(
        !result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "history.not-supported"
                && loss.message.ends_with("; subject: Sides")),
        "{:?}",
        result.report().losses
    );
    validate(result);
}

fn second_vertex(vertex: &str, offset: bool) -> Vec<u8> {
    two_sided(
        false,
        &[
            json!({"parameterId":"endBound","value":"THROUGH_ALL"}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"UP_TO_VERTEX"}),
            json!({"parameterId":"hasSecondDirectionOffset","value":offset}),
            json!({"parameterId":"secondDirectionBoundEntityVertex","queries":[
                {"queryType":"SKETCH_ENTITY","entityType":"VERTEX","historyType":"CREATION",
                 "operationId":["Base sketch.wireOp"],"sketchEntityId":vertex,
                 "deterministicIds":["corner"]}]}),
        ],
    )
}

#[test]
fn a_second_side_ends_at_a_sketch_vertex() {
    let result = decode(&second_vertex("line0.end", false));
    let start = &design_operation(result.ir(), "Sides")["value"]["span"]["start"];
    assert_eq!(start["kind"], "to_point", "{:?}", result.report().losses);
    assert!(start["value"].to_string().contains("line0.end"));
    validate(result);
}

#[test]
fn an_unknown_or_offset_second_vertex_stays_unread() {
    for (vertex, offset) in [("line9.end", false), ("line0.end", true)] {
        let result = decode(&second_vertex(vertex, offset));
        assert_eq!(
            design_operation(result.ir(), "Sides")["kind"],
            "unresolved",
            "{vertex} {offset}"
        );
        validate(result);
    }
}

#[test]
fn an_offset_from_a_construction_plane_assumes_nothing_about_its_extent() {
    let plane = |key: &str| {
        json!({"parameterId":key,"queries":[{
            "queryString":"query=dummyQuery(id+\"offset.planeOp\",EntityType.FACE);",
            "deterministicIds":["synthetic-plane"]}]})
    };
    let result = decode(&two_sided(
        true,
        &[
            json!({"parameterId":"endBound","value":"UP_TO_SURFACE"}),
            plane("endBoundEntityFace"),
            json!({"parameterId":"hasOffset","value":true}),
            json!({"parameterId":"offsetDistance","expression":"1 mm"}),
            json!({"parameterId":"offsetOppositeDirection","value":false}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"UP_TO_SURFACE"}),
            plane("secondDirectionBoundEntityFace"),
            json!({"parameterId":"hasSecondDirectionOffset","value":true}),
            json!({"parameterId":"secondDirectionOffsetDistance","expression":"2 mm"}),
            json!({"parameterId":"secondDirectionOffsetOppositeDirection","value":false}),
        ],
    ));
    let span = &design_operation(result.ir(), "Sides")["value"]["span"];
    for side in ["start", "end"] {
        assert_eq!(
            span[side]["kind"],
            "to_geometry",
            "{:?}",
            result.report().losses
        );
        assert_eq!(
            span[side]["value"]["offset"]["kind"], "translated",
            "{side}"
        );
        assert_eq!(span[side]["value"]["extend"], Value::Null, "{side}");
    }
    assert!(
        !result.report().losses.iter().any(|loss| matches!(
            loss.code.local_code(),
            "extrude.face-extension-assumed" | "extrude.first-intersection-assumed"
        )),
        "{:?}",
        result.report().losses
    );
    validate(result);
}

#[test]
fn a_second_side_body_keeps_its_producer_beside_an_up_to_next_end() {
    let result = decode(&two_sided(
        false,
        &[
            json!({"parameterId":"endBound","value":"UP_TO_NEXT"}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"UP_TO_BODY"}),
            json!({"parameterId":"secondDirectionOppositeDirection","value":true}),
            selected("secondDirectionBoundEntityBody", "body"),
        ],
    ));
    let span = &design_operation(result.ir(), "Sides")["value"]["span"];
    assert_eq!(span["end"]["kind"], "next", "{:?}", result.report().losses);
    let pick = &span["start"]["value"]["target"]["picks"]["value"][0];
    assert_eq!(
        pick["target"]["value"]["within"]["value"],
        "onshape:model:feature#Plate"
    );
    validate(result);
}

#[test]
fn a_surface_extrude_reads_its_second_flag_as_a_solid_one_and_charges_it() {
    for second in [false, true] {
        let bytes = two_sided(
            false,
            &[
                json!({"parameterId":"endBound","value":"BLIND"}),
                json!({"parameterId":"depth","expression":"5 mm"}),
                json!({"parameterId":"oppositeDirection","value":false}),
                json!({"parameterId":"hasSecondDirection","value":true}),
                json!({"parameterId":"secondDirectionBound","value":"BLIND"}),
                json!({"parameterId":"secondDirectionDepth","expression":"3 mm"}),
                json!({"parameterId":"secondDirectionOppositeDirection","value":second}),
            ],
        );
        let bytes = edit(&bytes, |path, document| {
            if path == "partstudios/studio/features.json" {
                let extrude = &mut document["features"][2];
                *parameter(extrude, "bodyType") =
                    json!({"parameterId":"bodyType","value":"SURFACE"});
                parameter(extrude, "entities")["parameterId"] = json!("surfaceEntities");
                parameter(extrude, "operationType")["parameterId"] = json!("surfaceOperationType");
            }
        });
        let result = decode(&bytes);
        let start = &design_operation(result.ir(), "Sides")["value"]["span"]["start"];
        let signed = if second { 3.0 } else { -3.0 };
        assert_eq!(
            start["value"],
            json!({"kind":"literal","value":signed}),
            "{second}: {:?}",
            result.report().losses
        );
        assert!(second_direction_charged(&result), "{second}");
        validate(result);
    }
}

#[test]
fn a_second_side_offset_of_an_unsettled_direction_form_stays_native() {
    let result = decode(&two_sided(
        false,
        &[
            json!({"parameterId":"endBound","value":"THROUGH_ALL"}),
            json!({"parameterId":"oppositeDirection","value":true}),
            json!({"parameterId":"hasSecondDirection","value":true}),
            json!({"parameterId":"secondDirectionBound","value":"UP_TO_SURFACE"}),
            json!({"parameterId":"secondDirectionOppositeDirection","value":false}),
            selected("secondDirectionBoundEntityFace", "far-face"),
            json!({"parameterId":"hasSecondDirectionOffset","value":true}),
            json!({"parameterId":"secondDirectionOffsetDistance","expression":"2 mm"}),
            json!({"parameterId":"secondDirectionOffsetOppositeDirection","value":false}),
        ],
    ));
    assert_ne!(design_operation(result.ir(), "Sides")["kind"], "extrude");
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.message.contains("sense of the second side offset")));
    validate(result);
}
