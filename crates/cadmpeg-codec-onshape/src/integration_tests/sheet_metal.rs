// SPDX-License-Identifier: Apache-2.0
//! Sheet-metal owned quantities and refusal paths.
use crate::loss::OnshapeLossCode;
use crate::test_support::{fixture, review};
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use serde_json::Value;

fn bundle(kind: &str, rows: Vec<Value>) -> Vec<u8> {
    review::plate_bundle(kind, &Value::Array(rows))
}

fn selection(key: &str) -> Value {
    json!({"parameterId":key,"queries":[{"deterministicIds":["upright"]}]})
}

fn set_parameter(rows: &mut [Value], id: &str, member: &str, value: &Value) {
    for row in rows {
        if row["parameterId"] == id {
            row[member] = value.clone();
        }
    }
}

fn flange() -> Vec<Value> {
    vec![
        selection("edges"),
        json!({"parameterId":"limitType","value":"BLIND"}),
        json!({"parameterId":"angleControlType","value":"BEND_ANGLE"}),
        json!({"parameterId":"isPartialFlange","value":false}),
        json!({"parameterId":"flangeAlignment","value":"MIDDLE"}),
        json!({"parameterId":"oppositeDirection","value":false}),
        json!({"parameterId":"useDefaultRadius","value":false}),
        json!({"parameterId":"distance","expression":"2 mm * 2"}),
        json!({"parameterId":"bendAngle","expression":"45 deg * 2"}),
        json!({"parameterId":"bendRadius","expression":"1 mm * 2"}),
    ]
}

fn assert_bindings(kind: &str, rows: Vec<Value>, count: usize) {
    fn count_parameters(value: &Value) -> usize {
        match value {
            Value::Object(fields) => {
                usize::from(value["kind"] == "parameter")
                    + fields.values().map(count_parameters).sum::<usize>()
            }
            Value::Array(rows) => rows.iter().map(count_parameters).sum(),
            _ => 0,
        }
    }
    let result = review::decode(&bundle(kind, rows));
    let operation = review::design_operation(result.ir(), "Corner round");
    assert_eq!(operation["kind"], "sheet_metal");
    assert_eq!(count_parameters(&operation), count);
}

#[test]
fn flange_expressions_keep_their_bindings() {
    assert_bindings("sheetMetalFlange", flange(), 3);
}

#[test]
fn rolled_hem_expressions_keep_their_bindings() {
    assert_bindings(
        "sheetMetalHem",
        vec![
            selection("edges"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"hemAlignment","value":"OUTER"}),
            json!({"parameterId":"hemType","value":"ROLLED"}),
            json!({"parameterId":"innerRadius","expression":"1 mm * 2"}),
            json!({"parameterId":"angle","expression":"90 deg * 2"}),
        ],
        2,
    );
}

#[test]
fn conversion_expression_keeps_its_binding() {
    assert_bindings(
        "sheetMetalStart",
        vec![
            selection("parts"),
            selection("faces"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"process","value":"CONVERT"}),
            json!({"parameterId":"thickness","expression":"1 mm * 2"}),
        ],
        1,
    );
}

#[test]
fn absent_sheet_metal_controls_refuse_as_a_native_form() {
    let hem = || rolled_hem(Some("IN_PLACE"));
    for (kind, rows, key) in [
        ("sheetMetalFlange", flange(), "flangeAlignment"),
        ("sheetMetalFlange", flange(), "useDefaultRadius"),
        ("sheetMetalFlange", flange(), "oppositeDirection"),
        ("sheetMetalHem", hem(), "oppositeDirection"),
        ("sheetMetalUnfold", unfold(), "unfoldAll"),
    ] {
        let mut rows = rows;
        rows.retain(|row| row["parameterId"] != key);
        let result = review::decode(&bundle(kind, rows));
        let operation = review::design_operation(result.ir(), "Corner round");
        assert_eq!(operation["kind"], "native", "{kind} {key}");
        assert!(
            result.report().losses.iter().any(|loss| {
                loss.code.to_string() == "onshape/sheet-metal.form-native"
                    && loss.message.contains(key)
            }),
            "{kind} {key}: {:?}",
            result.report().losses
        );
    }
}

#[test]
fn repeated_sheet_metal_parameters_keep_the_unresolved_code() {
    let mut rows = flange();
    rows.push(rows[0].clone());
    let result = review::decode(&bundle("sheetMetalFlange", rows));
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/history.design-operation-unresolved"));
}

#[test]
fn reversed_flange_encodes_the_angle_once() {
    let mut rows = flange();
    set_parameter(&mut rows, "oppositeDirection", "value", &json!(true));
    let result = review::decode(&bundle("sheetMetalFlange", rows));
    let operation = review::design_operation(result.ir(), "Corner round");
    assert_eq!(
        operation["value"]["kind"]["value"]["angle"]["kind"],
        "negated"
    );
}

#[test]
fn flange_alignment_names_the_face_that_stays_on_the_edge() {
    for (alignment, position) in [("OUTER", "material_inside"), ("INNER", "material_outside")] {
        let mut rows = flange();
        for row in &mut rows {
            if row["parameterId"] == "flangeAlignment" {
                row["value"] = json!(alignment);
            }
        }
        let result = review::decode(&bundle("sheetMetalFlange", rows));
        let operation = review::design_operation(result.ir(), "Corner round");
        assert_eq!(operation["value"]["kind"]["value"]["position"], position);
        assert_eq!(placement_losses(&result, alignment), 1, "{alignment}");
    }
}

/// The placement losses of `result` that name `reading`.
fn placement_losses(result: &cadmpeg_ir::codec::DecodeResult, reading: &str) -> usize {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| {
            loss.code.to_string() == "onshape/sheet-metal.flange-placement-assumed"
                && loss.message.contains(reading)
        })
        .count()
}

#[test]
fn a_flange_whose_outer_faces_meet_states_its_height_datum() {
    for (angle, datum) in [
        ("90 deg", json!("outer_sharp")),
        ("60 deg", json!("outer_sharp")),
        ("120 deg", json!("outer_sharp")),
        ("180 deg", Value::Null),
    ] {
        let mut rows = flange();
        for row in &mut rows {
            if row["parameterId"] == "bendAngle" {
                row["expression"] = json!(angle);
            }
        }
        let result = review::decode(&bundle("sheetMetalFlange", rows));
        let operation = review::design_operation(result.ir(), "Corner round");
        assert_eq!(operation["value"]["kind"]["value"]["height_datum"], datum);
        assert_eq!(
            placement_losses(&result, "intersection of the outer faces"),
            usize::from(!datum.is_null()),
            "{angle}"
        );
    }
}

#[test]
fn middle_flange_places_the_bend_tangent_to_the_side() {
    let result = review::decode(&bundle("sheetMetalFlange", flange()));
    let operation = review::design_operation(result.ir(), "Corner round");
    assert_eq!(
        operation["value"]["kind"]["value"]["position"],
        "tangent_to_side"
    );
}

#[test]
fn straight_hem_scaled_expression_refuses_with_its_native_parameters() {
    let result = review::decode(&bundle(
        "sheetMetalHem",
        vec![
            selection("edges"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"hemAlignment","value":"OUTER"}),
            json!({"parameterId":"hemType","value":"STRAIGHT"}),
            json!({"parameterId":"useMinimalGapForStraight","value":false}),
            json!({"parameterId":"innerRadius","expression":"1 mm * 2"}),
            json!({"parameterId":"length","expression":"10 mm"}),
        ],
    ));
    assert_ne!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "sheet_metal"
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/sheet-metal.form-native"));
}

#[test]
fn teardrop_hem_expressions_keep_their_bindings() {
    assert_bindings(
        "sheetMetalHem",
        vec![
            selection("edges"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"hemAlignment","value":"OUTER"}),
            json!({"parameterId":"hemType","value":"TEAR_DROP"}),
            json!({"parameterId":"useMinimalGapForTipGap","value":false}),
            json!({"parameterId":"innerRadius","expression":"1 mm * 2"}),
            json!({"parameterId":"length","expression":"5 mm * 2"}),
            json!({"parameterId":"tipGap","expression":"0.5 mm * 2"}),
        ],
        3,
    );
}

#[test]
fn shared_rule_expressions_and_minimal_gap_keep_their_bindings() {
    let bytes = review::edit(
        &bundle(
            "sheetMetalHem",
            vec![
                selection("edges"),
                json!({"parameterId":"oppositeDirection","value":false}),
                json!({"parameterId":"hemAlignment","value":"OUTER"}),
                json!({"parameterId":"hemType","value":"STRAIGHT"}),
                json!({"parameterId":"useMinimalGapForStraight","value":true}),
                json!({"parameterId":"length","expression":"10 mm"}),
            ],
        ),
        |path, value| {
            if path.ends_with("/features.json") {
                value["features"][1]["featureType"] = json!("sheetMetalStart");
                value["features"][1]["parameters"] = json!([
                    selection("parts"), selection("faces"),
                    {"parameterId":"process","value":"CONVERT"},
                    {"parameterId":"oppositeDirection","value":false},
                    {"parameterId":"thickness","expression":"1 mm * 2"},
                    {"parameterId":"radius","expression":"2 mm * 2"},
                    {"parameterId":"kFactor","expression":"0.2 * 2"},
                    {"parameterId":"minimalClearance","expression":"0.5 mm * 2"}
                ]);
            }
        },
    );
    let result = review::decode(&bytes);
    let rule = json::to_value(&result.ir().design.sheet_metal_rules[0]).unwrap();
    assert_eq!(rule["thickness"]["kind"], "parameter");
    assert_eq!(rule["bend"]["radius"]["kind"], "parameter");
    assert_eq!(rule["allowance"]["value"]["kind"], "parameter");
    let hem = review::design_operation(result.ir(), "Corner round");
    assert_eq!(
        hem["value"]["kind"]["value"]["form"]["value"]["gap"]["kind"],
        "parameter"
    );
}

fn rolled_hem(alignment: Option<&str>) -> Vec<Value> {
    let mut rows = vec![
        selection("edges"),
        json!({"parameterId":"oppositeDirection","value":false}),
        json!({"parameterId":"hemType","value":"ROLLED"}),
        json!({"parameterId":"innerRadius","expression":"1 mm"}),
        json!({"parameterId":"angle","expression":"180 deg"}),
    ];
    if let Some(alignment) = alignment {
        rows.push(json!({"parameterId":"hemAlignment","value":alignment}));
    }
    rows
}

#[test]
fn outer_hem_alignment_charges_the_placement_assumption_once() {
    for (alignment, position, count) in
        [("OUTER", "at_edge", 1), ("IN_PLACE", "tangent_to_side", 0)]
    {
        let result = review::decode(&bundle("sheetMetalHem", rolled_hem(Some(alignment))));
        let operation = review::design_operation(result.ir(), "Corner round");
        assert_eq!(
            operation["value"]["kind"]["value"]["position"], position,
            "{alignment}"
        );
        let charged = result
            .report()
            .losses
            .iter()
            .filter(|loss| OnshapeLossCode::HemPlacementAssumed.matches(loss))
            .count();
        assert_eq!(charged, count, "{alignment}");
    }
}

#[test]
fn absent_or_unknown_hem_alignment_refuses_as_a_native_form() {
    for alignment in [None, Some("MIDDLE")] {
        let result = review::decode(&bundle("sheetMetalHem", rolled_hem(alignment)));
        assert_ne!(
            review::design_operation(result.ir(), "Corner round")["kind"],
            "sheet_metal",
            "{alignment:?}"
        );
        assert!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code.to_string() == "onshape/sheet-metal.form-native"),
            "{alignment:?}"
        );
    }
}

fn extruded_wall(rows: &[(&str, Value)]) -> cadmpeg_ir::codec::DecodeResult {
    let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            let feature = &mut value["features"][1];
            feature["featureType"] = json!("sheetMetalStart");
            feature["parameters"] = json!([
                {"parameterId":"sketchCurves","queries":[
                    {"btType":"BTMIndividualSketchRegionQuery-140","featureId":"Base sketch"}]},
                {"parameterId":"process","value":"EXTRUDE"},
                {"parameterId":"oppositeDirection","value":false},
                {"parameterId":"depth","expression":"20 mm"},
                {"parameterId":"secondDirectionDepth","expression":"10 mm"},
                {"parameterId":"thickness","expression":"1 mm"}
            ]);
            feature["parameters"].as_array_mut().unwrap().extend(
                rows.iter()
                    .map(|(key, value)| json!({"parameterId":key,"value":value})),
            );
        }
    });
    review::decode(&bytes)
}

fn extruded_wall_extent(rows: &[(&str, Value)]) -> Value {
    let result = extruded_wall(rows);
    let operation = review::design_operation(result.ir(), "Plate");
    assert_eq!(
        operation["kind"],
        "sheet_metal",
        "{rows:?}: {:?}",
        result.report().losses
    );
    operation["value"]["kind"]["value"]["extent"].clone()
}

#[test]
fn a_sheet_metal_extrusion_with_a_second_direction_stays_native() {
    for bound in ["BLIND", "THROUGH_ALL"] {
        for (reversed, opposite) in [(false, false), (false, true), (true, false), (true, true)] {
            let result = extruded_wall(&[
                ("oppositeExtrudeDirection", json!(reversed)),
                ("symmetric", json!(false)),
                ("endBound", json!("BLIND")),
                ("hasSecondDirection", json!(true)),
                ("secondDirectionBound", json!(bound)),
                ("secondDirectionOppositeDirection", json!(opposite)),
            ]);
            let operation = review::design_operation(result.ir(), "Plate");
            assert_ne!(operation["kind"], "sheet_metal", "{bound}: {operation}");
            assert!(
                result.report().losses.iter().any(|loss| {
                    loss.code.to_string() == "onshape/sheet-metal.form-native"
                        && loss.message.contains("ONSHAPE-074")
                }),
                "{:?}",
                result.report().losses
            );
            review::validate(result);
        }
    }
}

#[test]
fn a_turned_sheet_metal_extrusion_runs_against_the_profile_normal() {
    let extent = |symmetric: bool, bound: &str| {
        extruded_wall_extent(&[
            ("oppositeExtrudeDirection", json!(true)),
            ("symmetric", json!(symmetric)),
            ("endBound", json!(bound)),
            ("hasSecondDirection", json!(false)),
        ])
    };
    let through = extent(false, "THROUGH_ALL");
    assert_eq!(through["start"], json!({"kind":"through_all"}));
    assert_eq!(through["end"], json!({"kind":"at_origin"}));
    assert_eq!(
        extent(true, "BLIND")["amount"],
        json!({"kind":"literal","value":20.0})
    );
}

#[test]
fn symmetric_sheet_metal_extrusion_reads_symmetric_bound_and_total_distance() {
    let bytes = review::edit(&fixture("plate-fillet"), |path, value| {
        if path.ends_with("/features.json") {
            let feature = &mut value["features"][1];
            feature["featureType"] = json!("sheetMetalStart");
            feature["parameters"] = json!([
                {"parameterId":"sketchCurves","queries":[
                    {"btType":"BTMIndividualSketchRegionQuery-140","featureId":"Base sketch"}]},
                {"parameterId":"process","value":"EXTRUDE"},
                {"parameterId":"oppositeDirection","value":false},
                {"parameterId":"endBound","value":"SYMMETRIC"},
                {"parameterId":"depth","expression":"2 * 10 mm"},
                {"parameterId":"thickness","expression":"1 mm"}
            ]);
        }
    });
    let result = review::decode(&bytes);
    let operation = review::design_operation(result.ir(), "Plate");
    assert_eq!(
        operation["kind"],
        "sheet_metal",
        "{:?}",
        result.report().losses
    );
    let extent = &operation["value"]["kind"]["value"]["extent"];
    assert_eq!(extent["kind"], "symmetric", "{extent}");
    let parameter = extent["amount"]["value"]
        .as_str()
        .expect("symmetric sheet-metal depth binds a parameter");
    let source_kind = result
        .ir()
        .design
        .parameters
        .iter()
        .find(|entry| entry.id.as_str() == parameter)
        .and_then(|entry| {
            entry
                .native_options
                .get(&cadmpeg_ir::codec_name!("onshape:source_kind"))
        });
    assert_eq!(
        source_kind,
        Some(&cadmpeg_ir::design::options::NativeOption::Text(
            cadmpeg_ir::design::dimension::Dimension::Literal(cadmpeg_core::nonblank_literal!(
                "TotalDistance"
            ))
        )),
        "expected TotalDistance parameter for {parameter}"
    );
}

fn corner_break(blend: &str) -> Vec<Value> {
    let mut rows = vec![
        selection("entities"),
        json!({"parameterId":"blendType","value":blend}),
        json!({"parameterId":"allowEdgeOverflow","value":false}),
    ];
    if blend == "FILLET" {
        rows.extend([
            json!({"parameterId":"crossSection","value":"CIRCULAR"}),
            json!({"parameterId":"blendControlType","value":"RADIUS"}),
            json!({"parameterId":"isAsymmetric","value":false}),
            json!({"parameterId":"radius","expression":"1 mm * 2"}),
        ]);
    } else {
        rows.extend([
            json!({"parameterId":"chamferType","value":"EQUAL_OFFSETS"}),
            json!({"parameterId":"chamferMethod","value":"FACE_OFFSET"}),
            json!({"parameterId":"width","expression":"1 mm * 2"}),
        ]);
    }
    rows
}

fn refused(kind: &str, rows: Vec<Value>, label: &str) {
    let result = review::decode(&bundle(kind, rows));
    assert_ne!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "sheet_metal",
        "{label}"
    );
    assert!(
        result.report().losses.iter().any(|loss| matches!(
            loss.code.to_string().as_str(),
            "onshape/sheet-metal.form-native" | "onshape/history.design-operation-unresolved"
        )),
        "{label}"
    );
}

#[test]
fn filleted_corner_break_states_a_round_with_its_radius() {
    assert_bindings("sheetMetalCornerBreak", corner_break("FILLET"), 1);
    let result = review::decode(&bundle("sheetMetalCornerBreak", corner_break("FILLET")));
    let operation = review::design_operation(result.ir(), "Corner round");
    let value = &operation["value"]["kind"];
    assert_eq!(value["kind"], "break_corner");
    assert_eq!(value["value"]["shape"]["kind"], "round");
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/history.parameter-not-projected"));
}

#[test]
fn equal_offset_corner_break_states_a_chamfer_with_its_leg() {
    assert_bindings("sheetMetalCornerBreak", corner_break("CHAMFER"), 1);
    let result = review::decode(&bundle("sheetMetalCornerBreak", corner_break("CHAMFER")));
    let operation = review::design_operation(result.ir(), "Corner round");
    assert_eq!(
        operation["value"]["kind"]["value"]["shape"]["kind"],
        "chamfer"
    );
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/history.parameter-not-projected"));
}

#[test]
fn corner_break_forms_without_an_ir_shape_refuse() {
    let mut cases: Vec<(&str, Vec<Value>)> = Vec::new();
    for (key, value) in [
        ("crossSection", json!("CONIC")),
        ("blendControlType", json!("WIDTH")),
        ("isAsymmetric", json!(true)),
        ("allowEdgeOverflow", json!(true)),
    ] {
        let mut rows = corner_break("FILLET");
        set_parameter(&mut rows, key, "value", &value);
        cases.push((key, rows));
    }
    for (key, value) in [
        ("chamferType", json!("TWO_OFFSETS")),
        ("chamferType", json!("OFFSET_ANGLE")),
        ("chamferMethod", json!("APEX_RANGE")),
    ] {
        let mut rows = corner_break("CHAMFER");
        set_parameter(&mut rows, key, "value", &value);
        cases.push((key, rows));
    }
    let mut unknown = corner_break("FILLET");
    set_parameter(&mut unknown, "blendType", "value", &json!("OTHER"));
    cases.push(("blendType", unknown));
    for (label, rows) in cases {
        refused("sheetMetalCornerBreak", rows, label);
    }
}

fn unfold() -> Vec<Value> {
    vec![
        selection("holdEntity"),
        selection("partToUnfold"),
        json!({"parameterId":"unfoldAll","value":true}),
    ]
}

#[test]
fn unfold_all_states_every_bend_about_the_held_face() {
    let result = review::decode(&bundle("sheetMetalUnfold", unfold()));
    let operation = review::design_operation(result.ir(), "Corner round");
    let value = &operation["value"]["kind"];
    assert_eq!(value["kind"], "unfold");
    assert_eq!(value["value"]["bends"]["kind"], "all");
    assert!(value["value"]["fixed"].is_object());
    assert!(result
        .report()
        .losses
        .iter()
        .any(
            |loss| loss.code.to_string() == "onshape/history.parameter-not-projected"
                && loss.message.contains("partToUnfold")
        ));
}

#[test]
fn unfold_without_all_bends_or_held_face_refuses() {
    let mut selected = unfold();
    set_parameter(&mut selected, "unfoldAll", "value", &json!(false));
    refused("sheetMetalUnfold", selected, "unfoldAll false");
    let mut absent = unfold();
    absent.retain(|row| row["parameterId"] != "unfoldAll");
    refused("sheetMetalUnfold", absent, "unfoldAll absent");
    let mut free = unfold();
    free.retain(|row| row["parameterId"] != "holdEntity");
    refused("sheetMetalUnfold", free, "holdEntity absent");
}

#[test]
fn refold_states_the_selected_bends() {
    let result = review::decode(&bundle("sheetMetalRefold", vec![selection("toRefold")]));
    let operation = review::design_operation(result.ir(), "Corner round");
    let value = &operation["value"]["kind"];
    assert_eq!(value["kind"], "refold");
    assert_eq!(value["value"]["bends"]["kind"], "selected");
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/history.parameter-not-projected"));
}

#[test]
fn refold_without_a_selection_refuses() {
    refused("sheetMetalRefold", Vec::new(), "toRefold absent");
    refused(
        "sheetMetalRefold",
        vec![json!({"parameterId":"toRefold","queries":[]})],
        "toRefold empty",
    );
}

#[test]
fn flange_refusals_name_the_unresolved_control() {
    for (key, value) in [
        ("limitType", json!("UP_TO_ENTITY")),
        ("angleControlType", json!("ALIGN_GEOMETRY")),
        ("isPartialFlange", json!(true)),
    ] {
        let mut rows = flange();
        set_parameter(&mut rows, key, "value", &value);
        let result = review::decode(&bundle("sheetMetalFlange", rows));
        assert!(result.report().losses.iter().any(|loss| {
            loss.code.to_string() == "onshape/sheet-metal.form-native" && loss.message.contains(key)
        }));
    }
}

#[test]
fn legacy_flange_controls_project_with_an_assumption() {
    let mut rows = flange();
    rows.retain(|row| row["parameterId"] != "isPartialFlange");
    let result = review::decode(&bundle("sheetMetalFlange", rows));
    assert_eq!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "sheet_metal"
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| { loss.code.to_string() == "onshape/sheet-metal.controls-assumed" }));
}

#[test]
fn legacy_round_corner_controls_project_with_an_assumption() {
    let result = review::decode(&bundle(
        "sheetMetalCornerBreak",
        vec![
            selection("entities"),
            json!({"parameterId":"blendType","value":"FILLET"}),
            json!({"parameterId":"radius","expression":"7 mm"}),
        ],
    ));
    assert_eq!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "sheet_metal"
    );
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| { loss.code.to_string() == "onshape/sheet-metal.controls-assumed" }));
}

#[test]
fn a_relief_style_without_a_neutral_shape_stays_a_native_option() {
    for (style, projected) in [("OBROUND", true), ("RECTANGULAR", false)] {
        let result = review::decode(&bundle(
            "sheetMetalStart",
            vec![
                selection("parts"),
                selection("faces"),
                json!({"parameterId":"oppositeDirection","value":false}),
                json!({"parameterId":"process","value":"CONVERT"}),
                json!({"parameterId":"thickness","expression":"2 mm"}),
                json!({"parameterId":"defaultBendReliefStyle","value":style}),
            ],
        ));
        assert_eq!(
            review::design_operation(result.ir(), "Corner round")["kind"],
            "sheet_metal"
        );
        let reported = result.report().losses.iter().any(|loss| {
            loss.code.to_string() == "onshape/history.parameter-not-projected"
                && loss.message.contains("defaultBendReliefStyle")
        });
        assert_eq!(reported, !projected, "{style}");
        let design = json::to_value(&result.ir().design).unwrap().to_string();
        assert_eq!(design.contains("RECTANGULAR"), !projected, "{style}");
    }
}

fn start(extra: Vec<Value>) -> Vec<Value> {
    let mut rows = vec![
        selection("parts"),
        selection("faces"),
        json!({"parameterId":"oppositeDirection","value":false}),
        json!({"parameterId":"process","value":"CONVERT"}),
        json!({"parameterId":"thickness","expression":"2 mm"}),
    ];
    rows.extend(extra);
    rows
}

fn unprojected(result: &cadmpeg_ir::codec::DecodeResult) -> Vec<&str> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.to_string() == "onshape/history.parameter-not-projected")
        .map(|loss| loss.message.as_str())
        .collect()
}

#[test]
fn shared_controls_without_a_design_field_stay_options_in_one_note() {
    let result = review::decode(&bundle(
        "sheetMetalStart",
        start(vec![
            json!({"parameterId":"defaultCornerStyle","value":"SIZED_ROUND"}),
            json!({"parameterId":"kFactorRolled","expression":"0.5"}),
            json!({"parameterId":"clearance","expression":"1 mm"}),
            json!({"parameterId":"bendsIncluded","value":true}),
        ]),
    ));
    let operation = review::design_operation(result.ir(), "Corner round");
    assert_eq!(operation["kind"], "sheet_metal");
    let options = &operation["value"]["native_options"];
    assert_eq!(
        options["onshape:defaultCornerStyle"]["value"]["value"],
        "SIZED_ROUND"
    );
    assert_eq!(options["onshape:kFactorRolled"]["value"]["value"], "0.5");
    assert_eq!(options["onshape:clearance"]["value"]["value"], "1 mm");
    assert_eq!(options["onshape:bendsIncluded"]["value"]["value"], true);
    let notes = unprojected(&result);
    assert_eq!(notes.len(), 1, "{notes:?}");
    assert!(notes[0].starts_with(
        "parameters defaultCornerStyle, kFactorRolled, clearance, bendsIncluded have no projected design field; subject: "
    ));
    review::validate(result);
}

#[test]
fn shared_controls_at_their_off_value_are_not_a_loss() {
    let result = review::decode(&bundle(
        "sheetMetalStart",
        start(vec![
            json!({"parameterId":"bends","queries":[]}),
            json!({"parameterId":"bendsIncluded","value":false}),
            json!({"parameterId":"flipDirectionUp","value":false}),
            json!({"parameterId":"tangentPropagation","value":false}),
            json!({"parameterId":"clearance","expression":"0.0 mm"}),
        ]),
    ));
    assert_eq!(
        review::design_operation(result.ir(), "Corner round")["kind"],
        "sheet_metal"
    );
    assert_eq!(unprojected(&result), Vec::<&str>::new());
    review::validate(result);
}

/// The fillet of the plate replaced by a flange between two planes above the Top plane, on the
/// upright edge that runs from z = 0 to z = 2 mm.
fn bounded_flange(offsets: [&str; 2], rows: Vec<Value>) -> Vec<u8> {
    let plane = |id: &str, offset: &str| {
        json!({"btType":"BTMFeature-134","featureId":id,"featureType":"cPlane","name":id,
        "parameters":[
            {"parameterId":"cplaneType","value":"OFFSET"},
            {"parameterId":"entities","queries":[
                {"btType":"BTMIndividualCreatedByQuery-137","featureId":"Top"}]},
            {"parameterId":"offset","expression":offset},
            {"parameterId":"oppositeDirection","value":false},
            {"parameterId":"flipNormal","value":false}
        ]})
    };
    let bounds = |key: &str, id: &str| {
        json!({"parameterId":key,"queries":[{"deterministicIds":[id],"queryString":format!(
            "query=qCompressed(1.0,\"%B5$QueryM4Sa$entityTypeBa$EntityTypeS4$FACESb$historyTypeS8$CREATIONSb$operationIdB2$IdA1S5.7${id}planeOpS9$queryTypeS5$DUMMY\",id);"
        )}]})
    };
    let mut parameters = rows;
    parameters.retain(|row| row["parameterId"] != "isPartialFlange");
    parameters.extend([
        json!({"parameterId":"isPartialFlange","value":true}),
        json!({"parameterId":"hasSecondBound","value":true}),
        json!({"parameterId":"flipFlangeBounds","value":false}),
        json!({"parameterId":"firstBoundType","value":"UP_TO_ENTITY"}),
        json!({"parameterId":"secondBoundType","value":"UP_TO_ENTITY"}),
        bounds("firstBoundingEntity", "upper"),
        bounds("secondBoundingEntity", "lower"),
    ]);
    let parameters = Value::Array(parameters);
    let moved = review::members(&fixture("plate-fillet"), |members| {
        let state = members
            .remove("partstudios/studio/bodydetails/2.json")
            .unwrap();
        members.insert("partstudios/studio/bodydetails/4.json".to_owned(), state);
    });
    review::edit(&moved, |path, value| {
        if path.ends_with("/bodydetails/index.json") {
            *value = json!([4]);
        }
        if path.ends_with("/features.json") {
            value["rollbackIndex"] = json!(5);
            let features = value["features"].as_array_mut().unwrap();
            features[2]["featureType"] = json!("sheetMetalFlange");
            features[2]["parameters"] = parameters.clone();
            features.insert(2, plane("lower", offsets[0]));
            features.insert(3, plane("upper", offsets[1]));
        }
    })
}

#[test]
fn a_flange_between_two_planes_states_its_setbacks_from_the_edge_ends() {
    let result = review::decode(&bounded_flange(["0.25 mm", "1.25 mm"], flange()));
    let operation = review::design_operation(result.ir(), "Corner round");
    let width = &operation["value"]["kind"]["value"]["width"];
    assert_eq!(width["kind"], "from_ends");
    for (key, expected) in [("first", 0.25), ("second", 0.75)] {
        let setback = &width["value"][key];
        assert_eq!(setback["kind"], "literal", "{width}");
        assert!((setback["value"].as_f64().unwrap() - expected).abs() < 1e-9);
    }
    assert!(result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code.to_string() == "onshape/sheet-metal.flange-bounds-assumed"));
}

#[test]
fn a_bound_beyond_the_edge_keeps_the_flange_native() {
    let result = review::decode(&bounded_flange(["0.25 mm", "3 mm"], flange()));
    assert!(result.report().losses.iter().any(|loss| {
        loss.code.to_string() == "onshape/sheet-metal.form-native"
            && loss.message.contains("outside it")
    }));
}

#[test]
fn a_sheet_metal_rule_takes_the_k_factor_only_where_it_is_the_bend_calculation() {
    for (kind, stated) in [
        (None, true),
        (Some("K_FACTOR"), true),
        (Some("BEND_ALLOWANCE"), false),
        (Some("BEND_DEDUCTION"), false),
    ] {
        let mut rows = vec![
            selection("parts"),
            selection("faces"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"process","value":"CONVERT"}),
            json!({"parameterId":"thickness","expression":"1 mm"}),
            json!({"parameterId":"kFactor","expression":"0.4"}),
        ];
        rows.extend(kind.map(|kind| json!({"parameterId":"bendCalculationType","value":kind})));
        let result = review::decode(&bundle("sheetMetalStart", rows));
        let rule = json::to_value(&result.ir().design.sheet_metal_rules[0]).unwrap();
        assert_eq!(rule.get("allowance").is_some(), stated, "{kind:?}: {rule}");
        let unread = result
            .report()
            .losses
            .iter()
            .filter(|loss| {
                OnshapeLossCode::DesignParameterUnprojected.matches(loss)
                    && review::names_parameter(&loss.message, "bendCalculationType")
            })
            .count();
        assert_eq!(unread, usize::from(!stated), "{kind:?}");
        review::validate(result);
    }
}

#[test]
fn a_held_k_factor_outside_the_sheet_states_no_allowance() {
    let decoded = |factor: &str| {
        let rows = vec![
            selection("parts"),
            selection("faces"),
            json!({"parameterId":"oppositeDirection","value":false}),
            json!({"parameterId":"process","value":"CONVERT"}),
            json!({"parameterId":"thickness","expression":"1 mm"}),
            json!({"parameterId":"kFactor","expression":factor}),
        ];
        let result = review::decode(&bundle("sheetMetalStart", rows));
        let allowance = result.ir().design.sheet_metal_rules[0].allowance.is_some();
        let refusals = result
            .report()
            .losses
            .iter()
            .filter(|loss| OnshapeLossCode::SheetMetalControlsAssumed.matches(loss))
            .count();
        (allowance, refusals)
    };
    let (inside, outside) = (decoded("0.4"), decoded("1.5"));
    assert!(inside.0);
    assert!(!outside.0);
    assert_eq!(outside.1, inside.1 + 1);
}
