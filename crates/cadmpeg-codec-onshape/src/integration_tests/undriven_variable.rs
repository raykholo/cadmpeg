// SPDX-License-Identifier: Apache-2.0
//! A quantity whose expression names a variable that no earlier assignment
//! binds keeps its source text and its stored value (§4).
use cadmpeg_core::json;
use cadmpeg_ir::design::expr::{Expression, ExpressionToken};
use cadmpeg_ir::design::parameter::{ParameterDefinition, ParameterValue};

use crate::loss::OnshapeLossCode;
use crate::reader::id;
use crate::test_support::review::{decode, design_operation, edit, parameter, validate};
use crate::test_support::{fixture, Charge};

#[test]
fn an_undriven_variable_keeps_the_source_text_and_the_stored_depth() {
    for assignment in [false, true] {
        let bytes = edit(&fixture("plate-fillet"), |path, response| {
            if !path.ends_with("features.json") {
                return;
            }
            let features = response["features"].as_array_mut().unwrap();
            *parameter(&mut features[1], "depth") = json!({
                "btType":"BTMParameterQuantity-147","parameterId":"depth",
                "expression":"#ghost","value":0.002,"units":"meter"
            });
            if assignment {
                features.insert(
                    1,
                    json!({"featureId":"ghost-variable","featureType":"assignVariable",
                        "parameters":[{"parameterId":"mode","value":"ASSIGNED"},
                        {"parameterId":"variableType","value":"LENGTH"},
                        {"parameterId":"name","value":"ghost"}]}),
                );
            }
        });
        let result = decode(&bytes);
        let depth = id("parameter", "Plate/depth");
        let stored = result
            .ir()
            .design
            .parameters
            .iter()
            .find(|candidate| candidate.id.as_str() == depth)
            .unwrap_or_else(|| panic!("{assignment}: {:?}", result.report().losses));
        let ParameterDefinition::Expression(Expression::Source { tokens, .. }) =
            &stored.definition
        else {
            panic!("{assignment}: {:?}", stored.definition);
        };
        assert_eq!(
            tokens.as_slice(),
            [ExpressionToken::Text("#ghost".to_owned())],
            "{assignment}"
        );
        let Some(ParameterValue::Number(value)) = stored.value else {
            panic!("{assignment}: {:?}", stored.value);
        };
        assert!((value.get() - 2.0).abs() < 1e-9, "{assignment}: {value:?}");
        let plate = design_operation(result.ir(), "Plate");
        assert_eq!(plate["kind"], "extrude", "{assignment}");
        assert_eq!(
            plate["value"]["span"]["end"]["value"],
            json!({"kind":"parameter","value":depth}),
            "{assignment}"
        );
        let losses = &result.report().losses;
        assert!(
            losses.iter().any(|loss| {
                OnshapeLossCode::ParameterExpressionText.matches(loss)
                    && loss.message
                        == format!(
                            "the parameter's expression stays Onshape source text; subject: {depth}"
                        )
            }),
            "{assignment}: {losses:?}"
        );
        assert!(
            losses
                .iter()
                .all(|loss| !OnshapeLossCode::VariableEvaluated.matches(loss)),
            "{assignment}: {losses:?}"
        );
        if assignment {
            assert!(
                losses.iter().any(|loss| crate::test_support::states(
                    "onshape/history.not-supported",
                    Charge::Note,
                    &loss.code.to_string(),
                    &loss.message
                )),
                "{losses:?}"
            );
        }
        validate(result);
    }
}
