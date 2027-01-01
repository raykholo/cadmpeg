// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::serde_erase::json;

use super::source_operands::scope_without_an_id;
use crate::loss::OnshapeLossCode;
use crate::test_support::review::{decode, design_operation, edit, validate};

#[test]
fn a_scope_selects_a_body_once_and_by_its_id_when_the_query_names_a_later_step() {
    let query = |step: &str, kind: &str| {
        json!({"deterministicIds":["body"],"queryString":format!(
            "query=makeQuery(id+\"{step}\",\"{kind}\",EntityType.BODY,{{}});")})
    };
    let own = query("Plate.opExtrude", "SWEPT_BODY");
    let later = query("Later.splitOp", "SPLIT");
    for (case, scope, assumed) in [
        ("repeated", json!([own, own]), false),
        ("later", json!([later]), true),
    ] {
        let bytes = edit(&scope_without_an_id(&[], None, &scope), |path, value| {
            if path.ends_with("/features.json") {
                let mut last = value["features"][1].clone();
                last["featureId"] = json!("Later");
                last["name"] = json!("Later");
                value["features"].as_array_mut().unwrap().push(last);
            }
        });
        let result = decode(&bytes);
        let operation = design_operation(result.ir(), "Cut");
        let picks = &operation["value"]["output"]["boolean"]["targets"]["picks"]["value"];
        assert_eq!(
            picks.as_array().map(Vec::len),
            Some(1),
            "{case}: {:?}",
            result.report().losses
        );
        assert_eq!(picks[0]["native"]["value"]["value"], "body", "{case}");
        let charged = result
            .report()
            .losses
            .iter()
            .any(|loss| OnshapeLossCode::ProducerAssumed.matches(loss));
        assert_eq!(charged, assumed, "{case}");
        validate(result);
    }
}
