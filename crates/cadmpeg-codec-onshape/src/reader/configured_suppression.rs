// SPDX-License-Identifier: Apache-2.0
//! The suppression of a feature that depends on the configuration.
//!
//! The `suppressed` field of such a feature states the last edit, whatever
//! configuration the response is for. Its `suppressionState` states a value
//! for each value of one configuration parameter.

use std::collections::BTreeMap;

use serde_json::Value;

use super::{external, rows, text, Mapping, Report};
use crate::archive::Bundle;
use crate::error::Error;
use crate::loss::OnshapeLossCode;

/// Applies the configuration of each linked Part Studio to its feature list.
pub(super) fn apply_to_bundle(bundle: &mut Bundle<'_>, report: &mut Report) -> Result<(), Error> {
    let manifest = bundle.json("manifest.json")?.clone();
    for (path, history) in bundle.json_mut() {
        if let Some(folder) = path.strip_suffix("/features.json") {
            apply(history, &external::configured(&manifest, folder), report);
        }
    }
    Ok(())
}

/// Writes the suppression that `configuration` selects over the `suppressed`
/// field of each feature in `history` that depends on the configuration. The
/// field stands, with a loss, where the stored rows do not select a value.
fn apply(history: &mut Value, configuration: &BTreeMap<String, String>, report: &mut Report) {
    for feature in history
        .get_mut("features")
        .and_then(Value::as_array_mut)
        .into_iter()
        .flatten()
    {
        let Some(state) = feature.get("suppressionState").filter(|state| {
            state
                .get("btType")
                .and_then(Value::as_str)
                .is_some_and(|kind| kind.starts_with("BTMSuppressionStateConfigured-"))
        }) else {
            continue;
        };
        match selected(state, configuration) {
            Ok(suppressed) => {
                if let Some(feature) = feature.as_object_mut() {
                    feature.insert("suppressed".to_owned(), Value::Bool(suppressed));
                }
            }
            Err(reason) => {
                let feature: &Value = feature;
                let subject = text(feature, "name")
                    .or_else(|_| text(feature, "featureId"))
                    .unwrap_or("feature");
                report.push_coded(
                    subject,
                    OnshapeLossCode::SuppressionConfigurationAssumed,
                    format!("the suppression depends on the configuration, and {reason}; assumed the suppression of the last edit (ONSHAPE-066)"),
                );
            }
        }
    }
}

/// The suppression that `state` lists for the value of its parameter in
/// `configuration`.
fn selected(state: &Value, configuration: &BTreeMap<String, String>) -> Mapping<bool> {
    let parameter = text(state, "configurationParameterId")?;
    let option = match configuration.get(parameter).map(String::as_str) {
        Some("true") => true,
        Some("false") => false,
        Some(_) => return Err(format!("the value of {parameter} is not Boolean")),
        None => return Err(format!("the bundle states no value of {parameter}")),
    };
    let mut listed = rows(state, "values")?
        .iter()
        .filter(|row| row.get("booleanValue").and_then(Value::as_bool) == Some(option));
    let (Some(row), None) = (listed.next(), listed.next()) else {
        return Err(format!(
            "its rows do not list the value of {parameter} once"
        ));
    };
    row.pointer("/value/value")
        .and_then(Value::as_bool)
        .ok_or_else(|| format!("its row for the value of {parameter} is not Boolean"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use cadmpeg_core::json;

    fn row(option: bool, suppressed: bool) -> Value {
        json!({"btType":"BTMConfiguredValueByBoolean-1501","booleanValue":option,
            "value":{"btType":"BTMParameterBoolean-144","value":suppressed}})
    }

    #[test]
    fn one_row_selects_the_suppression() {
        let state = |rows: Vec<Value>| json!({"configurationParameterId":"Rounded","values":rows});
        let configuration =
            |value: &str| BTreeMap::from([("Rounded".to_owned(), value.to_owned())]);
        let both = state(vec![row(false, true), row(true, false)]);
        assert_eq!(selected(&both, &configuration("false")), Ok(true));
        assert_eq!(selected(&both, &configuration("true")), Ok(false));
        for (state, configuration, reason) in [
            (&both, configuration("Large"), "is not Boolean"),
            (&both, BTreeMap::new(), "states no value of Rounded"),
            (
                &state(vec![row(false, true), row(false, false)]),
                configuration("false"),
                "do not list the value of Rounded once",
            ),
        ] {
            let refused = selected(state, &configuration).unwrap_err();
            assert!(refused.contains(reason), "{refused}");
        }
    }
}
