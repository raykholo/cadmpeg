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

/// The options that a bundle states for each configuration parameter, the most
/// likely one first. A configuration response can state two: the current one and
/// the default one.
type Saved = BTreeMap<String, Vec<String>>;

/// The current and the default options of a configuration response.
fn saved(table: &Value) -> Saved {
    let mut options = Saved::new();
    for (list, field) in [
        ("currentConfiguration", "value"),
        ("configurationParameters", "defaultValue"),
    ] {
        for row in rows(table, list).unwrap_or_default() {
            let option = match row.get(field) {
                Some(Value::String(option)) => option.clone(),
                Some(Value::Bool(option)) => option.to_string(),
                _ => continue,
            };
            if let Ok(parameter) = text(row, "parameterId") {
                let stated = options.entry(parameter.to_owned()).or_default();
                if !stated.contains(&option) {
                    stated.push(option);
                }
            }
        }
    }
    options
}

/// Applies the configuration that the bundle states for each Part Studio to
/// its feature list.
pub(super) fn apply_to_bundle(bundle: &mut Bundle<'_>, report: &mut Report) -> Result<(), Error> {
    let manifest = bundle.json("manifest.json")?.clone();
    let members = bundle.json_mut();
    let tables: BTreeMap<String, Saved> = members
        .iter()
        .filter_map(|(path, table)| {
            let folder = path.strip_suffix("/configuration.json")?;
            Some((folder.to_owned(), saved(table)))
        })
        .collect();
    for (path, history) in members {
        if let Some(folder) = path.strip_suffix("/features.json") {
            let mut options = tables.get(folder).cloned().unwrap_or_default();
            for (parameter, option) in external::configured(&manifest, folder) {
                options.insert(parameter, vec![option]);
            }
            apply(history, &options, report);
        }
    }
    Ok(())
}

/// Writes the suppression that `configuration` selects over the `suppressed`
/// field of each feature in `history` that depends on the configuration. The
/// field stands, with a loss, where the stored rows do not select a value.
fn apply(history: &mut Value, configuration: &Saved, report: &mut Report) {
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
        let assumption = match selected(state, configuration) {
            Ok((suppressed, assumption)) => {
                if let Some(feature) = feature.as_object_mut() {
                    feature.insert("suppressed".to_owned(), Value::Bool(suppressed));
                }
                assumption
            }
            Err(reason) => Some(format!(
                "{reason}; assumed the suppression of the last edit"
            )),
        };
        if let Some(assumption) = assumption {
            let feature: &Value = feature;
            let subject = text(feature, "name")
                .or_else(|_| text(feature, "featureId"))
                .unwrap_or("feature");
            report.push_coded(
                subject,
                OnshapeLossCode::SuppressionConfigurationAssumed,
                format!(
                    "the suppression depends on the configuration, and {assumption} (ONSHAPE-066)"
                ),
            );
        }
    }
}

/// The suppression that `state` lists for the first option of its parameter in
/// `configuration`, and the assumption it rests on where another option of the
/// parameter does not list the same one.
fn selected(state: &Value, configuration: &Saved) -> Mapping<(bool, Option<String>)> {
    let parameter = text(state, "configurationParameterId")?;
    let mut options = configuration.get(parameter).into_iter().flatten();
    let first = options
        .next()
        .ok_or_else(|| format!("the bundle states no value of {parameter}"))?;
    let suppressed = listed(state, parameter, first)?;
    let differs = options.any(|option| listed(state, parameter, option) != Ok(suppressed));
    Ok((
        suppressed,
        differs.then(|| {
            format!("its rows differ for the current and the default value of {parameter}; assumed the current value")
        }),
    ))
}

/// The suppression in the one row of `state` for `option`.
fn listed(state: &Value, parameter: &str, option: &str) -> Mapping<bool> {
    let mut matching = rows(state, "values")?.iter().filter(|row| {
        match (row.get("enumValue"), row.get("booleanValue")) {
            (Some(Value::String(value)), None) => value == option,
            (None, Some(Value::Bool(value))) => value.to_string() == option,
            _ => false,
        }
    });
    let (Some(row), None) = (matching.next(), matching.next()) else {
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

    fn list_row(option: &str, suppressed: bool) -> Value {
        json!({"btType":"BTMConfiguredValueByEnum-1923","enumName":"Size_conf","enumValue":option,
            "value":{"btType":"BTMParameterBoolean-144","value":suppressed}})
    }

    #[test]
    fn one_row_selects_the_suppression() {
        let state = |rows: Vec<Value>| json!({"configurationParameterId":"Size","values":rows});
        let configuration = |options: &[&str]| {
            let options = options.iter().map(|option| (*option).to_owned()).collect();
            Saved::from([("Size".to_owned(), options)])
        };
        let switch = state(vec![row(false, true), row(true, false)]);
        let list = state(vec![
            list_row("S", true),
            list_row("M", false),
            list_row("L", false),
        ]);
        for (state, options, suppressed, assumed) in [
            (&switch, ["false"].as_slice(), true, false),
            (&switch, &["true"], false, false),
            (&list, &["S"], true, false),
            (&list, &["M"], false, false),
            (&list, &["M", "L"], false, false),
            (&list, &["S", "M"], true, true),
            (&list, &["M", "S"], false, true),
            (&list, &["M", "XL"], false, true),
        ] {
            let (read, assumption) = selected(state, &configuration(options)).unwrap();
            assert_eq!(
                (read, assumption.is_some()),
                (suppressed, assumed),
                "{options:?}"
            );
        }
        for (state, configuration, reason) in [
            (&switch, configuration(&["Large"]), "do not list the value"),
            (&list, configuration(&["XL"]), "do not list the value"),
            (&switch, Saved::new(), "states no value of Size"),
            (
                &state(vec![row(false, true), row(false, false)]),
                configuration(&["false"]),
                "do not list the value of Size once",
            ),
        ] {
            let refused = selected(state, &configuration).unwrap_err();
            assert!(refused.contains(reason), "{refused}");
        }
    }

    #[test]
    fn a_configuration_response_states_the_current_and_the_default_options() {
        let table = json!({
            "currentConfiguration":[
                {"parameterId":"Size","value":"M"},{"parameterId":"Rounded","value":true}],
            "configurationParameters":[
                {"parameterId":"Size","defaultValue":"S"},
                {"parameterId":"Rounded","defaultValue":true},
                {"parameterId":"Depth","rangeAndDefault":{"defaultValue":4.0}}]});
        let options = |options: &[&str]| -> Vec<String> {
            options.iter().map(|option| (*option).to_owned()).collect()
        };
        assert_eq!(
            saved(&table),
            Saved::from([
                ("Rounded".to_owned(), options(&["true"])),
                ("Size".to_owned(), options(&["M", "S"])),
            ])
        );
    }
}
