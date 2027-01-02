// SPDX-License-Identifier: Apache-2.0
//! The suppression and the parameters of a feature that depend on the
//! configuration.
//!
//! The `suppressed` field of such a feature states the last edit, whatever
//! configuration the response is for. Its `suppressionState` states a value
//! for each value of one configuration parameter. A configured parameter
//! states its value in the same way.

use std::collections::BTreeMap;

use serde_json::Value;

use super::{external, rows, text, Mapping, Report};
use crate::archive::Bundle;
use crate::error::Error;
use crate::loss::OnshapeLossCode;

/// The options that a bundle states for each configuration parameter.
type Saved = BTreeMap<String, Options>;

/// The options of one parameter, the most likely one first. A configuration
/// response can state two: the current one and the default one.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
struct Options {
    stated: Vec<String>,
    /// The first option is the current one and not the default one.
    current: bool,
}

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
                let known = options.entry(parameter.to_owned()).or_default();
                known.current |= list == "currentConfiguration";
                if !known.stated.contains(&option) {
                    known.stated.push(option);
                }
            }
        }
    }
    options
}

/// Whether a configuration response states a current option that is not the default one.
pub(super) fn is_not_default(table: &Value) -> bool {
    saved(table)
        .values()
        .any(|options| options.stated.len() > 1)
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
                options.insert(
                    parameter,
                    Options {
                        stated: vec![option],
                        current: true,
                    },
                );
            }
            apply(history, &options, report);
        }
    }
    Ok(())
}

/// Writes the suppression and the parameters that `configuration` selects into
/// each feature of `history` that depends on the configuration. Where the
/// stored rows do not select a value, `suppressed` stands, with a loss, and the
/// parameter stays configured.
fn apply(history: &mut Value, configuration: &Saved, report: &mut Report) {
    for feature in history
        .get_mut("features")
        .and_then(Value::as_array_mut)
        .into_iter()
        .flatten()
    {
        let subject = text(feature, "name")
            .or_else(|_| text(feature, "featureId"))
            .unwrap_or("feature")
            .to_owned();
        for parameter in parameters(feature) {
            let Ok((value, assumption)) = selected(parameter, configuration) else {
                continue;
            };
            let mut value = value.clone();
            if let (Some(value), Some(id)) = (value.as_object_mut(), parameter.get("parameterId")) {
                value.insert("parameterId".to_owned(), id.clone());
            }
            if let Some(assumption) = assumption {
                report.push_coded(
                    &subject,
                    OnshapeLossCode::ParameterConfigurationAssumed,
                    format!(
                        "a parameter depends on the configuration, and {assumption} (ONSHAPE-066)"
                    ),
                );
            }
            *parameter = value;
        }
        let Some(state) = feature
            .get("suppressionState")
            .filter(|state| is(state, "BTMSuppressionStateConfigured-"))
        else {
            continue;
        };
        let stated = selected(state, configuration).and_then(|(value, assumption)| {
            let suppressed = value.get("value").and_then(Value::as_bool);
            let suppressed = suppressed.ok_or("its row for the value is not Boolean")?;
            Ok((suppressed, assumption))
        });
        let assumption = match stated {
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
            report.push_coded(
                &subject,
                OnshapeLossCode::SuppressionConfigurationAssumed,
                format!(
                    "the suppression depends on the configuration, and {assumption} (ONSHAPE-066)"
                ),
            );
        }
    }
}

fn is(node: &Value, class: &str) -> bool {
    node.get("btType")
        .and_then(Value::as_str)
        .is_some_and(|kind| kind.starts_with(class))
}

/// The configured parameters of `feature`.
fn parameters(feature: &mut Value) -> impl Iterator<Item = &mut Value> {
    feature
        .get_mut("parameters")
        .and_then(Value::as_array_mut)
        .into_iter()
        .flatten()
        .filter(|parameter| is(parameter, "BTMParameterConfigured-"))
}

/// The node that `state` lists for the first option of its parameter in
/// `configuration`, and the assumption it rests on where the bundle states no
/// current option, or another option does not list the same node.
fn selected<'a>(state: &'a Value, configuration: &Saved) -> Mapping<(&'a Value, Option<String>)> {
    let parameter = text(state, "configurationParameterId")?;
    let known = configuration.get(parameter);
    let mut options = known.into_iter().flat_map(|known| &known.stated);
    let first = options
        .next()
        .ok_or_else(|| format!("the bundle states no value of {parameter}"))?;
    let value = listed(state, parameter, first)?;
    let differs = options.any(|option| {
        !listed(state, parameter, option).is_ok_and(|other| content(other) == content(value))
    });
    let assumption = if known.is_some_and(|known| known.current) {
        differs.then(|| {
            format!("its rows differ for the current and the default value of {parameter}; assumed the current value")
        })
    } else {
        Some(format!(
            "the bundle states no current value of {parameter}; assumed the default value"
        ))
    };
    Ok((value, assumption))
}

/// The node in the one row of `state` for `option`.
fn listed<'a>(state: &'a Value, parameter: &str, option: &str) -> Mapping<&'a Value> {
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
    row.get("value")
        .filter(|value| value.is_object())
        .ok_or_else(|| format!("its row for the value of {parameter} states none"))
}

/// `node` without the identities of its nodes, which differ between rows that
/// state the same value.
fn content(node: &Value) -> Value {
    match node {
        Value::Object(fields) => fields
            .iter()
            .filter(|(key, _)| *key != "nodeId")
            .map(|(key, value)| (key.clone(), content(value)))
            .collect(),
        Value::Array(items) => items.iter().map(content).collect(),
        other => other.clone(),
    }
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
        let stated = |options: &[&str], current: bool| {
            let stated = options.iter().map(|option| (*option).to_owned()).collect();
            Saved::from([("Size".to_owned(), Options { stated, current })])
        };
        let configuration = |options: &[&str]| stated(options, true);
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
            assert_eq!(read["value"], json!(suppressed), "{options:?}");
            assert_eq!(assumption.is_some(), assumed, "{options:?}");
        }
        let (read, assumption) = selected(&switch, &stated(&["true"], false)).unwrap();
        assert_eq!(read["value"], json!(false));
        assert!(assumption.unwrap().contains("no current value of Size"));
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
                {"parameterId":"Finish","defaultValue":"Plain"},
                {"parameterId":"Depth","rangeAndDefault":{"defaultValue":4.0}}]});
        let options = |options: &[&str], current: bool| Options {
            stated: options.iter().map(|option| (*option).to_owned()).collect(),
            current,
        };
        assert_eq!(
            saved(&table),
            Saved::from([
                ("Finish".to_owned(), options(&["Plain"], false)),
                ("Rounded".to_owned(), options(&["true"], true)),
                ("Size".to_owned(), options(&["M", "S"], true)),
            ])
        );
    }
}
