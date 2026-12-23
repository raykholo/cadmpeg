// SPDX-License-Identifier: Apache-2.0
use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet};

use serde_json::Value;

use super::{features, rows};

#[derive(Clone, Copy, Debug)]
enum Disposition {
    Unread,
    Accounted,
    /// Stated, in a form the remark names.
    Remarked(&'static str),
    Partial(&'static str),
}

#[derive(Debug)]
pub(super) struct ParameterUsage<'a> {
    record: &'a Value,
    dispositions: BTreeMap<&'a str, Cell<Disposition>>,
}

impl<'a> ParameterUsage<'a> {
    pub(super) fn new(record: &'a Value) -> Self {
        let dispositions = Self::keys(record)
            .map(|key| (key, Cell::new(Disposition::Unread)))
            .collect();
        Self {
            record,
            dispositions,
        }
    }

    fn keys(record: &Value) -> impl Iterator<Item = &str> {
        rows(record, "parameters")
            .unwrap_or_default()
            .iter()
            .filter_map(|row| row["parameterId"].as_str())
    }

    pub(super) fn account(&self, keys: &[&str]) {
        for key in keys {
            if let Some(state) = self
                .dispositions
                .get(key)
                .filter(|state| matches!(state.get(), Disposition::Unread))
            {
                state.set(Disposition::Accounted);
            }
        }
    }

    pub(super) fn partial(&self, key: &str, reason: &'static str) {
        if let Some(state) = self.dispositions.get(key) {
            state.set(Disposition::Partial(reason));
        }
    }

    /// Account `key`, whose design field states it in the form `remark` names.
    pub(super) fn remark(&self, key: &str, remark: &'static str) {
        if let Some(state) = self.dispositions.get(key) {
            state.set(Disposition::Remarked(remark));
        }
    }

    pub(super) fn ignore_false(&self, keys: &[&str]) {
        self.ignore_value(keys, &Value::Bool(false));
    }

    pub(super) fn ignore_value(&self, keys: &[&str], value: &Value) {
        for &key in keys {
            if features::parameter(self.record, key)
                .is_ok_and(|row| row.get("value") == Some(value))
            {
                self.account(&[key]);
            }
        }
    }

    pub(super) fn ignore_empty_queries(&self, keys: &[&str]) {
        for &key in keys {
            if features::parameter(self.record, key).is_ok_and(|row| {
                row.get("queries")
                    .is_none_or(|queries| queries.as_array().is_some_and(Vec::is_empty))
            }) {
                self.account(&[key]);
            }
        }
    }

    /// Whether a stored parameter has no design field.
    pub(super) fn unread(&self) -> bool {
        Self::keys(self.record).any(|key| !self.read(key))
    }

    /// Whether [`Self::report`] names the parameter `key`: the record stores it
    /// and no design field states it.
    pub(super) fn reports(&self, key: &str) -> bool {
        self.dispositions.contains_key(key) && !self.read(key)
    }

    /// Whether a design field states the parameter `key`.
    pub(super) fn read(&self, key: &str) -> bool {
        matches!(
            self.dispositions.get(key).map(Cell::get),
            Some(Disposition::Accounted | Disposition::Remarked(_))
        )
    }

    /// What the design leaves unstated of the stored parameters: a clause for
    /// each parameter that a design field states in part or in another form,
    /// then one clause that names every parameter without a design field.
    pub(super) fn clauses(&self) -> Vec<String> {
        let mut seen = BTreeSet::new();
        let mut unread = Vec::new();
        let mut clauses = Vec::new();
        for key in Self::keys(self.record).filter(|key| seen.insert(*key)) {
            match self.dispositions.get(key).map(Cell::get) {
                Some(Disposition::Accounted) => {}
                Some(Disposition::Partial(reason) | Disposition::Remarked(reason)) => {
                    clauses.push(format!("parameter {key} {reason}"));
                }
                Some(Disposition::Unread) | None => unread.push(key),
            }
        }
        clauses.extend(unread_clause("parameter", &unread));
        clauses
    }
}

/// The clause that names `names`, each a `noun`, as without a design field.
pub(super) fn unread_clause(noun: &str, names: &[&str]) -> Option<String> {
    match names {
        [] => None,
        [name] => Some(format!("{noun} {name} has no projected design field")),
        names => Some(format!(
            "{noun}s {} have no projected design field",
            names.join(", ")
        )),
    }
}

#[cfg(test)]
mod tests {
    use super::ParameterUsage;
    use cadmpeg_core::json;

    #[test]
    fn one_clause_names_every_parameter_without_a_design_field() {
        let record = json!({"parameters":[
            {"parameterId":"first","value":true},
            {"parameterId":"stated","value":true},
            {"parameterId":"half","value":true},
            {"parameterId":"second","value":true},
            {"parameterId":"first","value":true}
        ]});
        let usage = ParameterUsage::new(&record);
        usage.account(&["stated"]);
        usage.partial("half", "is stated in part");
        assert_eq!(
            usage.clauses(),
            [
                "parameter half is stated in part",
                "parameters first, second have no projected design field",
            ]
        );
        usage.account(&["first"]);
        assert_eq!(
            usage.clauses()[1],
            "parameter second has no projected design field"
        );
    }
}
