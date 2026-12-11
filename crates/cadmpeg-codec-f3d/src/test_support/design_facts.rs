// SPDX-License-Identifier: Apache-2.0
//! Reads of the wire form of a decoded design.

use cadmpeg_core::serde_erase;
use cadmpeg_ir::CadIr;
use serde_json::Value;

/// The wire form of `ir`.
pub(crate) fn wire(ir: &CadIr) -> Value {
    serde_erase::to_json_value(ir).expect("serialize the IR")
}

/// The records of a wire list.
pub(crate) fn rows(list: &Value) -> &[Value] {
    list.as_array().map_or(&[], Vec::as_slice)
}

/// The value of the operation of `feature`, which is of kind `kind`.
pub(crate) fn operation<'a>(feature: &'a Value, kind: &str) -> &'a Value {
    let operation = &feature["definition"]["operation"];
    assert_eq!(operation["kind"], kind, "{feature}");
    &operation["value"]
}

/// The value of a dimension: a literal, or a parameter with its sign.
pub(crate) fn scalar(ir: &Value, dimension: &Value) -> f64 {
    let parameter = || {
        let record = rows(&ir["design"]["parameters"])
            .iter()
            .find(|parameter| parameter["id"] == dimension["value"])
            .unwrap_or_else(|| panic!("the parameter of {dimension}"));
        record["value"]["value"].as_f64().expect("parameter value")
    };
    match dimension["kind"].as_str() {
        Some("literal") => dimension["value"].as_f64().expect("literal value"),
        Some("parameter") => parameter(),
        Some("negated") => -parameter(),
        other => panic!("dimension of kind {other:?}"),
    }
}
