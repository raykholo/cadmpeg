// SPDX-License-Identifier: Apache-2.0
//! A part name that an extrude gives to a body which the final rollback state
//! does not hold.
#![allow(clippy::indexing_slicing)]

use crate::loss::OnshapeLossCode;
use crate::test_support::{fixture, review};
use cadmpeg_core::json;
use cadmpeg_ir::report::loss::LossNote;

const FINAL_STATE: &str = "partstudios/studio/bodydetails/4.json";
const CREATED_STATE: &str = "partstudios/studio/bodydetails/2.json";

fn intermediate_name_losses(bytes: &[u8]) -> Vec<LossNote> {
    review::decode(bytes)
        .report()
        .losses
        .iter()
        .filter(|loss| {
            loss.code.namespace() == "onshape"
                && loss.code.local_code() == "history.intermediate-part-name-untransferred"
        })
        .cloned()
        .collect()
}

#[test]
fn a_named_extrude_body_absent_from_the_final_state_charges_its_feature() {
    let bytes = review::edit(&fixture("derived"), |path, value| {
        if path == FINAL_STATE {
            value["bodies"][0]["id"] = json!("finished");
        }
    });
    let losses = intermediate_name_losses(&bytes);
    let [loss] = losses.as_slice() else {
        panic!("{losses:?}");
    };
    assert!(OnshapeLossCode::HistoricalPartName.matches(loss));
    assert!(loss.message.ends_with("; subject: Plate"), "{}", loss.message);
    assert!(
        loss.message.contains(&format!(
            "intermediate body {} has name \"Plate\"",
            crate::reader::id("body", "base")
        )),
        "{}",
        loss.message
    );
}

#[test]
fn a_named_extrude_body_kept_in_the_final_state_charges_nothing() {
    assert!(intermediate_name_losses(&fixture("derived")).is_empty());
}

#[test]
fn an_unnamed_extrude_body_absent_from_the_final_state_charges_nothing() {
    let bytes = review::edit(&fixture("derived"), |path, value| {
        if path == FINAL_STATE {
            value["bodies"][0]["id"] = json!("finished");
        }
        if path == CREATED_STATE {
            value["bodies"][0]["properties"] = json!({});
        }
    });
    assert!(intermediate_name_losses(&bytes).is_empty());
}
