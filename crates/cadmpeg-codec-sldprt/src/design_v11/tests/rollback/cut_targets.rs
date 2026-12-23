// SPDX-License-Identifier: Apache-2.0
//! The targets of the cuts of a part, by the solids the file saves and the
//! rollback position of its timeline.

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::options::{Boolean, BooleanOp, Targets};

use super::super::outside_history::{project_ending, End};
use super::super::{feature_named, part_with_history};
use crate::rollback::Reading;

const HISTORY: &[u8] = br#"<Keywords Name="Part">
    <Extrusion Name="Boss" Type="BossExtrude" id="8"/>
    <Extrusion Name="First" Type="BossExtrude" id="9"/>
    <Extrusion Name="Second" Type="BossExtrude" id="10"/>
</Keywords>"#;

/// Whether each of the two cuts after the base states each input body as its
/// target.
fn resolved(rollback: Reading, saved_solids: Option<usize>) -> [bool; 2] {
    let mut ir = part_with_history(
        HISTORY,
        &[
            ("moExtrusion_c", "Boss", 8),
            ("moExtrusion_c", "First", 9),
            ("moExtrusion_c", "Second", 10),
        ],
    );
    let native = crate::test_support::native::load_under(
        ir.native.namespace_any("sldprt").unwrap(),
        cadmpeg_core::decode::ResourceLimits::default(),
        ir.tolerances.linear,
    )
    .unwrap();
    let mut histories = native.feature_histories.clone();
    for record in histories
        .iter_mut()
        .flat_map(|history| &mut history.features)
        .filter(|record| ["First", "Second"].contains(&record.name.as_str()))
    {
        record.properties.insert(
            cadmpeg_core::nonblank_literal!("Operation"),
            "Cut".to_owned(),
        );
    }
    let lanes = &native.feature_input_lanes;
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let datums = crate::resolved_features::datums::Datums::default();
    let read = crate::design_read::DesignRead {
        nodes: crate::design_read::nodes::read(&histories, &datums, lanes).unwrap(),
        parameters: crate::history::parameters::project_parameters(&ctx, &histories).unwrap(),
        ..Default::default()
    };
    project_ending(
        &mut ir,
        &read,
        (&histories, &histories),
        lanes,
        crate::design_v11::EquationManagers::default(),
        End {
            rollback,
            saved_solids,
        },
    );
    ["First", "Second"].map(|name| {
        let FeatureOperation::Extrude(cut) = &feature_named(&ir, name).definition.operation else {
            panic!("{name}: a cut")
        };
        let Some(Boolean::Apply {
            op: BooleanOp::Cut,
            targets,
        }) = &cut.output.boolean
        else {
            panic!("{name}: {:?}", cut.output)
        };
        *targets == Some(Targets::All)
    })
}

fn recorded(names: &[&str]) -> std::collections::BTreeSet<String> {
    names.iter().map(|name| (*name).to_owned()).collect()
}

#[test]
fn the_saved_solids_prove_the_targets_at_the_end_of_the_timeline() {
    let end = || Reading::End {
        last: "Second".to_owned(),
        recorded: recorded(&["Boss", "First", "Second"]),
    };
    assert_eq!(resolved(end(), Some(1)), [true, true]);
    assert_eq!(resolved(end(), Some(2)), [false, false]);
    assert_eq!(resolved(end(), None), [false, false]);
}

#[test]
fn a_rolled_back_cut_keeps_its_unread_target() {
    let after = Reading::RolledBack {
        after: "First".to_owned(),
        later: vec!["Second".to_owned()],
        recorded: recorded(&["Boss", "First", "Second"]),
    };
    assert_eq!(resolved(after, Some(1)), [true, false]);
}

#[test]
fn an_unread_rollback_position_gives_the_saved_solids_no_place() {
    let unrecorded = Reading::End {
        last: "Boss".to_owned(),
        recorded: recorded(&["Boss"]),
    };
    assert_eq!(resolved(unrecorded, Some(1)), [false, false]);
}
