// SPDX-License-Identifier: Apache-2.0
//! The exterior shells that the decode of a stored state assumes.

use cadmpeg_ir::ids::{RegionId, ShellId};
use cadmpeg_ir::topology::{Region, Shell};

use super::*;

/// A topology that holds one region of two shells.
fn two_shell_region() -> Topology {
    let region = RegionId::mint("f3d:brep:entity#region").expect("identity grammar");
    let body = BodyId::mint("f3d:brep:entity#body").expect("identity grammar");
    let shells: Vec<ShellId> = ["f3d:brep:entity#outer", "f3d:brep:entity#inner"]
        .into_iter()
        .map(|id| ShellId::mint(id).expect("identity grammar"))
        .collect();
    Topology {
        shells: shells
            .iter()
            .map(|shell| Shell::new(shell.clone(), region.clone()))
            .collect(),
        regions: vec![Region::new(region, body, shells)],
        ..Topology::default()
    }
}

#[test]
fn a_stored_state_with_assumed_exterior_shells_charges_a_loss_keyed_by_its_evaluation() {
    let design = design(&["a", "b", "c"], "c", Vec::new());
    for (head, charged) in [(Topology::default(), true), (two_shell_region(), false)] {
        let state = StateRecords {
            exterior_shells_assumed: 2,
            ..records(two_shell_region())
        };
        let outcome = run(
            &design,
            vec![
                bound(0, 1, None),
                bound(0, 2, Some(1)),
                bound(0, 3, Some(2)),
            ],
            &[Stored {
                name: "BREP.x",
                states: &[1, 2, 3],
            }],
            &[Ok(read(
                3,
                head,
                vec![
                    (want(2, &[]), Ok(state)),
                    (want(1, &[]), Ok(records(Topology::default()))),
                ],
            ))],
            &[Consumed::default()],
            &no_fidelity(),
        );
        let [b, _] = outcome.evaluations.as_slice() else {
            panic!("two evaluations: {:#?}", outcome.evaluations);
        };
        let charges = outcome
            .losses
            .iter()
            .filter(|loss| loss.code == F3dLossCode::ExteriorShellAssumed.kind())
            .collect::<Vec<_>>();
        if charged {
            let [loss] = charges.as_slice() else {
                panic!("one loss: {:#?}", outcome.losses);
            };
            assert!(
                loss.message
                    .starts_with(&format!("{}: 2 solid region(s) ", b.id)),
                "{}",
                loss.message
            );
        } else {
            assert!(charges.is_empty(), "{charges:#?}");
        }
    }
}
