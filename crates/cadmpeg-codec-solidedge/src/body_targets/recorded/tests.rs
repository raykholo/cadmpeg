// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::options::{Boolean, Targets};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_test_support::losses::charged_local;

use super::{operand, state, Operand};
use crate::body_records::DesignBody;
use crate::features::{feature_id, function_span, Kind, Listed};
use crate::psm::{Cluster, SpaceMap, TypeTable};
use crate::test_support::bodies::{body_proxy, extent_document_with_owner};
use crate::test_support::{
    body_record, cluster_and_map, decode, extent_document, messages, part_body, part_owner_bodies,
    square, type_table, Object, ProfileFrame, Slot, Slots,
};

const BLOCK: &str = "JMProtrusionFunction";
const CUT: &str = "JMCutoutFunction";

fn entry(object: u32, name: &str) -> Listed {
    Listed {
        object,
        kind: Kind::Function(Some(name.to_owned())),
        suppressed: Some(false),
    }
}

/// The record of body `body` that the feature `creator` made.
fn record(body: u32, creator: u32, features: &[u32]) -> DesignBody {
    DesignBody {
        body: Some(body),
        creator,
        features: features.iter().copied().collect(),
    }
}

fn picked(bodies: &[u32]) -> Operand {
    Operand::Bodies(bodies.iter().copied().collect())
}

fn frame() -> ProfileFrame {
    ProfileFrame {
        origin: [0.0; 3],
        normal: [0.0, 0.0, 1.0],
        x_axis: [1.0, 0.0, 0.0],
    }
}

fn slots() -> Slots {
    Slots {
        kind: Slot::Double(13.0),
        side: Slot::Double(1.0),
        third: Slot::Double(0.01),
        angle: Slot::Empty,
    }
}

/// What the Boolean of a feature states.
#[derive(Debug, PartialEq)]
enum Stated {
    Creates,
    Unread,
    /// The creator object and the body identifier of each target.
    Targets(BTreeSet<(String, Option<i64>)>),
}

fn targets(bodies: &[(u32, i64)]) -> Stated {
    Stated::Targets(
        bodies
            .iter()
            .map(|(creator, body)| (feature_id(*creator).to_string(), Some(*body)))
            .collect(),
    )
}

fn stated(operation: &FeatureOperation) -> Stated {
    let FeatureOperation::Extrude(extrude) = operation else {
        panic!("expected an extrusion");
    };
    match &extrude.output.boolean {
        Some(Boolean::NewBody) => Stated::Creates,
        Some(Boolean::Apply {
            targets: Some(Targets::Selected(selection)),
            ..
        }) => match &selection.picks {
            Picks::Unread => Stated::Unread,
            Picks::Named(picks) => Stated::Targets(
                picks
                    .as_slice()
                    .iter()
                    .map(|pick| {
                        let PickTarget::FeatureResult(creator) = &pick.target else {
                            panic!("expected the result of a feature");
                        };
                        let body = pick.native.as_ref().map(|name| {
                            let NativeNameValue::Integers(ids) = &name.value else {
                                panic!("expected a body identifier");
                            };
                            assert_eq!(ids.len(), 1);
                            ids[0]
                        });
                        (creator.to_string(), body)
                    })
                    .collect(),
            ),
            Picks::Rule { .. } => panic!("expected picks"),
        },
        other => panic!("unexpected Boolean {other:?}"),
    }
}

/// What each feature of `listed` states, and the codes of the charged losses.
fn run(
    listed: &[Listed],
    records: &[DesignBody],
    operands: &[(u32, Operand)],
) -> (Vec<Stated>, Vec<String>) {
    let decoded = decode(extent_document(CUT, &frame(), &square(), slots()));
    let mut ir = decoded.ir().clone();
    let template = ir.design.features.remove(0);
    ir.design.features = listed
        .iter()
        .map(|entry| {
            let mut feature = template.clone();
            feature.id = feature_id(entry.object);
            let FeatureOperation::Extrude(extrude) = &mut feature.definition.operation else {
                panic!("expected an extrusion");
            };
            let cut = entry.kind != Kind::Function(Some(BLOCK.to_owned()));
            extrude.output = crate::extents::output(cut);
            feature
        })
        .collect();
    let mut losses = Vec::new();
    let operands = operands.iter().cloned().collect::<BTreeMap<_, _>>();
    state(listed, records, &operands, &mut ir, &mut losses);
    let found = ir
        .design
        .features
        .iter()
        .map(|feature| stated(&feature.definition.operation))
        .collect();
    let codes = [ASSUMED, UNREAD]
        .into_iter()
        .filter(|code| !charged_local(&losses, code).is_empty())
        .map(str::to_owned)
        .collect();
    (found, codes)
}

const ASSUMED: &str = "feature.boolean-target-assumed";
const UNREAD: &str = "feature.boolean-target-unread";

/// Two blocks and one cut. `a` and `b` are the feature lists of the bodies.
fn one_cut(a: &[u32], b: &[u32], slot: Operand) -> (Stated, Vec<String>) {
    let listed = [entry(10, BLOCK), entry(20, BLOCK), entry(30, CUT)];
    let records = [record(1, 10, a), record(101, 20, b)];
    let (mut found, codes) = run(&listed, &records, &[(30, slot)]);
    assert_eq!(found[..2], [Stated::Creates, Stated::Creates]);
    (found.remove(2), codes)
}

#[test]
fn a_cut_takes_the_bodies_that_its_slot_and_the_records_name() {
    let none = Vec::<String>::new();
    for slot in [picked(&[1]), Operand::Empty] {
        assert_eq!(
            one_cut(&[10, 30], &[20], slot),
            (targets(&[(10, 1)]), none.clone())
        );
    }
    for slot in [picked(&[101]), Operand::Empty] {
        assert_eq!(
            one_cut(&[10], &[20, 30], slot),
            (targets(&[(20, 101)]), none.clone())
        );
    }
    for slot in [picked(&[1, 101]), Operand::Empty] {
        assert_eq!(
            one_cut(&[10, 30], &[20, 30], slot),
            (targets(&[(10, 1), (20, 101)]), none.clone())
        );
    }
}

#[test]
fn a_reading_past_the_settled_rule_is_charged() {
    let both = targets(&[(10, 1), (20, 101)]);
    let assumed = vec![ASSUMED.to_owned()];
    // The slot picks a body that the records do not show as changed.
    assert_eq!(
        one_cut(&[10, 30], &[20], picked(&[1, 101])),
        (both, assumed.clone())
    );
    assert_eq!(
        one_cut(&[10, 30], &[20], Operand::Unread),
        (targets(&[(10, 1)]), assumed)
    );
}

#[test]
fn a_slot_and_records_that_disagree_leave_the_target_unread() {
    let unread = (Stated::Unread, vec![UNREAD.to_owned()]);
    // No record lists the cut.
    assert_eq!(one_cut(&[10], &[20], picked(&[1])), unread);
    assert_eq!(one_cut(&[10], &[20], Operand::Empty), unread);
    // A record of a body that the slot does not pick lists the cut.
    assert_eq!(one_cut(&[10], &[20, 30], picked(&[1])), unread);
    // The slot picks a body without a record.
    assert_eq!(one_cut(&[10, 30], &[20], picked(&[1, 7])), unread);
}

#[test]
fn a_target_must_exist_before_the_feature() {
    let listed = [entry(10, BLOCK), entry(30, CUT), entry(20, BLOCK)];
    let records = [record(1, 10, &[10]), record(101, 20, &[20, 30])];
    let (found, codes) = run(&listed, &records, &[(30, Operand::Empty)]);
    assert_eq!(found[1], Stated::Unread);
    assert_eq!(codes, [UNREAD]);
    // A later block with its own record merges no bodies.
    let records = [record(1, 10, &[10, 30]), record(101, 20, &[20])];
    let (found, codes) = run(&listed, &records, &[(30, Operand::Empty)]);
    assert_eq!(found[1], targets(&[(10, 1)]));
    assert!(codes.is_empty());
}

#[test]
fn a_later_feature_can_hide_the_target_of_a_cut_without_a_picked_body() {
    let records = [record(1, 10, &[10, 30]), record(101, 20, &[20])];
    let mut listed = vec![
        entry(10, BLOCK),
        entry(20, BLOCK),
        entry(30, CUT),
        entry(40, "JMBodyStateToggleAssocFunction"),
    ];
    let cut = |listed: &[Listed], slot| run(listed, &records, &[(30, slot)]).0.remove(2);
    assert_eq!(cut(&listed, Operand::Empty), Stated::Unread);
    assert_eq!(cut(&listed, picked(&[1])), targets(&[(10, 1)]));
    listed[3].suppressed = Some(true);
    assert_eq!(cut(&listed, Operand::Empty), targets(&[(10, 1)]));
    // A pattern can merge bodies, so the reading is an assumption.
    listed[3] = Listed {
        object: 40,
        kind: Kind::Group,
        suppressed: Some(false),
    };
    let (found, codes) = run(&listed, &records, &[(30, Operand::Empty)]);
    assert_eq!(found[2], targets(&[(10, 1)]));
    assert!(codes.contains(&ASSUMED.to_owned()));
}

#[test]
fn a_suppressed_cut_and_a_document_without_records_state_no_target() {
    let mut listed = [entry(10, BLOCK), entry(20, BLOCK), entry(30, CUT)];
    let (found, codes) = run(&listed, &[], &[(30, picked(&[1]))]);
    assert_eq!(found, [Stated::Unread, Stated::Unread, Stated::Unread]);
    assert!(codes.is_empty());
    listed[2].suppressed = Some(true);
    let records = [record(1, 10, &[10, 30]), record(101, 20, &[20])];
    let (found, codes) = run(&listed, &records, &[(30, picked(&[1]))]);
    assert_eq!(found[2], Stated::Unread);
    assert_eq!(codes, [UNREAD]);
}

/// The target slot of a cutout with `profiles` profiles whose slot, 468 bytes
/// after its name and 20 more for each later profile, names object 60.
fn slot_of(profiles: u32, class: u16, proxy: &[u8]) -> Operand {
    let object = |id, form, body| Object {
        id,
        form,
        flags: 0,
        body,
    };
    let mut body = part_body(CUT);
    let end = body.len();
    let later = usize::try_from(profiles - 1).unwrap();
    body.resize(end + 468 + 20 * later + 4, 0);
    for index in 0..profiles {
        let at = end + 72 + 20 * usize::try_from(index).unwrap();
        body[at..at + 4].copy_from_slice(&(50 + index).to_le_bytes());
    }
    let at = end + 468 + 20 * later;
    body[at..at + 4].copy_from_slice(&60_u32.to_le_bytes());
    let mut objects = vec![object(10, 0, body)];
    objects.extend((0..profiles).map(|index| object(50 + index, 1, vec![0; 8])));
    objects.push(object(60, class, proxy[8..].to_vec()));
    let (bytes, map) = cluster_and_map(&objects);
    let map = SpaceMap::parse(&map).unwrap();
    let cluster = Cluster::parse(&bytes, &map).unwrap();
    let names = ["CLSID_JMPart", "CLSID_JProfile", "CLSID_JMTopologyProxy"];
    let types = TypeTable::parse(&type_table(&names, &[])).unwrap();
    let cut = cluster.object(10).unwrap();
    let (_, end) = function_span(&cut).unwrap();
    operand(&cluster, &types, &cut, end)
}

#[test]
fn the_target_slot_moves_by_one_entry_for_each_later_profile() {
    for profiles in [1, 3] {
        assert_eq!(slot_of(profiles, 2, &body_proxy(&[101])), picked(&[101]));
        assert_eq!(
            slot_of(profiles, 2, &body_proxy(&[101, 1])),
            picked(&[1, 101])
        );
    }
    // The slot names an object of another class.
    assert_eq!(slot_of(1, 1, &body_proxy(&[1])), Operand::Unread);
}

#[test]
fn a_document_states_the_target_from_its_own_records() {
    let owner = |features: &[u32]| {
        part_owner_bodies(
            2,
            &[
                body_record(1, 0x8000_000c, 9, &[9], ""),
                body_record(1, 0x8000_000d, 10, features, "Body_B"),
            ],
        )
    };
    let result = decode(extent_document_with_owner(
        BLOCK,
        &frame(),
        &square(),
        slots(),
        &owner(&[10]),
    ));
    let feature = &result.ir().design.features[0];
    assert_eq!(stated(&feature.definition.operation), Stated::Creates);
    assert!(messages(&result, "feature.boolean-target-unread").is_empty());
    let result = decode(extent_document_with_owner(
        CUT,
        &frame(),
        &square(),
        slots(),
        &owner(&[10]),
    ));
    let feature = &result.ir().design.features[0];
    assert_eq!(stated(&feature.definition.operation), Stated::Unread);
    assert_eq!(messages(&result, "feature.boolean-target-unread").len(), 1);
}
