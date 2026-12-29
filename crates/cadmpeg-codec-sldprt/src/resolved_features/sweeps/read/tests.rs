use super::*;
use crate::records::FeatureInputClass;
use crate::resolved_features::sweeps::tests::{lane, operand};

fn placed(lane: &FeatureInputLane, start: usize, end: usize) -> Operand {
    path(lane, start, end).operand().cloned().unwrap()
}

fn input(circular: bool, repeated: bool) -> (FeatureInputLane, usize, usize) {
    let mut bytes = vec![0; 32];
    let (contact, source, options) = operand(&mut bytes, circular, repeated);
    let mut lane = lane(bytes);
    lane.classes.push(FeatureInputClass {
        id: "contact".into(),
        parent: lane.id.clone(),
        ordinal: 0,
        offset: u64::try_from(contact).unwrap(),
        name: "moWireContact_c".into(),
    });
    (lane, source, options)
}

#[test]
fn declared_and_repeated_general_curve_path_slots_have_the_same_source() {
    for repeated in [false, true] {
        let (lane, _, _) = input(false, repeated);
        let path = placed(&lane, 0, lane.native_payload.len());
        assert_eq!(path.source, Some(11));
        assert_eq!(path.radius_mm, None);
    }
}

#[test]
fn circular_section_diameter_is_converted_to_radius_in_millimetres() {
    let (lane, _, _) = input(true, false);
    assert_eq!(
        placed(&lane, 0, lane.native_payload.len()).radius_mm,
        Some(4.0)
    );
}

#[test]
fn malformed_source_keeps_the_path_identity() {
    let (mut lane, source, _) = input(true, false);
    lane.native_payload[source + 32] = 0;
    let operand = placed(&lane, 0, lane.native_payload.len());
    assert_eq!(operand.source, None);
    assert_eq!(operand.radius_mm, None);
}

#[test]
fn unreadable_section_keeps_the_source_and_path_record() {
    let (mut lane, _, options) = input(true, false);
    lane.native_payload[options + 90..options + 98].copy_from_slice(&f64::NAN.to_le_bytes());
    let operand = placed(&lane, 0, lane.native_payload.len());
    assert_eq!(operand.source, Some(11));
    assert_eq!(operand.radius_mm, None);
    assert!(path(&lane, 0, options).operand().is_some());
}

/// A wire contact whose body lies outside the owner's bytes supplies no path.
#[test]
fn a_contact_outside_the_owner_cannot_supply_the_path() {
    let (lane, _, _) = input(false, false);
    let contact = usize::try_from(lane.classes[0].offset).unwrap();
    let body = contact + 6 + "moWireContact_c".len();
    assert!(path(&lane, body + wire::LEN, lane.native_payload.len())
        .operand()
        .is_none());
}

#[test]
fn a_counted_snapshot_ends_before_the_sweep_options() {
    let (mut lane, source, _) = input(true, false);
    let body_flag = source + 52 + 32;
    let mut payload = lane.native_payload.to_vec();
    payload[body_flag] = 1;
    let mut body = vec![0];
    body.extend_from_slice(&37u32.to_le_bytes());
    body.push(0);
    body.extend_from_slice(&32u32.to_le_bytes());
    body.extend_from_slice(&crate::layout::zlb_wrapper_header::MAGIC_VALUE);
    body.extend_from_slice(&[0; 16]);
    let insertion = body_flag + 1;
    payload.splice(insertion..insertion, body);
    lane.native_payload = payload.into();
    assert_eq!(
        placed(&lane, 0, lane.native_payload.len()).radius_mm,
        Some(4.0)
    );
    lane.native_payload[source + 52 + 33 + 6..source + 52 + 33 + 10]
        .copy_from_slice(&u32::MAX.to_le_bytes());
    let path = placed(&lane, 0, lane.native_payload.len());
    assert_eq!(path.source, Some(11));
    assert_eq!(path.radius_mm, None);
}

#[test]
fn an_extended_path_header_keeps_its_independent_word() {
    for header in [0u32, 17000, u32::MAX] {
        let (mut lane, source, _) = input(true, true);
        let mut payload = lane.native_payload.to_vec();
        payload.splice(source..source, header.to_le_bytes());
        lane.native_payload = payload.into();
        let operand = placed(&lane, 0, lane.native_payload.len());
        assert_eq!(operand.source, Some(11));
        assert_eq!(operand.radius_mm, Some(4.0));
        assert!(operand.header_assumed);
    }
}

/// The options of a sweep that turns its section by `turns` turns.
fn twisted(options: &mut [u8], turns: f64) {
    options.fill(0);
    options[4] = 8;
    options[8..16].copy_from_slice(&1.0f64.to_le_bytes());
    options[34] = 2;
    options[56] = 1;
    options[60] = 1;
    options[64..72].copy_from_slice(&(turns * std::f64::consts::TAU).to_le_bytes());
    options[72..80].copy_from_slice(&turns.to_le_bytes());
}

#[test]
fn configurations_with_other_twists_agree_on_the_path() {
    let turned = |turns: Option<f64>| {
        let (mut lane, _, options) = input(false, false);
        if let Some(turns) = turns {
            twisted(&mut lane.native_payload[options..options + 105], turns);
        }
        path(&lane, 0, lane.native_payload.len())
    };
    let (one, other, none) = (turned(Some(1.25)), turned(Some(1.5)), turned(None));
    let common = |reads: &[&Read]| common_twist(reads.iter().copied());
    assert_eq!(common(&[&one, &one]), Some(1.25 * std::f64::consts::TAU));
    for differs in [&other, &none] {
        assert!(one.agrees(differs) && differs.agrees(&one));
        assert_eq!(common(&[&one, differs]), None);
        assert_eq!(common(&[differs, &one]), None);
    }
    // Another path is still another operand.
    let (mut lane, source, _) = input(false, false);
    lane.native_payload[source] ^= 1;
    assert!(!one.agrees(&path(&lane, 0, lane.native_payload.len())));
}

#[test]
fn sweep_options_of_the_confirmed_form_state_the_twist() {
    let (mut lane, _, options) = input(false, false);
    let span = options..options + 105;
    let read = |lane: &FeatureInputLane| placed(lane, 0, lane.native_payload.len()).twist;
    assert_eq!(read(&lane), None);
    twisted(&mut lane.native_payload[span.clone()], 1.25);
    assert_eq!(read(&lane), Some(1.25 * std::f64::consts::TAU));
    // The sense of any other setting is not known, nor that of a negative turn.
    for (at, value) in [(4, 9), (56, 2), (60, 0), (80, 1), (100, 1)] {
        twisted(&mut lane.native_payload[span.clone()], 1.25);
        lane.native_payload[options + at] = value;
        assert_eq!(read(&lane), None, "{at}");
    }
    twisted(&mut lane.native_payload[span.clone()], -1.25);
    assert_eq!(read(&lane), None);
    // An angle that is not its own number of turns is something else.
    twisted(&mut lane.native_payload[span], 1.25);
    lane.native_payload[options + 72..options + 80].copy_from_slice(&1.5f64.to_le_bytes());
    assert_eq!(read(&lane), None);
}
