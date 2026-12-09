// SPDX-License-Identifier: Apache-2.0
//! Sketch-block definitions placed in a consuming sketch.

use super::*;

#[test]
fn placed_definition_records_are_counted_once() {
    let mut inventory = block_inventory();
    let mut bytes = constraint_header(30, 0);
    bytes.extend_from_slice(&23u32.to_le_bytes());
    bytes.extend_from_slice(&25u32.to_le_bytes());
    let parsed = parse(&bytes, |_, source| {
        parse_constraint(SketchConstraintTag::Coincident, source, 22).expect("coincident")
    });
    inventory.constraints.push(Located::new(
        parsed,
        crate::record_identity::RecordTypeId::from_bytes(COINCIDENT_TYPE),
        cadmpeg_ir::identity_key!("segment"),
        30,
    ));
    let arena = DecodeArena::new();
    let (ctx, _) =
        DecodeContext::from_root_bytes(&[], &arena, &DecodePolicy::service()).expect("context");
    let projected = project(&ctx, &inventory, &[]).expect("projection");
    assert_eq!(projected.unresolved_entities, 1);
    assert_eq!(projected.unresolved_constraints, 0);
    assert!(projected
        .reads
        .constraints
        .iter()
        .any(|constraint| constraint.design.id.as_str()
            == "inventor:design:sketch-constraint#segment-9-30"));
    assert!(projected
        .reads
        .entities
        .iter()
        .any(|entity| entity.id.as_str() == "inventor:design:sketch-entity#segment-9-20"));
    inventory
        .entities
        .retain(|entity| entity.identity.record_ordinal != 9);
    let unplaced = project(&ctx, &inventory, &[]).expect("unplaced projection");
    assert!(unplaced.unresolved_entities >= 5);
    assert_eq!(unplaced.unresolved_constraints, 1);
}

#[test]
fn placed_circle_center_uses_the_definition_point() {
    let mut inventory = block_inventory();
    let mut bytes = constraint_header(30, 0);
    bytes.extend_from_slice(&22u32.to_le_bytes());
    bytes.extend_from_slice(&21u32.to_le_bytes());
    let parsed = parse(&bytes, |_, source| {
        parse_constraint(SketchConstraintTag::CircleCenter, source, 22).expect("center")
    });
    inventory.constraints.push(Located::new(
        parsed,
        crate::record_identity::RecordTypeId::from_bytes(super::super::CIRCLE_CENTER_TYPE),
        cadmpeg_ir::identity_key!("segment"),
        30,
    ));
    let arena = DecodeArena::new();
    let (ctx, _) =
        DecodeContext::from_root_bytes(&[], &arena, &DecodePolicy::service()).expect("context");
    let projected = project(&ctx, &inventory, &[]).expect("projection");
    assert_eq!(projected.unresolved_constraints, 0);
    let center = projected
        .reads
        .constraints
        .iter()
        .find_map(|constraint| constraint.center.as_ref())
        .expect("placed center");
    assert_eq!(
        center.curve.as_str(),
        "inventor:design:sketch-entity#segment-9-21"
    );
    assert_eq!(
        center.point.as_str(),
        "inventor:design:sketch-entity#segment-9-20"
    );
}

#[test]
fn block_member_links_resolve_to_placed_definition_lines() {
    let mut inventory = block_inventory();
    let mut bytes = entity_prefix(30, 3, 0);
    bytes.extend(list(2, &[10]));
    bytes.extend_from_slice(&25u32.to_le_bytes());
    let parsed = parse(&bytes, |_, source| {
        parse_entity(SketchEntityTag::BlockMember, source, 22).expect("member link")
    });
    inventory
        .entities
        .push(located(parsed, BLOCK_MEMBER_TYPE, 30));
    let losses = curve::native_losses(&inventory.entities);
    assert!(losses
        .iter()
        .any(|loss| loss.message.contains("block instance control value")));
    assert!(!losses
        .iter()
        .any(|loss| loss.message.contains("block member link")));
    let arena = DecodeArena::new();
    let (ctx, _) = DecodeContext::from_root_bytes(&[], &arena, &DecodePolicy::service())
        .expect("projection context");
    let projected = project(&ctx, &inventory, &[]).expect("projection");
    let placed = projected
        .reads
        .entities
        .iter()
        .filter(|entity| entity.id.as_str() == "inventor:design:sketch-entity#segment-9-24")
        .collect::<Vec<_>>();
    assert_eq!(placed.len(), 1);
    assert!(
        matches!(placed[0].curve.planar.as_ref(), Some(cadmpeg_ir::design::ops::sketch::PlanarCurve::Line { start, end })
        if start.get() == Point2::new(50.0, 10.0) && end.get() == Point2::new(50.0, 30.0))
    );
    let mut invalid = inventory;
    crate::test_support::sketch_curves::edit_entity(
        invalid.entities.last_mut().expect("member"),
        |payload| {
            let PmDcSketchEntityKind::BlockMember { member, .. } = &mut payload.kind else {
                unreachable!();
            };
            *member = PmDcReference::from_packed(4);
        },
    );
    assert!(curve::native_losses(&invalid.entities)
        .iter()
        .any(|loss| loss.message.contains("block member link")));
}
