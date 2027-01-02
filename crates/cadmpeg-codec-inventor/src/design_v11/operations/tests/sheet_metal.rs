// SPDX-License-Identifier: Apache-2.0

use super::*;

#[test]
fn a_wall_with_an_unread_attachment_keeps_its_dimensions() {
    let (ir, losses) = projected(&operation::Operation::WallWithUnreadAttachment {
        profile: native_profile(PROFILE_NAME),
        thickness: positive(2.0),
        side: Some(operands::PlateSide::Reverse),
        attachment: SELECTION.to_owned(),
        selection: Some(edges(SELECTION)),
    });
    assert!(losses.is_empty());
    let feature = &ir.design.features[0];
    assert_eq!(
        feature.unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    let FeatureOperation::SheetMetal(sheet) = &feature.definition.operation else {
        panic!("sheet metal");
    };
    let SheetMetalKind::Wall {
        thickness, side, ..
    } = &sheet.kind
    else {
        panic!("wall");
    };
    assert_eq!(*thickness, Some(Dimension::Literal(positive(2.0))));
    assert_eq!(*side, Some(NormalSide::Against));
    assert!(matches!(
        sheet
            .native_options
            .get(&cadmpeg_ir::codec_name!("inventor:attachment_edges")),
        Some(cadmpeg_ir::design::options::NativeOption::OrderedSelection(
            _
        ))
    ));
}

#[test]
fn a_contour_whose_direction_is_rounded_reads_its_span() {
    for reversed in [false, true] {
        let extent = |tilt: f64| {
            let (mut recorded, sketch) = contour_fixture(reversed);
            let operation::Operation::Contour { direction, .. } = &mut recorded else {
                panic!("contour");
            };
            *direction = unit(tilt, 0.0, if reversed { -1.0 } else { 1.0 });
            let mut ir = part(&recorded);
            let losses = project_sketched(&mut ir, recorded, vec![sketch]);
            let extent = match &ir.design.features[0].definition.operation {
                FeatureOperation::SheetMetal(sheet) => match &sheet.kind {
                    SheetMetalKind::ContourFlange { extent, .. } => extent.clone(),
                    _ => None,
                },
                _ => None,
            };
            (extent, losses.len())
        };
        let square = extent(0.0);
        assert!(square.0.is_some());
        assert_eq!(extent(1.0e-9), square);
        assert_eq!(extent(1.0e-3).0, None);
    }
}

#[test]
fn an_attached_contour_keeps_selector_order_without_a_setback() {
    let (mut recorded, sketch) = contour_fixture(false);
    let operation::Operation::Contour { attachment, .. } = &mut recorded else {
        panic!("contour");
    };
    *attachment = Some(operands::ContourAttachment {
        native: SELECTION.to_owned(),
        selectors: vec![903, 901],
    });
    let mut ir = part(&recorded);
    assert!(project_sketched(&mut ir, recorded, vec![sketch]).is_empty());
    let feature = &ir.design.features[0];
    assert_eq!(
        feature.unstated,
        Some(cadmpeg_ir::topology::Unstated::Members)
    );
    let FeatureOperation::SheetMetal(sheet) = &feature.definition.operation else {
        panic!("sheet metal");
    };
    let SheetMetalKind::ContourFlange {
        edges: Some(edges),
        width,
        extent,
        bend,
        ..
    } = &sheet.kind
    else {
        panic!("attached contour");
    };
    assert!(width.is_none());
    assert!(extent.is_none());
    assert!(bend.radius.is_some());
    let Picks::Named(members) = &edges.picks else {
        panic!("selector picks");
    };
    let sources = members
        .as_slice()
        .iter()
        .map(
            |pick| match &pick.native.as_ref().expect("native name").value {
                cadmpeg_ir::design::names::NativeNameValue::Integers(values) => values.clone(),
                _ => panic!("selector source"),
            },
        )
        .collect::<Vec<_>>();
    assert_eq!(sources, vec![vec![903], vec![901]]);
}

fn seam_record(
    producer: &str,
    form: cadmpeg_ir::design::ops::sheet_metal::CornerSeamForm,
    relief: cadmpeg_ir::design::ops::sheet_metal::CornerRelief,
) -> operation::Operation {
    use crate::feature::operation::operands::{EdgeRead, GeneratedEdge, SeamRead};
    let edge = |name: &str| GeneratedEdge {
        feature: feature_id(producer),
        local_id: cadmpeg_core::text::NonBlankString::new(name).expect("name"),
    };
    operation::Operation::CornerSeam {
        edges: EdgeRead::Generated {
            edges: vec![edge("edge-1"), edge("edge-2")],
            native: "inventor:edges#seam".to_owned(),
        },
        seam: Some(Box::new(SeamRead {
            form,
            relief: Some(relief),
        })),
    }
}

#[test]
fn a_corner_seam_binds_its_gap_and_relief_size_parameters() {
    use crate::design::ParameterValue;
    use cadmpeg_ir::design::ops::sheet_metal::{CornerRelief, CornerSeamForm};
    let gap = cadmpeg_ir::scalar::NonNegativeLength::new(8.0).map(Dimension::Literal);
    let size = Some(Dimension::Literal(positive(3.0)));
    for overlap in [false, true] {
        let recorded = if overlap {
            seam_record(
                "inventor:design:feature#synthetic",
                CornerSeamForm::Overlap {
                    gap: gap.clone(),
                    over: None,
                },
                CornerRelief::Square {
                    width: size.clone(),
                },
            )
        } else {
            seam_record(
                "inventor:design:feature#synthetic",
                CornerSeamForm::Butt { gap: gap.clone() },
                CornerRelief::Round {
                    diameter: size.clone(),
                },
            )
        };
        let record = crate::feature::tests::test_feature(100, 20, &[(3, 70), (12, 71)]);
        let (first, first_value) =
            crate::feature::fillet::tests::parameter(70, ParameterValue::Length(length(8.0)));
        let (second, second_value) =
            crate::feature::fillet::tests::parameter(71, ParameterValue::Length(length(3.0)));
        let mut ir = part(&recorded);
        ir.node.record = record.id();
        let read = [first_value.clone(), second_value.clone()];
        let operations = BTreeMap::from([(record.id(), recorded)]);
        let reads = crate::design_v11::Reads {
            parameters: &read,
            ..crate::design_v11::Reads::EMPTY
        };
        let losses = project_over(
            &mut ir,
            &[record],
            &[],
            &[first, second],
            &operations,
            reads,
        );
        assert!(losses.is_empty());
        let FeatureOperation::SheetMetal(sheet) = &ir.design.features[0].definition.operation
        else {
            panic!("sheet metal")
        };
        let SheetMetalKind::CornerSeam {
            corners,
            seam,
            relief,
            ..
        } = &sheet.kind
        else {
            panic!("corner seam")
        };
        assert_eq!(corners.len(), 1);
        let gap = Some(Dimension::Parameter(first_value.id));
        let size = Some(Dimension::Parameter(second_value.id));
        let (form, cut) = if overlap {
            (
                CornerSeamForm::Overlap { gap, over: None },
                CornerRelief::Square { width: size },
            )
        } else {
            (
                CornerSeamForm::Butt { gap },
                CornerRelief::Round { diameter: size },
            )
        };
        assert_eq!(*seam, form);
        assert_eq!(*relief, Some(cut));
    }
}

#[test]
fn a_corner_seam_without_its_edge_producer_is_native_and_charged() {
    use cadmpeg_ir::design::ops::sheet_metal::{CornerRelief, CornerSeamForm};
    let recorded = seam_record(
        "inventor:design:feature#absent",
        CornerSeamForm::Butt { gap: None },
        CornerRelief::Tear,
    );
    let mut ir = part(&recorded);
    let losses = project_noted(&mut ir, recorded);
    assert_eq!(losses.len(), 1);
    assert_eq!(
        losses[0].code,
        InventorLossCode::FeatureCornerSeamNative.kind()
    );
    let FeatureOperation::SheetMetal(sheet) = &ir.design.features[0].definition.operation else {
        panic!("sheet metal")
    };
    assert!(matches!(sheet.kind, SheetMetalKind::Native(_)));
}

#[test]
fn sheet_metal_cut_flange_and_rectangular_pattern_lower_together_without_stalling_history() {
    use crate::feature::operation::{
        operands::{Bend, BendRelief, EdgeRead, GeneratedEdge, PlateSide},
        BodyBoolean, Extent, ExtrudeOrigin, Operation, PatternLaw, Seed,
    };
    use cadmpeg_ir::design::ops::body::PatternSeeds;
    use cadmpeg_ir::design::selection::PickTarget;
    use cadmpeg_ir::scalar::NonNegativeLength;

    let node = |ordinal: u64, key: &str, name: &str, kind: &str| Node {
        id: feature_id(&format!("inventor:design:feature#{key}")),
        ordinal,
        placed: true,
        below_end: false,
        flat_pattern: false,
        holder: crate::feature::history::WorkGeometryHolder::User,
        name: Some(name.to_owned()),
        suppressed: Some(false),
        record: format!("inventor:pmdc:feature#{key}"),
        kind: NodeKind::Feature(kind.to_owned()),
        shown: None,
        inputs: Vec::new(),
    };

    let base_node = node(1, "base", "Face1", "SheetMetalPlate");
    let cut_node = node(
        2,
        "cut",
        "Cut1",
        "InventorClass:55dbdf16d3118c9b6000f2b21d6eefb0",
    );
    let plate_node = node(3, "flange-plate", "Plate2", "SheetMetalPlate");
    let bend_node = node(4, "flange-bend", "Bend1", "SheetMetalBend");
    let corner_node = node(5, "flange-corner", "Corner1", "SheetMetalCorner");
    let cut_pattern_node = node(
        6,
        "cut-pattern",
        "Rectangular Pattern1",
        "RectangularPattern",
    );
    let flange_pattern_node = node(
        7,
        "flange-pattern",
        "Rectangular Pattern2",
        "RectangularPattern",
    );

    let relief = BendRelief {
        width: positive(1.0),
        depth: positive(1.0),
        minimum_remnant: NonNegativeLength::new(0.5).expect("remnant"),
        seam_gap: NonNegativeLength::new(0.2).expect("gap"),
    };
    let cut_edge = EdgeRead::Generated {
        edges: vec![GeneratedEdge {
            feature: cut_node.id.clone(),
            local_id: cadmpeg_core::nonblank_literal!("edge-cut-1"),
        }],
        native: SELECTION.to_owned(),
    };
    let linear_law = |dx: f64| PatternLaw::Linear {
        direction: Some(direction(dx, 0.0, 0.0)),
        spacing: positive(20.0),
        count: 3,
        count_parameter: None,
        second: None,
        omitted: Vec::new(),
        symmetric: false,
        whole_length: false,
    };

    let sketch = sketch_read();
    let entity =
        cadmpeg_ir::design::ids::SketchEntityId::mint("inventor:design:entity#flange-loop")
            .expect("entity");
    let flange_profile = maps::ProfileRead::Regions {
        sketch: sketch.id.clone(),
        regions: vec![maps::RegionRead::Loops {
            outer: vec![entity],
            holes: Vec::new(),
        }],
    };
    let operations = BTreeMap::from([
        (
            base_node.record.clone(),
            Operation::Wall {
                profile: native_profile("inventor:pmdc:profile#base"),
                thickness: positive(2.0),
                side: PlateSide::Forward,
            },
        ),
        (
            cut_node.record.clone(),
            Operation::Extrude {
                profile_normal: None,
                profile: native_profile("inventor:pmdc:profile#cut"),
                direction: unit(0.0, 0.0, -1.0),
                origin: ExtrudeOrigin::ProfilePlane,
                extent: Box::new(Extent::One(blind(2.0))),
                op: BodyBoolean::Cut,
                solid: true,
                bodies: maps::BodyOperand::set(Vec::new()),
            },
        ),
        (
            plate_node.record.clone(),
            Operation::AttachedPlate {
                profile: flange_profile,
                thickness: positive(2.0),
                side: PlateSide::Forward,
                attachment: cut_edge.clone(),
            },
        ),
        (
            bend_node.record.clone(),
            Operation::Bend(Box::new(Bend {
                plate: plate_node.id.clone(),
                attachment: cut_edge,
                inside_radius: positive(2.0).into(),
                relief,
                transition: NonNegativeLength::new(1.0).expect("transition"),
            })),
        ),
        (
            corner_node.record.clone(),
            Operation::Corner {
                bend: bend_node.id.clone(),
            },
        ),
        (
            cut_pattern_node.record.clone(),
            Operation::Pattern {
                seeds: vec![Seed::Feature(cut_node.id.clone())],
                law: linear_law(1.0),
            },
        ),
        (
            flange_pattern_node.record.clone(),
            Operation::Pattern {
                seeds: vec![
                    Seed::Feature(plate_node.id.clone()),
                    Seed::Feature(bend_node.id.clone()),
                    Seed::Feature(corner_node.id.clone()),
                ],
                law: linear_law(1.0),
            },
        ),
    ]);

    let nodes = vec![
        base_node.clone(),
        cut_node.clone(),
        plate_node.clone(),
        bend_node.clone(),
        corner_node.clone(),
        cut_pattern_node.clone(),
        flange_pattern_node.clone(),
    ];
    let mut ir = crate::test_support::root_part_ir();
    let arena = DecodeArena::new();
    let (ctx, _) =
        DecodeContext::from_root_bytes(&[], &arena, &DecodePolicy::service()).expect("context");
    let sketches = crate::sketch::read::SketchReads {
        sketches: vec![sketch],
        ..crate::sketch::read::SketchReads::EMPTY
    };
    let reads = crate::design_v11::Reads {
        nodes: Nodes {
            nodes: &nodes,
            operations: &operations,
        },
        sketches: &sketches,
        ..crate::design_v11::Reads::EMPTY
    };
    let mut losses = Vec::new();
    crate::design_v11::project_history(&ctx, &mut ir, reads, false, &mut losses).expect("history");
    let inventory = crate::feature::FeatureInventory::default();
    let index = crate::design_v11::FinishIndex::new(
        &inventory,
        &[],
        &[],
        selections::SketchData {
            sketches: &sketches.sketches,
            entities: &sketches.entities,
            arrangements: None,
        },
    );
    project(&ctx, &mut ir, &[], reads.nodes, &index, &mut losses).expect("operations");
    assert!(losses.is_empty(), "{losses:?}");
    assert_eq!(ir.design.features.len(), 7);
    let op_of = |id: &FeatureId| {
        &ir.design
            .features
            .iter()
            .find(|feature| feature.id == *id)
            .expect("projected feature")
            .definition
            .operation
    };
    assert!(matches!(
        op_of(&base_node.id),
        FeatureOperation::SheetMetal(sheet) if matches!(sheet.kind, SheetMetalKind::Wall { .. })
    ));
    assert!(matches!(
        op_of(&cut_node.id),
        FeatureOperation::Extrude(extrude)
            if matches!(
                extrude.output.boolean,
                Some(Boolean::Apply { op: cadmpeg_ir::design::options::BooleanOp::Cut, .. })
            )
    ));
    assert!(matches!(
        op_of(&plate_node.id),
        FeatureOperation::SheetMetal(sheet) if matches!(sheet.kind, SheetMetalKind::AttachedPlate { .. })
    ));
    assert!(matches!(
        op_of(&bend_node.id),
        FeatureOperation::SheetMetal(sheet) if matches!(sheet.kind, SheetMetalKind::AttachedBend { .. })
    ));
    assert!(matches!(
        op_of(&corner_node.id),
        FeatureOperation::SheetMetal(sheet) if matches!(sheet.kind, SheetMetalKind::UnchangedCorner { .. })
    ));
    for (pattern_id, expected_seeds) in [
        (&cut_pattern_node.id, vec![cut_node.id.clone()]),
        (
            &flange_pattern_node.id,
            vec![
                plate_node.id.clone(),
                bend_node.id.clone(),
                corner_node.id.clone(),
            ],
        ),
    ] {
        let FeatureOperation::Pattern(pattern) = op_of(pattern_id) else {
            panic!("expected pattern for {pattern_id}");
        };
        assert!(matches!(pattern.layout, PatternLayout::Linear(_)));
        let PatternSeeds::Features { features, .. } = &pattern.seeds else {
            panic!("expected feature seeds for {pattern_id}");
        };
        let Picks::Named(picks) = &features.picks else {
            panic!("expected named picks");
        };
        let ids: Vec<_> = picks
            .as_slice()
            .iter()
            .map(|pick| match &pick.target {
                PickTarget::FeatureResult(id) => id.clone(),
                other => panic!("unexpected target {other:?}"),
            })
            .collect();
        assert_eq!(ids, expected_seeds);
    }
    let findings = validate(&ir);
    assert!(findings.is_empty(), "{findings:?}");
}
