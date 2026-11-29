// SPDX-License-Identifier: Apache-2.0

use super::*;

#[test]
fn split_body_sketch_tool_preserves_order_and_keeps_mixed_group_native() {
    let placement = placement();
    let sketch = neutral_sketch_id(&placement);
    let curves = [curve(30, 100, 101), curve(31, 200, 201)];
    let sketch_entities = [
        SketchEntity::new(
            neutral_sketch_curve_id(&sketch, 100, 101),
            sketch.clone(),
            SketchGeometry::try_from(SketchGeometryDefinition::Line {
                start: Point2::new(0.0, 0.0),
                end: Point2::new(1.0, 0.0),
            })
            .unwrap(),
        ),
        SketchEntity::new(
            neutral_sketch_curve_id(&sketch, 200, 201),
            sketch.clone(),
            SketchGeometry::try_from(SketchGeometryDefinition::Line {
                start: Point2::new(1.0, 0.0),
                end: Point2::new(1.0, 1.0),
            })
            .unwrap(),
        ),
    ];
    let sketches = [Sketch {
        id: sketch.clone(),
        name: None,
        configuration: None,
        visible: None,
        placement: SketchPlacement::Unresolved {},
        profiles: cadmpeg_ir::sketches::SketchProfiles::default(),
        native_ref: None,
    }];
    let mut group = group();
    group.operand_role =
        crate::records::topology::construction::DesignConstructionOperandRole::Other(
            DesignOperandRole::ROLE_0X21,
        );
    let placements = [placement];
    let groups = [group];
    for mixed in [false, true] {
        let mut operands = [operand(10, 0, 100), operand(11, 1, 200)];
        if mixed {
            operands[1].primary_identity = 43;
        }
        let mut feature = cadmpeg_ir::features::Feature {
            product_definition: None,
            id: cadmpeg_ir::features::FeatureId::mint("synthetic:test:feature#split").unwrap(),
            ordinal: 0,
            name: None,
            suppressed: None,
            dependencies: Default::default(),
            source_properties: Default::default(),
            source_tag: None,
            source_text: None,
            source_content: Default::default(),
            native_ref: None,
            evaluation: cadmpeg_ir::features::evaluation::FeatureEvaluation::from_definition(
                cadmpeg_ir::features::FeatureDefinition::Operation(
                    cadmpeg_ir::features::FeatureOperation::SplitBody {
                        targets: cadmpeg_ir::features::selections::BodySelection::Unresolved,
                        tool: cadmpeg_ir::features::direct_edit::SplitBodyTool::Faces(
                            cadmpeg_ir::features::selections::FaceSelection::Native(
                                groups[0].id.clone(),
                            ),
                        ),
                        extend_tool: Some(true),
                    },
                ),
            ),
        };
        crate::design::profile_select::bind_split_face_sketch_selections(
            std::slice::from_mut(&mut feature),
            &crate::design::profile_select::SketchCurveSelectionResolution {
                scopes: &[],
                groups: &groups,
                operands: &operands,
                profile_curves: &[],
                placements: &placements,
                curve_identities: &curves,
                sketches: &sketches,
                sketch_entities: &sketch_entities,
                spatial_sketches: &[],
                spatial_sketch_entities: &[],
            },
        );
        let cadmpeg_ir::features::FeatureDefinition::Operation(
            cadmpeg_ir::features::FeatureOperation::SplitBody {
                tool, extend_tool, ..
            },
        ) = feature.evaluation.definition()
        else {
            panic!("split body");
        };
        assert_eq!(*extend_tool, Some(true));
        let expected = if mixed {
            cadmpeg_ir::features::direct_edit::SplitBodyTool::Faces(
                cadmpeg_ir::features::selections::FaceSelection::Native(groups[0].id.clone()),
            )
        } else {
            cadmpeg_ir::features::direct_edit::SplitBodyTool::Path(
                PathRef::sketch_curves(
                    sketch.clone(),
                    vec![
                        neutral_sketch_curve_id(&sketch, 100, 101),
                        neutral_sketch_curve_id(&sketch, 200, 201),
                    ],
                )
                .unwrap(),
            )
        };
        assert_eq!(tool, &expected);
    }
}
