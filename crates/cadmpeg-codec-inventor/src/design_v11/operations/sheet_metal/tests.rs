// SPDX-License-Identifier: Apache-2.0
use super::super::selections;
use super::*;
use cadmpeg_core::json;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::sheet_metal::{
    AttachedRelief, AttachedReliefForm, NormalSide, SheetMetal, TransitionForm,
};
use cadmpeg_ir::design::selection::{NativeOwner, PickTarget};
use cadmpeg_ir::scalar::PositiveLength;
use serde_json::Value;
use std::collections::BTreeMap;

fn edges(value: &Value) -> cadmpeg_ir::design::selection::OrderedSelection {
    let native = value["value"]["native"].as_str();
    let items = match value["kind"].as_str().expect("edge kind") {
        "historical" => value["value"]["edges"]
            .as_array()
            .expect("edges")
            .iter()
            .map(|edge| {
                selections::named(
                    &serde_json::to_string(&(&value["value"]["state"], edge)).expect("key"),
                    None,
                )
                .expect("edge")
            })
            .collect(),
        "generated" => value["value"]["edges"]
            .as_array()
            .expect("edges")
            .iter()
            .map(|edge| {
                selections::named(
                    edge["local_id"].as_str().expect("local name"),
                    Some(NativeOwner::Feature(
                        FeatureId::mint(edge["feature"].as_str().expect("feature"))
                            .expect("identity"),
                    )),
                )
                .expect("edge")
            })
            .collect(),
        _ => {
            return selections::native(value["value"].as_str().expect("native"))
                .expect("native edges")
        }
    };
    let mut result = selections::selection(items).expect("edge selection");
    result.native = native.map(|text| {
        vec![text.to_owned()]
            .try_into()
            .expect("native edge source")
    });
    result
}

fn source(kind: &str, value: &Value) -> FeatureOperation {
    let length = |key: &str| {
        PositiveLength::new(value[key].as_f64().expect("length")).expect("positive length")
    };
    let kind = match kind {
        "sheet_metal_attached_plate" => SheetMetalKind::AttachedPlate {
            profile: match value["profile"]["kind"].as_str().expect("profile kind") {
                "sketch" => selections::selection(vec![selections::picked(PickTarget::Sketch(
                    cadmpeg_ir::design::ids::SketchId::mint(
                        value["profile"]["value"].as_str().expect("sketch"),
                    )
                    .expect("identity"),
                ))])
                .expect("profile"),
                _ => selections::native(value["profile"]["value"].as_str().expect("native"))
                    .expect("profile"),
            },
            thickness: Dimension::Literal(length("thickness")),
            side: match value["side"].as_str().expect("side") {
                "forward" => NormalSide::Along,
                "reverse" => NormalSide::Against,
                "symmetric" => NormalSide::Symmetric,
                _ => panic!("side"),
            },
            attachment: edges(&value["attachment"]),
        },
        "sheet_metal_bend" => SheetMetalKind::AttachedBend {
            plate: FeatureId::mint(value["plate"].as_str().expect("plate")).expect("identity"),
            attachment: edges(&value["attachment"]),
            inside_radius: Dimension::Literal(length("inside_radius")),
            relief: AttachedRelief {
                form: AttachedReliefForm::StyleDefault,
                width: Dimension::Literal(
                    PositiveLength::new(value["relief"]["width"].as_f64().expect("width"))
                        .expect("positive"),
                ),
                depth: Dimension::Literal(
                    PositiveLength::new(value["relief"]["depth"].as_f64().expect("depth"))
                        .expect("positive"),
                ),
                minimum_remnant: Dimension::Literal(
                    cadmpeg_ir::scalar::NonNegativeLength::new(
                        value["relief"]["minimum_remnant"]
                            .as_f64()
                            .expect("remnant"),
                    )
                    .expect("nonnegative"),
                ),
                seam_gap: Dimension::Literal(
                    cadmpeg_ir::scalar::NonNegativeLength::new(
                        value["relief"]["seam_gap"].as_f64().expect("gap"),
                    )
                    .expect("nonnegative"),
                ),
            },
            transition_form: TransitionForm::StyleDefault,
            transition_radius: Dimension::Literal(
                cadmpeg_ir::scalar::NonNegativeLength::new(
                    value["transition"]["radius"].as_f64().expect("radius"),
                )
                .expect("nonnegative"),
            ),
        },
        "sheet_metal_corner" => SheetMetalKind::UnchangedCorner {
            bend: FeatureId::mint(value["bend"].as_str().expect("bend")).expect("identity"),
        },
        _ => panic!("sheet metal"),
    };
    FeatureOperation::SheetMetal(Box::new(SheetMetal {
        kind,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    }))
}

#[test]
fn attached_plate_requires_a_separate_plate_contract() {
    let attachments = [
        json!({"kind":"native","value":"inventor:edges#attachment"}),
        json!({"kind":"historical","value":{
            "state":"inventor:design:feature-input#plate",
            "edges":["inventor:input-edge#second","inventor:input-edge#first"],
            "native":"inventor:edges#attachment"
        }}),
        json!({"kind":"generated","value":{
            "edges":[{"feature":"inventor:design:feature#base","local_id":"edge-2"},
                     {"feature":"inventor:design:feature#other","local_id":"edge-1"}],
            "native":"inventor:edges#attachment"
        }}),
    ];
    for attachment in attachments {
        for side in ["forward", "reverse", "symmetric"] {
            let value = source(
                "sheet_metal_attached_plate",
                &json!({
                    "profile":{"kind":"native","value":"inventor:profile#plate"},
                    "thickness":2.0,"side":side,"attachment":attachment
                }),
            );
            assert!(operation(&value, &[], &[])
                .expect("sheet-metal family")
                .is_err());
        }
    }
}

#[test]
fn attached_bend_requires_plate_relief_and_transition_operands() {
    let value = source(
        "sheet_metal_bend",
        &json!({
            "plate":"inventor:design:feature#plate",
            "attachment":{"kind":"native","value":"inventor:edges#attachment"},
            "inside_radius":1.0,
            "relief":{"form":"style_default","width":2.0,"depth":3.0,"minimum_remnant":4.0,"seam_gap":0.5},
            "transition":{"form":"style_default","radius":6.0}
        }),
    );
    assert!(operation(&value, &[], &[])
        .expect("sheet-metal family")
        .is_err());
}

#[test]
fn unchanged_corner_requires_a_geometry_preserving_contract() {
    let value = source(
        "sheet_metal_corner",
        &json!({
            "bend":"inventor:design:feature#bend","effect":"unchanged"
        }),
    );
    assert!(operation(&value, &[], &[])
        .expect("sheet-metal family")
        .is_err());
}

fn feature(key: &str, value: FeatureOperation) -> Feature {
    Feature {
        id: FeatureId::mint(format!("inventor:design:feature#{key}")).expect("feature identity"),
        name: None,
        suppressed: None,
        placement: None,
        component: None,
        driven_by: None,
        unstated: None,
        native_ref: None,
        definition: FeatureDefinition {
            operation: value,
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
    }
}

#[test]
fn attached_history_preserves_order_states_and_distinct_lengths() {
    let axes = crate::sketch::read::SketchAxes::new(
        cadmpeg_ir::math::Point3::new(0.0, 0.0, 0.0),
        cadmpeg_ir::math::Vector3::new(0.0, 0.0, 1.0),
        cadmpeg_ir::math::Vector3::new(1.0, 0.0, 0.0),
    )
    .expect("sketch plane");
    let sketch = crate::sketch::read::ReadSketch {
        id: cadmpeg_ir::design::ids::SketchId::mint("inventor:design:sketch#plate")
            .expect("sketch identity"),
        owner: FeatureId::mint("inventor:design:feature#plate").expect("feature identity"),
        name: None,
        frame: Some(cadmpeg_ir::design::construction::FrameValue {
            origin: axes.origin,
            x_axis: cadmpeg_ir::units::UnitVector3::normalized_nonzero(
                cadmpeg_ir::math::Vector3::new(1.0, 0.0, 0.0),
            )
            .expect("sketch x axis"),
            y_axis: cadmpeg_ir::units::UnitVector3::normalized_nonzero(
                cadmpeg_ir::math::Vector3::new(0.0, 1.0, 0.0),
            )
            .expect("sketch y axis"),
            z_axis: cadmpeg_ir::units::UnitVector3::normalized_nonzero(
                cadmpeg_ir::math::Vector3::new(0.0, 0.0, 1.0),
            )
            .expect("sketch normal"),
        }),
        axes,
        profiles: vec![vec![crate::sketch::read::CurveUse {
            entity: cadmpeg_ir::design::ids::SketchEntityId::mint("inventor:design:entity#circle")
                .expect("circle identity"),
            reversed: false,
        }]],
        native_ref: None,
    };
    let attachment = json!({"kind":"historical","value":{
        "state":"inventor:design:feature-input#plate",
        "edges":["inventor:input-edge#second","inventor:input-edge#first"],
        "native":"inventor:edges#attachment"
    }});
    let plate = source(
        "sheet_metal_attached_plate",
        &json!({
            "profile":{"kind":"sketch","value":sketch.id},
            "thickness":2.0,"side":"reverse","attachment":attachment
        }),
    );
    let bend = source(
        "sheet_metal_bend",
        &json!({
            "plate":"inventor:design:feature#plate","attachment":attachment,"inside_radius":1.0,
            "relief":{"form":"style_default","width":2.0,"depth":3.0,"minimum_remnant":4.0,"seam_gap":0.5},
            "transition":{"form":"style_default","radius":6.0}
        }),
    );
    let features = [
        feature("plate", plate.clone()),
        feature("bend", bend.clone()),
    ];
    let sketches = [sketch];
    let FeatureOperation::SheetMetal(value) = operation(&plate, &sketches, &features)
        .expect("sheet-metal family")
        .expect("attached plate")
    else {
        panic!("sheet metal")
    };
    let SheetMetalKind::AttachedPlate {
        side, attachment, ..
    } = value.kind
    else {
        panic!("attached plate")
    };
    assert_eq!(side, NormalSide::Against);
    let cadmpeg_ir::design::selection::Picks::Named(items) = attachment.picks else {
        panic!("members")
    };
    let native = items
        .as_slice()
        .iter()
        .map(|item| {
            item.native
                .as_ref()
                .expect("historical edge name")
                .value
                .clone()
        })
        .collect::<Vec<_>>();
    assert_eq!(
        native,
        ["second", "first"].map(|edge| NativeNameValue::Text(
            cadmpeg_core::text::NonBlankString::new(format!(
                "[\"inventor:design:feature-input#plate\",\"inventor:input-edge#{edge}\"]"
            ))
            .expect("historical state and edge key")
        ))
    );
    let FeatureOperation::SheetMetal(value) = operation(&bend, &sketches, &features)
        .expect("sheet-metal family")
        .expect("attached bend")
    else {
        panic!("sheet metal")
    };
    let SheetMetalKind::AttachedBend {
        inside_radius,
        relief,
        transition_radius,
        ..
    } = value.kind
    else {
        panic!("bend")
    };
    assert_eq!(
        inside_radius,
        Dimension::Literal(PositiveLength::new(1.0).expect("positive radius"))
    );
    assert_eq!(
        relief.width,
        Dimension::Literal(PositiveLength::new(2.0).expect("positive width"))
    );
    assert_eq!(
        relief.depth,
        Dimension::Literal(PositiveLength::new(3.0).expect("positive depth"))
    );
    assert_eq!(
        relief.minimum_remnant,
        Dimension::Literal(
            cadmpeg_ir::scalar::NonNegativeLength::new(4.0).expect("nonnegative remnant")
        )
    );
    assert_eq!(
        relief.seam_gap,
        Dimension::Literal(
            cadmpeg_ir::scalar::NonNegativeLength::new(0.5).expect("nonnegative seam gap")
        )
    );
    assert_eq!(
        transition_radius,
        Dimension::Literal(
            cadmpeg_ir::scalar::NonNegativeLength::new(6.0).expect("nonnegative transition radius")
        )
    );
    let corner = source(
        "sheet_metal_corner",
        &json!({"bend":"inventor:design:feature#bend","effect":"unchanged"}),
    );
    assert!(
        matches!(operation(&corner, &sketches, &features), Some(Ok(FeatureOperation::SheetMetal(value))) if matches!(value.kind, SheetMetalKind::UnchangedCorner { .. }))
    );
}

#[test]
fn generated_attachments_keep_producer_and_local_name() {
    let producer = feature(
        "base",
        source(
            "sheet_metal_corner",
            &json!({"bend":"inventor:design:feature#bend","effect":"unchanged"}),
        ),
    );
    let value = edges(&json!({"kind":"generated","value":{
        "edges":[{"feature":producer.id,"local_id":"edge-2"},{"feature":producer.id,"local_id":"edge-1"}],
        "native":"inventor:edges#attachment"
    }}));
    assert!(attachments::edges(&value, &[]).is_err());
    let selection =
        attachments::edges(&value, std::slice::from_ref(&producer)).expect("generated attachment");
    let cadmpeg_ir::design::selection::Picks::Named(items) = selection.picks else {
        panic!("members")
    };
    for (item, name) in items.as_slice().iter().zip(["edge-2", "edge-1"]) {
        assert_eq!(
            item,
            &selections::named(
                name,
                Some(cadmpeg_ir::design::selection::NativeOwner::Feature(
                    producer.id.clone()
                ))
            )
            .expect("generated edge name")
        );
    }
}
