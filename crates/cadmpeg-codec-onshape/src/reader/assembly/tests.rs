// SPDX-License-Identifier: Apache-2.0
use super::merge_design;
use cadmpeg_ir::design::names::{NameEntry, NativeName, NativeNameValue};
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::document::Design;
use std::collections::BTreeMap;

fn design(native: &str) -> Design {
    let mut design = Design::default();
    let body = super::id("body", native).try_into().unwrap();
    let entry = NameEntry {
        name: None,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("onshape"),
            value: NativeNameValue::Text(cadmpeg_core::text::NonBlankString::new(native).unwrap()),
        }),
    };
    design.names = BTreeMap::from([(EntityRef::Body(body), entry)]).into();
    design
}
#[test]
fn typed_design_append_preserves_each_name_table_entry() {
    let mut target = design("left");
    let source = design("right");
    let expected: BTreeMap<_, _> = target
        .names
        .entries()
        .iter()
        .chain(source.names.entries())
        .map(|(entity, name)| (entity.clone(), name.clone()))
        .collect();
    merge_design(&mut target, source);
    assert_eq!(target.names.entries(), &expected);
    merge_design(&mut target, Design::default());
    assert_eq!(target.names.entries(), &expected);
}

#[test]
fn a_fetched_external_studio_keeps_its_member_prefix() {
    assert_eq!(super::studio_prefix("external/0"), "external/0");
    assert_eq!(
        super::studio_prefix("0123456789abcdef01234567"),
        "partstudios/0123456789abcdef01234567"
    );
}

#[test]
fn merged_evaluations_keep_their_studio_scope_and_feature() {
    use cadmpeg_ir::design::evaluation::{Evaluation, EvaluationStatus};
    use cadmpeg_ir::design::refs::Evaluated;

    let evaluation = |studio| Evaluation {
        id: super::id("evaluation", studio).try_into().unwrap(),
        scope: super::product_id(studio).unwrap(),
        configuration: None,
        of: Evaluated::Tool(super::id("feature", studio).try_into().unwrap()),
        status: EvaluationStatus::Current,
        content: None,
        native_ref: None,
    };
    let left = evaluation("left");
    let right = evaluation("right");
    let mut target = Design::default();
    target.evaluations.push(left.clone());
    let mut source = Design::default();
    source.evaluations.push(right.clone());
    merge_design(&mut target, source);
    assert_eq!(target.evaluations, vec![left, right]);
    assert_ne!(target.evaluations[0].scope, target.evaluations[1].scope);
    assert_ne!(target.evaluations[0].of, target.evaluations[1].of);
}

#[test]
fn oversized_instance_arrays_are_bounded_before_expansion() {
    let definition =
        cadmpeg_core::json!({"instances": vec![serde_json::Value::Null; super::ROWS + 1]});
    assert!(matches!(
        super::split_rows(&definition, "instances"),
        super::Rows::Bounded(_)
    ));
}
