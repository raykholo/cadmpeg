// SPDX-License-Identifier: Apache-2.0

use super::*;

#[test]
fn cut_slot_layout_validates_compact_and_extended_operands() {
    build_extent_extrusion(
        ExtentCase {
            output: Output::Solid,
            operation: 2,
            extent: crate::feature::EXTENT_THROUGH_ALL,
            symmetric: false,
            solid_input: SolidInput::None,
        },
        &[],
        Vec::new(),
        IDENTITY_MATRIX,
        |_| {},
        |source, _, index, feature| {
            let definition = feature
                .expect("Cut operands")
                .evaluation
                .definition()
                .clone();
            let label = test_label(100, 5, crate::feature::sheet_cut::CLASS_ID, &[51]);
            for count in [20, 34] {
                let slots = source
                    .properties
                    .references()
                    .iter()
                    .enumerate()
                    .filter(|(slot, _)| *slot < count)
                    .filter_map(|(slot, reference)| Some((slot, reference.record_ordinal()?)))
                    .collect::<Vec<_>>();
                let source = test_feature(100, count, &slots);
                assert!(crate::feature::extrusion::matches(
                    index,
                    &source,
                    &label,
                    &definition
                ));
                let mut changed = definition.clone();
                let FeatureDefinition::Operation(FeatureOperation::Extrude { op, .. }) =
                    &mut changed
                else {
                    panic!("Cut extrusion");
                };
                *op = cadmpeg_ir::features::operation_settings::BooleanOp::Join;
                assert!(!crate::feature::extrusion::matches(
                    index, &source, &label, &changed
                ));
            }
        },
    )
    .expect("projected Cut operands");
}
