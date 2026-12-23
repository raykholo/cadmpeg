// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::feature::FeatureOperation as Operation;

use super::super::{objects, part_with_history, timeline_feature, typed_timeline_with};

#[test]
fn a_draft_names_the_one_preceding_reference_plane_of_its_neutral_element() {
    use crate::resolved_features::drafts::{DraftAnchor, DraftOperands};
    use cadmpeg_ir::math::Vector3;
    use cadmpeg_ir::units::UnitVector3;

    let ir = part_with_history(
        br#"<Keywords Name="Part"><Feature Name="Plane1" id="5"/><Feature Name="Draft1" id="9"/><Feature Name="Plane2" id="12"/></Keywords>"#,
        &[
            ("moRefPlane_c", "Plane1", 5),
            ("moDraft_c", "Draft1", 9),
            ("moRefPlane_c", "Plane2", 12),
        ],
    );
    let native = crate::test_support::native::load_under(
        ir.native.namespace_any("sldprt").unwrap(),
        cadmpeg_core::decode::ResourceLimits::default(),
        ir.tolerances.linear,
    )
    .unwrap();
    let record = native.feature_histories[0]
        .features
        .iter()
        .find(|record| record.name == "Draft1")
        .unwrap();
    for (source, named) in [(5, true), (6, false), (12, false)] {
        let mut objects = objects(&native.feature_histories, &native.feature_input_lanes);
        objects.drafts.insert(
            record.id.clone(),
            DraftOperands {
                anchor: Some(DraftAnchor::NeutralDatum(source)),
                faces: Vec::new(),
                pull_direction: UnitVector3::normalized(Vector3::new(0.0, 0.0, 1.0)).unwrap(),
                roles_assumed: true,
            },
        );
        let (timeline, _, _) = typed_timeline_with(&ir, &native, None, objects);
        let Operation::Draft(draft) = &timeline_feature(&timeline, "Draft1").definition.operation
        else {
            panic!("draft")
        };
        assert_eq!(draft.neutral.is_some(), named, "{source}");
        assert!(draft.parting.is_none(), "{source}");
    }
}
