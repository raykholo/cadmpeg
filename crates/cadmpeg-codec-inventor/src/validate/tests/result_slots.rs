// SPDX-License-Identifier: Apache-2.0
use super::{annotation, empty_data, TestResult};
use crate::feature::tests::{
    reference, reference_list, test_feature_at, test_label, test_property,
};
use crate::feature::{FeatureFamily, PmDcFeaturePropertyKind, PmDcFeatureReferenceFamily};
use cadmpeg_core::serde_erase::json;
use cadmpeg_ir::features::evaluation::{
    FeatureEvaluation, FeatureResultMembers, FeatureResultTopology,
};
use cadmpeg_ir::features::FeatureDefinition;

const MISMATCH: &str = "Inventor neutral feature result does not match its PmDc output slot";

/// The record ordinal of the surface-body record in extrusion slot 14.
const BODY: u32 = 30;
/// The record ordinal of the object collection in extrusion slot 26.
const COLLECTION: u32 = 31;

/// The output-slot findings of a solid extrusion of segment major version
/// `major` whose result names the native record `result_ref`.
fn extrusion_findings(major: u8, result_ref: u32) -> TestResult<usize> {
    let arena = cadmpeg_core::decode::DecodeArena::new();
    let (ctx, _) = cadmpeg_core::decode::DecodeContext::from_root_bytes(
        &[],
        &arena,
        &cadmpeg_core::decode::DecodePolicy::service(),
    )?;
    // Segment major versions 10 and 13 end the property vector before the
    // slot-26 result collection.
    let raw = if crate::pmdc::class_offsets::stores_class_offsets(major) {
        test_feature_at(major, 100, 26, &[(14, BODY)])
    } else {
        test_feature_at(major, 100, 27, &[(14, BODY), (26, COLLECTION)])
    };
    let body = test_property(
        BODY,
        PmDcFeaturePropertyKind::SurfaceBody {
            body: reference(40),
        },
    );
    let collection = test_property(
        COLLECTION,
        PmDcFeaturePropertyKind::References {
            family: PmDcFeatureReferenceFamily::ObjectCollection,
            items: reference_list(&[BODY + 1]),
        },
    );
    let native = if result_ref == BODY {
        body.id()
    } else {
        collection.id()
    };
    let class = *FeatureFamily::Extrusion
        .class_ids()
        .first()
        .ok_or("extrusion class")?;
    let mut data = empty_data();
    data.pm_dc_feature_labels = vec![test_label(100, 1, class, &[])];
    data.pm_dc_feature_properties = vec![body, collection];
    let mut feature = annotation(raw.id());
    data.pm_dc_features = vec![raw];
    let definition: FeatureDefinition = json::from_value(cadmpeg_core::json!({
        "kind": "operation", "value": {"kind": "extrude", "value": {
            "profile": {"kind": "planar", "value": {"kind": "native", "value": "test:profile"}},
            "direction": {"kind": "explicit", "vector": {"x": 0.0, "y": 0.0, "z": 1.0}},
            "start": {"kind": "profile_plane"},
            "extent": {
                "kind": "one_sided",
                "side": {"termination": {"kind": "blind", "length": 4.0}}
            },
            "op": "new_body",
            "solid": true
        }}
    }))?;
    feature.evaluation = FeatureEvaluation::from_definition(definition);
    let result = FeatureResultTopology::new(
        cadmpeg_ir::ids::FeatureResultTopologyId::compose(
            &cadmpeg_ir::identity_namespace!("inventor", "design", "feature-result"),
            cadmpeg_ir::identity_key!("generated"),
        ),
        feature.id.clone(),
        FeatureResultMembers::new(
            vec![cadmpeg_core::text::NonBlankString::new("body").ok_or("body")?],
            Vec::new(),
            Vec::new(),
            Vec::new(),
        )?,
        Some(native),
    );
    let mut ir = cadmpeg_ir::CadIr::empty();
    ir.model.features.push(feature);
    ir.model.feature_result_topologies.push(result);
    let mut found = Vec::new();
    super::super::validate_features(&ctx, &ir, &data, &mut found)?;
    Ok(found
        .iter()
        .filter(|finding| finding.message == MISMATCH)
        .count())
}

#[test]
fn an_older_extrusion_result_is_the_slot_14_body() -> TestResult {
    for major in [10, 13] {
        assert_eq!(extrusion_findings(major, BODY)?, 0, "{major}");
        assert_eq!(extrusion_findings(major, COLLECTION)?, 1, "{major}");
    }
    assert_eq!(extrusion_findings(16, COLLECTION)?, 0);
    assert_eq!(extrusion_findings(16, BODY)?, 1);
    Ok(())
}
