// SPDX-License-Identifier: Apache-2.0
//! The user parameters of NIST CTC-01.

use cadmpeg_ir::attributes::{AttributeTarget, AttributeValue, SourceAttribute};
use cadmpeg_test_support::EditableDecodeResult;

use crate::loss::CreoLossCode;

fn text(attribute: &SourceAttribute) -> Option<&str> {
    match &attribute.values[..] {
        [Some(AttributeValue::String(text))] => Some(text),
        _ => None,
    }
}

fn message(result: &EditableDecodeResult, code: CreoLossCode) -> String {
    let kind = code.kind();
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == kind)
        .map(|loss| loss.message.as_str())
        .collect::<Vec<_>>()
        .join("\n")
}

pub(super) fn nist_ctc_01_states_the_parameters_of_its_part_and_material(
    result: &EditableDecodeResult,
) {
    let model = &result.ir().model;
    let of_part = model
        .attributes
        .iter()
        .filter(|attribute| attribute.id.as_str().starts_with("creo:model:user_parameter#"))
        .filter(|attribute| attribute.target.entity == AttributeTarget::Document)
        .map(|attribute| (attribute.name.as_str(), text(attribute)))
        .collect::<Vec<_>>();
    assert_eq!(
        of_part,
        [
            ("PART_NUMBER", Some("NIST PMI CTC 01 ASME1")),
            ("REVISION", Some("D")),
            (
                "DESCRIPTION",
                Some("NIST PMI test model downloaded from http://go.usa.gov/mGVm")
            ),
        ]
    );

    let [material] = &model.physical_materials[..] else {
        panic!("one material: {:?}", model.physical_materials);
    };
    assert_eq!(material.name.as_deref(), Some("PTC_SYSTEM_MTRL_PROPS"));
    let of_material = model
        .attributes
        .iter()
        .filter(|attribute| {
            matches!(&attribute.target.entity, AttributeTarget::Record { id, .. }
                if id.as_str() == material.id.as_str())
        })
        .collect::<Vec<_>>();
    assert_eq!(of_material.len(), 9);
    let value = |name: &str| {
        of_material
            .iter()
            .find(|attribute| attribute.name == name)
            .and_then(|attribute| attribute.values[0].as_ref())
    };
    assert_eq!(
        value("PTC_MATERIAL_TYPE"),
        Some(&AttributeValue::Integer(9))
    );
    assert_eq!(
        value("PTC_MATERIAL_SUB_TYPE"),
        Some(&AttributeValue::String("LINEAR".to_owned()))
    );

    let system = message(result, CreoLossCode::ProductSystemParameterOmitted);
    for name in ["PRO_MP_SOURCE", "PTC_COMMON_NAME", "PTC_MASTER_MATERIAL"] {
        assert!(system.contains(name), "{system}");
    }
    assert!(message(result, CreoLossCode::ProductSystemParameterInferred).is_empty());
    assert!(
        message(result, CreoLossCode::ProductParameterUnresolved).starts_with("4 parameter row(s)")
    );
    assert!(
        message(result, CreoLossCode::ProductParameterUnitUnresolved)
            .ends_with(": TEMPERATURE (unit 33)")
    );
}
