// SPDX-License-Identifier: Apache-2.0
//! Component ownership through document and archive decode boundaries.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::report::check::RuleName;
use cadmpeg_ir::CadIr;

use crate::loss::F3dLossCode;
use crate::test_support::assembly_fixture::{f3d_with_identity_xrefs, f3z_archive, XREF_ROLE};
use crate::test_support::member_components::{document, INNER_CONTEXT, STEPS};
use crate::test_support::native_fixture::decode_full;

fn check_owners(ir: &CadIr, path: Option<&str>) -> Vec<ProductDefinitionId> {
    let prefix = path.map_or_else(String::new, |path| format!("{path}@"));
    let scope = match path {
        None => ir.design.scopes[0].definition.clone(),
        Some(path) => ir
            .model
            .product_definitions
            .iter()
            .find(|definition| {
                cadmpeg_f3d_native::ids::member_definition_key(definition.id.as_str()) == Some(path)
            })
            .expect("the linked document has a file definition")
            .id
            .clone(),
    };
    let local =
        crate::record_ids::neutral_component_id(&INNER_CONTEXT.to_owned().try_into().unwrap());
    let inner =
        ProductDefinitionId::mint(local.as_str().replacen("f3d:", &format!("f3d:{prefix}"), 1))
            .unwrap();
    let expected = [scope.clone(), scope.clone(), inner.clone(), inner.clone()];
    let mut owners = Vec::new();
    for (step, owner) in STEPS.into_iter().zip(expected) {
        let native = format!(
            "f3d:{prefix}FusionAssetName[Active]/Design1/BulkStream.dat:design-parameter-scope#{step}"
        );
        let feature = ir
            .design
            .features
            .iter()
            .find(|feature| {
                feature
                    .native_ref
                    .as_ref()
                    .is_some_and(|id| id.as_str() == native)
            })
            .expect("each stored step is a feature");
        assert_eq!(feature.component.as_ref(), Some(&owner));
        assert!(ir
            .model
            .product_definitions
            .iter()
            .any(|held| held.id == owner));
        owners.push(owner);
    }
    let span = ir.spanned_definitions(&scope);
    assert_eq!(span, BTreeSet::from([scope.as_str(), inner.as_str()]));
    for owner in [&scope, &inner] {
        let definition = ir
            .model
            .product_definitions
            .iter()
            .find(|held| held.id == *owner)
            .unwrap();
        assert_eq!(definition.bodies.len(), 1);
    }
    let scope = ir
        .design
        .scopes
        .iter()
        .find(|held| held.definition == scope)
        .unwrap();
    let held = scope
        .current
        .iter()
        .flat_map(|state| state.bodies.iter())
        .chain(&scope.unproduced)
        .cloned()
        .collect::<BTreeSet<_>>();
    let expected_bodies = ir
        .model
        .product_definitions
        .iter()
        .filter(|definition| span.contains(definition.id.as_str()))
        .flat_map(|definition| definition.bodies.iter())
        .cloned()
        .collect::<BTreeSet<_>>();
    assert_eq!(held, expected_bodies);
    assert_eq!(scope.unproduced, ir.unproduced_bodies(scope));
    owners
}

fn findings(ir: &CadIr) -> Vec<(RuleName, Option<String>)> {
    let mut findings = cadmpeg_ir::validate_neutral(ir)
        .expect("check the neutral model")
        .findings;
    findings.extend(crate::test_support::with_decode_context(|ctx| {
        crate::validate::validate_native(ctx, ir).expect("check the native records")
    }));
    findings
        .into_iter()
        .map(|finding| (finding.rule, finding.entity))
        .collect()
}

fn check_findings(ir: &CadIr) {
    let mut unstated = ir.clone();
    for feature in &mut unstated.design.features {
        feature.component = None;
    }
    assert_eq!(findings(ir), findings(&unstated));
}

#[test]
fn a_linked_document_states_the_same_root_and_inner_owners_as_its_standalone_decode() {
    let member = document();
    let alone = decode_full(&member);
    let owners = check_owners(alone.ir(), None);
    let root = f3d_with_identity_xrefs("assembly-design", "root.f3d", &[("member.f3d", XREF_ROLE)]);
    let archived = decode_full(&f3z_archive(
        "root.f3d",
        &[("root.f3d", &root), ("member.f3d", &member)],
    ));
    let linked = check_owners(archived.ir(), Some("member.f3d"));
    assert_eq!(alone.ir().design.features.len(), STEPS.len());
    assert_eq!(archived.ir().design.features.len(), STEPS.len());
    let mapped = owners
        .iter()
        .map(|owner| {
            if owner == &owners[0] {
                linked[0].clone()
            } else {
                ProductDefinitionId::mint(owner.as_str().replacen("f3d:", "f3d:member.f3d@", 1))
                    .unwrap()
            }
        })
        .collect::<Vec<_>>();
    assert_eq!(linked, mapped);
    assert!(archived
        .report()
        .losses
        .iter()
        .all(|loss| loss.code != F3dLossCode::HistoryMemberComponentUnstated.kind()));
    check_findings(alone.ir());
    check_findings(archived.ir());
}

#[test]
fn repeated_links_share_owners_and_equal_local_ids_of_distinct_files_stay_separate() {
    let member = document();
    let root = f3d_with_identity_xrefs(
        "assembly-design",
        "root.f3d",
        &[
            ("first.f3d", XREF_ROLE),
            ("first.f3d", "11111111-2222-4333-8444-555555555555"),
            ("second.f3d", "22222222-3333-4444-8555-666666666666"),
        ],
    );
    let archived = decode_full(&f3z_archive(
        "root.f3d",
        &[
            ("root.f3d", &root),
            ("first.f3d", &member),
            ("second.f3d", &member),
        ],
    ));
    let first = check_owners(archived.ir(), Some("first.f3d"));
    let second = check_owners(archived.ir(), Some("second.f3d"));
    assert!(first.iter().all(|owner| !second.contains(owner)));
    assert_eq!(archived.ir().design.features.len(), 2 * STEPS.len());
    assert_eq!(
        archived
            .ir()
            .model
            .occurrences
            .iter()
            .filter(|occurrence| occurrence.prototype == first[0])
            .count(),
        2
    );
    check_findings(archived.ir());
}

#[test]
fn a_linked_document_with_further_links_keeps_each_history_in_its_own_file() {
    use std::io::{Cursor, Write};

    let member = document();
    let mut zip = zip::ZipWriter::new_append(Cursor::new(member.clone())).unwrap();
    zip.start_file(
        "RedirectionsStream.dat",
        cadmpeg_container::member_options(zip::CompressionMethod::Stored),
    )
    .unwrap();
    zip.write_all(
        crate::test_support::assembly_fixture::redirections_json(
            "outer.f3d",
            &[("inner.f3d", XREF_ROLE)],
        )
        .as_bytes(),
    )
    .unwrap();
    let outer = zip.finish().unwrap().into_inner();
    let root = f3d_with_identity_xrefs("assembly-design", "root.f3d", &[("outer.f3d", XREF_ROLE)]);
    let archived = decode_full(&f3z_archive(
        "root.f3d",
        &[
            ("root.f3d", &root),
            ("outer.f3d", &outer),
            ("inner.f3d", &member),
        ],
    ));
    let outer = check_owners(archived.ir(), Some("outer.f3d"));
    let inner = check_owners(archived.ir(), Some("inner.f3d"));
    assert!(outer.iter().all(|owner| !inner.contains(owner)));
    assert_eq!(archived.ir().design.features.len(), 2 * STEPS.len());
    check_findings(archived.ir());
}

/// Each pick context of `value`, in document order.
fn contexts(value: &serde_json::Value, found: &mut Vec<serde_json::Value>) {
    match value {
        serde_json::Value::Object(fields) => {
            for (key, value) in fields {
                if key == "context" && !value.is_null() {
                    found.push(value.clone());
                } else {
                    contexts(value, found);
                }
            }
        }
        serde_json::Value::Array(values) => {
            for value in values {
                contexts(value, found);
            }
        }
        _ => {}
    }
}

/// The component and the pick contexts of each feature, by its native record.
fn stated_places(ir: &CadIr) -> BTreeMap<String, (Option<String>, Vec<serde_json::Value>)> {
    ir.design
        .features
        .iter()
        .map(|feature| {
            let native = feature.native_ref.as_ref().expect("a stored step");
            let mut found = Vec::new();
            contexts(
                &cadmpeg_core::serde_erase::json::to_value(feature).unwrap(),
                &mut found,
            );
            let component = feature.component.as_ref().map(|id| id.as_str().to_owned());
            (native.as_str().to_owned(), (component, found))
        })
        .collect()
}

#[test]
fn a_plane_of_the_root_component_keeps_its_context_in_a_linked_document() {
    for member in [
        &include_bytes!("../../../../corpus/f3d/mirror_bodies_root_origin_plane.f3d")[..],
        &include_bytes!("../../../../corpus/f3d/mirror_body_root_plane.f3d")[..],
    ] {
        let alone = decode_full(member);
        let root_component = alone.ir().design.scopes[0].definition.as_str().to_owned();
        let root =
            f3d_with_identity_xrefs("assembly-design", "root.f3d", &[("member.f3d", XREF_ROLE)]);
        let archived = decode_full(&f3z_archive(
            "root.f3d",
            &[("root.f3d", &root), ("member.f3d", member)],
        ));

        // The file definition stands for the root component; every other id takes the key.
        let stated = stated_places(alone.ir());
        assert!(stated.values().any(|(_, contexts)| !contexts.is_empty()));
        let expected = serde_json::to_string(&stated)
            .unwrap()
            .replace(&root_component, "ROOT")
            .replace("\"f3d:", "\"f3d:member.f3d@")
            .replace("ROOT", "f3d:xref:product-definition#member.f3d");
        let linked = serde_json::to_string(&stated_places(archived.ir())).unwrap();
        assert_eq!(linked, expected);
    }
}
