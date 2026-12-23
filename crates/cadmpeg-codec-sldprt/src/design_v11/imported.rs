// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::feature::{Feature, FeatureOperation, StoredOrigin};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};
use cadmpeg_ir::ids::{BodyId, Identity};
use cadmpeg_ir::report::loss::LossNote;

use crate::brep::attrib::NativeIdentity;
use crate::loss::SldprtLossCode;
use crate::records::{Feature as Record, FeatureHistory};

/// The type token of a reference surface that the source types as imported.
const IMPORTED_SURFACE_TOKEN: &str = "Surface-Imported";

/// The property that holds the first body identifier of an import's body head, without its index.
const HEAD_BODY: &str = "BaseBodyHead_M_";

/// What the stored solid states of its bodies.
pub(super) struct SolidBodies<'a> {
    /// The bodies of the current state.
    pub(super) current: &'a [BodyId],
    /// The `ATOM_ID_2001` identifiers of the bodies.
    pub(super) identities: &'a [NativeIdentity<BodyId>],
    /// The source identifier of the last feature that modified each body.
    pub(super) modifiers: &'a [(String, u32)],
    /// The evaluated states, whose bodies are not the current ones.
    pub(super) evaluations: Vec<&'a Evaluated>,
}

impl SolidBodies<'_> {
    /// The current bodies that `record` imported and that no later feature modified: the body
    /// names `record` as its last modifying feature, and the body head of `record` holds the
    /// body's identifier. A body with a second identifier or a second modifier has no owner.
    fn owned_by(&self, record: &Record) -> Vec<BodyId> {
        let Some(source) = record.source_value() else {
            return Vec::new();
        };
        let head = record
            .properties
            .iter()
            .filter(|(key, _)| key.as_str().starts_with(HEAD_BODY))
            .filter_map(|(_, value)| value.parse::<u32>().ok())
            .collect::<Vec<_>>();
        self.current
            .iter()
            .filter(|body| {
                let mut identities = self
                    .identities
                    .iter()
                    .filter(|identity| identity.target == **body);
                let mut modifiers = self
                    .modifiers
                    .iter()
                    .filter(|(modified, _)| modified == body.as_str());
                let (Some(identity), None) = (identities.next(), identities.next()) else {
                    return false;
                };
                let (Some((_, modifier)), None) = (modifiers.next(), modifiers.next()) else {
                    return false;
                };
                *modifier == source
                    && matches!(identity.values.as_slice(), [value] if head.contains(value))
            })
            .cloned()
            .collect()
    }

    /// Whether another configuration's state is the state after `feature`.
    fn evaluated_after(&self, feature: &FeatureId) -> bool {
        self.evaluations.iter().any(|evaluated| {
            matches!(evaluated, Evaluated::State(Position::After(Member::Feature(after))) if after == feature)
        })
    }
}

pub(super) fn project(
    features: &mut [Feature],
    histories: &[FeatureHistory],
    solid: &SolidBodies<'_>,
    losses: &mut Vec<LossNote>,
) {
    for record in histories
        .iter()
        .flat_map(|history| &history.features)
        .filter(|record| is_import_feature(record.input_class.as_deref()))
    {
        if stated_import(features, record, solid, losses)
            && surface_import_assumed(record.input_class.as_deref(), &record.kind)
        {
            losses.push(SldprtLossCode::FeatureImportedSurfaceAssumed.note(format!(
                "feature {}: reference surface of type {} is read as an imported surface.",
                record.id, record.kind
            )));
        }
    }
}

/// Whether a record of `class` is an import feature: an imported body, a multi-CAD import, or a
/// reference surface.
pub(super) fn is_import_feature(class: Option<&str>) -> bool {
    matches!(
        class,
        Some(super::operation::BASE_BODY_CLASS | "moMBimport_c" | "moRefSurface_c")
    )
}

/// Whether the import reading of a record of `class` and type token `kind` is an assumption: a
/// reference surface whose type token is not the token of an imported surface.
fn surface_import_assumed(class: Option<&str>, kind: &str) -> bool {
    class == Some("moRefSurface_c") && !kind.eq_ignore_ascii_case(IMPORTED_SURFACE_TOKEN)
}

fn stated_import(
    features: &mut [Feature],
    record: &Record,
    solid: &SolidBodies<'_>,
    losses: &mut Vec<LossNote>,
) -> bool {
    let mut matching = features.iter_mut().filter(|feature| {
        feature.native_ref.as_ref().map(Identity::as_str) == Some(record.id.as_str())
    });
    let Some(feature) = matching.next() else {
        return false;
    };
    if matching.next().is_some() || !state(&mut feature.definition.operation) {
        return false;
    }
    let owned = if solid.evaluated_after(&feature.id) {
        Vec::new()
    } else {
        solid.owned_by(record)
    };
    let binding = if owned.is_empty() {
        "current bodies and native values are retained without a feature body binding"
    } else {
        "the stored bodies that name the feature are bound to it"
    };
    losses.push(SldprtLossCode::FeatureImportedOptionsUnread.note(format!(
        "feature {}: import options remain unread; {binding}.",
        feature.id
    )));
    if let FeatureOperation::Stored { bodies, .. } = &mut feature.definition.operation {
        *bodies = (!owned.is_empty()).then_some(owned);
    }
    true
}

fn state(operation: &mut FeatureOperation) -> bool {
    let FeatureOperation::Native {
        native_options,
        source_settings,
        ..
    } = operation
    else {
        return false;
    };
    *operation = FeatureOperation::Stored {
        bodies: None,
        tessellations: Vec::new(),
        origin: StoredOrigin::Imported {},
        native_options: std::mem::take(native_options),
        source_settings: std::mem::take(source_settings),
    };
    true
}

#[cfg(test)]
mod tests {
    use super::*;

    fn body(key: &str) -> BodyId {
        BodyId::mint(format!("sldprt:brep:body#{key}")).expect("id")
    }

    /// An imported body of source identifier 30 whose head holds the body identifier 104.
    fn import() -> Record {
        Record {
            id: "sldprt:history:feature#0".into(),
            parent: "sldprt:history:feature-history#0".into(),
            xml_tag: "Feature".into(),
            tree_parent: None,
            source_id: crate::records::FeatureSource::from_value(30),
            ordinal: 0,
            name: "Imported1".into(),
            kind: "Imported".into(),
            input_class: Some("moBaseBody_c".into()),
            suppressed: false,
            parameters: std::collections::BTreeMap::new(),
            dimension_properties: std::collections::BTreeMap::new(),
            properties: [(
                cadmpeg_core::nonblank_literal!("BaseBodyHead_M_0"),
                "104".to_owned(),
            )]
            .into(),
            text: None,
            content: Vec::new(),
        }
    }

    /// The bodies of [`import`] in a solid of `(body, identifier, last modifying feature)`.
    fn owned(bodies: &[(&str, u32, u32)]) -> Vec<BodyId> {
        let mut current = bodies
            .iter()
            .map(|(key, _, _)| body(key))
            .collect::<Vec<_>>();
        current.dedup();
        let identities = bodies
            .iter()
            .map(|(key, identifier, _)| NativeIdentity {
                target: body(key),
                values: vec![*identifier],
            })
            .collect::<Vec<_>>();
        let modifiers = bodies
            .iter()
            .map(|(key, _, modifier)| (body(key).as_str().to_owned(), *modifier))
            .collect::<Vec<_>>();
        SolidBodies {
            current: &current,
            identities: &identities,
            modifiers: &modifiers,
            evaluations: Vec::new(),
        }
        .owned_by(&import())
    }

    #[test]
    fn an_import_owns_the_body_that_names_it_and_that_its_head_names() {
        assert_eq!(owned(&[("3", 104, 30)]), [body("3")]);
        assert_eq!(owned(&[("3", 104, 30), ("7", 105, 31)]), [body("3")]);
    }

    #[test]
    fn a_body_that_a_later_feature_modified_has_no_import_owner() {
        assert!(owned(&[("3", 104, 87)]).is_empty());
    }

    #[test]
    fn a_body_whose_identifiers_disagree_or_repeat_has_no_import_owner() {
        assert!(owned(&[("3", 105, 30)]).is_empty());
        assert!(owned(&[("3", 104, 30), ("3", 105, 30)]).is_empty());
        assert!(owned(&[]).is_empty());
    }

    #[test]
    fn an_import_whose_later_state_is_evaluated_apart_is_found() {
        let feature = FeatureId::mint("sldprt:model:feature#0").expect("id");
        let other = FeatureId::mint("sldprt:model:feature#1").expect("id");
        let state = Evaluated::State(Position::After(Member::Feature(feature.clone())));
        let solid = SolidBodies {
            current: &[],
            identities: &[],
            modifiers: &[],
            evaluations: vec![&state],
        };
        assert!(solid.evaluated_after(&feature));
        assert!(!solid.evaluated_after(&other));
    }

    #[test]
    fn import_classes_are_imports_whatever_their_type_token() {
        for class in ["moBaseBody_c", "moMBimport_c", "moRefSurface_c"] {
            assert!(is_import_feature(Some(class)), "{class}");
        }
        assert!(!is_import_feature(Some("moExtrusion_c")));
        assert!(!is_import_feature(None));
    }

    #[test]
    fn a_reference_surface_of_another_type_token_is_an_assumed_import() {
        assert!(!surface_import_assumed(
            Some("moRefSurface_c"),
            "Surface-Imported"
        ));
        assert!(surface_import_assumed(Some("moRefSurface_c"), "Localized"));
        assert!(!surface_import_assumed(Some("moBaseBody_c"), "Localized"));
        assert!(!surface_import_assumed(Some("moMBimport_c"), "Localized"));
    }

    #[test]
    fn stored_import_has_no_body_binding_and_preserves_options() {
        let options = [(
            cadmpeg_ir::codec_name!("sldprt:synthetic-option"),
            cadmpeg_ir::design::options::NativeOption::Bool(
                cadmpeg_ir::design::dimension::Dimension::Literal(true),
            ),
        )]
        .into_iter()
        .collect::<cadmpeg_ir::design::options::NativeOptions>();
        let mut operation = FeatureOperation::Native {
            kind: cadmpeg_ir::codec_name!("sldprt:Imported"),
            marker: None,
            native_options: options.clone(),
            source_settings: options.clone(),
        };
        assert!(state(&mut operation));
        assert!(matches!(operation, FeatureOperation::Stored {
            bodies: None, origin: StoredOrigin::Imported {},
            ref native_options, ref source_settings, ..
        } if native_options == &options && source_settings == &options));
        assert!(!state(&mut operation));
    }
}
