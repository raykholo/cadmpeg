// SPDX-License-Identifier: Apache-2.0
//! The feature id that a scope projects to, as the design reader derives it.

use super::super::read::member_feature_id;
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};

const ALONE: &str = "f3d:Design1/BulkStream.dat:design-parameter-scope#41";
const MEMBER: &str = "f3d:pin@Design1/BulkStream.dat:design-parameter-scope#41";

fn work_plane(id: &str) -> DesignParameterScope {
    DesignParameterScope::empty(id, DesignFeatureKind::WorkPlane, 41)
}

#[test]
fn a_root_scope_projects_to_its_neutral_feature_id() {
    let scope = work_plane(ALONE);
    assert_eq!(
        member_feature_id(&scope),
        crate::ids::neutral_feature_id(&scope)
    );
}

#[test]
fn a_member_scope_projects_to_the_id_the_member_states_alone_qualified_by_its_key() {
    let alone = crate::ids::neutral_feature_id(&work_plane(ALONE));
    let qualified = crate::ids::qualify(alone.as_str(), "pin").unwrap();
    assert_eq!(member_feature_id(&work_plane(MEMBER)).as_str(), qualified);
}
