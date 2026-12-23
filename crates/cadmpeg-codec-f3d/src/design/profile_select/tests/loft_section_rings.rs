// SPDX-License-Identifier: Apache-2.0
//! Loft sections whose stored rings close by their own curves in a Sketch
//! whose unlisted curves divide the area of the rings.

use super::super::{
    bind_loft_and_revolve_sketch_selections, ProfileGeometryWork, SketchProfileResolution,
};
use crate::design::profiles::{PlanarProfileRef, ProfileRef, SketchProfileRegion};
use crate::design::sketches::{Sketch, SketchEntity, SketchGeometry};
use crate::ids::neutral_sketch_curve_id;
use crate::loss::F3dLossCode;
use crate::record_ids::neutral_sketch_id;
use crate::records::feature::scope::{DesignParameterScope, DesignScopePayload};
use crate::records::sketch_placement::DesignSketchPlacement;
use crate::records::topology::construction::DesignConstructionOperandRole;
use crate::records::topology::entity_selection::DesignProfileCurveSelection;
use crate::records::topology::extrude_selection::DesignOperandRole;
use crate::test_support::multiple_profiles::{
    fixture_with_nested_records, region_selection_of_rings, StoredRing,
};
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::Length;

const STREAM: &str = "f3d:FusionAssetName[Active]/Design1/BulkStream.dat";
/// The entity suffix that the fixture gives the Sketch of its operand.
const OWNER: u32 = 172;

/// Where the selection stores the identity pairs of its curves: a selection
/// with secondary identities decodes as profile curve selections, and one
/// without them as the region selection of the sketch-profile operand.
#[derive(Clone, Copy, Debug)]
enum Form {
    CurveSelections,
    RegionSelection,
}

const FORMS: [Form; 2] = [Form::CurveSelections, Form::RegionSelection];

impl Form {
    fn secondary(self, primary: u64) -> u64 {
        match self {
            Self::CurveSelections => primary + 100,
            Self::RegionSelection => 0,
        }
    }

    fn ring(self, members: &[(u64, [u32; 3])], outer: bool) -> StoredRing {
        let members = members
            .iter()
            .map(|(primary, words)| (*primary, self.secondary(*primary), *words))
            .collect();
        (members, outer)
    }
}

/// The ring of a 20 by 10 rectangle. Curve 1 runs past the corner that it
/// shares with curve 2, so the ring names the first of its two pieces.
const RECTANGLE: [(u64, [u32; 3]); 4] = [
    (1, [0, 1, 2]),
    (2, [0, 1, 1]),
    (3, [0, 1, 1]),
    (4, [0, 1, 1]),
];

/// The curves 1 to 4 of the rectangle, then curves that divide it: the line 5
/// across it and the circle 6 inside its right part. The circle 7 lies inside
/// its left part.
fn geometry() -> Vec<SketchGeometry> {
    let line = |from: (f64, f64), to: (f64, f64)| {
        SketchGeometry::line(Point2::new(from.0, from.1), Point2::new(to.0, to.1)).unwrap()
    };
    let circle = |centre: (f64, f64), radius| {
        SketchGeometry::circle(
            Point2::new(centre.0, centre.1),
            Length::new(radius).unwrap(),
        )
        .unwrap()
    };
    vec![
        line((0.0, 0.0), (26.0, 0.0)),
        line((20.0, 0.0), (20.0, 10.0)),
        line((20.0, 10.0), (0.0, 10.0)),
        line((0.0, 10.0), (0.0, 0.0)),
        line((8.0, 0.0), (8.0, 10.0)),
        circle((14.0, 5.0), 2.0),
        circle((4.0, 5.0), 1.0),
    ]
}

struct Bound {
    section: Option<ProfileRef>,
    losses: Vec<cadmpeg_ir::report::loss::LossNote>,
    sketch: SketchId,
}

impl Bound {
    fn codes(&self) -> Vec<&str> {
        self.losses
            .iter()
            .map(|loss| loss.code.local_code())
            .collect()
    }

    fn assert_native(&self) {
        assert_eq!(self.codes(), ["feature.profile-region-unresolved"]);
        assert!(
            matches!(
                &self.section,
                Some(ProfileRef::Planar(PlanarProfileRef::SketchSelection { sketch, .. }))
                    if *sketch == self.sketch
            ),
            "{:?}",
            self.section
        );
    }
}

fn placement() -> DesignSketchPlacement {
    DesignSketchPlacement {
        display_name: None,
        frame: crate::records::sketch_placement::DesignSketchFrame::new(
            0,
            crate::records::sketch_placement::DesignSketchFrameForm::ScopeCompact,
        )
        .unwrap(),
        id: format!("{STREAM}:placement#20"),
        scope_record_index: Some(7),
        entity_id: crate::records::identity::DesignEntityId::try_from(format!("0_{OWNER}"))
            .unwrap(),
        visibility: None,
        class_tag: crate::records::references::DesignClassTag::try_from("277".to_owned()).unwrap(),
        record_index: 20,
        paired_class_tag: crate::records::references::DesignClassTag::try_from("277".to_owned())
            .unwrap(),
    }
}

/// Bind the one section of Loft scope 7, whose operand 100 stores `rings`, in
/// a Sketch of [`geometry`]. `edit` changes the decoded curve selections.
fn bind_edited(
    form: Form,
    rings: &[StoredRing],
    edit: impl FnOnce(&mut Vec<DesignProfileCurveSelection>),
) -> Bound {
    let (archive, _, headers, entity_headers) =
        fixture_with_nested_records(1, Some(([0, 0], 93)), &|bytes, record| {
            region_selection_of_rings(bytes, record, rings);
        });
    let placements = [placement()];
    let sketch = neutral_sketch_id(&placements[0]);
    let mut curves = Vec::new();
    let mut entities = Vec::new();
    for (primary, geometry) in (1u64..).zip(geometry()) {
        let secondary = form.secondary(primary);
        let mut curve = super::curve(u32::try_from(primary).unwrap() + 30, primary, secondary);
        curve.id = format!("{STREAM}:curve-{primary}");
        curve.owner_reference = Some(OWNER);
        curves.push(curve);
        entities.push(SketchEntity::new(
            neutral_sketch_curve_id(&sketch, primary, secondary),
            sketch.clone(),
            geometry,
        ));
    }
    let sketches = [Sketch {
        id: sketch.clone(),
        name: None,
        visible: None,
        frame: crate::design::test_support::sketch_frame(),
        origin: None,
        profiles: Vec::new(),
        native_ref: None,
    }];
    let mut group = super::group();
    group.id = format!("{STREAM}:construction-group#9");
    group.operand_role = DesignConstructionOperandRole::Other(DesignOperandRole::PROFILE);
    group
        .try_set_members(vec![crate::records::identity::Located {
            value: 100,
            offset: 0,
        }])
        .unwrap();
    let scopes = [DesignParameterScope::empty(
        &format!("{STREAM}:scope#7"),
        DesignScopePayload::Loft(None),
        7,
    )];
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let bound = crate::test_support::zip_fixture::with_scan(&archive, |scan| {
        let mut selections =
            crate::design::decode::operands::sketch_profiles::decode_profile_curve_selections(
                &ctx,
                scan,
                std::slice::from_ref(&group),
                &headers,
            )
            .unwrap();
        assert_eq!(
            selections.len(),
            match form {
                Form::CurveSelections => 1,
                Form::RegionSelection => 0,
            }
        );
        edit(&mut selections);
        let resolution = SketchProfileResolution {
            profile_curves: &selections,
            entities: &entity_headers,
            entity_selection_operands: &[],
            placements: &placements,
            curve_identities: &curves,
            sketches: &sketches,
            sketch_entities: &entities,
            spatial_sketches: &[],
            spatial_sketch_entities: &[],
            linear_tolerance: 1.0e-7,
            angular_tolerance: 1.0e-9,
        };
        bind_loft_and_revolve_sketch_selections(
            &ctx,
            &ProfileGeometryWork::new(),
            scan,
            std::slice::from_mut(&mut group),
            &headers,
            &resolution,
            (&scopes, &mut []),
        )
        .unwrap()
    });
    let section = bound
        .loft_sections
        .get(&(STREAM.to_owned(), 7, group.record_index))
        .cloned();
    Bound {
        section,
        losses: bound.losses,
        sketch,
    }
}

fn bind(form: Form, rings: &[StoredRing]) -> Bound {
    bind_edited(form, rings, |_| {})
}

#[test]
fn a_section_takes_the_area_of_its_ring_in_a_sketch_that_divides_it() {
    for form in FORMS {
        let bound = bind(form, &[form.ring(&RECTANGLE, true)]);
        assert_eq!(
            bound.codes(),
            ["feature.loft-section-rings-assumed"],
            "{form:?}"
        );
        assert_eq!(
            bound.losses[0].code,
            F3dLossCode::FeatureLoftSectionRingsAssumed.kind()
        );
        let Some(ProfileRef::Planar(PlanarProfileRef::SketchRegions { sketch, regions })) =
            &bound.section
        else {
            panic!("{form:?}: {:?}", bound.section)
        };
        assert_eq!(*sketch, bound.sketch);
        let [SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        }] = regions.as_slice()
        else {
            panic!("{form:?}: {regions:?}")
        };
        assert!(hole_boundaries.is_empty());
        let mut named = outer_boundary
            .iter()
            .map(|use_| use_.entity.clone())
            .collect::<Vec<_>>();
        named.sort_unstable();
        named.dedup();
        let mut sides = RECTANGLE
            .map(|(primary, _)| {
                neutral_sketch_curve_id(&bound.sketch, primary, form.secondary(primary))
            })
            .to_vec();
        sides.sort_unstable();
        assert_eq!(named, sides, "{form:?}");
    }
}

#[test]
fn a_ring_with_another_piece_leaves_the_section_native() {
    for form in FORMS {
        for words in [[0, 1, 3], [0, 2, 2], [1, 1, 2]] {
            let mut changed = RECTANGLE;
            changed[0].1 = words;
            bind(form, &[form.ring(&changed, true)]).assert_native();
        }
    }
}

#[test]
fn a_ring_with_a_gap_leaves_the_section_native() {
    for form in FORMS {
        // The circle inside the rectangle takes the place of the left side.
        let mut gap = RECTANGLE;
        gap[3].0 = 6;
        bind(form, &[form.ring(&gap, true)]).assert_native();
    }
}

#[test]
fn a_hole_ring_leaves_the_section_native() {
    for form in FORMS {
        bind(
            form,
            &[
                form.ring(&RECTANGLE, true),
                form.ring(&[(7, [1, 1, 1])], false),
            ],
        )
        .assert_native();
    }
}

#[test]
fn a_lost_profile_reference_leaves_the_section_native() {
    let form = Form::CurveSelections;
    bind_edited(form, &[form.ring(&RECTANGLE, true)], |selections| {
        selections[0].lost_reference_records.push(55);
    })
    .assert_native();
}

#[test]
fn the_loss_of_a_section_names_the_curve_pairs_that_its_sketch_does_not_hold() {
    let form = Form::CurveSelections;
    let mut absent = RECTANGLE;
    absent[3].0 = 77;
    let bound = bind(form, &[form.ring(&absent, true)]);
    bound.assert_native();
    assert!(
        bound.losses[0]
            .message
            .contains("curve identity pairs [(77, 177)]"),
        "{}",
        bound.losses[0].message
    );
    let mut changed = RECTANGLE;
    changed[0].1 = [0, 2, 2];
    let bound = bind(form, &[form.ring(&changed, true)]);
    assert!(
        bound.losses[0].message.contains("bound no unique region"),
        "{}",
        bound.losses[0].message
    );
}
