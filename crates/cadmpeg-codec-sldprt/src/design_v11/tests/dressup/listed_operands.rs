// SPDX-License-Identifier: Apache-2.0
//! The operands that a wrap, a dome, and a thicken list.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{ParameterId, SketchId};
use cadmpeg_ir::design::names::{GenerationRole, NameKind, TopoName};
use cadmpeg_ir::design::ops::dressup::{Emboss, EmbossEffect};
use cadmpeg_ir::design::selection::{MemberOrder, PickTarget, Picks, Selection};
use cadmpeg_ir::geometry::analytic::PlaneSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, Surface, SurfaceGeometry};
use cadmpeg_ir::ids::{FaceId, ShellId, SurfaceId};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::topology::{Face, FaceLoops, Sense};

use super::super::hole_start::hole_name_record;
use super::super::{objects, part_with_history, timeline_feature, typed_timeline_with_ids};
use super::{named_natively, unread};
use crate::brep::attrib::NativeIdentity;
use crate::records::{FeatureInputScalar, FeatureInputScalarRole};
use crate::test_support::hops::Class::Declared;
use crate::test_support::hops::{EdgeLane, Hop};

const SIDE: &str = "moFromSktEntSurfIdRep_c";

/// The hop of the side face `local` that the feature `producer` swept.
fn side(producer: u32, local: &[u32]) -> Option<Hop<'_>> {
    Some((Declared(SIDE), [producer, 100], local))
}

/// A part whose feature `Pick1` lists operands.
#[derive(Default)]
struct Case<'a> {
    /// The records of the history, `Pick1` with the source id 9 among them.
    records: &'a str,
    classes: &'a [(&'a str, &'a str, u32)],
    /// The depth, in metres, that the lane states for the `D1` of `Pick1`.
    depth: Option<f64>,
    /// The planar faces of the solid, by their heights and lists.
    solid: &'a [(f64, &'a [u32])],
}

/// `Pick1` of a case, with the features before it and what the decoder notes.
struct Seen {
    timeline: crate::design_v11::tree::Timeline,
    typed: crate::design_v11::typed::Typed<'static>,
    depth: Option<ParameterId>,
}

impl Seen {
    fn feature(&self) -> &Feature {
        timeline_feature(&self.timeline, "Pick1")
    }

    fn unread(&self) -> String {
        unread(self.feature(), &self.typed)
    }

    fn wrap(&self) -> &Emboss {
        let FeatureOperation::Emboss(emboss) = &self.feature().definition.operation else {
            panic!("expected a wrap")
        };
        emboss
    }

    /// The target of the side face `index` that the feature `name` swept.
    fn side(&self, name: &str, index: u32) -> PickTarget {
        PickTarget::Entity(TopoName::Generated {
            kind: NameKind::Face,
            feature: timeline_feature(&self.timeline, name).id.clone(),
            role: Some(GenerationRole::Side),
            generator: None,
            index: Some(index),
        })
    }

    fn result(&self, name: &str) -> PickTarget {
        PickTarget::FeatureResult(timeline_feature(&self.timeline, name).id.clone())
    }
}

/// The targets of `selection`, none where it is unread.
fn targets<O: MemberOrder>(selection: &Selection<O>) -> Vec<PickTarget> {
    match &selection.picks {
        Picks::Named(picks) => {
            let picks = picks.as_slice().iter();
            picks.map(|pick| pick.target.clone()).collect()
        }
        Picks::Unread => Vec::new(),
        _ => panic!("expected named picks"),
    }
}

/// What the decoder reads of `case`, whose lane `write` writes after the name of `Pick1`.
fn seen(case: &Case<'_>, write: impl FnOnce(&mut EdgeLane)) -> Seen {
    use crate::design_read::nodes::Role;
    use crate::design_read::sketches::{Sketch, SketchPlacement, SketchProfiles};

    let keywords = format!("<Keywords>{}</Keywords>", case.records);
    let mut ir = part_with_history(keywords.as_bytes(), case.classes);
    let mut identities = Vec::new();
    for (key, (height, list)) in case.solid.iter().enumerate() {
        let surface = SurfaceId::mint(format!("sldprt:test:surface#{key}")).unwrap();
        let face = FaceId::mint(format!("sldprt:test:face#{key}")).unwrap();
        let plane = PlaneSurface::try_new(
            Point3::new(0.0, 0.0, *height),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        );
        ir.geometry.surfaces.push(Surface {
            id: surface.clone(),
            geometry: SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane.unwrap())),
            source_object: None,
        });
        ir.geometry.faces.push(Face {
            id: face.clone(),
            shell: ShellId::mint("sldprt:test:shell#0").unwrap(),
            surface,
            sense: Sense::Forward,
            loops: FaceLoops::unspecified(Vec::new()),
            name: None,
            color: None,
            tolerance: None,
        });
        identities.push(NativeIdentity {
            target: face,
            values: list.to_vec(),
        });
    }
    let mut native = crate::test_support::native::load_under(
        ir.native.namespace_any("sldprt").unwrap(),
        cadmpeg_core::decode::ResourceLimits::default(),
        ir.tolerances.linear,
    )
    .unwrap();
    let records = native.feature_histories[0].features.clone();
    let record = |name: &str| records.iter().find(|record| record.name == name);

    let mut lane = EdgeLane::new();
    lane.append_bytes(&[0; 8]);
    write(&mut lane);
    let mut lane = lane.lane();
    lane.configuration = Some("0".into());
    lane.names = vec![
        hole_name_record("lane", 0, 0, "Pick1", 9),
        hole_name_record("lane", 1, 4, "D1", 77),
    ];
    lane.scalars = case
        .depth
        .into_iter()
        .map(|depth| FeatureInputScalar {
            id: "depth".into(),
            parent: "lane".into(),
            feature_ref: Some(record("Pick1").unwrap().id.clone()),
            ordinal: 0,
            offset: 4,
            object_id: None,
            name: "name-1".into(),
            value: Some(FiniteReal::new(depth).unwrap()),
            role: FeatureInputScalarRole::Driving,
            operands: Vec::new(),
            archive_class: None,
            archive_object_id: None,
        })
        .collect();
    native.feature_input_lanes = vec![lane];

    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let datums = crate::resolved_features::datums::Datums::default();
    let histories = &native.feature_histories;
    let mut read = crate::design_read::DesignRead {
        nodes: crate::design_read::nodes::read(histories, &datums, &native.feature_input_lanes)
            .unwrap(),
        parameters: crate::history::parameters::project_parameters(&ctx, histories).unwrap(),
        ..Default::default()
    };
    if let Some(sketch) = record("Sketch2") {
        let mut nodes = read.nodes.iter_mut();
        let node = nodes.find(|node| node.native_ref == sketch.id);
        node.unwrap().role = Role::Sketch(Some(sketch_id()));
        read.sketches.push(Sketch {
            id: sketch_id(),
            name: Some("Sketch2".into()),
            configuration: None,
            placement: SketchPlacement::try_resolved(
                Point3::new(0.0, 0.0, 9.0),
                Vector3::new(0.0, 0.0, 1.0),
                Vector3::new(1.0, 0.0, 0.0),
            )
            .unwrap(),
            profiles: SketchProfiles::default(),
            native_ref: None,
        });
    }
    let objects = objects(&native.feature_histories, &native.feature_input_lanes);
    let persistent = crate::design_v11::Persistent {
        faces: Box::leak(identities.into_boxed_slice()),
        wrapped: &[],
        bodies: &[],
    };
    let (timeline, entries, typed) =
        typed_timeline_with_ids(&ir, &native, None, objects, &read, None, persistent);
    let depth = entries
        .owned(&timeline_feature(&timeline, "Pick1").id, "D1")
        .cloned();
    Seen {
        timeline,
        typed,
        depth,
    }
}

fn sketch_id() -> SketchId {
    SketchId::mint("synthetic:test:sketch#wrapped").unwrap()
}

const WRAPPED: &str = r#"<Extrusion Name="Boss1" id="5"/><Sketch Name="Sketch2" id="8"><Dimension Name="D2">6mm</Dimension></Sketch><Feature Name="Pick1" id="9"><Dimension Name="D2">6mm</Dimension><Dimension Name="D1">2mm</Dimension></Feature>"#;

const WRAPPED_CLASSES: &[(&str, &str, u32)] = &[
    ("moExtrusion_c", "Boss1", 5),
    ("moProfileFeature_c", "Sketch2", 8),
    ("moEmboss_c", "Pick1", 9),
];

/// The list of the face that the wrap picks.
const PICKED: &[u32] = &[74, 5, 100, 0, 4];
/// The list of a cap that the wrap makes.
const CAP: &[u32] = &[40, 9, 200, 0, 1, 0];

/// A wrap that lists the side face 4 of `Boss1`, of a depth of 2 mm, in the solid `solid`.
fn wrapped(records: &str, solid: &[(f64, &[u32])]) -> Seen {
    let case = Case {
        records,
        classes: WRAPPED_CLASSES,
        depth: Some(0.002),
        solid,
    };
    seen(&case, |lane| {
        lane.append_words(&[1]);
        lane.face_operand(&[side(5, &[4])]);
    })
}

#[test]
fn a_wrap_states_its_face_its_sketch_and_the_side_of_its_caps() {
    for (height, raised) in [(7.0, true), (3.0, false)] {
        let seen = wrapped(WRAPPED, &[(5.0, PICKED), (height, CAP)]);
        let wrap = seen.wrap();
        assert_eq!(
            targets(wrap.face.as_ref().unwrap()),
            [seen.side("Boss1", 4)]
        );
        assert_eq!(targets(&wrap.profile), [PickTarget::Sketch(sketch_id())]);
        let depth = Some(Dimension::Parameter(seen.depth.clone().unwrap()));
        let effect = if raised {
            EmbossEffect::Emboss { depth }
        } else {
            EmbossEffect::Engrave { depth }
        };
        assert_eq!(wrap.effect, effect);
        let unread = seen.unread();
        assert!(unread.contains("the method of a wrap"), "{unread}");
        assert!(!unread.contains("the effect and the depth"), "{unread}");
        assert!(!unread.contains("the face of a wrap"), "{unread}");
        assert!(!unread.contains("the sketch of a wrap"), "{unread}");
    }
}

/// The record of a wrap can hold the value of the `D1` of its sketch.
#[test]
fn a_wrap_depth_that_its_record_does_not_hold_is_a_literal() {
    let records = WRAPPED.replace("2mm", "5mm");
    let seen = wrapped(&records, &[(5.0, PICKED), (7.0, CAP)]);
    let EmbossEffect::Emboss {
        depth: Some(Dimension::Literal(depth)),
    } = &seen.wrap().effect
    else {
        panic!("expected a raised wrap of a literal depth")
    };
    assert!((depth.get() - 2.0).abs() < 1.0e-9);
}

#[test]
fn a_wrap_whose_solid_does_not_settle_its_effect_keeps_it_native() {
    let solids: [&[(f64, &[u32])]; 4] = [
        // Caps on both sides, no cap, a cap at another depth, and no picked face.
        &[(5.0, PICKED), (7.0, CAP), (3.0, CAP)],
        &[(5.0, PICKED)],
        &[(5.0, PICKED), (8.0, CAP)],
        &[(7.0, CAP)],
    ];
    for solid in solids {
        let seen = wrapped(WRAPPED, solid);
        let wrap = seen.wrap();
        assert!(
            matches!(&wrap.effect, EmbossEffect::Native(effect) if effect.as_str() == "sldprt:wrap")
        );
        assert!(seen.unread().contains("the effect and the depth of a wrap"));
        assert_eq!(
            targets(wrap.face.as_ref().unwrap()),
            [seen.side("Boss1", 4)]
        );
    }
}

#[test]
fn a_wrap_that_does_not_repeat_the_sketch_before_it_names_no_sketch() {
    // Another value, and a dimension that the sketch does not hold.
    let other = WRAPPED.replacen("6mm", "8mm", 1);
    let renamed = WRAPPED.replacen("D2", "D3", 1);
    for records in [other, renamed] {
        let seen = wrapped(&records, &[(5.0, PICKED), (7.0, CAP)]);
        assert_eq!(seen.wrap().profile.picks, Picks::Unread);
        assert!(seen.unread().contains("the sketch of a wrap"));
    }
}

#[test]
fn a_wrap_that_lists_no_face_states_an_unread_face() {
    let case = Case {
        records: WRAPPED,
        classes: WRAPPED_CLASSES,
        depth: Some(0.002),
        solid: &[(5.0, PICKED), (7.0, CAP)],
    };
    let seen = seen(&case, |_| ());
    assert_eq!(seen.wrap().face.as_ref().unwrap().picks, Picks::Unread);
    let unread = seen.unread();
    assert!(unread.contains("the face of a wrap"), "{unread}");
    assert!(
        unread.contains("the effect and the depth of a wrap"),
        "{unread}"
    );
}

/// The feature `Pick1` of `class` after `Boss1`, whose lane lists the side faces of `faces`.
fn after_boss(class: &str, count: u16, faces: &[(u32, u32)]) -> Seen {
    let case = Case {
        records: r#"<Extrusion Name="Boss1" id="5"/><Feature Name="Pick1" id="9"/>"#,
        classes: &[("moExtrusion_c", "Boss1", 5), (class, "Pick1", 9)],
        ..Case::default()
    };
    seen(&case, |lane| {
        lane.operand_list(count);
        for (producer, local) in faces {
            lane.face_operand(&[side(*producer, &[*local])]);
        }
    })
}

fn dome_faces(seen: &Seen) -> Vec<PickTarget> {
    let FeatureOperation::Dome(dome) = &seen.feature().definition.operation else {
        panic!("expected a dome")
    };
    targets(&dome.faces)
}

#[test]
fn a_dome_states_the_faces_that_it_lists() {
    let seen = after_boss("moDome_c", 2, &[(5, 4), (5, 6)]);
    let expected = [seen.side("Boss1", 4), seen.side("Boss1", 6)];
    let faces = dome_faces(&seen);
    assert_eq!(faces.len(), 2);
    assert!(expected.iter().all(|face| faces.contains(face)));
    assert!(!seen.unread().contains("the faces of a dome"));
    assert_eq!(named_natively(seen.feature(), &seen.typed), 0);
}

#[test]
fn a_dome_face_of_no_known_feature_keeps_its_stored_list() {
    let seen = after_boss("moDome_c", 1, &[(77, 4)]);
    assert_eq!(dome_faces(&seen), [PickTarget::Native { within: None }]);
    assert_eq!(named_natively(seen.feature(), &seen.typed), 1);
}

#[test]
fn a_dome_list_of_another_count_stays_unread() {
    let seen = after_boss("moDome_c", 1, &[(5, 4), (5, 6)]);
    assert!(dome_faces(&seen).is_empty());
    assert!(seen.unread().contains("the faces of a dome"));
}

#[test]
fn a_shell_does_not_take_its_faces_from_the_list_reader() {
    let seen = after_boss("moShell_c", 1, &[(5, 4)]);
    let FeatureOperation::Shell(shell) = &seen.feature().definition.operation else {
        panic!("expected a shell")
    };
    assert_eq!(shell.removed.picks, Picks::Unread);
}

/// The thicken `Pick1` after `Made1` of the class `maker` and, where stated, `Between1` of the
/// class `between`.
fn thickened(maker: &str, between: Option<&str>, write: impl FnOnce(&mut EdgeLane)) -> Seen {
    let mut records = String::from(r#"<Feature Name="Made1" id="5"/>"#);
    let mut classes = vec![(maker, "Made1", 5)];
    if let Some(class) = between {
        records.push_str(r#"<Feature Name="Between1" id="7"/>"#);
        classes.push((class, "Between1", 7));
    }
    records.push_str(r#"<Feature Name="Pick1" id="9"/><Feature Name="Later1" id="11"/>"#);
    classes.extend([
        ("moThicken_c", "Pick1", 9),
        ("moRefSurface_c", "Later1", 11),
    ]);
    let case = Case {
        records: &records,
        classes: &classes,
        ..Case::default()
    };
    seen(&case, write)
}

fn thickened_faces(seen: &Seen) -> Vec<PickTarget> {
    let FeatureOperation::Thicken(thicken) = &seen.feature().definition.operation else {
        panic!("expected a thicken")
    };
    let faces = targets(&thicken.faces);
    assert_eq!(
        faces.is_empty(),
        seen.unread().contains("the thickened faces")
    );
    faces
}

/// Write the one surface body whose hops the features `producers` made.
fn surface_body(producers: &[u32]) -> impl FnOnce(&mut EdgeLane) + '_ {
    move |lane| {
        lane.operand_list(1);
        let hops = producers
            .iter()
            .map(|producer| side(*producer, &[4]))
            .collect::<Vec<_>>();
        lane.surface_body_operand(&hops);
    }
}

#[test]
fn a_thickened_sheet_is_the_result_of_the_feature_that_made_it() {
    for maker in ["moRefSurface_c", "moBlendRefSurface_c"] {
        for between in [None, Some("moThicken_c"), Some("moRefPlane_c")] {
            let seen = thickened(maker, between, surface_body(&[5, 5]));
            assert_eq!(thickened_faces(&seen), [seen.result("Made1")]);
        }
    }
}

#[test]
fn a_sheet_that_a_feature_between_can_change_stays_unread() {
    let seen = thickened(
        "moRefSurface_c",
        Some("moTrimRefSurface_c"),
        surface_body(&[5]),
    );
    assert!(thickened_faces(&seen).is_empty());
}

#[test]
fn a_sheet_of_no_one_maker_stays_unread() {
    // Hops of two features, and a feature that can make several sheets.
    let mixed = thickened("moRefSurface_c", None, surface_body(&[5, 7]));
    assert!(thickened_faces(&mixed).is_empty());
    let several = thickened("moOffsetRefSurface_c", None, surface_body(&[5]));
    assert!(thickened_faces(&several).is_empty());
}

#[test]
fn a_thickened_surface_feature_is_named_by_its_number() {
    let listed = |source: u32| {
        thickened("moOffsetRefSurface_c", None, |lane| {
            lane.operand_list(1).surface_feature_operand(source);
        })
    };
    let seen = listed(5);
    assert_eq!(thickened_faces(&seen), [seen.result("Made1")]);
    // No feature 6 is in the document, and the feature 11 comes after the thicken.
    for source in [6, 11] {
        assert!(thickened_faces(&listed(source)).is_empty());
    }
}
