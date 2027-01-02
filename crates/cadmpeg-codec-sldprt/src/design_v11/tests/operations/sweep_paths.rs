// SPDX-License-Identifier: Apache-2.0
//! The curves of a sketch that the path of a sweep or the guide of a loft names.

use super::*;
use crate::design_read::DesignRead;
use crate::native::SldprtNative;
use crate::test_support::carchive::walk_of;
use cadmpeg_ir::document::CadIr;
use cadmpeg_test_support::bytes::push_fields;

/// A part with the sketch `Sketch1`, whose curves have the chain identifiers 27,
/// 24 and 4, and a feature `Last` of `class`. The picks are those of the curves 4
/// and 27.
pub(super) fn with_chained_sketch(
    class: &str,
) -> (CadIr, DesignRead, SldprtNative, [PickTarget; 2]) {
    let ir = part_with_history(
        br#"<Keywords Name="Part">
            <Sketch Name="Sketch1" Type="ProfileFeature" id="8"><Dimension Name="D1">50</Dimension><Dimension Name="D2">30</Dimension><Dimension Name="D3">10</Dimension></Sketch>
            <Extrusion Name="Boss" Type="BossExtrude" id="7"><Dimension Name="D1">10</Dimension></Extrusion>
            <Feature Name="Last" id="9"/>
        </Keywords>"#,
        &[("moProfileFeature_c", "Sketch1", 8), ("moExtrusion_c", "Boss", 7), (class, "Last", 9)],
    );
    let (ir, mut read) = super::super::state_zero::read_fixture_for(ir);
    for entity in &mut read.sketch_entities {
        let marker = entity.native_ref.take();
        entity.native_ref = marker.map(|marker| marker.replace("native:", "sldprt:native:marker#"));
    }
    let mut native = crate::test_support::native::sldprt_native(&ir);
    let sketch = record_id(&native, "Sketch1");
    let lane = &mut native.feature_input_lanes[0];
    let mut payload = lane.native_payload.to_vec();
    // The sketch keeps the record of a deleted curve, whose identifier a later curve has.
    for (identifier, curve, selector) in [
        (27u32, "sldprt:native:marker#deleted", 5),
        (27, "sldprt:native:marker#l0", 4),
        (24, "sldprt:native:marker#l1", 4),
        (4, "sldprt:native:marker#l2", 4),
    ] {
        payload.extend(identifier.to_le_bytes());
        payload.extend([0; 4]);
        let offset = u64::try_from(payload.len()).unwrap();
        crate::test_support::sketch_records::coded_record_head(&mut payload, 1, selector);
        push_fields(&mut payload, "00 00 01 00 01 00 00 00 f64:-1.0 00*16");
        let kind = crate::records::SketchInputKind::LineOrCircle;
        let mut marker =
            crate::records::SketchInputEntity::new(curve, lane.id.as_str(), 0, offset, kind);
        marker.feature_ref = Some(sketch.clone());
        lane.sketch_entities.push(marker);
    }
    lane.native_payload = payload.into();
    let curves = ["sldprt:native:marker#l2", "sldprt:native:marker#l0"].map(|curve| {
        let mut entities = read.sketch_entities.iter();
        let entity = entities.find(|entity| entity.native_ref.as_deref() == Some(curve));
        PickTarget::SketchEntity(entity.unwrap().id().clone())
    });
    (ir, read, native, curves)
}

#[test]
fn a_walked_path_takes_the_curves_that_its_chain_names() {
    let (ir, read, native, curves) = with_chained_sketch("moSweep_c");
    let lane = &native.feature_input_lanes[0];
    for (chain, known) in [(vec![4, 27], true), (vec![4, 9999], false)] {
        let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
        let sweep = crate::carchive::reader::WalkedSweep {
            curve: crate::carchive::reader::WalkedSweepCurve::Unread,
            options: None,
            name: "Last".to_owned(),
            section: crate::carchive::reader::WalkedSweepSection::Unread,
            path: Some(8),
            chain: Some(chain),
            partial: true,
        };
        walk_of(&mut exact, &lane.id).sweeps = vec![sweep];
        let mut objects =
            super::super::objects(&native.feature_histories, &native.feature_input_lanes);
        objects.witnessed.exact_profiles = &exact;
        let (timeline, _, _) =
            super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
        let Operation::Sweep(sweep) = &timeline_feature(&timeline, "Last").definition.operation
        else {
            panic!("sweep")
        };
        let Picks::Named(picks) = &sweep.path.picks else {
            assert!(!known);
            continue;
        };
        assert!(known);
        let picks = picks.as_slice().iter().map(|pick| pick.target.clone());
        assert!(picks.eq(curves.clone()));
    }
}

#[test]
fn sweep_does_not_prove_orientation_from_a_different_walked_path() {
    let (ir, read, native, _) = with_chained_sketch("moSweep_c");
    let lane = &native.feature_input_lanes[0];
    let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
    let sweep = crate::carchive::reader::WalkedSweep {
        curve: crate::carchive::reader::WalkedSweepCurve::None,
        options: Some(crate::carchive::reader::WalkedSweepOptions::default()),
        name: "Last".to_owned(),
        section: crate::carchive::reader::WalkedSweepSection::Unread,
        path: Some(7),
        chain: None,
        partial: false,
    };
    walk_of(&mut exact, &lane.id).sweeps = vec![sweep];
    let mut objects = super::super::objects(&native.feature_histories, &native.feature_input_lanes);
    objects.witnessed.exact_profiles = &exact;
    objects.sweeps.insert(
        record_id(&native, "Last"),
        crate::resolved_features::sweeps::SweepOperands {
            path: Some(record_id(&native, "Sketch1")),
            radius: None,
        },
    );
    let (timeline, _, _) =
        super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
    let Operation::Sweep(sweep) = &timeline_feature(&timeline, "Last").definition.operation else {
        panic!("sweep")
    };
    assert_eq!(sweep.controls.orientation, None);
}

/// A guide of a loft that is one contour of a sketch takes the curves of that
/// contour. A guide that the walk does not give stays unread.
#[test]
fn a_loft_guide_takes_the_curves_of_its_contour() {
    loft_guides(false);
}

/// The lane of the loft can hold no curve of the sketch where the lane of the
/// configuration objects holds them.
#[test]
fn a_loft_guide_takes_the_curves_that_the_other_lane_of_its_configuration_holds() {
    loft_guides(true);
}

fn loft_guides(apart: bool) {
    use crate::carchive::reader::{GuideContour, WalkedGuides};
    let (ir, read, mut native, curves) = with_chained_sketch("moBlend_c");
    if apart {
        let mut other = native.feature_input_lanes[0].clone();
        other.id = "sldprt:feature-input:config-objects#1".to_owned();
        other.names.clear();
        native.feature_input_lanes.push(other);
        native.feature_input_lanes[0].sketch_entities.clear();
    }
    let lane = &native.feature_input_lanes[0];
    let (sketch, loft) = (record_id(&native, "Sketch1"), record_id(&native, "Last"));
    let contour = |curves| Some(GuideContour { sketch: 8, curves });
    let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
    let guides = WalkedGuides {
        name: "Last".to_owned(),
        guides: vec![contour(vec![4, 27]), contour(vec![9999]), None],
    };
    walk_of(&mut exact, &lane.id).guides = vec![guides];
    let mut objects = super::super::objects(&native.feature_histories, &native.feature_input_lanes);
    objects.witnessed.exact_profiles = &exact;
    let operands = LoftOperands {
        sections: Ok(vec![Ok(sketch.clone()), Ok(sketch)]),
        guides: Ok(vec![None, None, None]),
        short_form: false,
        guide_short_form: false,
    };
    objects.lofts.insert(loft, operands);
    let (timeline, _, _) =
        super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
    let Operation::Loft(loft) = &timeline_feature(&timeline, "Last").definition.operation else {
        panic!("loft")
    };
    let [first, others @ ..] = &loft.guides[..] else {
        panic!("three guides")
    };
    let Picks::Named(picks) = &first.path.picks else {
        panic!("the first guide is read")
    };
    let picks = picks.as_slice().iter().map(|pick| pick.target.clone());
    assert!(picks.eq(curves));
    assert_eq!(others.len(), 2);
    assert!(others.iter().all(|guide| guide.path.picks == Picks::Unread));
}

/// A fill surface that meets one contour of a sketch takes the curves of that contour, not the
/// whole sketch.
#[test]
fn a_fill_surface_meets_the_curves_of_a_contour() {
    use crate::carchive::reader::{GuideContour, WalkedCurveContact, WalkedEntity};
    use cadmpeg_ir::design::ops::surface::PatchBounds;

    let (ir, read, native, curves) = with_chained_sketch("moFillRefSurface_c");
    let lane = &native.feature_input_lanes[0];
    let name = lane.names.iter().find(|name| name.value == "Last");
    let at = usize::try_from(name.unwrap().offset).unwrap();
    let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
    let contour = GuideContour {
        sketch: 8,
        curves: vec![4, 27],
    };
    walk_of(&mut exact, &lane.id).curve_contacts = vec![WalkedCurveContact {
        end: at + 1,
        curve: Some(WalkedEntity::Contour(contour)),
        condition: Some(0x10),
    }];
    let mut objects = super::super::objects(&native.feature_histories, &native.feature_input_lanes);
    objects.witnessed.exact_profiles = &exact;
    let (timeline, _, _) =
        super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
    let Operation::Patch(patch) = &timeline_feature(&timeline, "Last").definition.operation else {
        panic!("patch")
    };
    let PatchBounds::Loops { outer, .. } = &patch.bounds else {
        panic!("loops")
    };
    let Picks::Named(picks) = &outer[0].curve.picks else {
        panic!("the contour is read")
    };
    let picks = picks.as_slice().iter().map(|pick| pick.target.clone());
    assert!(picks.eq(curves));
}

/// The object of a sweep that names a spatial sketch and no curves of it takes
/// the whole sketch as its path.
#[test]
fn a_walked_path_without_a_chain_takes_the_whole_spatial_sketch() {
    use crate::carchive::reader::{WalkedSweep, WalkedSweepCurve};
    use crate::design_read::nodes::Role;
    use crate::design_read::spatial_sketches::SpatialSketch;
    use cadmpeg_ir::design::ids::SpatialSketchId;
    use cadmpeg_test_support::ids::mint;

    let ir = part_with_history(
        br#"<Keywords Name="Part"><Sketch Name="Sketch1" Type="3DSketch" id="8"><Dimension Name="D1">50</Dimension><Dimension Name="D2">30</Dimension><Dimension Name="D3">10</Dimension></Sketch><Extrusion Name="Boss" id="5"/><Feature Name="Sweep1" Type="Sweep" id="9"/></Keywords>"#,
        &[
            ("mo3DProfileFeature_c", "Sketch1", 8),
            ("moExtrusion_c", "Boss", 5),
            ("moSweep_c", "Sweep1", 9),
        ],
    );
    let (ir, mut read) = super::super::state_zero::read_fixture_for(ir);
    let native = crate::test_support::native::sldprt_native(&ir);
    let spatial = mint::<SpatialSketchId>("sldprt:model:spatial-sketch#path");
    let mut nodes = read.nodes.iter_mut();
    let node = nodes.find(|node| node.name.as_deref() == Some("Sketch1"));
    node.unwrap().role = Role::SpatialSketch(Some(spatial.clone()));
    read.sketches.clear();
    read.sketch_entities.clear();
    read.sketch_constraints.clear();
    read.spatial_sketches.push(SpatialSketch {
        id: spatial,
        name: Some("Sketch1".into()),
        configuration: None,
        native_ref: None,
    });
    for (chain, partial, whole) in [
        (None, false, true),
        (None, true, false),
        (Some(vec![4]), true, false),
    ] {
        let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
        let sweep = WalkedSweep {
            curve: WalkedSweepCurve::Unread,
            options: None,
            name: "Sweep1".to_owned(),
            section: crate::carchive::reader::WalkedSweepSection::Unread,
            path: Some(8),
            chain,
            partial,
        };
        walk_of(&mut exact, &native.feature_input_lanes[0].id).sweeps = vec![sweep];
        let mut objects =
            super::super::objects(&native.feature_histories, &native.feature_input_lanes);
        objects.witnessed.exact_profiles = &exact;
        let (timeline, _, _) =
            super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
        let sketch = timeline_feature(&timeline, "Sketch1").id.clone();
        let Operation::Sweep(sweep) = &timeline_feature(&timeline, "Sweep1").definition.operation
        else {
            panic!("sweep")
        };
        let target = match &sweep.path.picks {
            Picks::Named(picks) => Some(picks.as_slice()[0].target.clone()),
            _ => None,
        };
        assert_eq!(target, whole.then_some(PickTarget::FeatureResult(sketch)));
    }
}

/// The listed sections replace the stored ones, and the stored guides keep the form that they
/// were read in.
#[test]
fn a_loft_of_listed_sections_reports_the_assumed_form_of_its_guides_alone() {
    use crate::carchive::reader::WalkedEntity;
    use crate::carchive::references::ReferenceList;

    let (ir, read, native, _) = with_chained_sketch("moBlend_c");
    let lane = &native.feature_input_lanes[0];
    let name = lane.names.iter().find(|name| name.value == "Last");
    let at = usize::try_from(name.unwrap().offset).unwrap();
    let (sketch, loft) = (record_id(&native, "Sketch1"), record_id(&native, "Last"));
    for guide_short_form in [true, false] {
        let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
        let sections = vec![Some(WalkedEntity::Curve(8)); 2];
        let list = ReferenceList {
            at,
            items: Some(sections),
        };
        walk_of(&mut exact, &lane.id).reference_lists = vec![list];
        let mut objects =
            super::super::objects(&native.feature_histories, &native.feature_input_lanes);
        objects.witnessed.exact_profiles = &exact;
        let operands = LoftOperands {
            sections: Ok(vec![Ok(sketch.clone()), Err("unread".to_owned())]),
            guides: Ok(vec![None]),
            short_form: true,
            guide_short_form,
        };
        objects.lofts.insert(loft.clone(), operands);
        let (timeline, _, typed) =
            super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
        let feature = timeline_feature(&timeline, "Last");
        let Operation::Loft(loft) = &feature.definition.operation else {
            panic!("loft")
        };
        assert_eq!(super::sketch_sections(loft), 2);
        let form = super::super::noted(
            &typed.operations,
            crate::loss::SldprtLossCode::FeatureComponentSourceFormAssumed,
        );
        assert_eq!(form.is_some(), guide_short_form);
    }
}

/// `docs/formats/sldprt.md`, "Block payload families": a section whose contour names a
/// curve that its sketch does not hold takes the whole sketch.
#[test]
fn a_loft_section_of_an_unmatched_contour_takes_the_whole_sketch() {
    use crate::carchive::reader::{GuideContour, WalkedEntity};
    use crate::carchive::references::ReferenceList;

    let (ir, read, native, curves) = with_chained_sketch("moBlend_c");
    let lane = &native.feature_input_lanes[0];
    let name = lane.names.iter().find(|name| name.value == "Last");
    let at = usize::try_from(name.unwrap().offset).unwrap();
    for (chain, known) in [(vec![4, 27], true), (vec![4, 9999], false)] {
        let contour = |curves| WalkedEntity::Contour(GuideContour { sketch: 8, curves });
        let group = WalkedEntity::Group(vec![contour(chain)]);
        let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
        walk_of(&mut exact, &lane.id).reference_lists = vec![ReferenceList {
            at,
            items: Some(vec![Some(contour(vec![4, 27])), Some(group)]),
        }];
        let mut objects =
            super::super::objects(&native.feature_histories, &native.feature_input_lanes);
        objects.witnessed.exact_profiles = &exact;
        let (timeline, _, typed) =
            super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
        let Operation::Loft(loft) = &timeline_feature(&timeline, "Last").definition.operation
        else {
            panic!("loft")
        };
        let [first, second] = loft.sections.as_slice() else {
            panic!("two sections")
        };
        let targets = [first, second].map(|section| {
            let cadmpeg_ir::design::ops::swept::SectionForm::Profile(profile) = &section.form
            else {
                panic!("a profile section")
            };
            let Picks::Named(picks) = &profile.picks else {
                panic!("a named section")
            };
            let picks = picks.as_slice().iter().map(|pick| pick.target.clone());
            picks.collect::<Vec<_>>()
        });
        assert_eq!(targets[0], curves);
        let whole = matches!(targets[1].as_slice(), [PickTarget::Sketch(_)]);
        assert_eq!(whole, !known);
        let code = crate::loss::SldprtLossCode::DesignProfileContourUnmatched;
        let note = super::super::noted(&typed.operations, code);
        assert_eq!(note.is_some(), !known);
    }
}

/// The references of a loft whose counts cover them give its guides, and it has no spine.
#[test]
fn a_loft_takes_the_guides_that_its_object_lists() {
    use crate::carchive::lofts::{LoftPart, LoftPartKind};
    use crate::carchive::reader::WalkedEntity;
    use crate::carchive::references::ReferenceList;
    use crate::loss::SldprtLossCode;

    let (ir, read, native, _) = with_chained_sketch("moBlend_c");
    let lane = &native.feature_input_lanes[0];
    let name = lane.names.iter().find(|name| name.value == "Last");
    let at = usize::try_from(name.unwrap().offset).unwrap();
    let part = |kind, before, after| LoftPart {
        at,
        kind,
        before: Some(before),
        after: Some(after),
    };
    // The curve 9 has no feature, so the loft has a guide that is not read.
    for (count, curve, listed, named) in [(1, 8, 1, 1), (1, 9, 1, 0), (2, 8, 0, 0)] {
        let guide = LoftPartKind::Reference(Some(WalkedEntity::Curve(curve)));
        let mut exact = crate::resolved_features::profiles::ExactProfiles::default();
        let walk = walk_of(&mut exact, &lane.id);
        walk.reference_lists = vec![ReferenceList {
            at,
            items: Some(vec![Some(WalkedEntity::Curve(8)); 2]),
        }];
        walk.surfaces.loft_parts = vec![
            part(LoftPartKind::Mark, 0, 0),
            part(LoftPartKind::Reference(None), 2, 0),
            part(LoftPartKind::Reference(None), 0, 0),
            part(LoftPartKind::Contact, count, 0),
            part(guide, 0, 0),
        ];
        let mut objects =
            super::super::objects(&native.feature_histories, &native.feature_input_lanes);
        objects.witnessed.exact_profiles = &exact;
        let (timeline, _, typed) =
            super::super::typed_timeline_with_read(&ir, &native, None, objects, &read);
        let Operation::Loft(loft) = &timeline_feature(&timeline, "Last").definition.operation
        else {
            panic!("loft")
        };
        assert_eq!(super::sketch_sections(loft), 2);
        assert_eq!(loft.guides.len(), listed);
        let mut guides = loft.guides.iter();
        let is_named = |guide: &&cadmpeg_ir::design::ops::swept::Guide| {
            matches!(guide.path.picks, Picks::Named(_))
        };
        assert_eq!(guides.by_ref().filter(is_named).count(), named);
        let noted = |code| super::super::noted(&typed.operations, code);
        let unread = noted(SldprtLossCode::DesignOperandUnread);
        let unread = unread.is_some_and(|note| note.message.contains("the spine of a loft"));
        assert_eq!(unread, listed == 0);
        let guides = noted(SldprtLossCode::FeatureLoftGuidesUnresolved);
        assert_eq!(guides.is_some(), listed == 0);
    }
}

/// A configuration holds its own copy of the path sketch, whose curves keep their chain
/// identifiers. The records of the copy stand at other places of their stream.
#[test]
fn a_path_in_a_configuration_takes_the_curves_of_the_timelines_sketch() {
    use crate::design_read::nodes::Role;
    use crate::design_read::sketches::SketchEntity;
    use crate::design_read::SweepPath;
    use cadmpeg_ir::design::ids::{ConfigurationId, SketchEntityId, SketchId};

    let mint =
        |key: &str| ConfigurationId::mint(format!("sldprt:model:configuration#{key}")).unwrap();
    let (active, other) = (mint("active"), mint("other"));
    for (renumbered, known) in [(false, true), (true, false)] {
        let (ir, mut read, mut native, curves) = with_chained_sketch("moSweep_c");
        let last = record_id(&native, "Last");
        let own = SketchId::mint("sldprt:model:sketch#copy").unwrap();
        let copied_record = |record: &str| record.replace("marker#l", "marker#copy");

        let mut lane = native.feature_input_lanes[0].clone();
        lane.id = "sldprt:native:lane#copy".to_owned();
        for marker in &mut lane.sketch_entities {
            marker.id = copied_record(&marker.id);
            marker.ordinal += 5;
        }
        if renumbered {
            let end = lane.sketch_entities.last().unwrap().offset();
            let at = usize::try_from(end).unwrap() - 8;
            let mut payload = lane.native_payload.to_vec();
            payload[at..at + 4].copy_from_slice(&5_u32.to_le_bytes());
            lane.native_payload = payload.into();
        }
        native.feature_input_lanes.push(lane);

        let drawn = read.sketch_entities[0].sketch.clone();
        let mut sketch = read
            .sketches
            .iter()
            .find(|sketch| sketch.id == drawn)
            .unwrap()
            .clone();
        sketch.id = own.clone();
        sketch.profiles = crate::design_read::sketches::SketchProfiles::default();
        read.sketches.push(sketch);
        let mut paths = [None, None];
        let mut copies = Vec::new();
        for (index, entity) in read.sketch_entities.iter().enumerate() {
            let Some(record) = entity.native_ref.as_deref() else {
                continue;
            };
            let id = format!("sldprt:model:sketch-entity#copy:{}", index + 5);
            let id = SketchEntityId::mint(id).unwrap();
            let curve = PickTarget::SketchEntity(entity.id().clone());
            if let Some(place) = curves.iter().position(|taken| *taken == curve) {
                paths[place] = Some(id.clone());
            }
            let copy = SketchEntity::new(id, own.clone(), entity.geometry.clone());
            copies.push(copy.with_native_ref(Some(copied_record(record))));
        }
        let paths = paths.map(Option::unwrap).to_vec();
        read.sketch_entities.extend(copies);

        let mut nodes = read.nodes.clone();
        for node in &mut nodes {
            if node.sketch() == Some(&drawn) {
                node.role = Role::Sketch(Some(own.clone()));
            }
        }
        let planar = |paths: Vec<SketchEntityId>| {
            std::collections::HashMap::from([(last.clone(), SweepPath::Planar(paths))])
        };
        let base = curves.iter().map(|curve| match curve {
            PickTarget::SketchEntity(id) => id.clone(),
            _ => panic!("a curve of a sketch"),
        });
        read.sweep_paths = planar(base.collect());
        let active_paths = read.sweep_paths.clone();
        read.configuration_nodes =
            [(active.clone(), read.nodes.clone()), (other.clone(), nodes)].into();
        read.configuration_sweep_paths = [
            (active.clone(), active_paths),
            (other.clone(), planar(paths)),
        ]
        .into();

        let (histories, lanes) = (&native.feature_histories, &native.feature_input_lanes);
        let datums = crate::resolved_features::datums::Datums::default();
        let sketch_record = record_id(&native, "Sketch1");
        let reading = |lanes| {
            let mut objects = super::super::objects(histories, lanes);
            let operands = crate::resolved_features::sweeps::SweepOperands {
                path: Some(sketch_record.clone()),
                radius: None,
            };
            objects.sweeps.insert(last.clone(), operands);
            crate::design_v11::read::Read::new(
                histories,
                lanes,
                &datums,
                &datums,
                crate::design_v11::read::selections::Hops::default(),
                objects,
                ir.tolerances,
            )
        };
        let configured = [
            (active.clone(), reading(&lanes[..1])),
            (other.clone(), reading(&lanes[1..])),
        ];
        let mut timeline = crate::design_v11::tree::timeline(histories).unwrap();
        let entries =
            crate::design_v11::parameters::Entries::new(histories, histories, &timeline).unwrap();
        let typed = crate::design_v11::typed::project(
            &ir.model.tessellations,
            &read,
            &reading(lanes),
            &mut timeline,
            &entries,
            &crate::design_v11::typed::Scope {
                ctx: &cadmpeg_core::decode::test_support::service_decode_context(),
                definition: &ir.design.scopes[0].definition,
                outside_profile: &std::collections::HashSet::new(),
                geometry: &ir.geometry,
                linear: ir.tolerances.linear.get(),
                configured: &configured,
                active: Some(&active),
                built: None,
                sheet: crate::design_v11::sheet_metal::Inputs::default(),
            },
            crate::design_v11::tests::no_ids(),
        )
        .unwrap();

        let path = |features: &[cadmpeg_ir::design::feature::Feature]| {
            let mut features = features.iter();
            let last = features.find(|feature| feature.name.as_deref() == Some("Last"));
            let Operation::Sweep(sweep) = &last.unwrap().definition.operation else {
                panic!("sweep")
            };
            let Picks::Named(picks) = &sweep.path.picks else {
                return None;
            };
            let picks = picks.as_slice().iter().map(|pick| pick.target.clone());
            Some(picks.collect::<Vec<_>>())
        };
        let stated = typed.configured.iter();
        let stated = stated
            .map(|stated| path(&stated.features))
            .collect::<Vec<_>>();
        let held = Some(curves.to_vec());
        assert_eq!(path(&timeline.features), held);
        assert_eq!(stated, [held.clone(), held.filter(|_| known)]);
        let code = crate::loss::SldprtLossCode::FeatureSweepPathRetained.kind();
        let retained = typed.operations.iter().filter(|note| note.code == code);
        assert_eq!(retained.count(), usize::from(!known));
    }
}
