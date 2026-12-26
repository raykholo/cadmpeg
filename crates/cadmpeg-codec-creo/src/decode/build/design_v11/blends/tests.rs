// SPDX-License-Identifier: Apache-2.0
use super::*;
use cadmpeg_ir::design::ops::dressup::{BlendControls, Chamfer, ChamferSet, Fillet, FilletSection};
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::selection::Ordered;
use cadmpeg_ir::design::selection::Picks;

fn feature(id: u32) -> FeatureId {
    FeatureId::mint(format!("{FEATURE}{id}")).expect("feature")
}

fn operation(chamfer: bool) -> FeatureOperation {
    if chamfer {
        FeatureOperation::Chamfer(Box::new(Chamfer {
            sets: vec![ChamferSet {
                edges: selections::unread(),
                size: Some(ChamferSize::Distance(Dimension::Literal(
                    PositiveLength::new(99.0).expect("prior measured size"),
                ))),
                reference: None,
                flip: None,
                measure: None,
            }],
            controls: BlendControls::default(),
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
        }))
    } else {
        FeatureOperation::Fillet(Box::new(Fillet {
            sets: vec![FilletSet::Edges {
                edges: selections::unread(),
                section: FilletSection {
                    size: Some(FilletSize::Radius(Dimension::Literal(
                        PositiveLength::new(99.0).expect("prior measured size"),
                    ))),
                    profile: None,
                    weight: None,
                },
                spine: None,
                hold: [None, None],
            }],
            controls: BlendControls::default(),
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
        }))
    }
}

#[test]
fn input_reference_requires_one_topology_row_and_an_earlier_owner() {
    let mut scan = crate::test_support::empty_container_scan();
    let order = [feature(4), feature(7)];
    let row = crate::test_support::curve_topology_row(12, 4, [20, 21]);
    scan.curves.topology_rows.push(row.clone());
    let names = Names::new(&scan, order.iter());
    let picks = input_edges::<Ordered>(&scan, &feature(7), &[12], &names).expect("one input edge");
    assert!(
        matches!(&picks.picks, Picks::Named(picks) if picks.as_slice().len() == 1 && picks.as_slice().first().expect("pick").native == Some(super::super::names::native(12)))
    );
    assert_eq!(
        input_edges::<Ordered>(&scan, &feature(4), &[12], &names),
        None
    );
    assert_eq!(
        input_edges::<Ordered>(&scan, &feature(7), &[13], &names),
        None
    );
    scan.curves.topology_rows.clear();
    scan.curves.nonvisible_topology_rows.push(row.clone());
    let names = Names::new(&scan, order.iter());
    let picks =
        input_edges::<Ordered>(&scan, &feature(7), &[12], &names).expect("historical input edge");
    assert!(
        matches!(&picks.picks, Picks::Named(picks) if matches!(&picks.as_slice().first().expect("pick").target, PickTarget::Native { within: Some(NativeOwner::Feature(owner)) } if *owner == feature(4)))
    );
    scan.curves.topology_rows.push(row);
    let names = Names::new(&scan, order.iter());
    assert_eq!(
        input_edges::<Ordered>(&scan, &feature(7), &[12], &names),
        None
    );
}

#[test]
fn stored_sizes_reach_both_design_operations_and_conflicts_emit_a_loss() {
    let prototype = b"\xe3\xe0\x01type\0\x08\xe0\x01dim_type\0\x03\xe0\x01feat_id\0\x07\xe0\x01attr_arr\0\xf8\x00\xe0\x00dim_dat_ptr\0\xe3\xe0\x02value\0\x2f\x14\x00";
    for chamfer in [false, true] {
        for (tail, conflict) in [(b"\x2f\x14\x00".as_slice(), false), (b"\x2f\x18\x00", true)] {
            let mut prototype = prototype.to_vec();
            let kind = if chamfer { 9 } else { 3 };
            let label = b"\xe0\x01dim_type\0";
            let at = cadmpeg_core::bytes::find(&prototype, label).expect("kind");
            *prototype.get_mut(at + label.len()).expect("kind slot") = kind;
            let later = [b"\xe3\x08".as_slice(), &[kind, 7, 0xe3], tail].concat();
            let bytes = crate::test_support::dim_array(
                b"",
                &[
                    crate::test_support::DimSlot::Prototype(&prototype),
                    crate::test_support::DimSlot::Later(&later),
                ],
            )
            .0;
            let mut scan = crate::test_support::empty_container_scan();
            scan.features.dimensions = dimensions::dimensions(&bytes);
            let mut ir = CadIr::empty();
            ir.design
                .features
                .push(super::super::feature(feature(7), operation(chamfer), None));
            let names = Names::new(&scan, [feature(4), feature(7)].iter());
            let mut losses = Vec::new();
            project(&scan, &mut ir, &names, &mut losses);
            let item = ir.design.features.first().expect("blend");
            let value = match &item.definition.operation {
                FeatureOperation::Fillet(fillet) => match fillet.sets.first().expect("set") {
                    FilletSet::Edges { section, .. } => {
                        section.size.as_ref().map(|size| match size {
                            FilletSize::Radius(Dimension::Literal(value)) => value.get(),
                            _ => panic!("literal"),
                        })
                    }
                    _ => panic!("edges"),
                },
                FeatureOperation::Chamfer(chamfer) => chamfer
                    .sets
                    .first()
                    .expect("set")
                    .size
                    .as_ref()
                    .map(|size| match size {
                        ChamferSize::Distance(Dimension::Literal(value)) => value.get(),
                        _ => panic!("literal"),
                    }),
                _ => panic!("blend"),
            };
            assert_eq!(value, if conflict { None } else { Some(5.0) });
            assert_eq!(
                losses
                    .iter()
                    .any(|note| note.code == CreoLossCode::FeatureBlendSizeUnresolved.kind()),
                conflict
            );
            assert_eq!(
                losses
                    .iter()
                    .any(|note| note.code == CreoLossCode::FeatureChamferDistanceAssumed.kind()),
                chamfer && !conflict
            );
        }
    }
}

#[test]
fn stored_reference_walk_uses_normalized_nd_section_names() {
    let labelled = b"\xe0\x00edge_refs\0\xf8\x01\xf7\x44\xfb\xe2\xf7\x45\x0c\x01\xe1";
    let payload = [b"\x07\x90\x01\xe3\xf6\x83\x91\xe1".as_slice(), labelled].concat();
    let bytes = crate::test_support::build_prt("test", &[("ND:0:AllFeatur:1", payload)]);
    let mut scan = crate::container::scan_bytes_ok(bytes);
    let section = scan
        .framing
        .sections
        .iter()
        .find(|section| section.name() == "AllFeatur")
        .expect("normalized section");
    let region = section_region(&scan.framing.data, section).expect("section bytes");
    scan.features.rows = crate::feature::rows::rows(
        region,
        &std::collections::BTreeSet::from([7]),
        section.offset(),
    );
    assert_eq!(stored_edges(&scan, 7), Some(vec![12]));
    assert_eq!(stored_edges(&scan, 8), None);
    let order = [feature(4), feature(7)];
    let names = Names::new(&scan, order.iter());
    let mut selection = selections::unread::<cadmpeg_ir::design::selection::Ordered>();
    let mut losses = Vec::new();
    project_edges(&scan, &feature(7), &names, &mut losses, 7, &mut selection);
    assert!(matches!(selection.picks, Picks::Unread));
    assert_eq!(
        losses.first().expect("unresolved edge").code,
        CreoLossCode::FeatureBlendEdgesUnresolved.kind()
    );
}

#[test]
fn stored_size_scales_to_millimetres() {
    let mut scan = crate::test_support::empty_container_scan();
    scan.framing.principal_unit = Some(crate::legacy::PrincipalUnitSystem::InchPoundMassSecond);
    let mut losses = Vec::new();
    let size = constant_size(
        &scan,
        RoundDimensionRadius::Constant(cadmpeg_ir::scalar::PositiveReal::new(0.5).expect("radius")),
        &feature(7),
        &mut losses,
    )
    .expect("scaled");
    assert!((size.get() - 12.7).abs() < 1e-12);
    assert!(losses.is_empty());
    let huge = RoundDimensionRadius::Constant(
        cadmpeg_ir::scalar::PositiveReal::new(f64::MAX).expect("finite"),
    );
    assert_eq!(constant_size(&scan, huge, &feature(7), &mut losses), None);
    assert_eq!(
        losses.first().expect("overflow loss").code,
        CreoLossCode::FeatureBlendSizeUnresolved.kind()
    );
}
