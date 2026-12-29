// SPDX-License-Identifier: Apache-2.0
//! The wall of a thin extrude and the twist of a sweep.

use cadmpeg_ir::design::ops::swept::Twist;
use cadmpeg_ir::design::options::ThinWall;

use super::super::super::read::objects::Objects;
use super::*;

#[test]
fn a_thin_class_or_kind_states_no_form_of_its_result() {
    for (tag, kind, class) in [
        ("Extrusion", "BossExtrude", "moBossThin_c"),
        ("Extrusion", "CutExtrude", "moCutThin_c"),
        ("Extrusion", "Cut-Extrude-Thin", "moExtrusion_c"),
        ("Revolve", "Revolve", "moRevolutionThin_c"),
    ] {
        let history = format!(
            r#"<Keywords Name="Part"><{tag} Name="Thin1" Type="{kind}" id="9"/></Keywords>"#
        );
        let ir = part_with_history(history.as_bytes(), &[(class, "Thin1", 9)]);
        let native = crate::test_support::native::load_under(
            ir.native.namespace("sldprt").unwrap(),
            cadmpeg_core::decode::ResourceLimits::default(),
            ir.tolerances.linear,
        )
        .unwrap();
        let (timeline, _, typed) = typed_timeline(&ir, &native);
        let feature = timeline_feature(&timeline, "Thin1");
        let output = match &feature.definition.operation {
            Operation::Extrude(extrude) => &extrude.output,
            Operation::Revolve(revolve) => &revolve.output,
            other => panic!("{class}: {other:?}"),
        };
        assert_eq!(output.body, None, "{class}");
        assert!(unread(feature, &typed).contains("the wall of a thin feature"));
    }
}

/// The operation of the only record, of `class` with the dimensions
/// `dimensions`, whose objects `state` sets, with the parameters it binds and
/// the operands it leaves unread.
fn stated(
    (tag, class): (&str, &str),
    dimensions: &[(&str, &str)],
    state: impl Fn(&mut Objects<'_>, &str),
    check: impl FnOnce(&Operation, &dyn Fn(&str) -> ParameterId, &str),
) {
    let sizes = dimensions
        .iter()
        .map(|(name, value)| {
            [r#"<Dimension Name=""#, name, r#"">"#, value, "</Dimension>"].concat()
        })
        .collect::<String>();
    let history =
        format!(r#"<Keywords Name="Part"><{tag} Name="One" id="9">{sizes}</{tag}></Keywords>"#);
    let ir = part_with_history(history.as_bytes(), &[(class, "One", 9)]);
    let native = crate::test_support::native::load_under(
        ir.native.namespace("sldprt").unwrap(),
        cadmpeg_core::decode::ResourceLimits::default(),
        ir.tolerances.linear,
    )
    .unwrap();
    let record = native.feature_histories[0].features[0].id.clone();
    let mut objects = objects(&native.feature_histories, &native.feature_input_lanes);
    state(&mut objects, &record);
    let (timeline, entries, typed) = typed_timeline_with(&ir, &native, None, objects);
    let feature = timeline_feature(&timeline, "One");
    let parameter = |name: &str| entries.owned(&feature.id, name).unwrap().clone();
    let unread = unread(feature, &typed);
    check(&feature.definition.operation, &parameter, &unread);
}

#[test]
fn a_centered_wall_is_as_thick_as_its_dimension() {
    let sizes = [("D1", "20"), ("D5", "4")];
    for centered in [true, false] {
        stated(
            ("Extrusion", "moBossThin_c"),
            &sizes,
            |objects, record| {
                if centered {
                    objects.centered_walls.insert(record.to_owned());
                }
            },
            |operation, id, unread| {
                let Operation::Extrude(extrude) = operation else {
                    panic!("expected extrude")
                };
                let wall = ThinWall::new(Thickness::Symmetric(Dimension::Parameter(id("D5"))));
                assert_eq!(
                    extrude.output.body,
                    centered.then_some(BodyForm::Thin(wall))
                );
                assert_eq!(unread.contains("the wall of a thin feature"), !centered);
                assert_eq!(unread.contains("the cap ends of a thin feature"), centered);
            },
        );
    }
}

#[test]
fn the_twist_of_a_sweep_is_its_dimension_where_the_options_state_it() {
    for twisted in [true, false] {
        stated(
            ("Feature", "moSweep_c"),
            &[("D4", "450°")],
            |objects, record| {
                let operands = SweepOperands {
                    path: None,
                    radius: None,
                    twisted,
                };
                objects.sweeps.insert(record.to_owned(), operands);
            },
            |operation, id, unread| {
                let Operation::Sweep(sweep) = operation else {
                    panic!("expected sweep")
                };
                let angle = Twist::Angle(Dimension::Parameter(id("D4")));
                assert_eq!(sweep.controls.twist, twisted.then_some(angle));
                assert!(unread.contains("the orientation"));
                assert_eq!(unread.contains("the twist of a sweep"), !twisted);
            },
        );
    }
}
