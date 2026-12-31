//! Arcs that the source runs clockwise, which the design states from their
//! other end.

use super::super::{project, Sketches};
use super::*;
use cadmpeg_ir::design::ops::sketch::PlanarCurve;

fn arc(radius: f64, start: f64, end: f64) -> Option<SketchGeometry> {
    SketchGeometry::arc(
        Point2::new(0.0, 0.0),
        Length::new(radius).unwrap(),
        Angle::new(start).unwrap(),
        Angle::new(end).unwrap(),
    )
}

/// The angles of the stated arc `key`.
fn angles(out: &Sketches, key: &str) -> [f64; 2] {
    let found = out.entities.iter().find(|held| held.id == eid(key));
    let (EntityDefinition::Free(PlanarCurve::Arc { start, end, .. })
    | EntityDefinition::Defined {
        solved: Some(PlanarCurve::Arc { start, end, .. }),
        ..
    }) = &found.unwrap().definition
    else {
        panic!("{key} is an arc")
    };
    [start.get(), end.get()]
}

#[test]
fn a_clockwise_arc_and_its_end_points_change_ends() {
    for (stored, stated, at_p1, tip) in [
        ([0.0, -1.5], [-1.5, 0.0], DefiningRole::End, "start"),
        ([0.0, 1.5], [0.0, 1.5], DefiningRole::Start, "end"),
    ] {
        let (mut model, incidence) = stored_points_model([&[10, 11], &[10, 11]]);
        for entity in &mut model.entities {
            if *entity.id() == eid("arc") {
                entity.geometry = arc(30.0, stored[0], stored[1]).unwrap();
            }
        }
        model.constraints.push(related(
            "tip",
            coincident(SketchLocus::End(eid("arc")), "line"),
        ));
        let (out, _) = restated(&model, &incidence);
        assert_eq!(angles(&out, "arc"), stated);
        assert!(roles_of(&out, "p1").contains(&role("arc", at_p1)));
        let minted = format!("arc:{tip}");
        assert_eq!(
            roles_of(&out, &minted),
            [role(
                "arc",
                if tip == "start" {
                    DefiningRole::Start
                } else {
                    DefiningRole::End
                }
            )]
        );
        let on = out
            .constraints
            .iter()
            .find(|held| held.id.as_str() == constraint("tip"))
            .unwrap();
        assert!(matches!(&on.relation, SketchRelation::Coincident {
            a: Operand::Entity(a), ..
        } if *a == eid(&minted)));
    }
}

#[test]
fn an_offset_of_a_clockwise_arc_lies_on_the_other_side_of_the_stated_arc() {
    for (source, side) in [([0.0, 1.5], 1.0), ([1.5, 0.0], -1.0)] {
        let mut model = model();
        model.entities.extend([
            drawn("inner", arc(10.0, source[0], source[1])),
            drawn("outer", arc(12.0, source[0], source[1])),
        ]);
        model.constraints.push(related(
            "offset",
            SketchConstraintDefinition::Offset {
                pairs: vec![SketchOffsetPair {
                    source: eid("inner"),
                    result: eid("outer"),
                    source_reversed: false,
                }],
                distance: Length::new(2.0).unwrap(),
                parameter: None,
            },
        ));
        let mut features = [unresolved_sketch(OWNER)];
        let mut out = Sketches::default();
        project(
            &scope(&model, &BTreeSet::new(), &[]),
            &mut features,
            &mut out,
            &mut Vec::new(),
        )
        .expect("the session admits the evaluation");
        assert_eq!(angles(&out, "inner"), [0.0, 1.5]);
        let relation = &out
            .constraints
            .iter()
            .find(|held| held.id.as_str() == constraint("offset"))
            .unwrap()
            .relation;
        let SketchRelation::Offset(SketchOffset {
            distance: Dimension::Literal(distance),
            ..
        }) = relation
        else {
            panic!("an offset: {relation:#?}")
        };
        assert_eq!(distance.get(), side * 2.0);
    }
}
