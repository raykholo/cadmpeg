// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::construction::Construction;
use cadmpeg_ir::design::container::{Container, OrderedKind, Rollback};
use cadmpeg_ir::design::evaluation::{
    CurrentState, Evaluation, EvaluationStatus, StateBase, StateContent, StateDelta,
};
use cadmpeg_ir::design::feature::{FeatureDefinition, OperationFamily};
use cadmpeg_ir::design::ids::{ContainerId, EvaluationId};
use cadmpeg_ir::design::ops::sketch::SketchSolve;
use cadmpeg_ir::design::options::SolidOutput;
use cadmpeg_ir::design::scope::DesignScope;
use cadmpeg_ir::design::selection::{Anchor, Selection};
use cadmpeg_ir::geometry::analytic::LineCurve;
use cadmpeg_ir::geometry::CurveGeometry;
use cadmpeg_ir::ids::{
    BodyId, CoedgeId, EdgeId, FaceId, Identity, LoopId, PointId, RegionId, ShellId, SurfaceId,
};
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition};
use cadmpeg_ir::topology::{
    BodyKind, EdgeCarrier, EdgeEnds, Face, FaceLoops, Loop, LoopBoundary, LoopRing, Region, Sense,
    Shell,
};
use cadmpeg_ir::units::UnitVector3;

use super::*;
use crate::records::sketch_geometry::SketchText;
use crate::records::sketch_links::SketchCurveLink;

const SKETCH: &str = "f3d:model:sketch#1";
/// The record index and the base number of the first text.
const FIRST: (u32, u64) = (7, 100);
/// The record index and the base number of the second text.
const SECOND: (u32, u64) = (8, 500);

/// One curve of a ring, from its first point in sketch coordinates.
#[derive(Clone, Copy)]
enum Side {
    Line([f64; 2]),
    /// A quadratic spline, with its middle pole.
    Bend([f64; 2], [f64; 2]),
}

use Side::{Bend, Line};

/// A square counterclockwise from `(low, low)`, with sides of `size`.
fn square(low: f64, size: f64) -> Vec<Side> {
    let high = low + size;
    vec![
        Line([low, low]),
        Line([high, low]),
        Line([high, high]),
        Line([low, high]),
    ]
}

fn frame() -> FrameValue {
    FrameValue {
        origin: FinitePoint3::new(Point3::new(1.0, 2.0, 3.0)).unwrap(),
        x_axis: UnitVector3::Y_AXIS,
        y_axis: UnitVector3::Z_AXIS,
        z_axis: UnitVector3::X_AXIS,
    }
}

/// The model point at `at` in the sketch plane, raised by `height`.
fn model(at: [f64; 2], height: f64) -> Point3 {
    Point3::new(1.0 + height, 2.0 + at[0], 3.0 + at[1])
}

fn id(key: impl std::fmt::Display) -> String {
    format!("f3d:brep:entity#{key}")
}

/// The body whose one face has the edges of the outlines.
fn body() -> Topology {
    let (shell, region) = (
        ShellId::mint(id("shell")).unwrap(),
        RegionId::mint(id("region")).unwrap(),
    );
    let body = BodyId::mint(id("body")).unwrap();
    let face = FaceId::mint(id("face")).unwrap();
    Topology {
        bodies: vec![Body {
            id: body.clone(),
            kind: BodyKind::Solid,
            transform: None,
            name: None,
            color: None,
            visible: None,
            unstated: None,
        }],
        regions: vec![Region::new(region.clone(), body, vec![shell.clone()])],
        shells: vec![Shell::new(shell.clone(), region)],
        faces: vec![Face {
            id: face.clone(),
            shell,
            surface: SurfaceId::mint(id("surface")).unwrap(),
            sense: Sense::Forward,
            loops: FaceLoops::unspecified(vec![LoopId::mint(id("loop")).unwrap()]),
            name: None,
            color: None,
            tolerance: None,
        }],
        ..Topology::default()
    }
}

/// Adds the outline of `text` to `state`, one edge per side of `rings`, and
/// the sketch links of the edges to `records`. `copy` names the edges.
fn draw(
    state: &mut Topology,
    records: &mut Records,
    (record, base): (u32, u64),
    copy: &str,
    rings: &[Vec<Side>],
) {
    let mut number = i64::try_from(base).unwrap() + 1;
    for ring in rings {
        let key = |at: usize| {
            format!(
                "{copy}-{record}-{}",
                number + 3 * i64::try_from(at).unwrap()
            )
        };
        for (at, side) in ring.iter().enumerate() {
            let next = (at + 1) % ring.len();
            let from = match *side {
                Line(from) | Bend(from, _) => from,
            };
            let to = match ring[next] {
                Line(from) | Bend(from, _) => from,
            };
            let (start, end) = (model(from, 0.0), model(to, 0.0));
            let (geometry, range) = match *side {
                Line(_) => {
                    let along = end.vector_from(start);
                    let length = along.norm();
                    let line = LineCurve::try_new(start, along.scale(1.0 / length)).unwrap();
                    (SolvedCurveGeometry::Line(line), [0.0, length])
                }
                Bend(_, middle) => {
                    let points = vec![start, model(middle, 0.0), end];
                    let spline = NurbsCurve::new(
                        2,
                        vec![0.0, 0.0, 0.0, 1.0, 1.0, 1.0],
                        NurbsPoles3::Polynomial { points },
                        false,
                    );
                    (SolvedCurveGeometry::Nurbs(spline.unwrap()), [0.0, 1.0])
                }
            };
            let name = key(at);
            let edge = EdgeId::mint(id(format!("edge-{name}"))).unwrap();
            let curve = CurveId::mint(id(format!("curve-{name}"))).unwrap();
            let point = PointId::mint(id(format!("point-{name}"))).unwrap();
            let vertex = |at: usize| VertexId::mint(id(format!("vertex-{}", key(at)))).unwrap();
            state.points.push(Point::new(
                point.clone(),
                FinitePoint3::new(start).unwrap(),
                None,
            ));
            state.vertices.push(Vertex {
                id: vertex(at),
                point,
                tolerance: None,
            });
            state.curves.push(Curve {
                id: curve.clone(),
                geometry: CurveGeometry::Solved(geometry),
                parameter_range: None,
                source_object: None,
            });
            state.edges.push(Edge {
                id: edge.clone(),
                carrier: EdgeCarrier::new(Some(curve), Some(range)).unwrap(),
                ends: Some(EdgeEnds::new(vertex(at), vertex(next))),
                tolerance: None,
            });
            // The start cap and the side face each use the edge.
            for face in ["cap", "side"] {
                let coedge = CoedgeId::mint(id(format!("coedge-{face}-{name}"))).unwrap();
                state.coedges.push(Coedge {
                    id: coedge.clone(),
                    owner_loop: LoopId::mint(id("loop")).unwrap(),
                    edge: edge.clone(),
                    radial_next: coedge.clone(),
                    sense: Sense::Forward,
                    pcurves: Vec::new(),
                    use_curve: None,
                });
                records.sketch_curve_links.push(SketchCurveLink {
                    id: format!("f3d:brep:sketch-link#{face}-{name}"),
                    target: AttributeTarget::Coedge(coedge),
                    sketch_curve_id: number + 3 * i64::try_from(at).unwrap(),
                    ref_b: u64::from(record),
                    sense: None,
                    role: 1,
                    closure: 1,
                });
            }
        }
        number += 3 * i64::try_from(ring.len()).unwrap();
    }
    let coedges = state.coedges.iter().map(|coedge| coedge.id.clone());
    let ring = LoopRing::new(coedges.collect(), Vec::new()).unwrap();
    state.loops = vec![Loop {
        id: LoopId::mint(id("loop")).unwrap(),
        face: FaceId::mint(id("face")).unwrap(),
        boundary: LoopBoundary::Ring(ring),
    }];
}

fn text_record((record, base): (u32, u64), content: &str) -> SketchText {
    let mut text = crate::test_support::sketch_text::neutral_text_record();
    text.id = format!("f3d:Design/BulkStream.dat:sketch-text#{record}");
    text.record_index = record;
    text.base_id = Some(base);
    text.text = content.to_owned();
    text
}

fn text_entity(record: u32) -> SketchEntityId {
    SketchEntityId::mint(format!("f3d:model:sketch-entity#text-{record}")).unwrap()
}

fn feature_id(key: &str) -> FeatureId {
    FeatureId::mint(format!("f3d:model:feature#{key}")).unwrap()
}

fn feature(key: &str, operation: FeatureOperation) -> Feature {
    Feature {
        id: feature_id(key),
        name: None,
        suppressed: None,
        definition: FeatureDefinition {
            operation,
            assembly: None,
            refine: None,
            fuzzy_tolerance: None,
        },
        placement: None,
        component: None,
        driven_by: None,
        unstated: None,
        native_ref: None,
    }
}

fn extrude_of(targets: Vec<PickTarget>) -> FeatureOperation {
    let picks = targets
        .into_iter()
        .map(super::super::selections::picked)
        .collect();
    FeatureOperation::Extrude(Box::new(Extrude {
        profile: Selection {
            at: Anchor::Input,
            picks: Picks::Named(Members::new(picks).unwrap()),
            native: None,
        },
        loops: None,
        direction: None,
        origin: None,
        span: None,
        draft: None,
        fit: None,
        outside: None,
        sheet_cut: None,
        output: SolidOutput {
            body: None,
            boolean: None,
        },
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    }))
}

/// A sketch with texts, and the features after it.
struct Case {
    ir: CadIr,
    records: Records,
    scope: Scope,
}

impl Case {
    /// The timeline of the sketch, an Extrude of `texts`, and `later`. The
    /// state after each Extrude is the one that `states` gives for its key.
    fn new(
        texts: Vec<SketchText>,
        later: Vec<Feature>,
        records: Records,
        states: Vec<(&str, Topology)>,
    ) -> Self {
        let definition = crate::tree::file_root_id();
        let sketch = SketchId::mint(SKETCH).unwrap();
        let mut ir = CadIr::empty();
        let targets = texts
            .iter()
            .map(|text| PickTarget::SketchEntity(text_entity(text.record_index)))
            .collect();
        ir.design.features = vec![
            feature("sketch", FeatureOperation::Sketch(sketch.clone())),
            feature("extrude", extrude_of(targets)),
        ];
        ir.design.features.extend(later);
        ir.design.sketches.push(Sketch {
            id: sketch.clone(),
            owner: feature_id("sketch"),
            name: None,
            plane: SketchPlane::Placed(Box::new(Construction {
                inputs: Vec::new(),
                after: Vec::new(),
                solution: None,
                mode: None,
                resolved: Some(frame()),
                resolved_in: BTreeMap::new(),
            })),
            origin: None,
            solve: SketchSolve {
                state: None,
                status: EvaluationStatus::Current,
            },
            loops: Vec::new(),
            native_options: NativeOptions::new(),
            source_settings: NativeOptions::new(),
            native_ref: None,
        });
        ir.design.sketch_entities = texts
            .iter()
            .map(|text| SketchEntity {
                id: text_entity(text.record_index),
                sketch: sketch.clone(),
                definition: EntityDefinition::Defined {
                    form: Box::new(EntityForm::Native(cadmpeg_core::nonblank_literal!(
                        "f3d:text"
                    ))),
                    solved: None,
                },
                roles: Vec::new(),
                construction: Some(false),
                centerline: None,
                native: None,
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
                native_ref: Some(Identity::new(text.id.clone()).unwrap()),
            })
            .collect();
        ir.design.evaluations = states
            .into_iter()
            .map(|(after, records)| Evaluation {
                id: EvaluationId::mint(format!("f3d:eval:evaluation#{after}")).unwrap(),
                scope: definition.clone(),
                configuration: None,
                of: Evaluated::State(Position::After(Member::Feature(feature_id(after)))),
                status: EvaluationStatus::Current,
                content: Some(StateContent {
                    base: StateBase::Empty,
                    delta: StateDelta {
                        records,
                        ..StateDelta::default()
                    },
                }),
                native_ref: None,
            })
            .collect();
        let members = ir
            .design
            .features
            .iter()
            .map(|feature| Member::Feature(feature.id.clone()))
            .collect::<Vec<_>>();
        let timeline = ContainerId::mint("f3d:design:container#timeline").unwrap();
        ir.design.containers.push(Container::Ordered {
            id: timeline.clone(),
            name: None,
            kind: OrderedKind::Timeline,
            members: members.clone(),
            folders: Vec::new(),
            rollback: Some(Rollback::End),
            placement: None,
        });
        ir.design.scopes.push(DesignScope {
            definition: definition.clone(),
            roots: vec![timeline],
            active_configuration: None,
            active_arrangements: BTreeSet::new(),
            occurrences: BTreeMap::new(),
            current: Vec::new(),
            unproduced: BTreeSet::new(),
            unstated: None,
        });
        Self {
            ir,
            records: Records {
                sketch_texts: texts,
                ..records
            },
            scope: Scope::of_items(definition, members, BTreeMap::new()),
        }
    }

    /// The case of one text `content` with the outline `rings`.
    fn of(content: &str, rings: &[Vec<Side>]) -> Self {
        let (mut state, mut records) = (body(), Records::default());
        draw(&mut state, &mut records, FIRST, "a", rings);
        Self::new(
            vec![text_record(FIRST, content)],
            Vec::new(),
            records,
            vec![("extrude", state)],
        )
    }

    fn state(&mut self) -> &mut Topology {
        &mut self.ir.design.evaluations[0]
            .content
            .as_mut()
            .unwrap()
            .delta
            .records
    }

    fn run(&mut self) -> (Vec<Mark>, Vec<LossNote>) {
        let texts = gather(&self.ir, &self.records, &self.scope);
        let (mut marks, mut losses) = (Vec::new(), Vec::new());
        crate::test_support::with_decode_context(|ctx| {
            resolve(
                ctx,
                &mut self.ir,
                &self.scope,
                &texts,
                &mut marks,
                &mut losses,
            )
        })
        .unwrap();
        (marks, losses)
    }

    /// The targets of the profile of the feature `key`.
    fn targets(&self, key: &str) -> Vec<PickTarget> {
        let feature = self
            .ir
            .design
            .features
            .iter()
            .find(|feature| feature.id == feature_id(key))
            .unwrap();
        let FeatureOperation::Extrude(extrude) = &feature.definition.operation else {
            panic!("expected an Extrude")
        };
        named(extrude)
            .iter()
            .map(|pick| pick.target.clone())
            .collect()
    }

    /// Asserts that the text stays in the profile, with a loss that gives
    /// `reason`.
    fn refused(mut self, reason: &str) {
        let before = self.ir.clone();
        let (marks, losses) = self.run();
        assert_eq!(self.ir.design, before.design, "{reason}");
        assert!(marks.is_empty(), "{reason}");
        let [loss] = losses.as_slice() else {
            panic!("{reason}: expected one loss, got {losses:?}")
        };
        assert_eq!(
            loss.code,
            F3dLossCode::FeatureExtrudeTextOutlineUnstated.kind()
        );
        assert!(loss.message.contains(reason), "{reason}: {}", loss.message);
    }
}

fn numbers(uses: &[BoundaryUse], record: u32) -> Vec<(i64, bool)> {
    let head = format!("{}:outline-", text_entity(record));
    uses.iter()
        .map(|usage| {
            assert_eq!(usage.fragment, None);
            let number = usage.entity.as_str().strip_prefix(&head).unwrap();
            (number.parse().unwrap(), usage.reversed.unwrap())
        })
        .collect()
}

fn regions(targets: &[PickTarget]) -> Vec<&SketchRegion> {
    targets
        .iter()
        .map(|target| match target {
            PickTarget::SketchRegion { sketch, region } => {
                assert_eq!(sketch.as_str(), SKETCH);
                region
            }
            other => panic!("expected a region, got {other:?}"),
        })
        .collect()
}

#[test]
fn a_text_profile_names_the_regions_of_the_outline_after_the_extrude() {
    // The second letter has a counter, and its counter is an island.
    let mut case = Case::of(
        "I O",
        &[
            square(0.0, 1.0),
            square(10.0, 9.0),
            square(12.0, 5.0),
            square(14.0, 1.0),
        ],
    );
    let (marks, losses) = case.run();
    let targets = case.targets("extrude");
    let regions = regions(&targets);
    let [letter, ring, island] = regions.as_slice() else {
        panic!("expected three regions, got {regions:?}")
    };
    let forward = |first: i64| (0..4).map(|at| (first + 3 * at, false)).collect::<Vec<_>>();
    assert_eq!(numbers(&letter.outer, FIRST.0), forward(101));
    assert!(letter.holes.is_empty());
    assert_eq!(numbers(&ring.outer, FIRST.0), forward(113));
    let [hole] = ring.holes.as_slice() else {
        panic!("expected one hole, got {:?}", ring.holes)
    };
    assert_eq!(
        numbers(hole, FIRST.0),
        [(134, true), (131, true), (128, true), (125, true)]
    );
    assert_eq!(numbers(&island.outer, FIRST.0), forward(137));

    // The text stays in the sketch, and each curve has sketch coordinates.
    let entities = &case.ir.design.sketch_entities;
    assert_eq!(entities.len(), 17);
    assert_eq!(entities[0].id, text_entity(FIRST.0));
    assert_eq!(entities[1].construction, Some(false));
    let EntityDefinition::Free(PlanarCurve::Line { start, end }) = &entities[5].definition else {
        panic!("expected a line, got {:?}", entities[5].definition)
    };
    assert!((start.u - 10.0).abs() < 1.0e-9 && (start.v - 10.0).abs() < 1.0e-9);
    assert!((end.u - 19.0).abs() < 1.0e-9 && (end.v - 10.0).abs() < 1.0e-9);

    let [loss] = losses.as_slice() else {
        panic!("expected one loss, got {losses:?}")
    };
    assert_eq!(
        loss.code,
        F3dLossCode::FeatureExtrudeTextOutlineAsCurves.kind()
    );
    assert_eq!(
        marks,
        [Mark {
            feature: feature_id("extrude"),
            field: "value.profile".to_owned(),
            exactness: Exactness::Inferred,
        }]
    );
}

#[test]
fn a_spline_of_an_outline_keeps_its_poles_and_its_direction() {
    let ring = vec![Line([0.0, 0.0]), Bend([4.0, 0.0], [2.0, 6.0])];
    let mut case = Case::of("D", &[ring]);
    // The edge of the spline runs against its curve.
    let Some(CurveGeometry::Solved(SolvedCurveGeometry::Nurbs(spline))) = case
        .state()
        .curves
        .get_mut(1)
        .map(|curve| &mut curve.geometry)
    else {
        panic!("expected a spline")
    };
    let points = [[0.0, 0.0], [2.0, 6.0], [4.0, 0.0]].map(|at| model(at, 0.0));
    *spline = NurbsCurve::new(
        2,
        vec![0.0, 0.0, 0.0, 1.0, 1.0, 1.0],
        NurbsPoles3::Polynomial {
            points: points.to_vec(),
        },
        false,
    )
    .unwrap();
    case.run();
    let targets = case.targets("extrude");
    let regions = regions(&targets);
    assert_eq!(regions.len(), 1);
    assert_eq!(
        numbers(&regions[0].outer, FIRST.0),
        [(101, false), (104, true)]
    );
    let EntityDefinition::Free(PlanarCurve::Nurbs(spline)) =
        &case.ir.design.sketch_entities[2].definition
    else {
        panic!("expected a spline")
    };
    assert_eq!(spline.degree(), 2);
    let poles = spline.control_points();
    for (pole, expected) in poles.iter().zip([[0.0, 0.0], [2.0, 6.0], [4.0, 0.0]]) {
        assert!((pole.u - expected[0]).abs() < 1.0e-9 && (pole.v - expected[1]).abs() < 1.0e-9);
    }
}

#[test]
fn an_outline_that_the_state_does_not_hold_whole_is_refused() {
    let two = [square(0.0, 1.0), square(5.0, 1.0)];
    let without = |numbers: std::ops::Range<i64>| {
        let mut case = Case::of("LI", &two);
        case.records
            .sketch_curve_links
            .retain(|link| !numbers.contains(&link.sketch_curve_id));
        case
    };
    // The first letter is not in the state, then a curve of a letter.
    without(101..113).refused("lacks a curve of the outline");
    without(104..105).refused("lacks a curve of the outline");
    // The last letter is not in the state.
    without(113..125).refused("fewer letters than the text");
    // The last curve of the last letter is not in the state.
    without(122..123).refused("separate closed rings");
    without(0..1000).refused("no sketch link names the text");

    let mut case = Case::of("LI", &two);
    case.state().coedges.clear();
    case.refused("holds no curve of the outline");
}

#[test]
fn letters_that_touch_are_refused() {
    let mut case = Case::of("LI", &[square(0.0, 1.0), square(1.0, 1.0)]);
    let state = case.state();
    let shared = state.edges[2].ends.as_ref().unwrap().start.clone();
    let replaced = state.edges[4].ends.as_ref().unwrap().start.clone();
    for edge in &mut state.edges {
        let ends = edge.ends.as_mut().unwrap();
        for end in [&mut ends.start, &mut ends.end] {
            if *end == replaced {
                *end = shared.clone();
            }
        }
    }
    case.refused("separate closed rings");
}

#[test]
fn a_letter_that_a_cut_divides_is_refused() {
    let ring = vec![Line([0.0, 0.0]), Bend([4.0, 0.0], [2.0, 6.0])];
    let mut case = Case::of("D", &[ring]);
    let carrier = case.state().curves[1].id.clone();
    case.state().edges[1].carrier = EdgeCarrier::new(Some(carrier), Some([0.0, 0.5])).unwrap();
    case.refused("uses a spline in part");
}

#[test]
fn an_outline_off_the_sketch_plane_is_refused() {
    let mut case = Case::of("I", &[square(0.0, 1.0)]);
    for (point, at) in
        case.state()
            .points
            .iter_mut()
            .zip([[0.0, 0.0], [1.0, 0.0], [1.0, 1.0], [0.0, 1.0]])
    {
        *point = Point::new(
            point.id.clone(),
            FinitePoint3::new(model(at, 0.5)).unwrap(),
            None,
        );
    }
    for curve in &mut case.state().curves {
        let CurveGeometry::Solved(SolvedCurveGeometry::Line(line)) = &mut curve.geometry else {
            panic!("expected a line")
        };
        let origin = line.origin().get();
        let raised = Point3::new(origin.x + 0.5, origin.y, origin.z);
        *line = LineCurve::new(FinitePoint3::new(raised).unwrap(), line.direction());
    }
    case.refused("not in the plane of its sketch");
}

#[test]
fn an_outline_in_other_coordinates_than_its_sketch_is_refused() {
    let one = || Case::of("I", &[square(0.0, 1.0)]);
    let mut case = one();
    case.state().bodies[0].transform = Transform::affine([
        [1.0, 0.0, 0.0, 0.0],
        [0.0, 1.0, 0.0, 4.0],
        [0.0, 0.0, 1.0, 0.0],
    ]);
    case.refused("a placement moves the body");

    let part = ProductDefinitionId::mint("f3d:model:component#part").unwrap();
    let mut case = one();
    case.ir.design.features[1].component = Some(part.clone());
    case.refused("different components");

    let mut case = one();
    let mut definition = ProductDefinition::root(part, ExternalDocument::default());
    definition.bodies = vec![BodyId::mint(id("body")).unwrap()];
    case.ir.model.product_definitions.push(definition);
    case.refused("a body of another component");
}

#[test]
fn a_text_that_no_one_record_proves_is_refused() {
    let mut case = Case::of("I", &[square(0.0, 1.0)]);
    case.records.sketch_texts[0].base_id = None;
    case.refused("no base number");

    // Two Design streams of one document each hold a text of the index.
    let mut case = Case::of("I", &[square(0.0, 1.0)]);
    let mut twin = text_record(FIRST, "I");
    twin.id = format!("f3d:Other/BulkStream.dat:sketch-text#{}", FIRST.0);
    case.records.sketch_texts.push(twin);
    case.refused("several texts of the document");

    // The links are of another document.
    let mut case = Case::of("I", &[square(0.0, 1.0)]);
    for link in &mut case.records.sketch_curve_links {
        link.id = link.id.replace("f3d:brep", "f3d:part.f3d@brep");
    }
    case.refused("no sketch link names the text");
}

#[test]
fn a_sketch_that_another_feature_takes_whole_gets_no_curves() {
    let mut case = Case::of("I", &[square(0.0, 1.0)]);
    let whole = PickTarget::Sketch(SketchId::mint(SKETCH).unwrap());
    case.ir
        .design
        .features
        .push(feature("other", extrude_of(vec![whole])));
    case.refused("takes the whole sketch");
}

#[test]
fn each_text_of_a_profile_is_read_from_its_own_links() {
    let (mut state, mut records) = (body(), Records::default());
    draw(&mut state, &mut records, FIRST, "a", &[square(0.0, 1.0)]);
    draw(&mut state, &mut records, SECOND, "a", &[square(5.0, 1.0)]);
    // The state holds one letter of the two of the second text.
    let mut case = Case::new(
        vec![text_record(FIRST, "I"), text_record(SECOND, "II")],
        Vec::new(),
        records,
        vec![("extrude", state)],
    );
    let (_, losses) = case.run();
    let targets = case.targets("extrude");
    let texts = targets
        .iter()
        .filter(|target| matches!(target, PickTarget::SketchEntity(_)))
        .collect::<Vec<_>>();
    assert_eq!(texts, [&PickTarget::SketchEntity(text_entity(SECOND.0))]);
    let outlined = targets
        .iter()
        .filter_map(|target| match target {
            PickTarget::SketchRegion { region, .. } => Some(numbers(&region.outer, FIRST.0).len()),
            _ => None,
        })
        .collect::<Vec<_>>();
    assert_eq!(outlined, [4]);
    let codes = losses.iter().map(|loss| loss.code.clone());
    assert_eq!(
        codes.collect::<Vec<_>>(),
        [
            F3dLossCode::FeatureExtrudeTextOutlineAsCurves.kind(),
            F3dLossCode::FeatureExtrudeTextOutlineUnstated.kind(),
        ]
    );
}

#[test]
fn a_second_extrude_of_a_text_takes_the_outline_of_the_first() {
    let (mut first, mut records) = (body(), Records::default());
    draw(&mut first, &mut records, FIRST, "a", &[square(0.0, 1.0)]);
    // The second Extrude adds its own edges for the same curves.
    let mut second = first.clone();
    draw(&mut second, &mut records, FIRST, "b", &[square(0.0, 1.0)]);
    let text = PickTarget::SketchEntity(text_entity(FIRST.0));
    let mut case = Case::new(
        vec![text_record(FIRST, "I")],
        vec![feature("again", extrude_of(vec![text]))],
        records,
        vec![("extrude", first), ("again", second)],
    );
    let (marks, losses) = case.run();
    assert_eq!(case.targets("again"), case.targets("extrude"));
    assert_eq!(regions(&case.targets("again")).len(), 1);
    assert_eq!(case.ir.design.sketch_entities.len(), 5);
    assert_eq!(marks.len(), 2);
    let code = F3dLossCode::FeatureExtrudeTextOutlineAsCurves.kind();
    assert_eq!(losses.len(), 2);
    assert!(losses.iter().all(|loss| loss.code == code));
}

#[test]
fn an_extrude_without_its_own_state_takes_the_current_state_only_if_it_is_the_same() {
    let last = |operation: FeatureOperation| {
        let (mut state, mut records) = (body(), Records::default());
        draw(&mut state, &mut records, FIRST, "a", &[square(0.0, 1.0)]);
        let mut case = Case::new(
            vec![text_record(FIRST, "I")],
            vec![feature("later", operation)],
            records,
            Vec::new(),
        );
        case.ir.design.scopes[0].current = vec![CurrentState {
            at: Position::After(Member::Feature(feature_id("later"))),
            bodies: vec![BodyId::mint(id("body")).unwrap()],
            poses: BTreeMap::new(),
            status: EvaluationStatus::Current,
            native_ref: None,
        }];
        case.ir.geometry = state;
        case
    };
    let empty = SketchId::mint("f3d:model:sketch#later").unwrap();
    let mut case = last(FeatureOperation::Sketch(empty));
    case.run();
    assert_eq!(regions(&case.targets("extrude")).len(), 1);

    last(FeatureOperation::unresolved(OperationFamily::Fillet))
        .refused("no stored state follows the Extrude");
}

#[test]
fn a_piece_of_a_curve_and_a_pick_within_a_sketch_are_told_apart() {
    let sketches = |value: Value| {
        let mut divided = BTreeSet::new();
        divided_sketches(&value, None, &mut divided);
        divided.into_iter().collect::<Vec<_>>()
    };
    let region = |usage: Value| {
        cadmpeg_core::json!({
            "kind": "sketch_region",
            "value": { "sketch": "a", "region": { "outer": [usage], "holes": [] } }
        })
    };
    assert_eq!(
        sketches(region(
            cadmpeg_core::json!({ "entity": "e", "fragment": { "index": 0, "count": 2 } })
        )),
        ["a"]
    );
    assert!(sketches(region(cadmpeg_core::json!({ "entity": "e" }))).is_empty());
    let sketch = cadmpeg_core::json!({ "kind": "sketch", "value": "b" });
    assert_eq!(sketches(sketch.clone()), ["b"]);
    let within = cadmpeg_core::json!({ "kind": "native", "value": { "within": sketch } });
    assert!(sketches(within).is_empty());
}
