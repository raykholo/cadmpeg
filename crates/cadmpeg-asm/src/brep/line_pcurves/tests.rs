// SPDX-License-Identifier: Apache-2.0
//! Tests for line pcurves that tolerant coedges use past their knots.

use super::restate_line_pcurves;
use crate::brep::{decode_with_purpose, id, AsmBrep, DecodePurpose};
use crate::ids::IdFormat;
use crate::sab::{Record, Token};
use cadmpeg_ir::geometry::pcurve::PcurveGeometry;
use cadmpeg_ir::ids::CoedgeId;

const FORMAT: IdFormat = crate::asm_format!("f3d");

/// The pcurve every face of [`line_pcurve_uses`] shares.
const LINE_PCURVE: i64 = 1;

/// One tolerant or ordinary coedge on a plane face. Its edge runs between the
/// points of the pcurve line at `vertices`, and states `edge` as its interval.
struct LineUseFixture {
    stated: Option<[f64; 2]>,
    edge: [f64; 2],
    vertices: [f64; 2],
}

/// Decode faces that share one line pcurve. The pcurve has poles (0, 0) and
/// (1, 0) on the plane z = 0, so its point at `t` is (t, 0, 0) in native units.
/// Return the pcurve knots and the range of each coedge use, in `uses` order.
fn line_pcurve_uses(
    knots: [f64; 2],
    reversed: bool,
    uses: &[LineUseFixture],
) -> (Vec<f64>, Vec<[f64; 2]>) {
    knots_and_ranges(&decoded_line_uses(knots, reversed, uses), uses.len())
}

/// The coedge of use `ordinal`.
fn coedge_id(ordinal: usize) -> CoedgeId {
    let index = 12 + 10 * i64::try_from(ordinal).expect("test value fits");
    CoedgeId::mint(id(FORMAT, index).as_str()).expect("identity grammar")
}

/// The knots of the shared pcurve and the range of each of `uses` coedges.
fn knots_and_ranges(brep: &AsmBrep, uses: usize) -> (Vec<f64>, Vec<[f64; 2]>) {
    let [pcurve] = brep.pcurves.as_slice() else {
        panic!("the faces share one pcurve");
    };
    let PcurveGeometry::Nurbs { nurbs } = &pcurve.geometry else {
        panic!("an inline pcurve is a NURBS");
    };
    let ranges = (0..uses)
        .map(|ordinal| {
            let coedge = coedge_id(ordinal);
            brep.coedges
                .iter()
                .find(|candidate| candidate.id == coedge)
                .expect("coedge record decodes")
                .pcurves[0]
                .parameter_range
                .expect("the use holds a range")
                .endpoints()
        })
        .collect();
    (nurbs.knots().to_vec(), ranges)
}

fn decoded_line_uses(knots: [f64; 2], reversed: bool, uses: &[LineUseFixture]) -> AsmBrep {
    let record = |index: i64, name: &str, tokens: Vec<Token>| Record {
        index: usize::try_from(index).expect("test value fits"),
        name: name.into(),
        tokens: tokens.into(),
        offset: 0,
        len: 0,
    };
    let head = || vec![Token::Ref(-1), Token::Long(-1), Token::Ref(-1)];
    let then = |tail: Vec<Token>| {
        let mut tokens = head();
        tokens.extend(tail);
        tokens
    };
    // Knots are stored in order; the poles give (t, 0) at every knot.
    let mut pcurve = then(vec![
        Token::Long(0),
        if reversed { Token::True } else { Token::False },
        Token::SubtypeOpen,
        Token::Ident("exp_par_cur".into()),
        Token::Ident("nubs".into()),
        Token::Long(1),
        Token::Enum(0),
        Token::Long(2),
        Token::Double(knots[0]),
        Token::Long(1),
        Token::Double(knots[1]),
        Token::Long(1),
    ]);
    pcurve.extend([knots[0], 0.0, knots[1], 0.0].map(Token::Double));
    pcurve.push(Token::SubtypeClose);
    let mut records = vec![
        record(
            0,
            "plane-surface",
            then(vec![
                Token::Position([0.0, 0.0, 0.0]),
                Token::Vector3([0.0, 0.0, 1.0]),
                Token::Vector3([1.0, 0.0, 0.0]),
                Token::False,
                Token::False,
                Token::False,
                Token::False,
                Token::False,
            ]),
        ),
        record(LINE_PCURVE, "pcurve", pcurve),
    ];
    for (ordinal, line_use) in uses.iter().enumerate() {
        let base = 10 + 10 * i64::try_from(ordinal).expect("test value fits");
        let [face, lp, coedge, edge, start, end, start_point, end_point, curve] =
            std::array::from_fn(|offset| base + i64::try_from(offset).expect("test value fits"));
        records.push(record(
            face,
            "face",
            then(vec![
                Token::Ref(-1),
                Token::Ref(lp),
                Token::Ref(999),
                Token::Ref(-1),
                Token::Ref(0),
                Token::False,
                Token::False,
            ]),
        ));
        records.push(record(
            lp,
            "loop",
            then(vec![Token::Ref(-1), Token::Ref(coedge), Token::Ref(face)]),
        ));
        let mut fields = then(vec![
            Token::Ref(coedge),
            Token::Ref(coedge),
            Token::Ref(-1),
            Token::Ref(edge),
            Token::False,
            Token::Ref(lp),
            Token::Ref(LINE_PCURVE),
        ]);
        if let Some(stated) = line_use.stated {
            fields.extend(stated.map(Token::Double));
        }
        records.push(record(
            coedge,
            if line_use.stated.is_some() {
                "tcoedge-coedge"
            } else {
                "coedge"
            },
            fields,
        ));
        records.push(record(
            edge,
            "edge",
            then(vec![
                Token::Ref(start),
                Token::Double(line_use.edge[0]),
                Token::Ref(end),
                Token::Double(line_use.edge[1]),
                Token::Ref(coedge),
                Token::Ref(curve),
                Token::False,
            ]),
        ));
        for (vertex, point, side) in [(start, start_point, 0), (end, end_point, 1)] {
            records.push(record(
                vertex,
                "vertex",
                then(vec![Token::Ref(edge), Token::Long(side), Token::Ref(point)]),
            ));
            let at = line_use.vertices[usize::try_from(side).expect("test value fits")];
            records.push(record(
                point,
                "point",
                then(vec![Token::Position([at, 0.0, 0.0])]),
            ));
        }
        records.push(record(
            curve,
            "straight-curve",
            then(vec![
                Token::Position([0.0, 0.0, 0.0]),
                Token::Vector3([1.0, 0.0, 0.0]),
            ]),
        ));
    }
    let mut bytes = Vec::from(&b"ASM BinaryFile4"[..]);
    for word in [22500u32, 0, 2, 0] {
        bytes.extend_from_slice(&word.to_le_bytes());
    }
    let arena = cadmpeg_core::decode::DecodeArena::new();
    let (ctx, _) = cadmpeg_core::decode::DecodeContext::from_root_bytes(
        &bytes,
        &arena,
        &cadmpeg_core::decode::DecodePolicy::service(),
    )
    .expect("fixture is within the service input limit");
    decode_with_purpose(
        &ctx,
        &records,
        &bytes,
        "BREP.line-pcurve.smbh",
        FORMAT,
        DecodePurpose::Model,
    )
    .expect("the line pcurve fixture decodes")
}

fn tolerant(stated: [f64; 2], vertices: [f64; 2]) -> LineUseFixture {
    LineUseFixture {
        stated: Some(stated),
        edge: vertices,
        vertices,
    }
}

#[test]
fn a_line_pcurve_reaches_the_vertices_past_its_knots() {
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[tolerant([2.0, 3.0], [2.0, 3.0])]);
    assert_eq!(knots, [0.0, 0.0, 3.0, 3.0]);
    assert_eq!(ranges, [[2.0, 3.0]]);
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], true, &[tolerant([2.0, 3.0], [-3.0, -2.0])]);
    assert_eq!(knots, [-3.0, -3.0, 1.0, 1.0]);
    assert_eq!(ranges, [[-3.0, -2.0]]);
}

#[test]
fn a_line_pcurve_stays_when_its_held_interval_meets_the_vertices() {
    // The vertices are at the poles; the stated interval is elsewhere.
    let fixture = LineUseFixture {
        stated: Some([2.0, 3.0]),
        edge: [2.0, 3.0],
        vertices: [0.0, 1.0],
    };
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[fixture]);
    assert_eq!(knots, [0.0, 0.0, 1.0, 1.0]);
    assert_eq!(ranges, [[0.0, 1.0]]);
    // The stated sign leaves the span and the negated one lies inside it.
    let fixture = LineUseFixture {
        stated: Some([2.0, 3.0]),
        edge: [2.0, 3.0],
        vertices: [-3.0, -2.0],
    };
    let (knots, ranges) = line_pcurve_uses([-3.0, -2.0], false, &[fixture]);
    assert_eq!(knots, [-3.0, -3.0, -2.0, -2.0]);
    // The negated edge interval, in the order of the edge ends.
    assert_eq!(ranges, [[-2.0, -3.0]]);
}

#[test]
fn a_symmetric_interval_takes_its_direction_from_the_vertices() {
    for vertices in [[-3.0, 3.0], [3.0, -3.0]] {
        let fixture = LineUseFixture {
            stated: Some([-3.0, 3.0]),
            edge: [-3.0, 3.0],
            vertices,
        };
        let (knots, ranges) = line_pcurve_uses([0.0, 1.0], true, &[fixture]);
        assert_eq!(knots, [-3.0, -3.0, 3.0, 3.0]);
        assert_eq!(ranges, [vertices]);
    }
}

#[test]
fn a_shared_line_pcurve_spans_every_use_in_both_walk_orders() {
    let outside = || tolerant([2.0, 3.0], [2.0, 3.0]);
    let ordinary = || LineUseFixture {
        stated: None,
        edge: [0.0, 1.0],
        vertices: [0.0, 1.0],
    };
    let below = || tolerant([-2.0, -1.0], [-2.0, -1.0]);

    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[outside(), ordinary()]);
    assert_eq!(knots, [0.0, 0.0, 3.0, 3.0]);
    assert_eq!(ranges, [[2.0, 3.0], [0.0, 1.0]]);
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[ordinary(), outside()]);
    assert_eq!(knots, [0.0, 0.0, 3.0, 3.0]);
    assert_eq!(ranges, [[0.0, 1.0], [2.0, 3.0]]);

    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[outside(), below()]);
    assert_eq!(knots, [-2.0, -2.0, 3.0, 3.0]);
    assert_eq!(ranges, [[2.0, 3.0], [-2.0, -1.0]]);
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[below(), outside()]);
    assert_eq!(knots, [-2.0, -2.0, 3.0, 3.0]);
    assert_eq!(ranges, [[-2.0, -1.0], [2.0, 3.0]]);
}

#[test]
fn a_line_pcurve_stays_when_neither_interval_meets_the_vertices() {
    let fixture = LineUseFixture {
        stated: Some([2.0, 3.0]),
        edge: [2.0, 3.0],
        vertices: [5.0, 6.0],
    };
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[fixture]);
    assert_eq!(knots, [0.0, 0.0, 1.0, 1.0]);
    assert_eq!(ranges, [[0.0, 1.0]]);
}

#[test]
fn a_line_pcurve_stays_when_both_orders_meet_the_vertices() {
    // Both ends of the edge are at one point, and the stated interval is
    // shorter than the allowance, so no vertex gives its direction.
    let fixture = LineUseFixture {
        stated: Some([2.0, 2.0005]),
        edge: [2.0, 2.0005],
        vertices: [2.0, 2.0],
    };
    let (knots, ranges) = line_pcurve_uses([0.0, 1.0], false, &[fixture]);
    assert_eq!(knots, [0.0, 0.0, 1.0, 1.0]);
    assert_eq!(ranges, [[0.0, 1.0]]);
}

#[test]
fn a_shared_line_pcurve_keeps_its_span_for_a_use_without_a_range() {
    let moved = || LineUseFixture {
        stated: None,
        edge: [2.0, 3.0],
        vertices: [2.0, 3.0],
    };
    let ordinary = || LineUseFixture {
        stated: None,
        edge: [0.0, 1.0],
        vertices: [0.0, 1.0],
    };
    let stated = [(coedge_id(0), [2.0, 3.0])];
    let arena = cadmpeg_core::decode::DecodeArena::new();
    let (ctx, _) = cadmpeg_core::decode::DecodeContext::from_root_bytes(
        &[],
        &arena,
        &cadmpeg_core::decode::DecodePolicy::service(),
    )
    .expect("test decode context");

    let mut brep = decoded_line_uses([0.0, 1.0], false, &[moved(), ordinary()]);
    let whole = brep
        .coedges
        .iter_mut()
        .find(|coedge| coedge.id == coedge_id(1))
        .expect("coedge record decodes");
    whole.pcurves[0].parameter_range = None;
    let before = brep.pcurves.clone();
    restate_line_pcurves(&ctx, &mut brep, &stated, None).expect("the pass runs");
    assert_eq!(brep.pcurves, before);

    // With a range on the other use, the same interval applies.
    let mut brep = decoded_line_uses([0.0, 1.0], false, &[moved(), ordinary()]);
    restate_line_pcurves(&ctx, &mut brep, &stated, None).expect("the pass runs");
    let (knots, ranges) = knots_and_ranges(&brep, 2);
    assert_eq!(knots, [0.0, 0.0, 3.0, 3.0]);
    assert_eq!(ranges, [[2.0, 3.0], [0.0, 1.0]]);
}
