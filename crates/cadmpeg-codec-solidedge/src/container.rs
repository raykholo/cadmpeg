// SPDX-License-Identifier: Apache-2.0
//! Solid Edge compound directory access.

use cadmpeg_container::compound::{
    CompoundClassId, CompoundEntry, CompoundPrefixProbe, CompoundSnapshot,
};
use cadmpeg_core::container::ContainerRole;
use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::codec::Confidence;
use cadmpeg_ir::{ContainerKind, ContainerSummary};
use cadmpeg_parasolid::records::node_type;
use cadmpeg_parasolid::records::primary::Node;

use std::collections::BTreeMap;

use crate::dialect;
use crate::loss::SolidEdgeLossCode;

/// Root entries that identify a Solid Edge document.
const SITES_LIST: &str = "JSitesList";
const PSM_ROOTS: &str = "PSMroots";
/// Root entries that identify a family-of-assemblies document.
const FAMILY_INFO: &str = "FamilyInfo";
const FAMILY_PUBLISH: &str = "FOAPublishData";

/// Root storage classes of part, sheet-metal, and assembly documents.
const DOCUMENT_CLASSES: [CompoundClassId; 3] = [
    CompoundClassId::from_guid(
        0x23c5_2e80,
        0x4698,
        0x11ce,
        [0xb3, 0x07, 0x08, 0x00, 0x36, 0x3a, 0x1e, 0x02],
    ),
    CompoundClassId::from_guid(
        0xdd85_22e0,
        0x2375,
        0x11d0,
        [0xac, 0x05, 0x08, 0x00, 0x36, 0xfd, 0x18, 0x02],
    ),
    CompoundClassId::from_guid(
        0x00c6_bf00,
        0x483b,
        0x11ce,
        [0x95, 0x1a, 0x08, 0x00, 0x36, 0x01, 0xbe, 0x52],
    ),
];
/// Root storage class of a family-of-assemblies document.
const FAMILY_CLASS: CompoundClassId = CompoundClassId::from_guid(
    0x04d6_13a0,
    0xa322,
    0x40b5,
    [0xa2, 0xa4, 0x36, 0xca, 0x0d, 0xe6, 0xf5, 0xd9],
);

fn evidence<'a>(paths: impl IntoIterator<Item = &'a str>, class: CompoundClassId) -> bool {
    let (mut sites, mut roots, mut info, mut publish) = (false, false, false, false);
    for path in paths {
        sites |= path.eq_ignore_ascii_case(SITES_LIST);
        roots |= path.eq_ignore_ascii_case(PSM_ROOTS);
        info |= path.eq_ignore_ascii_case(FAMILY_INFO);
        publish |= path.eq_ignore_ascii_case(FAMILY_PUBLISH);
    }
    (sites && roots && DOCUMENT_CLASSES.contains(&class))
        || (info && publish && class == FAMILY_CLASS)
}

pub(crate) fn detect(ctx: &DecodeContext<'_>, prefix: View<'_>) -> Result<Confidence, CodecError> {
    Ok(match CompoundPrefixProbe::inspect(ctx, prefix)? {
        CompoundPrefixProbe::DirectoryEvidence { paths, root_class }
            if evidence(paths.iter().map(String::as_str), root_class) =>
        {
            Confidence::High
        }
        _ => Confidence::No,
    })
}

pub(crate) fn open<'a>(
    ctx: &DecodeContext<'a>,
    root: View<'a>,
) -> Result<CompoundSnapshot<'a>, CodecError> {
    let snapshot = CompoundSnapshot::new(ctx, root)?;
    if !evidence(
        snapshot.entries().iter().map(CompoundEntry::path),
        snapshot.root_class(),
    ) {
        return Err(CodecError::WrongFormat(
            "Solid Edge directory signature or root class is absent".into(),
        ));
    }
    Ok(snapshot)
}

pub(crate) fn summary(
    ctx: &DecodeContext<'_>,
    root: View<'_>,
) -> Result<ContainerSummary, CodecError> {
    let snapshot = open(ctx, root)?;
    let losses = snapshot
        .deviations()
        .map(|deviation| SolidEdgeLossCode::ContainerNoncanonical.note(deviation.description()))
        .collect();
    Ok(ContainerSummary::classified(
        dialect::layers(),
        ContainerKind::Cfb,
        snapshot.container_entries(|entry| match entry {
            CompoundEntry::Storage(_) => ContainerRole::Storage,
            CompoundEntry::Stream(_) => ContainerRole::Stream,
        }),
        losses,
        structure(ctx, &snapshot)?,
    ))
}

fn structure(
    ctx: &DecodeContext<'_>,
    snapshot: &CompoundSnapshot<'_>,
) -> Result<Vec<String>, CodecError> {
    let mut notes = Vec::new();
    for entry in snapshot.entries() {
        let CompoundEntry::Stream(entry) = entry else {
            continue;
        };
        if !crate::partition::is_primary(entry.path()) {
            continue;
        }
        let source = snapshot.open(ctx, entry)?;
        let Ok(payload) = crate::partition::payload(source) else {
            continue;
        };
        let origin = payload.start() - source.start();
        let Some(records) = cadmpeg_parasolid::records::PrimaryRecords::read(payload.window())?
        else {
            continue;
        };
        let index: BTreeMap<u32, Node<'_>> =
            records.nodes().map(|node| (node.index(), node)).collect();
        for node in records.nodes() {
            let range = node.range();
            notes.push(format!(
                "structure partition {} {} {} {}",
                entry.path(),
                node.kind(),
                origin + range.start,
                range.len()
            ));
            if node.kind() == cadmpeg_parasolid::records::node_type::SWEPT_SURF {
                let state = match node.is_null("scale") {
                    Some(true) => 0,
                    Some(false) => 1,
                    None => 2,
                };
                let sweep = SweepStructure::of(&index, node);
                notes.push(format!(
                    "structure sweep {} {} {state} {} {} {} {}",
                    entry.path(),
                    origin + range.start,
                    sweep.signs,
                    sweep.section_kind,
                    sweep.pcurve_span.code(),
                    sweep.edge_span.code()
                ));
            }
        }
    }
    if let (Some(map_entry), Some(cluster_entry)) = (
        snapshot.stream(crate::psm::SPACE_MAP_STREAM),
        snapshot.stream("PSMcluster0"),
    ) {
        let map_bytes = snapshot.open(ctx, map_entry)?;
        let cluster_bytes = snapshot.open(ctx, cluster_entry)?;
        if let Some(map) = crate::psm::SpaceMap::parse(map_bytes.window()) {
            if let Some(cluster) = crate::psm::Cluster::parse(cluster_bytes.window(), &map) {
                for item in map.items() {
                    if let Some(object) = cluster.object(item.id) {
                        notes.push(format!(
                            "structure object PSMcluster0 {} {} {}",
                            object.form,
                            item.offset,
                            object.bytes.len()
                        ));
                    }
                }
            }
        }
    }
    Ok(notes)
}

/// Agreement of a stored parameter span with the displacement along the sweep.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u8)]
enum SpanAgreement {
    Differs = 0,
    Equal = 1,
    Absent = 2,
}

impl SpanAgreement {
    fn code(self) -> u8 {
        match self {
            Self::Differs => 0,
            Self::Equal => 1,
            Self::Absent => 2,
        }
    }
}

/// Structure flags of one swept surface: the sign bit of each sweep
/// component, the node type of its section, and whether the parameter spans
/// on its faces equal the displacement along the sweep.
#[derive(Debug, Clone, PartialEq, Eq)]
struct SweepStructure {
    signs: String,
    section_kind: u16,
    pcurve_span: SpanAgreement,
    edge_span: SpanAgreement,
}

const EPS_SWEEP_SPAN_M: f64 = 1.0e-9;

impl SweepStructure {
    fn of(index: &BTreeMap<u32, Node<'_>>, swept: Node<'_>) -> Self {
        let sweep = swept.vector("sweep");
        let signs = sweep.map_or_else(
            || "???".to_owned(),
            |sweep| {
                sweep
                    .iter()
                    .map(|value| if value.is_sign_negative() { '-' } else { '+' })
                    .collect()
            },
        );
        let section_kind = swept
            .pointer("section")
            .and_then(|at| index.get(&at))
            .map_or(0, Node::kind);
        let unit = sweep.and_then(|sweep| {
            let length = dot(sweep, sweep).sqrt();
            (length > 0.0).then(|| sweep.map(|value| value / length))
        });
        let mut along = Vec::new();
        let mut pcurve_v = Vec::new();
        let mut edge_span = SpanAgreement::Absent;
        for curve in face_curves(index, swept.index()) {
            match curve.kind() {
                node_type::SP_CURVE => pcurve_v.extend(pcurve_v_values(index, curve)),
                node_type::TRIMMED_CURVE => {
                    let (Some(unit), Some(start), Some(end), Some(p1), Some(p2)) = (
                        unit,
                        curve.vector("point_1"),
                        curve.vector("point_2"),
                        curve.real("parm_1"),
                        curve.real("parm_2"),
                    ) else {
                        continue;
                    };
                    let displacement = dot(sub(end, start), unit).abs();
                    let agrees = ((p2 - p1).abs() - displacement).abs() <= EPS_SWEEP_SPAN_M;
                    edge_span = match (edge_span, agrees) {
                        (SpanAgreement::Differs, _) | (_, false) => SpanAgreement::Differs,
                        _ => SpanAgreement::Equal,
                    };
                }
                _ => {}
            }
            if let (Some(unit), Some(centre)) = (unit, curve.vector("centre")) {
                along.push(dot(centre, unit));
            }
        }
        let pcurve_span = match (spread(&pcurve_v), spread(&along)) {
            (Some(span), Some(displacement)) if span > 0.0 => {
                if (span - displacement).abs() <= EPS_SWEEP_SPAN_M {
                    SpanAgreement::Equal
                } else {
                    SpanAgreement::Differs
                }
            }
            _ => SpanAgreement::Absent,
        };
        Self {
            signs,
            section_kind,
            pcurve_span,
            edge_span,
        }
    }
}

/// The edge and fin curves of every face on `surface`.
fn face_curves<'r>(index: &BTreeMap<u32, Node<'r>>, surface: u32) -> Vec<Node<'r>> {
    let mut curves = Vec::new();
    let mut seen = std::collections::BTreeSet::new();
    let mut add = |at: Option<u32>, curves: &mut Vec<Node<'r>>| {
        if let Some(node) = at
            .filter(|at| seen.insert(*at))
            .and_then(|at| index.get(&at))
        {
            curves.push(*node);
        }
    };
    for face in index
        .values()
        .filter(|node| node.kind() == node_type::FACE && node.pointer("surface") == Some(surface))
    {
        let mut visited_loops = std::collections::BTreeSet::new();
        let mut next_loop = face.pointer("loop");
        while let Some(loop_at) = next_loop.filter(|at| visited_loops.insert(*at)) {
            let Some(face_loop) = index.get(&loop_at) else {
                break;
            };
            let first = face_loop.pointer("halfedge");
            let mut visited_fins = std::collections::BTreeSet::new();
            let mut fin_at = first;
            while let Some(at) = fin_at.filter(|at| visited_fins.insert(*at)) {
                let Some(fin) = index.get(&at) else {
                    break;
                };
                add(fin.pointer("curve"), &mut curves);
                let edge_curve = fin
                    .pointer("edge")
                    .and_then(|edge| index.get(&edge))
                    .and_then(|edge| edge.pointer("curve"));
                add(edge_curve, &mut curves);
                fin_at = fin.pointer("forward");
            }
            next_loop = face_loop.pointer("next");
        }
    }
    curves
}

/// The surface `v` value of each control point of an `SP_CURVE`.
fn pcurve_v_values(index: &BTreeMap<u32, Node<'_>>, curve: Node<'_>) -> Vec<f64> {
    let nurbs = curve
        .pointer("b_curve")
        .and_then(|at| index.get(&at))
        .and_then(|b_curve| b_curve.pointer("nurbs"))
        .and_then(|at| index.get(&at));
    let Some(nurbs) = nurbs else {
        return Vec::new();
    };
    let (Some(dimension), Some(rational)) = (nurbs.short("vertex_dim"), nurbs.logical("rational"))
    else {
        return Vec::new();
    };
    let Some(vertices) = nurbs
        .pointer("bspline_vertices")
        .and_then(|at| index.get(&at))
        .and_then(|vertices| vertices.reals("vertices"))
    else {
        return Vec::new();
    };
    let dimension = usize::from(dimension);
    if dimension < 2 + usize::from(rational) {
        return Vec::new();
    }
    vertices
        .chunks_exact(dimension)
        .filter_map(|row| {
            if rational {
                let weight = row[dimension - 1];
                (weight.abs() > 0.0).then(|| row[1] / weight)
            } else {
                Some(row[1])
            }
        })
        .collect()
}

fn spread(values: &[f64]) -> Option<f64> {
    let low = values.iter().copied().reduce(f64::min)?;
    let high = values.iter().copied().reduce(f64::max)?;
    Some(high - low)
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a[0] * b[0] + a[1] * b[1] + a[2] * b[2]
}

fn sub(a: [f64; 3], b: [f64; 3]) -> [f64; 3] {
    [a[0] - b[0], a[1] - b[1], a[2] - b[2]]
}
