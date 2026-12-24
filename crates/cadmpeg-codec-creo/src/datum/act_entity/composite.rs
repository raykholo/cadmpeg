// SPDX-License-Identifier: Apache-2.0
//! Composite datum curves of `ActEntity` whose components are lines and arcs.

use std::fmt;

use cadmpeg_core::bytes::find_iter;

use super::{Cursor, CURVE_LABEL, MAX_DATUM_RECORDS};
use crate::psb;
use crate::vecmath::{add, cross, dot, scale, sub};

const ARC_LABEL: &[u8] = b"\xe0\x00entity(arc_z)\x00";
const COMPOSITE_TYPE: u32 = 41;
const ARC_TYPE: u8 = 15;
const CLOSED: u32 = 1;
/// Largest relative distance between the ends of two joined components, and
/// between an arc end and its circle.
const EPS_COMPONENT_END: f64 = 1.0e-9;

/// The shape of one component.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum ComponentShape {
    /// The line between the two stored ends.
    Line,
    /// The arc that runs from the first end by `sweep` about `axis`.
    Arc {
        center: [f64; 3],
        radius: f64,
        axis: [f64; 3],
        sweep: f64,
    },
}

/// One component curve of a composite.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Component {
    /// Entity identifier of the component.
    pub(crate) id: u32,
    /// Offset of the component record in the section.
    pub(crate) offset: usize,
    /// The stored `end1` and `end2`.
    pub(crate) ends: [[f64; 3]; 2],
    pub(crate) shape: ComponentShape,
    /// Whether the composite passes the component from `end1` to `end2`: the
    /// stored `flip` is 1 or omitted, not null.
    pub(crate) forward: bool,
}

/// One closed composite curve.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct CompositeCurve {
    /// Entity identifier of the composite.
    pub(crate) id: u32,
    /// Offset of the composite record in the section.
    pub(crate) offset: usize,
    /// The components in the order of the `comprefs` array.
    pub(crate) components: Vec<Component>,
}

/// What a composite record states that the read layout does not hold.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CompositeFault {
    /// The fields up to `attributes` have another order or count.
    Header,
    /// The composite does not state that it is closed.
    NotClosed,
    /// The record of this component is no line and no `arc_z` of the layout.
    Component(u32),
    /// The stored ends of this arc do not lie on its circle at its angles.
    ArcEnds(u32),
    /// The components do not join end to end in one closed run.
    Run,
    /// Another curve of the section has the identifier of this composite or of
    /// one of its components.
    RepeatedId,
}

impl fmt::Display for CompositeFault {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Header => formatter.write_str("its header has another field order or component count"),
            Self::NotClosed => formatter.write_str("its closed field is not 1"),
            Self::Component(id) => {
                write!(formatter, "component {id} is not a line or arc_z record")
            }
            Self::ArcEnds(id) => write!(formatter, "the ends of arc {id} are not on its circle"),
            Self::Run => formatter.write_str("its components do not join in one closed run"),
            Self::RepeatedId => formatter.write_str("a curve identifier occurs twice"),
        }
    }
}

/// A composite record that is not read, with its identifier where that is read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct UnreadComposite {
    pub(crate) id: Option<u32>,
    pub(crate) fault: CompositeFault,
}

/// The entries of a `comprefs` array and the cursor after the header.
struct Header<'a> {
    id: u32,
    components: Vec<u32>,
    closed: u32,
    rows: Cursor<'a>,
}

/// Read the composite curves of the named `entity_ptr(compcrv)` records.
pub(crate) fn named_composites(body: &[u8]) -> Vec<Result<CompositeCurve, UnreadComposite>> {
    find_iter(body, CURVE_LABEL)
        .map(|offset| named_composite(body, offset))
        .take(MAX_DATUM_RECORDS)
        .collect()
}

fn named_composite(
    body: &[u8],
    offset: usize,
) -> Result<CompositeCurve, UnreadComposite> {
    let header = named_header(body, offset).ok_or(UnreadComposite {
        id: None,
        fault: CompositeFault::Header,
    })?;
    composite(header, offset)
}

/// Read the positional composite rows of an `ActEntity` payload, in stored
/// order.
pub(crate) fn positional_composites(body: &[u8]) -> Vec<Result<CompositeCurve, UnreadComposite>> {
    find_iter(body, b"\xe3")
        .filter_map(|offset| Some(composite(positional_header(body, offset)?, offset)))
        .take(MAX_DATUM_RECORDS)
        .collect()
}

fn named_header(body: &[u8], offset: usize) -> Option<Header<'_>> {
    let mut cursor = Cursor::after_label(body, offset, CURVE_LABEL)?;
    cursor.expect(b"\xe3\xe0\x01id\0")?;
    let id = cursor.compact()?;
    cursor.expect(b"\xe0\x01type\0")?;
    (cursor.compact()? == COMPOSITE_TYPE).then_some(())?;
    cursor.expect(b"\xe0\x00gen_info\0")?;
    cursor.gen_info()?;
    cursor.expect(b"\xe0\x01always_1\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x00comprefs\0\xf8")?;
    let count = cursor.component_count()?;
    cursor.skip_class()?;
    cursor.expect(b"\xfb\xe2\xe0\x01component_ptr\0")?;
    let first = cursor.compact()?;
    cursor.expect(b"\xe0\x01component_flip\0")?;
    cursor.compact()?;
    cursor.expect(b"\xe0\x01copied\0")?;
    cursor.compact()?;
    let components = cursor.further_components(first, count)?;
    cursor.expect(b"\xe0\x01closed\0\xf2")?;
    let closed = cursor.compact()?;
    cursor.expect(b"\xe0\x01attributes\0")?;
    cursor.compact()?;
    Some(Header {
        id,
        components,
        closed,
        rows: cursor,
    })
}

fn positional_header(body: &[u8], offset: usize) -> Option<Header<'_>> {
    let mut cursor = Cursor { body, at: offset };
    cursor.expect(b"\xe3")?;
    cursor.skip_class()?;
    let id = cursor.compact()?;
    (cursor.compact()? == COMPOSITE_TYPE).then_some(())?;
    cursor.gen_info()?;
    cursor.skip_class()?;
    cursor.compact()?;
    cursor.expect(b"\xf8")?;
    let count = cursor.component_count()?;
    cursor.skip_class()?;
    cursor.expect(b"\xfb\xe2")?;
    cursor.skip_class()?;
    let first = cursor.compact()?;
    cursor.compact()?;
    cursor.compact()?;
    let components = cursor.further_components(first, count)?;
    cursor.expect(b"\xf2")?;
    cursor.skip_class()?;
    let closed = cursor.compact()?;
    cursor.compact()?;
    Some(Header {
        id,
        components,
        closed,
        rows: cursor,
    })
}

/// Read the component records, which stand in the reverse order of `comprefs`.
fn composite(header: Header<'_>, offset: usize) -> Result<CompositeCurve, UnreadComposite> {
    let Header {
        id,
        components: references,
        closed,
        mut rows,
    } = header;
    let unread = |fault| UnreadComposite {
        id: Some(id),
        fault,
    };
    if closed != CLOSED {
        return Err(unread(CompositeFault::NotClosed));
    }
    let mut components = Vec::new();
    for &reference in references.iter().rev() {
        let component = rows
            .component(reference)
            .ok_or_else(|| unread(CompositeFault::Component(reference)))?;
        if !component.ends_on_circle() {
            return Err(unread(CompositeFault::ArcEnds(reference)));
        }
        components.push(component);
    }
    components.reverse();
    if !closed_run(&components) {
        return Err(unread(CompositeFault::Run));
    }
    Ok(CompositeCurve {
        id,
        offset,
        components,
    })
}

/// Whether the components, each in its stored direction, join end to end in one
/// closed run.
fn closed_run(components: &[Component]) -> bool {
    let start = |component: &Component| component.ends[usize::from(!component.forward)];
    let end = |component: &Component| component.ends[usize::from(component.forward)];
    components
        .iter()
        .zip(components.iter().cycle().skip(1))
        .all(|(component, next)| same_point(end(component), start(next)))
}

fn same_point(left: [f64; 3], right: [f64; 3]) -> bool {
    left.into_iter().zip(right).all(|(left, right)| {
        (left - right).abs() <= EPS_COMPONENT_END * left.abs().max(right.abs()).max(1.0)
    })
}

impl Component {
    /// Whether an arc starts at `end1` and ends at `end2`.
    fn ends_on_circle(&self) -> bool {
        let ComponentShape::Arc {
            center,
            radius,
            axis,
            sweep,
        } = self.shape
        else {
            return true;
        };
        let [start, end] = self.ends;
        let radial = sub(start, center);
        let reached = add(
            center,
            add(
                scale(radial, sweep.cos()),
                scale(cross(axis, radial), sweep.sin()),
            ),
        );
        let near = |value: f64, expected: f64| {
            (value - expected).abs() <= EPS_COMPONENT_END * expected.abs().max(1.0)
        };
        sweep > 0.0
            && sweep <= std::f64::consts::TAU
            && radius > 0.0
            && near(dot(axis, axis), 1.0)
            && near(dot(axis, radial), 0.0)
            && near(dot(radial, radial).sqrt(), radius)
            && same_point(reached, end)
    }
}

impl Cursor<'_> {
    /// Pass a `gen_info` value: `e2`, an optional class reference, and one
    /// integer.
    fn gen_info(&mut self) -> Option<()> {
        self.expect(b"\xe2")?;
        if matches!(self.peek(), Some(0xf0 | 0xf1)) {
            self.at = self.at.checked_add(1)?;
        }
        self.skip_class()?;
        self.compact().map(drop)
    }

    fn component_count(&mut self) -> Option<usize> {
        let count = usize::try_from(self.compact()?).ok()?;
        (2..=MAX_DATUM_RECORDS).contains(&count).then_some(count)
    }

    /// The component identifiers of a `comprefs` array after its first entry.
    fn further_components(&mut self, first: u32, count: usize) -> Option<Vec<u32>> {
        let mut components = vec![first];
        while components.len() < count {
            if components.len() == 1 {
                self.expect(b"\xf1")?;
                self.skip_class()?;
            }
            self.expect(b"\xe2")?;
            components.push(self.compact()?);
            self.compact()?;
            self.compact()?;
        }
        Some(components)
    }

    /// The component record of entity `id`: a labelled or positional `arc_z`,
    /// or a positional line, which has no `type` field.
    fn component(&mut self, id: u32) -> Option<Component> {
        if self.peek() == Some(psb::token::NAMED_RECORD) {
            return self.named_arc(id);
        }
        if self.peek() == Some(0xf1) {
            self.expect(b"\xf1")?;
        }
        self.skip_class()?;
        let offset = self.at;
        self.expect(b"\xe3")?;
        (self.compact()? == id).then_some(())?;
        let arc = self.peek() == Some(ARC_TYPE);
        if arc {
            self.expect(&[ARC_TYPE])?;
        }
        self.gen_info()?;
        self.skip_class()?;
        if arc {
            let forward = self.flip()?;
            let center = self.triple()?;
            let radius = self.scalar()?;
            let ends = [self.triple()?, self.triple()?];
            let angles = [self.angle()?, self.angle()?];
            let axis = self.triple()?;
            return arc_component((id, offset), (center, radius, axis), ends, angles, forward);
        }
        let forward = self.peek() != Some(0xf6);
        if !forward {
            self.expect(b"\xf6")?;
        }
        let values = self.scalars(6)?;
        let (start, end) = values.split_at_checked(3)?;
        Some(Component {
            id,
            offset,
            ends: [start.try_into().ok()?, end.try_into().ok()?],
            shape: ComponentShape::Line,
            forward,
        })
    }

    fn named_arc(&mut self, id: u32) -> Option<Component> {
        let offset = self.at;
        self.expect(ARC_LABEL)?;
        self.expect(b"\xf1\xe3\xe0\x01id\0")?;
        (self.compact()? == id).then_some(())?;
        self.expect(b"\xe0\x01type\0")?;
        self.expect(&[ARC_TYPE])?;
        self.expect(b"\xe0\x00gen_info\0")?;
        self.gen_info()?;
        self.expect(b"\xe0\x01flip\0")?;
        let forward = self.flip()?;
        self.expect(b"\xe0\x02center\0\xf8\x03")?;
        let center = self.triple()?;
        self.expect(b"\xe0\x02radius\0")?;
        let radius = self.scalar()?;
        self.expect(b"\xe0\x02end1\0\xf8\x03")?;
        let start = self.triple()?;
        self.expect(b"\xe0\x02end2\0\xf8\x03")?;
        let end = self.triple()?;
        self.expect(b"\xe0\x02t0\0")?;
        let first = self.angle()?;
        self.expect(b"\xe0\x02t1\0")?;
        let last = self.angle()?;
        self.expect(b"\xe0\x02z_vec\0\xf8\x03")?;
        let axis = self.triple()?;
        arc_component(
            (id, offset),
            (center, radius, axis),
            [start, end],
            [first, last],
            forward,
        )
    }

    /// Whether the `flip` value of an arc is 1 and not null.
    fn flip(&mut self) -> Option<bool> {
        if self.peek() == Some(0xf6) {
            self.expect(b"\xf6")?;
            return Some(false);
        }
        (self.compact()? == 1).then_some(true)
    }

    fn scalar(&mut self) -> Option<f64> {
        self.scalars(1)?.first().copied()
    }
}

/// The arc from `t0` = 0 to `t1`. No arc with another first angle is observed,
/// so the direction that such an angle counts from is not known.
fn arc_component(
    (id, offset): (u32, usize),
    (center, radius, axis): ([f64; 3], f64, [f64; 3]),
    ends: [[f64; 3]; 2],
    [first, last]: [f64; 2],
    forward: bool,
) -> Option<Component> {
    (first == 0.0).then_some(Component {
        id,
        offset,
        ends,
        shape: ComponentShape::Arc {
            center,
            radius,
            axis,
            sweep: last,
        },
        forward,
    })
}

#[cfg(test)]
pub(crate) mod tests;
