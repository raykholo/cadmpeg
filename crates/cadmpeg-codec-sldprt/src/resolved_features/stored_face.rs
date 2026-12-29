// SPDX-License-Identifier: Apache-2.0
//! The face of another document that a reference keeps a copy of
//! (`docs/formats/sldprt.md` "In-context references").
//!
//! The copy is a sheet body in a compressed stream. In a part document it is in
//! the coordinates of the part, and in the record of a flexible part in those
//! of the assembly.

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::geometry::analytic::PlaneSurface;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};
use cadmpeg_parasolid::xt::layout_profile::ParasolidFixedLayout;
use cadmpeg_parasolid::xt::node_kind::NodeKind;
use cadmpeg_parasolid::xt::topology::{Graph, Node};
use memchr::memmem;

/// The magic of a compressed stream.
const STREAM_MAGIC: [u8; 16] = [
    0x23, 0x1d, 0xd5, 0x71, 0xda, 0x81, 0x48, 0xa2, 0xa8, 0x58, 0x98, 0xb2, 0x1b, 0x89, 0xef, 0x99,
];
/// The marker in the object of every face reference.
const REFERENCE_MARKER: [u8; 16] = [
    0x7d, 0xc3, 0x94, 0x25, 0xad, 0x49, 0xb2, 0x54, 0x7d, 0xc3, 0x94, 0x25, 0xad, 0x49, 0xb2, 0x54,
];
/// The bytes from the i32 `-1` that opens the stored face to the magic: the
/// `-1`, four f64, u32 `1`, a zero byte, the u32 length, a zero byte, and the
/// u32 length after it.
const LEAD: usize = 50;
/// Where the u32 `1`, the two zero bytes, and the two lengths are in the lead.
const ONE: usize = 36;
const FIRST_ZERO: usize = 40;
const LENGTH: usize = 41;
const SECOND_ZERO: usize = 45;
const INNER_LENGTH: usize = 46;
/// How much longer the first length is than the second.
const LENGTH_STEP: u32 = 5;

/// The bytes of the reference whose marker is at `marker`: up to the marker of
/// the next reference, and at most to `end`.
pub(crate) fn reference(payload: &[u8], marker: usize, end: usize) -> Option<&[u8]> {
    let own = payload.get(marker..end)?;
    let next = own
        .get(REFERENCE_MARKER.len()..)
        .and_then(|rest| memmem::find(rest, &REFERENCE_MARKER));
    own.get(..next.map_or(own.len(), |next| next + REFERENCE_MARKER.len()))
}

/// The plane of the one face that `record` keeps a copy of, or `None` where it
/// keeps none or more than one, or where the face is not flat.
pub(crate) fn plane(
    ctx: &DecodeContext<'_>,
    record: &[u8],
) -> Result<Option<PlaneSurface>, CodecError> {
    let mut stored =
        memmem::find_iter(record, &STREAM_MAGIC).filter_map(|magic| stream(record, magic));
    let (Some(frame), None) = (stored.next(), stored.next()) else {
        return Ok(None);
    };
    let streams = crate::parasolid::extract_streams_with_offsets(frame, ctx)?.streams;
    let [stream] = streams.as_slice() else {
        return Ok(None);
    };
    let graph = Graph::parse(&stream.payload, &ParasolidFixedLayout);
    if graph.kind_count(NodeKind::Face) != 1 {
        return Ok(None);
    }
    let mut surfaces = graph.nodes().filter_map(Node::surface_geometry);
    Ok(match (surfaces.next(), surfaces.next()) {
        (Some(SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane))), None) => Some(plane),
        _ => None,
    })
}

/// The stream of a stored face whose magic is at `magic`, from the magic on.
fn stream(record: &[u8], magic: usize) -> Option<&[u8]> {
    let lead = record.get(magic.checked_sub(LEAD)?..magic)?;
    let framed = lead.starts_with(&[0xff; 4])
        && View::u32_le_at(lead, ONE) == Some(1)
        && lead.get(FIRST_ZERO) == Some(&0)
        && lead.get(SECOND_ZERO) == Some(&0);
    let inner = View::u32_le_at(lead, INNER_LENGTH)?;
    if !framed || View::u32_le_at(lead, LENGTH)? != inner.checked_add(LENGTH_STEP)? {
        return None;
    }
    record.get(magic..magic.checked_add(usize::try_from(inner).ok()?)?)
}

#[cfg(test)]
pub(crate) mod tests {
    use super::{plane, reference, REFERENCE_MARKER, STREAM_MAGIC};
    use crate::test_support::parasolid::{
        parasolid_with_body, tilted_triangle_body, triangle_body, BODY_SCHEMA,
    };
    use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

    /// A stored face: its lead and its compressed stream.
    pub(crate) fn stored(body: &[u8]) -> Vec<u8> {
        let stream = parasolid_with_body("backed up face", BODY_SCHEMA, body);
        let packed = crate::test_support::container::zlib(&stream);
        let words = |value: usize| u32::try_from(value).unwrap().to_le_bytes();
        let inner = STREAM_MAGIC.len() + 8 + packed.len() + 8;
        let mut bytes = vec![0xff; 4];
        for value in [-1.0_f64, 1.0, 1.0, -1.0] {
            bytes.extend(value.to_le_bytes());
        }
        bytes.extend(words(1));
        bytes.push(0);
        bytes.extend(words(inner + 5));
        bytes.push(0);
        bytes.extend(words(inner));
        bytes.extend(STREAM_MAGIC);
        bytes.extend(words(stream.len()));
        bytes.extend(words(packed.len()));
        bytes.extend(packed);
        bytes.extend([0; 8]);
        bytes
    }

    fn normal(record: &[u8]) -> Option<[f64; 3]> {
        let arena = DecodeArena::new();
        let policy = DecodePolicy::service();
        let (ctx, _) = DecodeContext::from_root_bytes(record, &arena, &policy).unwrap();
        let plane = plane(&ctx, record).unwrap()?;
        let normal = plane.frame().axis().as_raw();
        Some([normal.x, normal.y, normal.z])
    }

    #[test]
    fn the_stored_face_of_a_reference_gives_its_plane() {
        let flat = [vec![7; 30], stored(&triangle_body())].concat();
        assert_eq!(normal(&flat), Some([0.0, 0.0, 1.0]));
        let tilted = [vec![7; 30], stored(&tilted_triangle_body())].concat();
        assert_eq!(normal(&tilted), Some([0.0, 1.0, 0.0]));
        assert_eq!(normal(&[7; 90]), None);
        // Which of two faces the reference means is not stated.
        assert_eq!(normal(&[flat.clone(), tilted].concat()), None);
        // A stream without the lead of a stored face is something else.
        let mut other = flat;
        other[30] = 0;
        assert_eq!(normal(&other), None);
    }

    #[test]
    fn a_reference_ends_at_the_marker_of_the_next() {
        let bytes = [
            &[1, 2][..],
            &REFERENCE_MARKER,
            &[3, 4, 5],
            &REFERENCE_MARKER,
            &[6],
        ]
        .concat();
        let first = [&REFERENCE_MARKER[..], &[3, 4, 5]].concat();
        assert_eq!(reference(&bytes, 2, bytes.len()), Some(first.as_slice()));
        assert_eq!(reference(&bytes, 2, 20), bytes.get(2..20));
        assert_eq!(reference(&bytes, 2, bytes.len() + 1), None);
    }
}
