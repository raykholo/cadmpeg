// SPDX-License-Identifier: Apache-2.0
//! Four nullable feature references in operation-header order.
#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use cadmpeg_core::bytes::take_at;
use cadmpeg_ir::native::bytes::NativeBytes;

use super::model_objects::read_om_scalar;
use super::reference_index::FeatureReferenceToken;

/// Position in the four-reference operation header.
#[derive(
    Debug,
    Clone,
    Copy,
    PartialEq,
    Eq,
    PartialOrd,
    Ord,
    serde::Serialize,
    serde::Deserialize,
    cadmpeg_derive::WireCode,
)]
#[serde(try_from = "u8", into = "u8")]
#[repr(u8)]
#[wire(repr = u8, method = number, error = "input_slot/input_slots: expected 0..=3")]
pub(crate) enum HeaderSlot {
    Zero = 0,
    One = 1,
    Two = 2,
    Three = 3,
}

impl HeaderSlot {
    pub(crate) const ALL: [Self; 4] = [Self::Zero, Self::One, Self::Two, Self::Three];
    pub(crate) fn index(self) -> usize {
        usize::from(self.number())
    }
}

impl std::fmt::Display for HeaderSlot {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        std::fmt::Display::fmt(&self.number(), f)
    }
}

/// The first bytes of every operation header: the kind 205 of its object.
pub(super) const HEADER_KIND: [u8; 2] = [0x80, 0xcd];

/// The markers that start an operation header: the kind, 0, the status, and 0,
/// each as a short. The status is 3, or 131 with a bit whose meaning is not
/// known.
const HEADER_MARKERS: [&[u8]; 2] = [&[0x80, 0xcd, 0x01, 0x04, 0x01], STATUS_BIT_MARKER];

/// The marker of a status with the bit 128.
const STATUS_BIT_MARKER: &[u8] = &[0x80, 0xcd, 0x01, 0x80, 0x83, 0x01];

/// The length of the marker that `bytes` start with.
pub(super) fn header_marker_len(bytes: &[u8]) -> Option<u8> {
    let marker = HEADER_MARKERS
        .into_iter()
        .find(|marker| bytes.starts_with(marker))?;
    u8::try_from(marker.len()).ok()
}

/// The bytes of a header in front of its slots: the marker, a real, and two ff
/// bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct HeaderStart {
    marker_len: u8,
    len: u8,
}

/// The lengths of a real in its forms (`siemens_nx.md` §2.3).
const REAL_LENS: [u64; 3] = [1, 4, 8];
const FILL: [u8; 2] = [0xff, 0xff];

impl HeaderStart {
    /// The start of the header in `bytes`, whose marker has `marker_len` bytes.
    pub(super) fn read(bytes: &[u8], marker_len: u8) -> Option<Self> {
        let mut at = usize::from(marker_len);
        read_om_scalar(bytes, &mut at)?.is_finite().then_some(())?;
        (take_at(bytes, &mut at, FILL.len())? == FILL).then_some(())?;
        let len = u8::try_from(at).ok()?;
        Some(Self { marker_len, len })
    }

    pub(super) fn len(self) -> u8 {
        self.len
    }

    /// The start of a header whose slots stand `len` bytes behind its first
    /// byte. Each length belongs to one marker and one form of the real.
    pub(crate) fn of_len(len: u64) -> Option<Self> {
        let fill = u64::try_from(FILL.len()).ok()?;
        let marker_len = HEADER_MARKERS.into_iter().find_map(|marker| {
            let marker_len = u8::try_from(marker.len()).ok()?;
            let real_len = len.checked_sub(fill)?.checked_sub(u64::from(marker_len))?;
            REAL_LENS.contains(&real_len).then_some(marker_len)
        })?;
        let len = u8::try_from(len).ok()?;
        Some(Self { marker_len, len })
    }
}

/// Whether `object` has the marker of an operation header.
pub(super) fn holds_header_marker(object: &[u8]) -> bool {
    HEADER_MARKERS
        .into_iter()
        .any(|marker| cadmpeg_core::bytes::find(object, marker).is_some())
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, serde::Deserialize)]
#[serde(try_from = "HeaderReferencesWire")]
pub(crate) struct HeaderReferences(pub(crate) [Option<FeatureReferenceToken>; 4]);

impl HeaderReferences {
    pub(super) fn read(bytes: &[u8]) -> Option<Self> {
        let mut at = 0_usize;
        let tokens = super::read_fixed_array(bytes, &mut at, |bytes, offset| {
            if *bytes.get(offset)? == 0xff {
                Some((None, 1))
            } else {
                let value = FeatureReferenceToken::read(bytes.get(offset..)?)?;
                Some((Some(value), value.raw().len()))
            }
        })?;
        Some(Self(tokens))
    }

    pub(crate) fn values(self) -> [Option<u32>; 4] {
        self.0.map(|token| token.map(FeatureReferenceToken::value))
    }

    pub(crate) fn from_wire(values: [Option<u32>; 4], raw: [&[u8]; 4]) -> Result<Self, String> {
        let mut tokens = [None; 4];
        for (slot, (value, raw)) in values.into_iter().zip(raw).enumerate() {
            tokens[slot] = match value {
                None if raw == [0xff] => None,
                None => return Err(format!("raw_object_indices[{slot}]: null requires ff")),
                Some(value) => Some(FeatureReferenceToken::from_wire(value, raw).map_err(
                    |error| format!("object_indices/raw_object_indices[{slot}]: {error}"),
                )?),
            };
        }
        Ok(Self(tokens))
    }
}

#[derive(serde::Deserialize)]
#[cfg_attr(test, derive(serde::Serialize))]
struct HeaderReferencesWire {
    object_indices: [Option<u32>; 4],
    raw_object_indices: [NativeBytes<Vec<u8>>; 4],
}

#[derive(serde::Serialize)]
struct HeaderReferencesRef<'a> {
    object_indices: [Option<u32>; 4],
    raw_object_indices: [NativeBytes<&'a [u8]>; 4],
}

impl serde::Serialize for HeaderReferences {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        HeaderReferencesRef {
            object_indices: self.values(),
            raw_object_indices: (self.0.each_ref().map(|token| {
                token
                    .as_ref()
                    .map_or(&[0xff][..], FeatureReferenceToken::raw)
            }))
            .map(Into::into),
        }
        .serialize(serializer)
    }
}

impl TryFrom<HeaderReferencesWire> for HeaderReferences {
    type Error = String;

    fn try_from(wire: HeaderReferencesWire) -> Result<Self, Self::Error> {
        Self::from_wire(
            wire.object_indices,
            wire.raw_object_indices.each_ref().map(|raw| raw.as_slice()),
        )
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct OperationHeader<O = usize> {
    offset: O,
    start: HeaderStart,
    objects: HeaderReferences,
    byte_len: u8,
    end_offset: O,
    object_offsets: [O; 4],
}

macro_rules! checked_header {
    ($offset:ty) => {
        impl OperationHeader<$offset> {
            pub(crate) fn new(
                offset: $offset,
                header_start: HeaderStart,
                objects: HeaderReferences,
            ) -> Option<Self> {
                let start = offset.checked_add(<$offset>::from(header_start.len))?;
                let (object_offsets, end_offset) =
                    super::compact::compact_offsets(&objects.0, start, |token| {
                        token
                            .as_ref()
                            .map_or(1, |token| usize::from(token.byte_len()))
                    })?;
                let objects_len = u8::try_from(end_offset.checked_sub(start)?).ok()?;
                let byte_len = header_start.len.checked_add(objects_len)?;
                Some(Self {
                    offset,
                    start: header_start,
                    objects,
                    byte_len,
                    end_offset,
                    object_offsets,
                })
            }
        }
    };
}
checked_header!(usize);
checked_header!(u64);

impl<O: Copy> OperationHeader<O> {
    pub(crate) fn offset(self) -> O {
        self.offset
    }
    pub(crate) fn start(self) -> HeaderStart {
        self.start
    }
    /// Whether the status of the operation has the bit 128.
    pub(crate) fn has_status_bit(self) -> bool {
        usize::from(self.start.marker_len) == STATUS_BIT_MARKER.len()
    }
    pub(crate) fn objects(self) -> HeaderReferences {
        self.objects
    }
    pub(crate) fn byte_len(self) -> u8 {
        self.byte_len
    }
    pub(crate) fn end_offset(self) -> O {
        self.end_offset
    }
    pub(crate) fn object_offsets(self) -> [O; 4] {
        self.object_offsets
    }
}

#[cfg(test)]
mod tests {
    use super::HeaderSlot;
    use cadmpeg_core::serde_erase::json;

    #[test]
    fn header_slots_keep_numeric_wire_order_and_id_padding() {
        for (number, slot) in (0u8..4).zip(HeaderSlot::ALL) {
            assert_eq!(slot.number(), number);
            assert_eq!(slot.index(), usize::from(number));
            assert_eq!(HeaderSlot::try_from(number), Ok(slot));
            assert_eq!(format!("{slot:010}"), format!("{number:010}"));
            let wire = number.to_string();
            assert_eq!(json::to_string(&slot).unwrap(), wire);
            assert_eq!(serde_json::from_str::<HeaderSlot>(&wire).unwrap(), slot);
        }
        for number in 4u8..=255 {
            let error = serde_json::from_str::<HeaderSlot>(&number.to_string()).unwrap_err();
            assert!(error.to_string().contains("input_slot"));
        }
    }
}
