// SPDX-License-Identifier: Apache-2.0
//! Lanes whose edge-selection vectors hold identity hops, and a lane that holds
//! an identity-reference object (`sldprt.md` §2.3).

use crate::layout::identity_reference_header::MARKER_VALUE;
use crate::records::{FeatureInputClass, FeatureInputEdgeSelection, FeatureInputLane};

/// The class tag of `moFR_c` in the lane.
const RECORD_TAG: u16 = 0x8123;

/// The tag of the `moFR_c` object that a reference's one hop declares in place.
const FR_RECORD_TAG: u16 = 290;

/// The hop count of an identity-reference object of one hop.
const FACE_REF_HOPS: u32 = 1;

/// The selector that an identity-reference object of a face writes.
const FACE_REF_SELECTOR: u32 = 0x0000_0200;

/// The map index of the one `moExtObject_c` object.
const DOCUMENT: u16 = 0x0131;

/// How a hop writes its class: in place, or by its map index.
#[derive(Clone, Copy)]
pub(crate) enum Class<'a> {
    Declared(&'a str),
    Tag(u16),
}

/// A hop: its class, its producer and time stamp, and its own words.
pub(crate) type Hop<'a> = (Class<'a>, [u32; 2], &'a [u32]);

/// An entry of a vector: a hop, after the hops that wrap it, the outermost
/// first. A null entry holds none.
pub(crate) type Entry<'a> = &'a [Hop<'a>];

/// The face of an item of a face fillet: a reference of one hop, or the map
/// index of a reference that the lane holds.
#[derive(Clone, Copy)]
pub(crate) enum ItemFace<'a> {
    New(Hop<'a>),
    Held(u16),
}

/// The class index of the item pairs that [`EdgeLane::item_pairs`] writes.
pub(crate) const ITEM_PAIR: u16 = 0x36aa;

/// The lane under construction.
pub(crate) struct EdgeLane(FeatureInputLane);

impl EdgeLane {
    pub(crate) fn new() -> Self {
        Self(FeatureInputLane {
            id: "lane".into(),
            configuration: None,
            native_payload: Vec::new().into(),
            classes: Vec::new(),
            names: Vec::new(),
            scalars: Vec::new(),
            relation_bindings: Vec::new(),
            relation_instances: Vec::new(),
            body_selections: Vec::new(),
            edge_selections: Vec::new(),
            surface_selections: Vec::new(),
            generated_surface_identities: Vec::new(),
            references: Vec::new(),
            sketch_entities: Vec::new(),
        })
    }

    /// Open the stream as a compound-file part's `ResolvedFeatures` stream
    /// does: a u16 and the declaration of `class`.
    pub(crate) fn compound_opening(&mut self, class: &str) -> &mut Self {
        self.0.native_payload.extend([0; 2]);
        self.declare(class)
    }

    pub(crate) fn declare(&mut self, name: &str) -> &mut Self {
        let at = self.stream_len();
        self.0.classes.push(FeatureInputClass {
            id: format!("class:{at}"),
            parent: "lane".into(),
            ordinal: u32::try_from(self.0.classes.len()).unwrap(),
            offset: u64::try_from(at).unwrap(),
            name: name.into(),
        });
        self.record(name)
    }

    /// Write the declaration of the record class `name`, which takes no class
    /// index.
    fn record(&mut self, name: &str) -> &mut Self {
        let payload = &mut self.0.native_payload;
        payload.extend([0xff, 0xff, 1, 0]);
        payload.extend(u16::try_from(name.len()).unwrap().to_le_bytes());
        payload.extend(name.bytes());
        self
    }

    fn words(&mut self, words: &[u32]) {
        for word in words {
            self.0.native_payload.extend(word.to_le_bytes());
        }
    }

    /// Append the words `words` to the stream.
    pub(crate) fn append_words(&mut self, words: &[u32]) -> &mut Self {
        self.words(words);
        self
    }

    /// Append the bytes `bytes` to the stream.
    pub(crate) fn append_bytes(&mut self, bytes: &[u8]) -> &mut Self {
        self.0.native_payload.extend_from_slice(bytes);
        self
    }

    /// The length of the stream.
    pub(crate) fn stream_len(&self) -> usize {
        self.0.native_payload.len()
    }

    /// Pad the stream with zeros to `len` bytes.
    pub(crate) fn pad_to(&mut self, len: usize) -> &mut Self {
        let at = self.stream_len();
        assert!(at <= len, "a stream of {at} bytes cannot pad back to {len}");
        self.0.native_payload.resize(len, 0);
        self
    }

    /// Write the identity-reference object `class` at the end of the stream. Its
    /// one hop is of the class `hop`, declared in place, and its `moFR_c` object
    /// names the producer `producer` at the time stamp `timestamp` with the own
    /// words `own`.
    pub(crate) fn face_ref(
        &mut self,
        class: &str,
        hop: &str,
        [producer, timestamp]: [u32; 2],
        own: &[u32],
    ) {
        self.declare(class);
        // The 38-byte header: u32 `1`, u32 `0`, the hop count, the selector,
        // the record identifier, the marker and u16 `0`.
        self.words(&[1, 0, FACE_REF_HOPS, FACE_REF_SELECTOR, 0]);
        self.0.native_payload.extend(MARKER_VALUE);
        self.0.native_payload.extend(0_u16.to_le_bytes());
        self.declare(hop);
        self.0.native_payload.extend(0_u16.to_le_bytes());
        self.record("moFR_c");
        self.0.native_payload.extend(FR_RECORD_TAG.to_le_bytes());
        self.words(&[producer, timestamp]);
        self.words(own);
    }

    /// The vector of the record `record` whose entries are `hops`, a null
    /// one where `None`, whose path holds `locals` and whose edge lies in the
    /// result of the record `owner`.
    pub(crate) fn vector(
        &mut self,
        record: &str,
        owner: Option<&str>,
        locals: &[u32],
        hops: &[Option<Hop<'_>>],
    ) -> &mut Self {
        let entries = hops
            .iter()
            .map(|hop| hop.as_ref().map_or(&[][..], std::slice::from_ref))
            .collect::<Vec<_>>();
        self.entries(record, owner, locals, &entries)
    }

    /// [`Self::vector`] whose entries are `entries`, some of which wrap a hop.
    pub(crate) fn entries(
        &mut self,
        record: &str,
        owner: Option<&str>,
        locals: &[u32],
        entries: &[Entry<'_>],
    ) -> &mut Self {
        self.words(&[1, 0, u32::try_from(entries.len()).unwrap(), 0x0204, 7]);
        let offset = self.0.native_payload.len();
        self.0.native_payload.extend(MARKER_VALUE);
        self.0.native_payload.extend([0; 2]);
        for entry in entries {
            if entry.is_empty() {
                self.0.native_payload.extend([0; 2]);
            }
            self.entry(entry);
        }
        self.words(&[0, 0]);
        self.0.edge_selections.push(FeatureInputEdgeSelection {
            id: format!("vector:{offset}"),
            parent: "lane".into(),
            ordinal: u32::try_from(self.0.edge_selections.len()).unwrap(),
            offset: u64::try_from(offset).unwrap(),
            object_name_ref: "name".into(),
            feature_ref: record.into(),
            local_edge_ids: locals.to_vec(),
            components: Vec::new(),
            references: Vec::new(),
            producer_feature_refs: Vec::new(),
            terminal_feature_ref: owner.map(str::to_owned),
            mark_reference: false,
        });
        self
    }

    /// Write the heads of the hops of `entry`, then their own words, those of
    /// the wrapped hop first.
    fn entry(&mut self, entry: Entry<'_>) {
        for (class, [producer, timestamp], _) in entry {
            match class {
                Class::Declared(name) => {
                    self.declare(name);
                }
                Class::Tag(index) => self.tag(*index),
            }
            for half in [0, RECORD_TAG, DOCUMENT] {
                self.0.native_payload.extend(half.to_le_bytes());
            }
            self.words(&[*producer, *timestamp]);
        }
        for (_, _, own) in entry.iter().rev() {
            self.words(own);
        }
    }

    fn tag(&mut self, index: u16) {
        self.0.native_payload.extend((0x8000 | index).to_le_bytes());
    }

    /// Write a face fillet's count `count` of item pairs and the items
    /// `items`, whose references write the version number `version`. The
    /// result is the offset of the marker of each reference.
    pub(crate) fn item_pairs(
        &mut self,
        count: u16,
        version: u32,
        items: &[ItemFace<'_>],
    ) -> Vec<u64> {
        self.0.native_payload.extend(count.to_le_bytes());
        let mut markers = Vec::new();
        for (index, face) in items.iter().enumerate() {
            if index == 0 {
                self.declare("moFaceBlendItemPair_c");
                self.declare("moFaceBlendItem_c");
            } else {
                if index % 2 == 0 {
                    self.tag(ITEM_PAIR);
                }
                self.tag(ITEM_PAIR + 2);
            }
            match face {
                ItemFace::New(hop) => {
                    self.tag(0x15e3);
                    self.words(&[1, 0, 1, FACE_REF_SELECTOR, 7]);
                    markers.push(u64::try_from(self.stream_len()).unwrap());
                    self.0.native_payload.extend(MARKER_VALUE);
                    self.0.native_payload.extend([0; 2]);
                    self.entry(std::slice::from_ref(hop));
                    self.0.native_payload.extend([0; 10]);
                    self.words(&[version, 0, 0]);
                }
                ItemFace::Held(index) => self.0.native_payload.extend(index.to_le_bytes()),
            }
            self.0.native_payload.extend([0; 3]);
        }
        markers
    }

    pub(crate) fn lane(&self) -> FeatureInputLane {
        self.0.clone()
    }
}
