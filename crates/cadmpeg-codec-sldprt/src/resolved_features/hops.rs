// SPDX-License-Identifier: Apache-2.0
//! The identity hops of the reference vectors of a lane
//! (`docs/formats/sldprt.md` §2.3).

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Bound;

use cadmpeg_core::decode::View;

use super::is_class_token;
use super::parameter_classes::{has_assignment, only_assignments, DECLARATION_PREFIX};
use crate::layout::{identity_hop_body as body, identity_reference_header as header};
use crate::records::FeatureInputLane;

const IDENTITY_CLASS_SUFFIX: &str = "IdRep_c";
/// The ending of the second form of an identity class. Every such class wraps a hop.
const SECOND_IDENTITY_CLASS_SUFFIX: &str = "IdRep2_c";

// resource-cap: MAX_VECTOR_HOPS = 1
const MAX_VECTOR_HOPS: u32 = 64;

/// The bytes that can lie between the end of a hop's `moFR_c` object and the
/// next hop: its own words, and a null entry.
// resource-cap: MAX_HOP_GAP = N
const MAX_HOP_GAP: usize = 20;

/// The zero bytes that follow the entries of a vector in every form.
const VECTOR_TRAILER: [u8; 4] = [0; 4];

/// The zero bytes that follow a last entry that wraps a hop. They tell the words that the entry
/// leaves out from the trailer.
const WRAPPING_TRAILER: [u8; 8] = [0; 8];

/// The most hops that wrap one another in one entry.
// resource-cap: MAX_WRAPS = 1
const MAX_WRAPS: usize = 4;

/// The most readings of the entries of one vector that are followed at a time.
// resource-cap: MAX_READINGS = 1
const MAX_READINGS: usize = 16;

/// The classes of a hop that wraps no other: the class, its code in a
/// `FACE_ID_2001` list (§5), and its own words.
const CLASSES: [(&str, u32, usize); 10] = [
    ("moFromSktEntSurfIdRep_c", 74, 1),
    ("moFromSktEnt3IntSurfIdRep_c", 83, 3),
    ("moEndFaceSurfIdRep_c", 40, 2),
    ("moEndFace3IntSurfIdRep_c", 81, 3),
    ("moFilletSurfIdRep_c", 72, 1),
    ("moSurfaceIdRep_c", 36, 0),
    ("moWzdHoleSurfIdRep_c", 49, 2),
    ("moSweepSideSurfIdRep_c", 46, 2),
    ("moSimpleSurfIdRep_c", 77, 1),
    ("moThinOffsetSurfIdRep_c", 78, 1),
];

/// What [`selection_hops`] reads of the reference vectors of a lane.
#[derive(Debug, Default)]
pub(crate) struct SelectionHops<'c> {
    /// The hops of each edge selection and the first hop of each surface
    /// selection, by the offset of the vector's marker, each hop as the
    /// `FACE_ID_2001` list of the face it names.
    pub(crate) hops: HashMap<u64, Vec<Vec<u32>>>,
    /// The tags whose fallback classes contradict their face-list candidates.
    pub(crate) contradicted: Vec<u16>,
    /// The class of each hop tag that the face-list joins and the declaration
    /// order settle, by its map index (the tag with bit 15 clear). A
    /// contradicted tag is not listed.
    pub(crate) classes: HashMap<u16, &'c str>,
}

/// The classes of a hop that wraps the hop of a face it copies or offsets: the class, its code
/// in a `FACE_ID_2001` list (§5), and its own words, which stand before the wrapped hop there and
/// after it in a lane. A word that the lane leaves out is `0`.
const WRAPPING_CLASSES: [(&str, u32, usize); 7] = [
    ("moMirPatternSurfIdRep_c", code::MIRROR_PATTERN, 0),
    ("moIndirectSurfIdRep_c", code::INDIRECT, 0),
    ("moLPatternSurfIdRep_c", code::LINEAR_PATTERN, 2),
    ("moCirPatternSurfIdRep_c", code::CIRCULAR_PATTERN, 1),
    ("moCirPatternSurfIdRep2_c", code::CIRCULAR_PATTERN_2, 2),
    ("moShellSurfIdRep_c", code::SHELL, 0),
    ("moCopySurfIdRep_c", code::COPY, 1),
];

/// The codes of the wrapping classes in a `FACE_ID_2001` list.
pub(crate) mod code {
    pub(crate) const CIRCULAR_PATTERN: u32 = 52;
    pub(crate) const COPY: u32 = 53;
    pub(crate) const INDIRECT: u32 = 56;
    pub(crate) const LINEAR_PATTERN: u32 = 57;
    pub(crate) const MIRROR_PATTERN: u32 = 59;
    pub(crate) const SHELL: u32 = 65;
    pub(crate) const CIRCULAR_PATTERN_2: u32 = 124;
}

/// The own words of the wrapping class whose code is `code`.
pub(crate) fn wrapper_words(code: u32) -> Option<usize> {
    let mut classes = WRAPPING_CLASSES.iter();
    classes
        .find(|(_, known, _)| *known == code)
        .map(|(_, _, words)| *words)
}

/// The `FACE_ID_2001` list of a hop of `class` that wraps the hop of the list `inner` and
/// writes `words` after it.
pub(crate) fn wrapper_list(
    class: &str,
    producer: u32,
    timestamp: u32,
    words: &[u32],
    inner: &[u32],
) -> Option<Vec<u32>> {
    let &(_, code, own) = WRAPPING_CLASSES
        .iter()
        .find(|(name, _, _)| *name == class)?;
    let written = words.len().min(own);
    if words[written..].iter().any(|word| *word != 0) {
        return None;
    }
    let mut list = vec![code, producer, timestamp, 0];
    list.extend_from_slice(&words[..written]);
    list.resize(list.len() + own - written, 0);
    list.extend_from_slice(inner);
    Some(list)
}

/// The own words one identity class writes (`sldprt.md` §2.3).
pub(crate) fn own_words(class: &str) -> Option<usize> {
    CLASSES
        .iter()
        .find(|(name, _, _)| *name == class)
        .map(|(_, _, words)| *words)
}

/// `FACE_ID_2001` list words for one `*IdRep_c` hop (`[code, fid, ts, 0, own...]`).
pub(crate) fn face_id_list(
    class: &str,
    producer: u32,
    timestamp: u32,
    own: &[u8],
) -> Option<Vec<u32>> {
    let &(_, code, words) = CLASSES.iter().find(|(name, _, _)| *name == class)?;
    if own.len() != words.checked_mul(4)? {
        return None;
    }
    let mut list = vec![code, producer, timestamp, 0];
    for index in 0..words {
        list.push(View::u32_le_at(own, index.checked_mul(4)?)?);
    }
    Some(list)
}

/// The hops of each edge selection of `lane` and the first hop of each surface
/// selection, by the offset of the vector's marker, each hop as the
/// `FACE_ID_2001` list of the face it names. The first hop of a face's vector
/// is the face, and the hops after it are the faces beside it. In the vector
/// of an edge, the list of a wrapping hop holds the list of the hop it wraps.
/// A null entry, the wrapping hop of a face's vector and a hop whose class is
/// not established have no list, and the vector that needs it is not listed.
///
/// `declared` are the identity classes that the lane's `Config-N` declares,
/// in stream order, and `faces` the `FACE_ID_2001` lists of the part, those
/// that wrap a list among them.
#[cfg(test)]
pub(crate) fn selection_hops<'a>(
    lane: &'a FeatureInputLane,
    declared: impl Iterator<Item = &'a str>,
    faces: impl Iterator<Item = &'a [u32]>,
) -> SelectionHops<'a> {
    selection_hops_with(lane, declared, faces, &[])
}

pub(crate) fn selection_hops_with<'a>(
    lane: &'a FeatureInputLane,
    declared: impl Iterator<Item = &'a str>,
    faces: impl Iterator<Item = &'a [u32]>,
    extra_surface_offsets: &[u64],
) -> SelectionHops<'a> {
    let Some(vectors) = Vectors::new_with(lane, extra_surface_offsets) else {
        return SelectionHops::default();
    };
    let (mut classes, contradicted) = vectors.classes(declared, faces);
    let edges = lane.edge_selections.iter().filter_map(|edge| {
        let marker = usize::try_from(edge.offset).ok()?;
        Some((edge.offset, vectors.lists(marker, &classes)?))
    });
    let faces = lane
        .surface_selections
        .iter()
        .map(|face| face.offset)
        .chain(extra_surface_offsets.iter().copied())
        .filter_map(|offset| {
            let marker = usize::try_from(offset).ok()?;
            vectors.count(marker)?;
            let (list, _) = vectors.list(entries(marker)?, &classes)?;
            Some((offset, vec![list]))
        });
    let hops = edges.chain(faces).collect();
    classes.retain(|tag, _| !contradicted.contains(tag));
    SelectionHops {
        hops,
        contradicted,
        classes,
    }
}

/// The `FACE_ID_2001` lists that `values` holds end to end, each of a class
/// that wraps no other.
pub(crate) fn face_lists(values: &[i64]) -> Option<Vec<&[i64]>> {
    let lists = face_list_prefix(values);
    let read = lists.iter().map(|list| list.len()).sum::<usize>();
    (read == values.len()).then_some(lists)
}

/// The `FACE_ID_2001` lists that `values` holds end to end, up to the first
/// word that no class of established own-word count delimits: a wrapping
/// class, whose hop follows its own words, ends them.
pub(crate) fn face_list_prefix(mut values: &[i64]) -> Vec<&[i64]> {
    let mut lists = Vec::new();
    while let [code, _, _, 0, ..] = values {
        let Some(&(_, _, words)) = CLASSES
            .iter()
            .find(|(_, class, _)| i64::from(*class) == *code)
        else {
            break;
        };
        let Some((list, rest)) = values.split_at_checked(words + 4) else {
            break;
        };
        lists.push(list);
        values = rest;
    }
    lists
}

/// The `FACE_ID_2001` lists that `values` holds end to end, each with the list
/// it wraps.
pub(crate) fn nested_face_lists(mut values: &[i64]) -> Option<Vec<&[i64]>> {
    let mut lists = Vec::new();
    while !values.is_empty() {
        let (list, rest) = values.split_at_checked(nested_list_len(values)?)?;
        lists.push(list);
        values = rest;
    }
    Some(lists)
}

/// The words of the first list of `values`, with those of the list it wraps.
fn nested_list_len(values: &[i64]) -> Option<usize> {
    let mut len = 0_usize;
    loop {
        let &[code, _, _, 0, ..] = values.get(len..)? else {
            return None;
        };
        let code = u32::try_from(code).ok()?;
        if let Some(&(_, _, words)) = CLASSES.iter().find(|(_, class, _)| *class == code) {
            return len.checked_add(4)?.checked_add(words);
        }
        len = len.checked_add(4)?.checked_add(wrapper_words(code)?)?;
    }
}

/// The most own words that a hop of each tag can hold: the words before the
/// next hop that starts after it.
fn room(hops: &BTreeMap<usize, Hop<'_>>) -> HashMap<u16, usize> {
    let mut room = HashMap::<u16, usize>::new();
    for (&at, hop) in hops {
        let HopClass::Tag(tag) = hop.class else {
            continue;
        };
        let next = hops.range((Bound::Excluded(at), Bound::Unbounded)).next();
        if let Some((&next, _)) = next.filter(|&(&next, _)| next >= hop.own) {
            let words = (next - hop.own) / 4;
            room.entry(tag)
                .and_modify(|room| *room = (*room).min(words))
                .or_insert(words);
        }
    }
    room
}

/// The offset of the vector of each edge and surface selection of `lane`.
fn offsets(lane: &FeatureInputLane) -> impl Iterator<Item = u64> + '_ {
    let edges = lane.edge_selections.iter().map(|edge| edge.offset);
    edges.chain(lane.surface_selections.iter().map(|surface| surface.offset))
}

/// The class of a hop, as the stream writes it.
#[derive(Clone, Copy)]
enum HopClass<'a> {
    Declared(&'a str),
    Tag(u16),
}

#[derive(Clone, Copy)]
struct Hop<'a> {
    class: HopClass<'a>,
    producer: u32,
    timestamp: u32,
    /// The offset of the class's own words.
    own: usize,
}

/// The hops of the reference vectors of a lane.
struct VectorHops<'a> {
    /// The hops, by their offset.
    by_offset: BTreeMap<usize, Hop<'a>>,
    /// The tags whose hops the entry counts of the vectors prove to wrap a
    /// hop.
    wrapping: BTreeSet<u16>,
}

/// One reading of an entry of a vector.
struct Reading {
    list: Vec<u32>,
    /// Where the entry ends.
    end: usize,
    /// Whether the hop of the entry wraps another.
    wraps: bool,
}

struct Vectors<'a> {
    lane: &'a FeatureInputLane,
    /// The class of each declaration of the lane and the offset at which it
    /// ends, by its offset.
    declarations: BTreeMap<usize, (&'a str, usize)>,
    /// The class tag of `moFR_c`.
    record: u16,
}

impl<'a> Vectors<'a> {
    /// `None` where the first hops of the lane's vectors give `moFR_c` no one
    /// tag.
    fn new_with(lane: &'a FeatureInputLane, extra_offsets: &[u64]) -> Option<Self> {
        let declarations = lane
            .classes
            .iter()
            .filter_map(|class| {
                let end = class
                    .offset
                    .checked_add(DECLARATION_PREFIX)?
                    .checked_add(u64::try_from(class.name.len()).ok()?)?;
                Some((
                    usize::try_from(class.offset).ok()?,
                    (class.name.as_str(), usize::try_from(end).ok()?),
                ))
            })
            .collect();
        let mut vectors = Self {
            lane,
            declarations,
            record: 0,
        };
        let records = offsets(lane)
            .chain(extra_offsets.iter().copied())
            .filter_map(|offset| {
                let entry = entries(usize::try_from(offset).ok()?)?;
                let (_, body) = vectors.opening(entry)?;
                vectors.u16_at(body.checked_add(body::RECORD_TAG)?)
            })
            .filter(|&tag| tag != 0xffff && is_class_token(tag))
            .collect::<BTreeSet<_>>();
        let mut records = records.into_iter();
        if let Some(record) = records.next() {
            if records.next().is_some() {
                return None;
            }
            vectors.record = record;
        }
        Some(vectors)
    }

    fn u16_at(&self, at: usize) -> Option<u16> {
        View::u16_le_at(&self.lane.native_payload, at)
    }

    fn u32_at(&self, at: usize) -> Option<u32> {
        View::u32_le_at(&self.lane.native_payload, at)
    }

    /// The class of the object at `at` and the offset of its body.
    fn opening(&self, at: usize) -> Option<(HopClass<'a>, usize)> {
        if let Some(&(name, end)) = self.declarations.get(&at) {
            return Some((HopClass::Declared(name), end));
        }
        let tag = self.u16_at(at).filter(|&tag| is_class_token(tag))?;
        Some((HopClass::Tag(tag & 0x7fff), at.checked_add(2)?))
    }

    /// The hop at `at`, where its `moFR_c` object refers to a document
    /// written before it or declares `moFR_c` inline.
    fn hop(&self, at: usize) -> Option<Hop<'a>> {
        const INLINE_FR_DECLARATION: [u8; 12] = [
            0xff, 0xff, 0x01, 0x00, 0x06, 0x00, b'm', b'o', b'F', b'R', b'_', b'c',
        ];
        let (class, start) = self.opening(at)?;
        if self.u16_at(start.checked_add(body::ZERO)?)? != body::ZERO_VALUE {
            return None;
        }
        let tag_at = start.checked_add(body::RECORD_TAG)?;
        let shift = if self
            .lane
            .native_payload
            .get(tag_at..tag_at + INLINE_FR_DECLARATION.len())
            == Some(INLINE_FR_DECLARATION.as_slice())
        {
            INLINE_FR_DECLARATION.len() - 2
        } else if self.record != 0 && self.u16_at(tag_at)? == self.record {
            0
        } else {
            return None;
        };
        let document = self.u16_at(start.checked_add(body::DOCUMENT + shift)?)?;
        if document & 0x8000 != 0 {
            return None;
        }
        Some(Hop {
            class,
            producer: self.u32_at(start.checked_add(body::PRODUCER + shift)?)?,
            timestamp: self.u32_at(start.checked_add(body::TIMESTAMP + shift)?)?,
            own: start.checked_add(body::LEN + shift)?,
        })
    }

    /// The number of entries of the vector whose marker is at `marker`.
    fn count(&self, marker: usize) -> Option<u32> {
        let start = marker.checked_sub(header::MARKER)?;
        (self.u16_at(start.checked_add(header::ZERO_TAIL)?)? == header::ZERO_TAIL_VALUE)
            .then_some(())?;
        self.u32_at(start.checked_add(header::HOP_COUNT)?)
            .filter(|count| (1..=MAX_VECTOR_HOPS).contains(count))
    }

    /// The hop within [`MAX_HOP_GAP`] bytes of the end of the head of `hop`.
    fn next_hop(&self, hop: &Hop<'a>) -> Option<usize> {
        (0..=MAX_HOP_GAP)
            .step_by(2)
            .filter_map(|gap| hop.own.checked_add(gap))
            .find(|&at| self.hop(at).is_some())
    }

    /// The hops of every reference vector of the lane.
    ///
    /// A vector counts its entries, and a wrapped hop is no entry. Where the
    /// hops that follow one another exceed the count by the number of hops
    /// that start at the end of the head before them, each of these is the
    /// hop that the one before it wraps.
    fn hops(&self) -> VectorHops<'a> {
        let mut by_offset = BTreeMap::new();
        let mut wrapping = BTreeSet::new();
        let mut plain = BTreeSet::new();
        for marker in memchr::memmem::find_iter(&self.lane.native_payload, &header::MARKER_VALUE) {
            let Some(count) = self
                .count(marker)
                .and_then(|count| usize::try_from(count).ok())
            else {
                continue;
            };
            let Some(most) = count.checked_mul(MAX_WRAPS + 1) else {
                continue;
            };
            let mut run = Vec::new();
            let mut next = entries(marker);
            while let Some((at, hop)) = next.and_then(|at| Some((at, self.hop(at)?))) {
                run.push((at, hop));
                next = (run.len() < most).then(|| self.next_hop(&hop)).flatten();
            }
            let touching = run
                .windows(2)
                .filter(|pair| pair[0].1.own == pair[1].0)
                .map(|pair| match pair[0].1.class {
                    HopClass::Tag(tag) => Some(tag),
                    HopClass::Declared(_) => None,
                })
                .collect::<Vec<_>>();
            let tags = touching.iter().copied().flatten();
            if run.len() > count && run.len() - count == touching.len() {
                wrapping.extend(tags);
            } else {
                if run.len() <= count {
                    plain.extend(tags);
                }
                run.truncate(count);
            }
            by_offset.extend(run);
        }
        wrapping.retain(|tag| !plain.contains(tag));
        VectorHops {
            by_offset,
            wrapping,
        }
    }

    /// The class of each hop tag. Map indices rise in declaration order
    /// (§2.2), so the tags, ascending, are given declared identity classes in
    /// order, each declared before the tag's first use, and a tag that a join
    /// with a face names takes that class. A tag to which every such
    /// assignment gives one class has that class; any other has the class of
    /// its join, where it has one. If no assignment exists, only singleton
    /// joins constrain the declaration-order assignment. A tag whose hops
    /// wrap a hop names no class that wraps none, and only such a tag names a
    /// class of the second form.
    fn classes<'c>(
        &self,
        declared: impl Iterator<Item = &'c str>,
        faces: impl Iterator<Item = &'c [u32]>,
    ) -> (HashMap<u16, &'c str>, Vec<u16>)
    where
        'a: 'c,
    {
        let VectorHops {
            by_offset: hops,
            mut wrapping,
        } = self.hops();
        let mut first_use = BTreeMap::<u16, usize>::new();
        for (&at, hop) in &hops {
            if let HopClass::Tag(tag) = hop.class {
                first_use.entry(tag).or_insert(at);
            }
        }
        let tokens = first_use.into_iter().collect::<Vec<_>>();
        let mut seen = BTreeSet::new();
        let declarations = declared
            .map(|name| (None, name))
            .chain(
                self.declarations
                    .iter()
                    .map(|(&at, &(name, _))| (Some(at), name)),
            )
            .filter(|(_, name)| {
                name.ends_with(IDENTITY_CLASS_SUFFIX)
                    || name.ends_with(SECOND_IDENTITY_CLASS_SUFFIX)
            })
            .filter(|(_, name)| seen.insert(*name))
            .collect::<Vec<_>>();
        let joined = self.joined(&hops, faces);
        wrapping.extend(
            joined
                .iter()
                .filter(|(_, names)| names.iter().any(|name| own_words(name).is_none()))
                .map(|(&tag, _)| tag),
        );
        let admits = |tag: u16, name: &str| {
            if wrapping.contains(&tag) {
                own_words(name).is_none()
            } else {
                !name.ends_with(SECOND_IDENTITY_CLASS_SUFFIX)
            }
        };
        let fits = |token: usize, declaration: usize, singleton: bool| {
            let (tag, first_use) = tokens[token];
            let (at, name) = declarations[declaration];
            admits(tag, name)
                && at.is_none_or(|at| at < first_use)
                && joined
                    .get(&tag)
                    .is_none_or(|joined| (singleton && joined.len() != 1) || joined.contains(name))
        };
        let fallback = !has_assignment(tokens.len(), declarations.len(), |t, d| fits(t, d, false));
        let only = only_assignments(tokens.len(), declarations.len(), |t, d| {
            fits(t, d, fallback)
        });
        let mut contradicted = Vec::new();
        let mut classes = joined
            .iter()
            .filter_map(|(&tag, names)| {
                let mut names = names.iter();
                let name = *names.next()?;
                names.next().is_none().then_some((tag, name))
            })
            .collect::<HashMap<_, _>>();
        for ((tag, _), only) in tokens.into_iter().zip(only) {
            if let Some((_, name)) = only.and_then(|declaration| declarations.get(declaration)) {
                if fallback && joined.get(&tag).is_some_and(|names| !names.contains(name)) {
                    contradicted.push(tag);
                }
                classes.insert(tag, name);
            }
        }
        (classes, contradicted)
    }

    /// The classes that each tag can name by the faces its hops join: a hop
    /// joins a `FACE_ID_2001` list of its producer and time stamp whose
    /// fields are the hop's own words. A tag's classes are those of the lists
    /// that every one of its joining hops joins; a tag whose hops share no
    /// list has none. A hop that wraps another joins the lists that
    /// [`Self::wrapper_joins`] gives.
    fn joined<'f>(
        &self,
        hops: &BTreeMap<usize, Hop<'a>>,
        faces: impl Iterator<Item = &'f [u32]>,
    ) -> HashMap<u16, BTreeSet<&'static str>> {
        let mut by_stamp = HashMap::<(u32, u32), Vec<(&'static str, &[u32])>>::new();
        let mut wrapped = HashMap::<(u32, u32), Vec<&[u32]>>::new();
        for list in faces {
            let &[code, producer, timestamp, 0, ref fields @ ..] = list else {
                continue;
            };
            let class = CLASSES.iter().find(|&&(_, class, words)| {
                class == code && words == fields.len() && !fields.is_empty()
            });
            if let Some(&(name, _, _)) = class {
                by_stamp
                    .entry((producer, timestamp))
                    .or_default()
                    .push((name, fields));
            } else if !CLASSES.iter().any(|&(_, class, _)| class == code) {
                wrapped.entry((producer, timestamp)).or_default().push(list);
            }
        }
        let room = room(hops);
        let mut votes = HashMap::<u16, BTreeSet<&'static str>>::new();
        for hop in hops.values() {
            let HopClass::Tag(tag) = hop.class else {
                continue;
            };
            let names = by_stamp
                .get(&(hop.producer, hop.timestamp))
                .into_iter()
                .flatten()
                .filter(|(_, fields)| room.get(&tag).is_none_or(|&room| fields.len() <= room))
                .filter(|(_, fields)| self.words(hop.own, fields.len()).as_deref() == Some(*fields))
                .map(|&(name, _)| name)
                .collect::<BTreeSet<_>>();
            if !names.is_empty() {
                votes
                    .entry(tag)
                    .and_modify(|votes| votes.retain(|name| names.contains(name)))
                    .or_insert(names);
            }
        }
        votes.retain(|_, names| !names.is_empty());
        votes.extend(self.wrapper_joins(hops, &wrapped));
        let mut takers = HashMap::<&'static str, usize>::new();
        for names in votes.values() {
            if let [name] = names.iter().collect::<Vec<_>>().as_slice() {
                *takers.entry(**name).or_default() += 1;
            }
        }
        // One class takes one cell: tags that each join only the same class
        // contradict one another, and the declarations pair them instead.
        votes.retain(|_, names| names.len() != 1 || names.iter().all(|name| takers[name] == 1));
        votes
    }

    /// The class of each tag whose hops wrap a hop, by the lists `wrapped`, by
    /// producer and time stamp. A hop joins such a list where the list holds
    /// the producer, the time stamp and the own words of the hop it wraps, and
    /// its own words are those that follow in the lane. A tag has a class
    /// where every list that its hops join is of that class.
    fn wrapper_joins(
        &self,
        hops: &BTreeMap<usize, Hop<'a>>,
        wrapped: &HashMap<(u32, u32), Vec<&[u32]>>,
    ) -> HashMap<u16, BTreeSet<&'static str>> {
        let mut joins = HashMap::<u16, BTreeSet<u32>>::new();
        for hop in hops.values() {
            let HopClass::Tag(tag) = hop.class else {
                continue;
            };
            let Some(lists) = wrapped.get(&(hop.producer, hop.timestamp)) else {
                continue;
            };
            let Some(inner) = self.hop(hop.own) else {
                continue;
            };
            let codes = lists
                .iter()
                .filter_map(|list| self.wrapper_code(&inner, list));
            joins.entry(tag).or_default().extend(codes);
        }
        joins
            .into_iter()
            .filter_map(|(tag, codes)| {
                let mut codes = codes.into_iter();
                let code = codes.next()?;
                let (name, _, _) = WRAPPING_CLASSES
                    .iter()
                    .find(|(_, known, _)| *known == code)?;
                codes
                    .next()
                    .is_none()
                    .then(|| (tag, BTreeSet::from([*name])))
            })
            .collect()
    }

    /// The code of `list` where it wraps the list of the hop `inner` and its
    /// own words follow that hop. A code of no known class has no own words.
    fn wrapper_code(&self, inner: &Hop<'a>, list: &[u32]) -> Option<u32> {
        let (&[code, _, _, 0], rest) = list.split_first_chunk::<4>()? else {
            return None;
        };
        let (own, of) = rest.split_at_checked(wrapper_words(code).unwrap_or(0))?;
        let (&[of, producer, timestamp, 0], fields) = of.split_first_chunk::<4>()? else {
            return None;
        };
        let known = CLASSES
            .iter()
            .any(|&(_, known, words)| known == of && words == fields.len());
        if !known || [producer, timestamp] != [inner.producer, inner.timestamp] {
            return None;
        }
        let written = self.words(inner.own, fields.len().checked_add(own.len())?)?;
        (written == [fields, own].concat()).then_some(code)
    }

    fn words(&self, at: usize, count: usize) -> Option<Vec<u32>> {
        (0..count)
            .map(|word| self.u32_at(at.checked_add(word.checked_mul(4)?)?))
            .collect()
    }

    /// The list of the hop at `at`, and where its own words end.
    fn list(&self, at: usize, classes: &HashMap<u16, &str>) -> Option<(Vec<u32>, usize)> {
        let hop = self.hop(at)?;
        let class = match hop.class {
            HopClass::Declared(name) => name,
            HopClass::Tag(tag) => classes.get(&tag)?,
        };
        let &(_, code, words) = CLASSES.iter().find(|(name, _, _)| *name == class)?;
        let mut list = vec![code, hop.producer, hop.timestamp, 0];
        list.extend(self.words(hop.own, words)?);
        Some((list, hop.own.checked_add(words.checked_mul(4)?)?))
    }

    /// The readings of the entry at `at`, one for each count of own words that
    /// its wrapping hops can write. `wraps` is the number of hops that can
    /// still wrap another.
    fn readings(&self, at: usize, classes: &HashMap<u16, &str>, wraps: usize) -> Vec<Reading> {
        if let Some((list, end)) = self.list(at, classes) {
            return vec![Reading {
                list,
                end,
                wraps: false,
            }];
        }
        let Some((hop, wraps)) = self.hop(at).zip(wraps.checked_sub(1)) else {
            return Vec::new();
        };
        let class = match hop.class {
            HopClass::Declared(name) => Some(name),
            HopClass::Tag(tag) => classes.get(&tag).copied(),
        };
        let class =
            class.and_then(|class| WRAPPING_CLASSES.iter().find(|(name, _, _)| *name == class));
        let Some(&(class, _, own)) = class else {
            return Vec::new();
        };
        let mut readings = Vec::new();
        for inner in self.readings(hop.own, classes, wraps) {
            readings.extend((0..=own).filter_map(|written| {
                let words = self.words(inner.end, written)?;
                Some(Reading {
                    list: wrapper_list(class, hop.producer, hop.timestamp, &words, &inner.list)?,
                    end: inner.end.checked_add(written.checked_mul(4)?)?,
                    wraps: true,
                })
            }));
        }
        readings
    }

    /// Where the entry after `reading` starts: at its end, or after the u16
    /// `0` that a wrapping hop can write there.
    fn entry_after(&self, reading: &Reading) -> Option<usize> {
        if self.hop(reading.end).is_some() || !reading.wraps {
            return Some(reading.end);
        }
        let after = reading.end.checked_add(2)?;
        (self.u16_at(reading.end)? == 0 && self.hop(after).is_some()).then_some(after)
    }

    /// Whether the zero bytes that end a vector follow `reading`.
    fn ends_vector(&self, reading: &Reading) -> bool {
        let trailer: &[u8] = if reading.wraps {
            &WRAPPING_TRAILER
        } else {
            &VECTOR_TRAILER
        };
        let end = reading.end.checked_add(trailer.len());
        end.and_then(|end| self.lane.native_payload.get(reading.end..end)) == Some(trailer)
    }

    /// The hop lists of the vector whose marker is at `marker`, where its
    /// entries have one reading that fills it.
    fn lists(&self, marker: usize, classes: &HashMap<u16, &str>) -> Option<Vec<Vec<u32>>> {
        let count = self.count(marker)?;
        let mut open = vec![(Vec::new(), entries(marker)?)];
        for _ in 1..count {
            let mut next = Vec::new();
            for (lists, at) in &open {
                for reading in self.readings(*at, classes, MAX_WRAPS) {
                    let Some(start) = self.entry_after(&reading) else {
                        continue;
                    };
                    let mut lists: Vec<Vec<u32>> = lists.clone();
                    lists.push(reading.list);
                    if !next.contains(&(lists.clone(), start)) {
                        next.push((lists, start));
                    }
                }
            }
            if next.is_empty() || next.len() > MAX_READINGS {
                return None;
            }
            open = next;
        }
        let mut whole = BTreeSet::new();
        for (lists, at) in open {
            for reading in self.readings(at, classes, MAX_WRAPS) {
                if self.ends_vector(&reading) {
                    let mut lists = lists.clone();
                    lists.push(reading.list);
                    whole.insert(lists);
                }
            }
        }
        let one = whole.pop_first()?;
        whole.is_empty().then_some(one)
    }
}

/// The offset of the first entry of the vector whose marker is at `marker`.
fn entries(marker: usize) -> Option<usize> {
    marker.checked_sub(header::MARKER)?.checked_add(header::LEN)
}

#[cfg(test)]
mod tests;
