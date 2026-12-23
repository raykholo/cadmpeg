// SPDX-License-Identifier: Apache-2.0
//! Body records of `CLSID_JMPartOwner` (`docs/formats/solidedge.md` §12.3).

use std::collections::BTreeSet;

use cadmpeg_core::decode::View;

use crate::layout::{
    part_owner_bodies as owner, part_owner_body_count as record_count,
    part_owner_body_entry as entry, part_owner_body_form as record_form,
    part_owner_body_record as record, part_owner_body_tail as tail, part_owner_body_zeros as zeros,
};
use crate::psm::{Cluster, TypeTable};

pub(crate) mod older;

/// The object class that holds the body records.
const OWNER_CLASS: &str = "CLSID_JMPartOwner";
/// The record kind of a design body.
const KIND_DESIGN: u8 = 1;
/// The record kind of a construction body.
const KIND_CONSTRUCTION: u8 = 2;
/// The record markers read (§12.3).
const MARKERS: [u8; 4] = [0x04, 0x84, 0x86, 0x9c];
/// The marker bit that selects a record form and a tail value.
const HAS_FORM: u8 = 0x80;
/// The marker bit that selects the bodies a multi-body Boolean combined.
const HAS_COMBINED: u8 = 0x02;
/// The marker bits that select a counted name after the feature list.
const HAS_SOURCE_NAME: u8 = 0x18;
/// The creator form that states a feature object identifier.
const CREATOR_OBJECT: u8 = 1;
/// The creator form that states a counted name.
const CREATOR_NAME: u8 = 2;
/// The record-form bit that selects the eight zero bytes after the form.
const LONG_FORM: u32 = 0x8000_0000;
/// The record-form bit that a record with combined bodies sets.
const COMBINED: u32 = 0x0400;
/// The record-form bit that states a body name and ordinal.
const NAMED: u32 = 1;
/// The value that follows the last record.
const END: u32 = 15;
/// The entries that one byte of the block before the entry table covers.
const ENTRIES_PER_BLOCK_BYTE: usize = 8;

/// The feature objects of one design body record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct DesignBody {
    /// The body identifier (§12.1). `None` where an older record states none.
    pub(crate) body: Option<u32>,
    /// The feature object that created the body. `None` where the record names
    /// the creator by text.
    pub(crate) creator: Option<u32>,
    /// The feature objects that the record lists.
    pub(crate) features: BTreeSet<u32>,
}

/// The feature objects of one construction body record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ConstructionBody {
    /// The body identifier (§12.1).
    pub(crate) body: u32,
    /// The feature object that created the body. `None` where the record names
    /// the creator by text.
    pub(crate) creator: Option<u32>,
    /// The feature objects that the record lists.
    pub(crate) features: BTreeSet<u32>,
}

/// The body records of one owner object, each kind in stored order.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct BodyRecords {
    pub(crate) design: Vec<DesignBody>,
    pub(crate) construction: Vec<ConstructionBody>,
}

impl BodyRecords {
    /// The design body record of a document whose records state one design body.
    pub(crate) fn sole_design(&self) -> Option<&DesignBody> {
        match self.design.as_slice() {
            [body] => Some(body),
            _ => None,
        }
    }
}

/// The body records of a document. `None` where no record set reads, or where
/// more than one does.
pub(crate) fn body_records(cluster: &Cluster<'_>, types: &TypeTable) -> Option<BodyRecords> {
    let older_form = types.has_legacy_feature_storage();
    let mut sets = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
        .filter_map(|object| {
            records(object.bytes).or_else(|| {
                let design = older_form.then(|| older::records(object.bytes)).flatten()?;
                Some(BodyRecords {
                    design,
                    ..BodyRecords::default()
                })
            })
        });
    let found = sets.next()?;
    sets.next().is_none().then_some(found)
}

/// The offset after the entry table of an owner object. The table starts one
/// byte later for each further eight entries.
fn table_end(bytes: &[u8]) -> Option<usize> {
    let entries = usize::try_from(View::u32_le_at(bytes, owner::ENTRY_COUNT)?).ok()?;
    entries
        .checked_mul(entry::LEN)?
        .checked_add(owner::LEN)?
        .checked_add(
            entries
                .checked_sub(1)
                .map_or(0, |rest| rest / ENTRIES_PER_BLOCK_BYTE),
        )
}

/// The feature object identifiers of a list.
fn identifiers(list: &[u8]) -> Option<BTreeSet<u32>> {
    (0..list.len() / 4)
        .map(|index| View::u32_le_at(list, index * 4))
        .collect()
}

/// The body records of one owner object. `None` unless the counted records end
/// at [`END`].
fn records(bytes: &[u8]) -> Option<BodyRecords> {
    let count_at = table_end(bytes)?.checked_add(record_count::RECORD_COUNT)?;
    let count = usize::try_from(View::u32_le_at(bytes, count_at)?).ok()?;
    let mut reader = Reader {
        bytes,
        at: count_at.checked_add(4)?,
    };
    let remaining = bytes.get(reader.at..)?.len();
    if count == 0 || count > remaining / (record::LEN + tail::LEN) {
        return None;
    }
    let mut bodies = BodyRecords::default();
    for _ in 0..count {
        reader.record(&mut bodies)?;
    }
    (reader.u32()? == END).then_some(bodies)
}

/// A position in the records of one owner object.
struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Reader<'a> {
    fn take(&mut self, len: usize) -> Option<&'a [u8]> {
        let end = self.at.checked_add(len)?;
        let window = self.bytes.get(self.at..end)?;
        self.at = end;
        Some(window)
    }

    fn u32(&mut self) -> Option<u32> {
        View::u32_le_at(self.take(4)?, 0)
    }

    /// A `u32` count and that many units of `width` bytes.
    fn counted(&mut self, width: usize) -> Option<&'a [u8]> {
        let count = usize::try_from(self.u32()?).ok()?;
        self.take(count.checked_mul(width)?)
    }

    /// Read the next record and add its body to `bodies`, if its kind is read.
    fn record(&mut self, bodies: &mut BodyRecords) -> Option<()> {
        let head = self.take(record::LEN)?;
        let marker = *head.get(record::MARKER)?;
        if head.get(record::ZERO) != Some(&record::ZERO_VALUE) || !MARKERS.contains(&marker) {
            return None;
        }
        let form = if marker & HAS_FORM == 0 {
            0
        } else {
            let form = View::u32_le_at(self.take(record_form::LEN)?, record_form::FORM)?;
            if form & LONG_FORM != 0 {
                self.take(zeros::LEN)?;
            }
            form
        };
        let combined = marker & HAS_COMBINED != 0;
        if combined != (form & COMBINED != 0) || (combined && form & NAMED != 0) {
            return None;
        }
        let fixed = self.take(tail::LEN)?;
        let body = View::u32_le_at(fixed, tail::BODY_ID)?;
        let creator = match *fixed.get(tail::CREATOR_FORM)? {
            CREATOR_OBJECT => Some(self.u32()?),
            CREATOR_NAME => {
                self.counted(1)?;
                None
            }
            _ => return None,
        };
        if combined {
            self.counted(4)?;
        }
        let list = self.counted(4)?;
        if marker & HAS_SOURCE_NAME != 0 {
            self.counted(1)?;
        }
        if form & NAMED != 0 {
            // The name, then the body ordinal.
            self.counted(2)?;
            self.u32()?;
        } else if marker & HAS_FORM != 0 {
            self.u32()?;
        }
        if combined {
            // The combining features, then the bodies they combined.
            self.counted(4)?;
            self.counted(4)?;
        }
        let features = identifiers(list)?;
        match head.get(record::KIND) {
            Some(&KIND_DESIGN) => bodies.design.push(DesignBody {
                body: Some(body),
                creator,
                features,
            }),
            Some(&KIND_CONSTRUCTION) => bodies.construction.push(ConstructionBody {
                body,
                creator,
                features,
            }),
            _ => {}
        }
        Some(())
    }
}

#[cfg(test)]
mod tests;
