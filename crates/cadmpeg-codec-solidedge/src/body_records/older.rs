// SPDX-License-Identifier: Apache-2.0
//! Body records of the older part owner (`docs/formats/solidedge.md` §12.3).

use cadmpeg_core::decode::View;

use super::{
    identifiers, table_end, DesignBody, Reader, CREATOR_OBJECT, END, KIND_DESIGN, OWNER_CLASS,
};
use crate::layout::{
    part_owner_body_record as record, part_owner_body_tail as tail,
    part_owner_function_end as function_end, part_owner_older_body_ones as ones,
    part_owner_older_body_start as start,
};
use crate::psm::{Cluster, TypeTable};

/// The record kind of a construction body.
const KIND_CONSTRUCTION: u8 = 2;
/// The marker of a design body record.
const MARKER_DESIGN: u8 = 0x06;
/// The marker of a construction body record.
const MARKER_CONSTRUCTION: u8 = 0x05;
/// The last function name of an older part owner, with its zero byte.
const LAST_FUNCTION: &[u8] = b"JMPartOwnerTransFunction\0";

/// The design body records of one older owner object. `None` unless at least
/// one record reads and the records end at [`END`].
pub(super) fn records(bytes: &[u8]) -> Option<Vec<DesignBody>> {
    let table_end = table_end(bytes)?;
    let first = table_end.checked_add(start::LEN)?;
    if bytes.get(table_end.checked_add(start::PREFIX)?..first)? != start::PREFIX_VALUE {
        return None;
    }
    let mut reader = Reader { bytes, at: first };
    let mut design = Vec::new();
    while View::u32_le_at(bytes, reader.at)? != END {
        body(&mut reader, &mut design)?;
    }
    (reader.at > first).then_some(design)
}

/// Read the next record and add its body to `bodies`, if it is a design body.
fn body(reader: &mut Reader<'_>, bodies: &mut Vec<DesignBody>) -> Option<()> {
    let head = reader.take(record::LEN)?;
    if head.get(record::ZERO) != Some(&record::ZERO_VALUE) {
        return None;
    }
    let design = match (*head.get(record::KIND)?, *head.get(record::MARKER)?) {
        (KIND_DESIGN, MARKER_DESIGN) => true,
        (KIND_CONSTRUCTION, MARKER_CONSTRUCTION) => false,
        _ => return None,
    };
    let fields = reader.take(tail::LEN)?;
    let creator = reader.u32()?;
    if fields.get(tail::CREATOR_FORM) != Some(&CREATOR_OBJECT)
        || View::u32_le_at(fields, tail::BODY_ID) != Some(creator)
    {
        return None;
    }
    if design {
        let words = reader.take(ones::LEN)?;
        if View::u32_le_at(words, ones::ONE) != Some(ones::ONE_VALUE)
            || View::u32_le_at(words, ones::ONE_REPEAT) != Some(ones::ONE_REPEAT_VALUE)
        {
            return None;
        }
    }
    let features = identifiers(reader.counted(4)?)?;
    if design {
        bodies.push(DesignBody {
            creator: Some(creator),
            features,
        });
    }
    Some(())
}

/// Whether the document has older feature storage and each part owner ends
/// without body records.
pub(crate) fn stores_no_record(cluster: &Cluster<'_>, types: &TypeTable) -> bool {
    let mut owners = cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(OWNER_CLASS))
        .peekable();
    types.has_legacy_feature_storage()
        && owners.peek().is_some()
        && owners.all(|owner| ends_at_functions(owner.bytes))
}

/// Whether the owner object ends with the references of its last function.
fn ends_at_functions(bytes: &[u8]) -> bool {
    crate::features::counted_name_end(bytes, LAST_FUNCTION).is_some_and(|end| {
        end.checked_add(function_end::LEN) == Some(bytes.len())
            && end
                .checked_add(function_end::REFERENCE_COUNT)
                .and_then(|at| View::u32_le_at(bytes, at))
                == Some(function_end::REFERENCE_COUNT_VALUE)
    })
}

#[cfg(test)]
mod tests;
