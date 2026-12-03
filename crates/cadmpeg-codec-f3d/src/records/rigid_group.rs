// SPDX-License-Identifier: Apache-2.0
use crate::records::feature::scope::DesignParameterScope;
use cadmpeg_core::decode::u64_from_index;
#[derive(Debug, Clone, Copy)]
pub(crate) struct OrdinaryRigidGroupTail {
    pub(crate) previous_history: usize,
    second_reference: usize,
    prefix: usize,
    final_reference: usize,
    zero_tail: usize,
    end: usize,
}

impl OrdinaryRigidGroupTail {
    fn new(additional_reference: bool, wide_field: bool) -> Self {
        use crate::layout::ordinary_rigid_group_tail_76 as short;
        use crate::layout::ordinary_rigid_group_tail_88 as long;
        let reference_width = long::PREVIOUS_HISTORY_STATE_ID - long::ADDITIONAL_REFERENCE;
        let reference_shift = usize::from(additional_reference) * reference_width;
        let second_reference = short::SECOND_REFERENCE + reference_shift;
        let prefix = second_reference + reference_width;
        let narrow_width = short::THIRD_REFERENCE - short::SECOND_REFERENCE - reference_width;
        let wide_width = long::THIRD_REFERENCE - long::SECOND_REFERENCE - reference_width;
        let field_width = if wide_field { wide_width } else { narrow_width };
        let final_reference = prefix + field_width;
        let zero_tail = final_reference + reference_width;
        Self {
            previous_history: short::PREVIOUS_HISTORY_STATE_ID + reference_shift,
            second_reference,
            prefix,
            final_reference,
            zero_tail,
            end: zero_tail
                + if wide_field {
                    long::LEN - long::ZERO_TAIL
                } else {
                    short::LEN - short::ZERO_TAIL
                },
        }
    }

    fn unique_closed(length: usize, candidates: impl Iterator<Item = Self>) -> Option<Self> {
        let mut closed = candidates.filter(|candidate| candidate.end == length);
        let candidate = closed.next()?;
        closed.next().is_none().then_some(candidate)
    }

    pub(crate) fn for_length(length: usize) -> Option<Self> {
        Self::unique_closed(
            length,
            [false, true].into_iter().flat_map(|additional| {
                [false, true]
                    .into_iter()
                    .map(move |wide| Self::new(additional, wide))
            }),
        )
    }

    pub(crate) fn read(tail: &[u8]) -> Option<Self> {
        use crate::layout::ordinary_rigid_group_tail_76 as short;
        let target = |at| crate::bytes::local_reference_target(tail, at, false).is_some();
        if !tail
            .get(short::ZERO_RUN..short::FIRST_REFERENCE)?
            .iter()
            .all(|byte| *byte == 0)
            || !target(short::FIRST_REFERENCE)
        {
            return None;
        }
        Self::unique_closed(
            tail.len(),
            [false, true].into_iter().filter_map(|additional| {
                let narrow = Self::new(additional, false);
                if additional && !target(short::PREVIOUS_HISTORY_STATE_ID) {
                    return None;
                }
                let mut field = cadmpeg_core::decode::View::over_retained(tail);
                field.seek(narrow.prefix)?;
                let wide = match field.u8()? {
                    0 => false,
                    1 => true,
                    _ => return None,
                };
                let candidate = Self::new(additional, wide);
                (target(candidate.second_reference)
                    && target(candidate.final_reference)
                    && tail
                        .get(candidate.zero_tail..candidate.end)?
                        .iter()
                        .all(|byte| *byte == 0))
                .then_some(candidate)
            }),
        )
    }
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct RigidGroupLayout {
    pub(crate) members: usize,
    pub(crate) count_at: usize,
    pub(crate) pathless_reference: usize,
    pub(crate) first_reference: usize,
    pub(crate) stride: usize,
    pub(crate) empty_table: usize,
}

impl RigidGroupLayout {
    pub(crate) fn new(frame_length: u64, tail_length: u64) -> Option<Self> {
        let mut candidates = [false, true]
            .into_iter()
            .filter_map(|alternate| Self::with_prologue(frame_length, tail_length, alternate));
        let layout = candidates.next()?;
        candidates.next().is_none().then_some(layout)
    }

    fn with_prologue(frame_length: u64, tail_length: u64, alternate: bool) -> Option<Self> {
        use crate::layout::assembly_alternate_rigid_group_prefix as expanded;
        use crate::layout::assembly_rigid_as_built_scope as ordinary;
        use crate::layout::assembly_typed_rigid_group_scope as typed;
        let (kind_end, count_at, first_reference, stride, empty_base) =
            if OrdinaryRigidGroupTail::for_length(usize::try_from(tail_length).ok()?).is_some() {
                (
                    ordinary::SCOPE_TAIL,
                    ordinary::LOCATOR_COUNT,
                    ordinary::FIRST_LOCATOR_REFERENCE,
                    ordinary::SECOND_LOCATOR_REFERENCE - ordinary::FIRST_LOCATOR_REFERENCE,
                    ordinary::REFERENCE_COUNT,
                )
            } else if tail_length == u64_from_index(typed::LEN - typed::SCOPE_TAIL) {
                (
                    typed::SCOPE_TAIL,
                    typed::LOCATOR_COUNT,
                    typed::FIRST_LOCATOR_REFERENCE,
                    typed::SECOND_LOCATOR_REFERENCE - typed::FIRST_LOCATOR_REFERENCE,
                    typed::REFERENCE_COUNT,
                )
            } else {
                return None;
            };
        let shift = if alternate {
            expanded::PATHLESS_LOCATOR_REFERENCE - ordinary::PATHLESS_LOCATOR_REFERENCE
        } else {
            0
        };
        let kind_end = kind_end.checked_add(shift)?;
        let base = u64_from_index(kind_end.checked_sub(2_usize.checked_mul(stride)?)?)
            .checked_add(tail_length)?;
        let member_bytes = usize::try_from(frame_length.checked_sub(base)?).ok()?;
        if !member_bytes.is_multiple_of(stride) || member_bytes / stride < 2 {
            return None;
        }
        let empty_table = empty_base
            .checked_add(shift)?
            .checked_add(member_bytes.checked_sub(2_usize.checked_mul(stride)?)?)?;
        Some(Self {
            members: member_bytes / stride,
            count_at: count_at.checked_add(shift)?,
            pathless_reference: ordinary::PATHLESS_LOCATOR_REFERENCE.checked_add(shift)?,
            first_reference: first_reference.checked_add(shift)?,
            stride,
            empty_table,
        })
    }

    pub(crate) fn prologue_matches(self, frame: cadmpeg_core::decode::View<'_>) -> bool {
        use crate::layout::assembly_alternate_rigid_group_prefix as alternate;
        use crate::layout::assembly_rigid_as_built_scope as ordinary;
        let bytes = frame.window();
        let zero = |range: std::ops::Range<usize>| {
            bytes
                .get(range)
                .is_some_and(|run| run.iter().all(|byte| *byte == 0))
        };
        if self.pathless_reference == alternate::PATHLESS_LOCATOR_REFERENCE {
            zero(alternate::ZERO_RUN_8..alternate::LEADING_BLOCK_PRESENCE)
                && bytes.get(alternate::LEADING_BLOCK_PRESENCE)
                    == Some(&alternate::LEADING_BLOCK_PRESENCE_VALUE)
                && bytes.get(alternate::PROPERTY_BLOCK_PRESENCE)
                    == Some(&alternate::PROPERTY_BLOCK_PRESENCE_VALUE)
                && cadmpeg_core::decode::View::u32_le_at(bytes, alternate::PROPERTY_COUNT)
                    == Some(alternate::PROPERTY_COUNT_VALUE)
                && bytes.get(alternate::ZERO_SEPARATOR) == Some(&alternate::ZERO_SEPARATOR_VALUE)
        } else {
            zero(ordinary::ZERO_RUN_8..ordinary::LEADING_BLOCK_PRESENCE)
                && bytes.get(ordinary::LEADING_BLOCK_PRESENCE)
                    == Some(&ordinary::LEADING_BLOCK_PRESENCE_VALUE)
                && bytes.get(ordinary::PROPERTY_BLOCK_PRESENCE)
                    == Some(&ordinary::PROPERTY_BLOCK_PRESENCE_VALUE)
                && bytes.get(ordinary::ZERO_SEPARATOR) == Some(&ordinary::ZERO_SEPARATOR_VALUE)
        }
    }

    pub(crate) fn for_scope(scope: &DesignParameterScope) -> Option<Self> {
        if scope.kind() != crate::records::feature::scope::DesignFeatureKind::AsBuilt
            || !scope.reference_members().is_empty()
        {
            return None;
        }
        Self::new(
            scope.frame_length(),
            scope
                .paired_byte_offset()
                .checked_sub(scope.feature_ordinal_offset())?,
        )
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn rigid_group_tail_requires_unique_exact_closure() {
        use super::OrdinaryRigidGroupTail;
        let candidate = OrdinaryRigidGroupTail::new(false, false);
        assert!(OrdinaryRigidGroupTail::unique_closed(76, [candidate].into_iter()).is_some());
        assert!(OrdinaryRigidGroupTail::unique_closed(77, [candidate].into_iter()).is_none());
        assert!(
            OrdinaryRigidGroupTail::unique_closed(76, [candidate, candidate].into_iter()).is_none()
        );
        for length in 0..=196 {
            let expected = matches!(length, 76 | 77 | 87 | 88);
            assert_eq!(
                OrdinaryRigidGroupTail::for_length(length).is_some(),
                expected
            );
        }
    }
}
