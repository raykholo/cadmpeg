// SPDX-License-Identifier: Apache-2.0

use super::extrusion_lane;
use crate::resolved_features::terminations::extrusion_end_specs;

/// The draft words of the block inside the extrusion's object reach its end
/// spec.
#[test]
fn the_draft_words_of_the_block_reach_the_end_spec() {
    let block = 200;
    let draft = |words: [u8; 4]| {
        let mut payload = vec![0; 400];
        payload[100..102].copy_from_slice(&[0x0c, 0x8e]);
        payload[block + 2] = 1;
        payload[block + 5] = 1;
        for (index, word) in words.into_iter().enumerate() {
            payload[block + 16 + 4 * index] = word;
        }
        payload[block + 40..block + 42].copy_from_slice(&[0x4f, 0x82]);
        let (histories, lane) = extrusion_lane(payload);
        let arena = cadmpeg_core::decode::DecodeArena::new();
        let (ctx, _) = cadmpeg_core::decode::DecodeContext::from_root_bytes(
            &lane.native_payload,
            &arena,
            &cadmpeg_core::decode::DecodePolicy::service(),
        )
        .unwrap();
        let specs = extrusion_end_specs(
            &ctx,
            &histories,
            std::slice::from_ref(&lane),
            &crate::resolved_features::extrusion_start::WalkedStartTags::default(),
        )
        .unwrap();
        specs["extrusion"]
            .draft
            .map(|draft| (draft.first, draft.second))
    };
    assert_eq!(draft([1, 0, 0, 0]), Some((Some(false), None)));
    assert_eq!(draft([1, 1, 1, 0]), Some((Some(true), Some(false))));
    assert_eq!(draft([0, 0, 0, 0]), None);
    assert_eq!(draft([1, 0, 2, 0]), None);
}
