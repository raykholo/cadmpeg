// SPDX-License-Identifier: Apache-2.0

use crate::loss::SldprtLossCode;

use super::decode;

/// Corpus parts whose feature stream ends with a `moFavoriteHandle_c`.
const PARTS: [&str; 2] = [
    "corpus/sldprt/Pair2/extrude_start_offset_pos.SLDPRT",
    "corpus/sldprt/Pair2/extrude_start_offset_flip.SLDPRT",
];

/// The archive walk reads the bytes after the last favourite handle as the
/// stream end instead of a class declaration.
#[test]
fn a_last_favourite_handle_does_not_stop_the_walk() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../");
    let code = SldprtLossCode::FeatureInputArchiveWalkStopped.kind();
    for part in PARTS {
        let decoded = decode(std::fs::read(format!("{root}{part}")).unwrap());
        let stopped: Vec<&str> = decoded
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code == code)
            .map(|loss| loss.message.as_str())
            .collect();
        assert!(stopped.is_empty(), "{part}: {stopped:?}");
    }
}
