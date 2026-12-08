// SPDX-License-Identifier: Apache-2.0

use crate::loss::SldprtLossCode;

use super::decode;

#[test]
fn detail_folder_with_note_child_does_not_stop_walk() {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../");
    let code = SldprtLossCode::FeatureInputArchiveWalkStopped.kind();
    let decoded = decode(
        std::fs::read(format!(
            "{root}corpus/nist-pmi/sldprt/nist_ftc_06_asme1_rd_sw1802.SLDPRT"
        ))
        .unwrap(),
    );
    assert!(
        !decoded.report().losses.iter().any(|l| l.code == code),
        "walk stopped"
    );
}
