// SPDX-License-Identifier: Apache-2.0
use crate::decode::kernel_loss;
use cadmpeg_asm::brep::loss::AsmLoss;
use cadmpeg_asm::brep::open_bodies::{Gap, NearlyClosedBody};
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::report::Severity;

#[test]
fn stored_and_omitted_body_boundaries_have_distinct_codes() {
    for (gap, code) in [
        (
            Gap::Stored,
            crate::loss::InventorLossCode::TopologyBodyNearlyClosed,
        ),
        (
            Gap::LeftOut,
            crate::loss::InventorLossCode::TopologyBodyFaceLeftOut,
        ),
    ] {
        let body = NearlyClosedBody {
            body: BodyId::mint("inventor:brep:entity#0").unwrap(),
            faces: 23,
            open_edges: 3,
            edges: 36,
            one_sided_inner_faces: 0,
            gap,
        };
        let note = kernel_loss(&AsmLoss::BodyGap(&body));
        let expected = code.note(String::new());
        assert_eq!(note.code, expected.code);
        assert_eq!(note.severity, Severity::Warning);
    }
}
