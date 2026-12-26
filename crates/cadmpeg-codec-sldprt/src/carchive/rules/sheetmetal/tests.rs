// SPDX-License-Identifier: Apache-2.0

use super::hem_chain;
use crate::carchive::reader::WalkedHemChain;
use crate::test_support::carchive::{declaration, read_with};
use cadmpeg_test_support::bytes::push_fields;

fn element(locals: [u32; 2]) -> Vec<u8> {
    let mut bytes = declaration("moHemEdgeChainElement_c");
    bytes.extend(declaration("moCompEdge_c"));
    bytes.extend(declaration("moUnitComponent_c"));
    push_fields(&mut bytes, "02 00 00 00 00*39 ff*16 00*20 00");
    bytes.extend(declaration("moEdgeRef_c"));
    push_fields(&mut bytes, "u32:1 u32:0 u32:2 u32:0 u32:0");
    bytes.extend(crate::resolved_features::selections::COMPACT_EDGE_VECTOR_MARKER);
    bytes.extend([0, 0]);
    for local in locals {
        bytes.extend(declaration("moFromSktEntSurfIdRep_c"));
        bytes.extend([0, 0]);
        bytes.extend(declaration("moFR_c"));
        push_fields(&mut bytes, "00 00 u32:31 u32:77");
        bytes.extend(local.to_le_bytes());
    }
    bytes.extend([0; 8]);
    bytes
}

#[test]
fn hem_chain_walk_keeps_each_counted_edge_component() {
    for locals in [vec![[3, 0]], vec![[3, 0], [4, 0]]] {
        let mut bytes = u16::try_from(locals.len()).unwrap().to_le_bytes().to_vec();
        for pair in &locals {
            bytes.extend(element(*pair));
        }
        read_with(&bytes, Some(17000), |reader| {
            hem_chain(reader).expect("the counted edge chain");
            let edges = locals
                .into_iter()
                .map(|pair| Some(pair.map(|local| vec![74, 31, 77, 0, local]).to_vec()))
                .collect();
            assert_eq!(
                reader.hem_chains,
                [WalkedHemChain {
                    start: 0,
                    end: bytes.len(),
                    edges
                }]
            );
            assert_eq!(reader.p, bytes.len());
        });
    }
}

#[test]
fn hem_chain_walk_keeps_the_slot_of_an_unread_edge() {
    let mut bytes = 2_u16.to_le_bytes().to_vec();
    bytes.extend(element([3, 0]));
    bytes.extend(declaration("moHemEdgeChainElement_c"));
    bytes.extend([0, 0]);
    read_with(&bytes, Some(17000), |reader| {
        hem_chain(reader).expect("a chain with a null component");
        assert_eq!(
            reader.hem_chains[0].edges,
            [
                Some(vec![vec![74, 31, 77, 0, 3], vec![74, 31, 77, 0, 0]]),
                None,
            ]
        );
    });
}
