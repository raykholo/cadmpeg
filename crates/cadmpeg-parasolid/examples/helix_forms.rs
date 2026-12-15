// SPDX-License-Identifier: Apache-2.0
//! Count helix-form references in extracted neutral-binary partition streams.

use std::collections::BTreeMap;

use cadmpeg_parasolid::records::PrimaryRecords;

fn census(records: &PrimaryRecords<'_>) -> BTreeMap<String, usize> {
    let nodes: Vec<_> = records.nodes().collect();
    let mut counts = BTreeMap::new();
    for form in nodes.iter().filter(|node| matches!(node.kind(), 163 | 184)) {
        let family = if form.kind() == 163 {
            "HELIX_CU_FORM"
        } else {
            "HELIX_SU_FORM"
        };
        let mut add = |key: &str| {
            *counts.entry(format!("{family}.{key}")).or_default() += 1;
        };
        add("nodes");
        let data: Vec<_> = nodes
            .iter()
            .filter(|node| node.pointer("analytic_form") == Some(form.index()))
            .collect();
        if data.is_empty() {
            add("unreferenced");
        }
        for datum in data {
            add(&format!("referrer_type_{}", datum.kind()));
            for carrier in nodes.iter().filter(|node| {
                matches!(node.kind(), 124 | 134)
                    && node.pointer("data") == Some(datum.index())
            }) {
                add(&format!("carrier_type_{}", carrier.kind()));
                let nurbs = carrier.pointer("nurbs").and_then(|index| {
                    nodes.iter().find(|node| {
                        node.index() == index
                            && node.kind() == if carrier.kind() == 124 { 126 } else { 136 }
                    })
                });
                add(if nurbs.is_some() {
                    "nurbs_present"
                } else {
                    "nurbs_absent"
                });
                add("transfer_unchecked");
                for field in ["axis", "radius", "pitch", "handedness"] {
                    add(&format!("{field}_agreement_unestablished"));
                }
            }
        }
    }
    counts
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut totals = BTreeMap::<String, usize>::new();
    for path in std::env::args_os().skip(1) {
        let bytes = std::fs::read(path)?;
        let records = PrimaryRecords::read(&bytes)?.ok_or("not a partition stream")?;
        if records.stop_offset().is_some() {
            return Err("incomplete partition stream".into());
        }
        for (key, count) in census(&records) {
            *totals.entry(key).or_default() += count;
        }
    }
    println!("{}", serde_json::to_string(&totals)?);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn helix_form_reference_does_not_imply_carrier_agreement() {
        let description = b": TRANSMIT FILE (partition) synthetic";
        let schema = b"SCH_999_13006";
        let mut bytes = b"PS".to_vec();
        bytes.extend_from_slice(&u32::try_from(description.len()).unwrap().to_be_bytes());
        bytes.extend_from_slice(description);
        bytes.extend_from_slice(&u32::try_from(schema.len()).unwrap().to_be_bytes());
        bytes.extend_from_slice(schema);
        bytes.extend_from_slice(&0u32.to_be_bytes());
        bytes.extend_from_slice(&[0, 135, 0, 2, 0, 0, 3]);
        bytes.extend_from_slice(&[0, 163, 0, 3]);
        for value in [0f64, 0., 0., 0., 0., 1.] {
            bytes.extend_from_slice(&value.to_be_bytes());
        }
        bytes.push(b'+');
        for value in [0f64, 1., 2., 0., 0.001] {
            bytes.extend_from_slice(&value.to_be_bytes());
        }
        bytes.extend_from_slice(&[0, 1, 0, 1]);
        let records = PrimaryRecords::read(&bytes).unwrap().unwrap();
        assert_eq!(records.stop_offset(), None);
        let counts = census(&records);
        assert_eq!(counts["HELIX_CU_FORM.nodes"], 1);
        assert_eq!(counts["HELIX_CU_FORM.referrer_type_135"], 1);
        assert!(!counts.contains_key("HELIX_CU_FORM.nurbs_present"));
    }
}
