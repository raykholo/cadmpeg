// SPDX-License-Identifier: Apache-2.0

use std::collections::BTreeMap;
use std::path::Path;

use super::*;
use crate::container::{AlibreContainer, SAB_STREAM};

#[test]
fn corpus_save_format_33_retains_unverified_admission() {
    let corpus = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../corpus/alibre");
    let mut paths: Vec<_> = std::fs::read_dir(corpus)
        .unwrap()
        .map(|entry| entry.unwrap().path())
        .filter(|path| {
            matches!(
                path.extension().and_then(|extension| extension.to_str()),
                Some("AD_PRT" | "AD_SMP")
            )
        })
        .collect();
    paths.sort();
    assert!(!paths.is_empty());
    for path in paths {
        let bytes = std::fs::read(&path).unwrap();
        let arena = DecodeArena::new();
        let policy = DecodePolicy::default();
        let (ctx, root) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).unwrap();
        let container = AlibreContainer::open(&ctx, root).unwrap();
        let stream = container.stream(&ctx, SAB_STREAM).unwrap();
        let kernel = crate::dialect::kernel_stream(stream.window()).unwrap();
        assert_eq!(kernel.header.metadata.save_format_major(), Some(33));
        assert_eq!(kernel.header.metadata.save_format_minor(), Some(0));
        let classification = crate::dialect::classify(Some(&kernel));
        assert!(classification.kernel_loss().is_some());
        let limit = cadmpeg_asm::acis_header::solved_record_limit_with_header(
            stream.window(),
            &kernel.header,
        );
        let mut records = cadmpeg_asm::sab::frame_for_header(
            &ctx,
            stream.window(),
            kernel.records_at,
            limit.unwrap_or(stream.window().len()),
            cadmpeg_asm::kernel_header::RefWidth::Four,
            &kernel.header.metadata,
            limit.is_none(),
        )
        .unwrap();
        let mut classes = BTreeMap::<_, usize>::new();
        for record in &records {
            *classes.entry(record.name.clone()).or_default() += 1;
        }
        let removed = cadmpeg_asm::sab::normalize_extended_base(
            &mut records,
            kernel.header.metadata.save_format_version,
        );
        println!(
            "{}: framed classes {classes:?}; removed base integers {}, body integers {}; exact semantic end consumption unproven",
            path.file_name().unwrap().to_string_lossy(),
            removed.base_integers,
            removed.body_integers,
        );
        let part = decode(&bytes);
        println!("part measures: {:?}", measured_body(part.ir()));
        let twin = path.with_extension("stp");
        if twin.is_file() {
            let twin_bytes = std::fs::read(twin).unwrap();
            let result = cadmpeg_codec_step::StepCodec::default()
                .decode(&mut Cursor::new(twin_bytes), &DecodeOptions::default())
                .unwrap();
            println!("STEP measures: {:?}", measured_body(result.ir()));
        } else {
            println!("STEP twin absent");
        }
    }
}
