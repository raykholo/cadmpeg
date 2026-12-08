//! A zip holding several CAD designs becomes one pair per design.
//!
//! Every upload route ends in `save_checked_input`, which calls `plan` for a `.zip` and, when the
//! zip holds two or more designs, `add_children` inside the intake transaction. The pair that
//! keeps the original zip is then `expanded` (it leaves every checker list and count) and each
//! design names it in `parent_pair_id`. A zip with one design is left as one pair; a zip with no
//! design, or one that cannot be opened, ends in the terminal status `unknown` with a plain
//! reason, so no zip waits in `new`. `expand_existing` does the same for a zip pair that is
//! already stored (the `expand-zip-pair` admin command).
use super::bundles::{self, Entry, Set};
use super::*;

/// One design found in the zip: its files and what the CAD reader says it is.
pub(super) struct Design {
    set: Set,
    program: String,
    version: Option<String>,
    /// The STEP of the same stem could not be read, so the design is kept without it.
    step_ok: bool,
}
pub(super) enum Plan {
    /// One design: the zip stays one pair, as before.
    Whole,
    /// Nothing to make a pair of, or the zip could not be opened: the reason the pair ends as
    /// `unknown`.
    Unusable(String),
    /// Two or more designs. `staging` holds the unpacked files until the pairs are committed.
    Many {
        entries: Vec<Entry>,
        designs: Vec<Design>,
        _staging: Temporary,
    },
}
impl Plan {
    /// How many pairs the zip becomes (0 when it is not split).
    pub(super) fn designs(&self) -> usize {
        match self {
            Plan::Many { designs, .. } => designs.len(),
            _ => 0,
        }
    }
    /// The unpacked bytes that become extra stored files.
    pub(super) fn bytes(&self) -> i64 {
        match self {
            Plan::Many {
                entries, designs, ..
            } => designs
                .iter()
                .flat_map(|d| set_ids(&d.set))
                .map(|i| entries[i].file.size)
                .sum(),
            _ => 0,
        }
    }
}
fn set_ids(set: &Set) -> Vec<usize> {
    std::iter::once(set.native)
        .chain(set.step)
        .chain(set.models.iter().copied())
        .chain(set.sheets.iter().copied())
        .chain(set.pdf)
        .collect()
}
/// A file worth keeping from a zip: a CAD design, its STEP or drawing sheets. Documents, images
/// and the rest of an archive's contents are not pairs.
fn cad_file(ext: &str) -> bool {
    native_ext(ext) || drawing_ext(ext) || matches!(ext, "dxf" | "bin")
}

/// Unpacks `zip` into a private staging folder beside the pairs and finds its designs, pairing
/// each with the STEP of the same name. Blocking: call it from a blocking task.
pub(super) fn plan(st: &AppState, zip: &std::path::Path, budget: u64) -> Plan {
    let pairs = st.data_dir.join("pairs");
    if std::fs::create_dir_all(&pairs).is_err() {
        return Plan::Unusable("The zip could not be unpacked here.".into());
    }
    let staging = Temporary(pairs.join(format!(".split-{:032x}", rand::random::<u128>())));
    let all = match bundles::unpack(zip, &staging.0, budget) {
        Ok(entries) => entries,
        Err(e) => return Plan::Unusable(format!("The zip was not split into designs: {}", e.1)),
    };
    let total = all.iter().filter(|e| !e.blocked).count();
    let entries: Vec<Entry> = all
        .into_iter()
        .filter(|e| !e.blocked && e.file.size > 0 && cad_file(&e.file.ext))
        .collect();
    let mut designs = Vec::new();
    for ids in bundles::groups(&entries) {
        let Ok(set) = bundles::classify_final(&entries, &ids) else {
            continue;
        };
        let native = &entries[set.native].file;
        if !(native_ext(&native.ext) || drawing_ext(&native.ext)) {
            continue;
        }
        let (program, version) = if drawing_ext(&native.ext) && set.sheets.is_empty() {
            ("unknown format".into(), None)
        } else if !set.sheets.is_empty() {
            match bundles::verified(st, native) {
                Ok(identity) => identity,
                Err(_) => continue,
            }
        } else {
            bundles::verified(st, native).unwrap_or_else(|_| {
                (
                    crate::formats::program_for(&native.ext)
                        .unwrap_or_else(|| "unknown format".into()),
                    None,
                )
            })
        };
        let step_ok = set
            .step
            .is_none_or(|i| bundles::verified(st, &entries[i].file).is_ok());
        designs.push(Design {
            set,
            program,
            version,
            step_ok,
        });
    }
    match designs.len() {
        0 => Plan::Unusable(format!(
            "The zip holds no CAD design we can make a pair of ({total} file{} inside), so it was not split.",
            if total == 1 { "" } else { "s" }
        )),
        1 => Plan::Whole,
        _ => Plan::Many {
            entries,
            designs,
            _staging: staging,
        },
    }
}

/// Ends a pair as `unknown` with a plain reason: nothing is left waiting in `new`.
pub(super) fn terminal(c: &Connection, id: i64, reason: &str) -> Result<(), Error> {
    let reason: String = reason.chars().take(300).collect();
    c.execute(
        "UPDATE pairs SET status='unknown',reason=?2,updated=?3,checked_at=?3 WHERE id=?1",
        params![id, reason, db::now()],
    )
    .map_err(sql)?;
    Ok(())
}

/// Adds one pair per design of `plan` for the zip pair `parent` (same volunteer, consent, note
/// and source), hard-linking the unpacked files, and marks `parent` expanded. Designs the owner
/// already submitted are skipped. Returns the new pairs, with their extensions for thumbnails.
/// Files written stay in the guards until the caller has committed.
pub(super) fn add_children(
    st: &AppState,
    c: &Connection,
    parent: i64,
    plan: &Plan,
    guards: &mut Vec<Temporary>,
) -> Result<Vec<(i64, String)>, Error> {
    let Plan::Many {
        entries, designs, ..
    } = plan
    else {
        return Ok(vec![]);
    };
    let (volunteer, discord): (Option<i64>, Option<String>) = c
        .query_row(
            "SELECT volunteer_id,discord_user_id FROM pairs WHERE id=?1",
            [parent],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .map_err(sql)?;
    let owner_discord: Option<String> = match (&discord, volunteer) {
        (Some(d), _) => Some(d.clone()),
        (None, Some(v)) => c
            .query_row(
                "SELECT discord_user_id FROM volunteers WHERE id=?1",
                [v],
                |r| r.get(0),
            )
            .ok()
            .flatten(),
        _ => None,
    };
    let mut made = Vec::new();
    let mut skipped = 0;
    for d in designs {
        let native = &entries[d.set.native].file;
        let taken: bool = c
            .query_row(
                "SELECT EXISTS(SELECT 1 FROM pairs WHERE native_sha256=?1 AND id!=?4 AND ((?2 IS NOT NULL AND volunteer_id=?2) OR (?3 IS NOT NULL AND discord_user_id=?3)))",
                params![native.hash, volunteer, owner_discord, parent],
                |r| r.get(0),
            )
            .map_err(sql)?;
        if taken {
            skipped += 1;
            continue;
        }
        let step = d.set.step.filter(|_| d.step_ok).map(|i| &entries[i].file);
        let reason = if !d.set.sheets.is_empty() {
            Some("drawing, checked by hand")
        } else {
            matches!(native.ext.as_str(), "sldasm" | "asm" | "catproduct")
                .then_some("assembly, format not verified")
        };
        c.execute(
            "INSERT INTO pairs(volunteer_id,discord_user_id,source,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,step_schema,native_name,step_name,consent,note,reason,created,updated,link_id,report_id,source_program,discord_username,discord_display_name,is_test,bundle_id,parent_pair_id,privacy_hit,privacy_scan)
             SELECT volunteer_id,discord_user_id,source,?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,consent,note,?11,?12,?12,link_id,report_id,source_program,discord_username,discord_display_name,is_test,bundle_id,id,privacy_hit,privacy_scan FROM pairs WHERE id=?13",
            params![
                d.program,
                d.version,
                native.ext,
                native.hash,
                native.size,
                step.map(|f| &f.hash),
                step.map(|f| f.size),
                step.and_then(|f| f.step_schema.as_deref()),
                native.name,
                step.map(|f| &f.name),
                reason,
                db::now(),
                parent
            ],
        )
        .map_err(sql)?;
        let id = c.last_insert_rowid();
        let dest = st.data_dir.join("pairs").join(id.to_string());
        // The id was just allocated: a folder already there is an orphan of a rolled-back insert.
        let _ = std::fs::remove_dir_all(&dest);
        std::fs::create_dir_all(&dest)?;
        guards.push(Temporary(dest.clone()));
        std::fs::hard_link(&native.path, dest.join(format!("native.{}", native.ext)))?;
        if let Some(f) = step {
            std::fs::hard_link(&f.path, dest.join("step.step"))?;
        }
        for (role, dir, ids) in [
            ("model", "models", &d.set.models),
            ("sheet", "sheets", &d.set.sheets),
        ] {
            for (seq, i) in ids.iter().enumerate() {
                let f = &entries[*i].file;
                let stored = stored_name(&f.name, format!("{role}-{seq}.{}", f.ext));
                std::fs::create_dir_all(dest.join(dir))?;
                std::fs::hard_link(&f.path, dest.join(dir).join(&stored))?;
                add_file(c, id, role, seq, &stored, f)?;
            }
        }
        if let Some(i) = d.set.pdf {
            let f = &entries[i].file;
            std::fs::hard_link(&f.path, dest.join("sheet.pdf"))?;
            add_file(c, id, "pdf", 0, &f.name, f)?;
        }
        made.push((id, native.ext.clone()));
    }
    let n = made.len() as i64;
    if n == 0 {
        terminal(
            c,
            parent,
            "Every design in this zip was already submitted, so it was not split again.",
        )?;
        return Ok(made);
    }
    let first = made.first().map_or(0, |m| m.0);
    let last = made.last().map_or(0, |m| m.0);
    let again = if skipped > 0 {
        format!(", {skipped} already submitted")
    } else {
        String::new()
    };
    c.execute(
        "UPDATE pairs SET expanded=?2 WHERE id=?1",
        params![parent, n],
    )
    .map_err(sql)?;
    terminal(
        c,
        parent,
        &format!(
            "Zip split into {n} design pairs (#{first} to #{last}{again}); this pair keeps the original zip."
        ),
    )?;
    // Notes sent before the zip belong to the last design, as for any design.
    attach_supplementary(c, last)?;
    Ok(made)
}

/// The `expand-zip-pair` admin command for one pair: splits a stored zip pair that holds several
/// designs into one pair per design. Changes nothing when `dry_run`. Returns what happened.
pub(crate) fn expand_existing(st: &AppState, id: i64, dry_run: bool) -> Result<String, String> {
    let p = {
        let c = st.conn().map_err(|e| e.1)?;
        row(&c, id).map_err(|_| format!("pair #{id} does not exist"))?
    };
    if p["native_ext"] != "zip" {
        return Err(format!("pair #{id} is not a zip upload"));
    }
    if !p["expanded"].is_null() {
        return Err(format!(
            "pair #{id} was already split into {} pairs",
            p["expanded"]
        ));
    }
    let zip = st
        .data_dir
        .join("pairs")
        .join(id.to_string())
        .join("native.zip");
    if !zip.is_file() {
        return Err(format!("pair #{id} has no stored zip"));
    }
    let plan = plan(st, &zip, bundles::MAX_UNPACKED);
    let owner = p["volunteer_id"].as_i64();
    let line = match &plan {
        Plan::Whole => format!("pair #{id}: holds one design, left as it is"),
        Plan::Unusable(why) => {
            if !dry_run {
                let c = st.conn().map_err(|e| e.1)?;
                terminal(&c, id, why).map_err(|e| e.1)?;
            }
            format!(
                "pair #{id}: {}{why}",
                if dry_run {
                    "would end as unknown: "
                } else {
                    "ended as unknown: "
                }
            )
        }
        Plan::Many { designs, .. } if dry_run => {
            format!(
                "pair #{id}: would be split into {} design pairs",
                designs.len()
            )
        }
        Plan::Many { .. } => {
            let mut c = st.conn().map_err(|e| e.1)?;
            let tx = c
                .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
                .map_err(sql)?;
            let again: Option<i64> = tx
                .query_row("SELECT expanded FROM pairs WHERE id=?1", [id], |r| r.get(0))
                .map_err(sql)?;
            if again.is_some() {
                return Err(format!("pair #{id} was already split"));
            }
            if let Some(v) = owner {
                if db::bytes_for(&tx, v)? + plan.bytes() > MAX_BYTES_PER_VOLUNTEER {
                    return Err(format!(
                        "pair #{id}: the unpacked files would pass the owner's 5 GB limit"
                    ));
                }
            }
            let mut guards = Vec::new();
            let made = add_children(st, &tx, id, &plan, &mut guards).map_err(|e| e.1)?;
            tx.commit().map_err(sql)?;
            for g in &mut guards {
                g.0.clear();
            }
            drop(c);
            // A command-line run ends with the process, so make the previews now.
            for (child, ext) in &made {
                thumbnails::run(&st.data_dir.join("pairs").join(child.to_string()), ext);
            }
            format!(
                "pair #{id}: split into {} design pairs ({})",
                made.len(),
                made.iter()
                    .map(|m| format!("#{}", m.0))
                    .collect::<Vec<_>>()
                    .join(", ")
            )
        }
    };
    Ok(line)
}

/// Marks every `new` pair the checker list leaves out for a format reason, so none waits
/// unseen: a drawing without a reason says it is checked by hand; a note-type file nobody
/// attached to a design within a week, and a zip that was never split, end as `unknown` with the
/// reason. Pairs a design owns (notes), refiled or split pairs are left alone: they are not
/// waiting. Returns how many pairs it marked.
pub(super) fn mark_unlisted(c: &Connection, now: i64) -> Result<usize, Error> {
    let kinds = NOT_DESIGNS
        .iter()
        .map(|e| format!("'{e}'"))
        .collect::<Vec<_>>()
        .join(",");
    let mut marked = 0;
    marked += c
        .execute(
            "UPDATE pairs SET reason='drawing, checked by hand',updated=?1 WHERE status='new' AND COALESCE(reason,'')='' AND EXISTS(SELECT 1 FROM pair_files WHERE pair_id=pairs.id AND role='sheet')",
            [now],
        )
        .map_err(sql)?;
    marked += c
        .execute(
            &format!("UPDATE pairs SET status='unknown',reason='A note or supplementary file that no design of this person took in within a week.',updated=?1,checked_at=?1 WHERE status='new' AND note_of IS NULL AND refiled IS NULL AND expanded IS NULL AND lower(native_ext) IN ({kinds}) AND created<?2"),
            params![now, now - NOTE_WINDOW],
        )
        .map_err(sql)?;
    marked += c
        .execute(
            "UPDATE pairs SET status='unknown',reason='A zip that was not split into designs (it holds one design, or the portal could not open it); an admin can retry with expand-zip-pair.',updated=?1,checked_at=?1 WHERE status='new' AND native_ext='zip' AND expanded IS NULL AND refiled IS NULL AND note_of IS NULL AND created<?2",
            params![now, now - ZIP_GRACE],
        )
        .map_err(sql)?;
    Ok(marked)
}
/// How long a zip may wait for the checker before it is marked, in seconds.
const ZIP_GRACE: i64 = 3600;

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    struct Fixture {
        st: AppState,
        dir: Temporary,
    }
    impl Fixture {
        fn new() -> Self {
            let dir = Temporary(PathBuf::from(env!("CARGO_MANIFEST_DIR")).join(format!(
                "../.lane/zipsplit-{:032x}", rand::random::<u128>()
            )));
            std::fs::create_dir_all(&dir.0).unwrap();
            let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("..");
            let booklet_path = root.join("recipes.html");
            let expect_path = root.join("expect.json");
            let st = AppState {
                db: std::sync::Mutex::new(db::open(&dir.0.join("test.db")).unwrap()),
                content: std::sync::RwLock::new(Arc::new(crate::web::load_content(&booklet_path, &expect_path).unwrap())),
                booklet_path, expect_path, data_dir: dir.0.clone(),
                tools: crate::check::Tools { cadmpeg_inventor: "unused".into(), cadmpeg_f3d: "unused".into(), solidcraft_cli: "unused".into(), timeout_secs: 1 },
                ai: None, bot: None, check_token: None, large_check_token: None,
                owner_logins: vec![], pair_inspector: Some(crate::pairs::fixture_inspect),
                admin_token: String::new(), checks: tokio::sync::Semaphore::new(1),
                wake_cmd: None, last_wake: Default::default(), report_reads: Default::default(),
            };
            Self { st, dir }
        }
        fn archive(&self, files: &[(&str, &[u8])]) -> PathBuf {
            let path = self.dir.0.join("input.zip");
            let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
            for (name, bytes) in files {
                zip.start_file(*name, zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored)).unwrap();
                zip.write_all(bytes).unwrap();
            }
            zip.finish().unwrap();
            path
        }
        fn clean(&self) {
            assert_eq!(std::fs::read_dir(self.dir.0.join("pairs")).unwrap().count(), 0);
        }
        fn rejected(&self, path: &std::path::Path, budget: u64, reason: &str) {
            match plan(&self.st, path, budget) {
                Plan::Unusable(actual) => assert_eq!(actual, reason),
                _ => panic!("expected unusable archive: {reason}"),
            }
            self.clean();
        }
    }
    const UNSAFE: &str = "The zip was not split into designs: Unsafe ZIP path or symlink rejected; the original zip is kept.";
    const LIMIT: &str = "The zip was not split into designs: Unpacked ZIP exceeds 4 GB or your remaining 5 GB storage limit.";
    const NO_END: &str = "The zip was not split into designs: ZIP end directory is missing.";

    #[test]
    fn normal_split_contents_accounting_and_lifetime() {
        let f = Fixture::new();
        let path = f.archive(&[("one.sldprt", b"part one"), ("two.sldprt", b"part two"), ("readme.txt", b"note")]);
        let p = plan(&f.st, &path, 20);
        assert_eq!(p.designs(), 2);
        assert_eq!(p.bytes(), 16);
        let Plan::Many { entries, designs, .. } = &p else { panic!("expected split") };
        assert_eq!(entries.len(), 2);
        for (i, expected) in [b"part one", b"part two"].iter().enumerate() {
            assert_eq!(std::fs::read(&entries[i].file.path).unwrap(), *expected);
            assert_eq!(designs[i].program, "SolidWorks");
            assert!(designs[i].step_ok);
        }
        drop(p);
        f.clean();
        assert!(path.is_file());
    }

    #[test]
    fn empty_single_and_non_design_entries() {
        let f = Fixture::new();
        for (files, count) in [(vec![], 0), (vec![("empty.sldprt", &b""[..])], 1), (vec![("note.txt", &b"text"[..])], 1)] {
            let path = f.archive(&files);
            f.rejected(&path, 100, &format!("The zip holds no CAD design we can make a pair of ({count} file{} inside), so it was not split.", if count == 1 { "" } else { "s" }));
        }
        let path = f.archive(&[("one.sldprt", b"part")]);
        let p = plan(&f.st, &path, 4);
        assert!(matches!(p, Plan::Whole));
        assert_eq!(p.bytes(), 0);
        assert_eq!(p.designs(), 0);
        f.clean();
    }

    #[test]
    fn exact_and_insufficient_budgets() {
        let f = Fixture::new();
        let path = f.archive(&[("a.sldprt", b"aaaa"), ("b.sldprt", b"bbbb")]);
        for budget in [0, 3, 4, 7] { f.rejected(&path, budget, LIMIT); }
        for budget in [8, 9, u64::MAX] {
            let p = plan(&f.st, &path, budget);
            assert_eq!(p.designs(), 2);
            assert_eq!(p.bytes(), 8);
            drop(p);
            f.clean();
        }
    }

    #[test]
    fn hostile_paths_reject_even_after_valid_entry() {
        let f = Fixture::new();
        for name in ["../escape.sldprt", "/absolute.sldprt", "dir/../../escape.sldprt", "dir\\escape.sldprt", "C:/escape.sldprt"] {
            let path = f.archive(&[("good.sldprt", b"good"), (name, b"bad")]);
            f.rejected(&path, 100, UNSAFE);
            assert!(!f.dir.0.join("escape.sldprt").exists());
        }
    }

    // Patch headers rather than relying on ZipWriter to emit invalid or duplicate members.
    fn patch(path: &std::path::Path, signature: &[u8], offset: usize, value: &[u8]) {
        let mut bytes = std::fs::read(path).unwrap();
        let positions: Vec<_> = bytes.windows(signature.len()).enumerate().filter_map(|(i, b)| (b == signature).then_some(i)).collect();
        assert!(!positions.is_empty());
        for i in positions { bytes[i + offset..i + offset + value.len()].copy_from_slice(value); }
        std::fs::write(path, bytes).unwrap();
    }

    #[test]
    fn huge_declared_sizes_are_rejected_without_allocating_them() {
        let f = Fixture::new();
        let path = f.archive(&[("a.sldprt", b"part")]);
        patch(&path, b"PK\x01\x02", 24, &(u32::MAX - 1).to_le_bytes());
        f.rejected(&path, 100, LIMIT);
    }

    #[test]
    fn corrupt_and_truncated_directories() {
        let f = Fixture::new();
        for bytes in [&b""[..], &b"not a zip"[..], &b"PK\x03\x04"[..]] {
            let path = f.dir.0.join("bad.zip");
            std::fs::write(&path, bytes).unwrap();
            f.rejected(&path, 100, NO_END);
        }
        let path = f.archive(&[("a.sldprt", b"part")]);
        let original = std::fs::read(&path).unwrap();
        for cut in [1, 10, 22] {
            std::fs::write(&path, &original[..original.len() - cut]).unwrap();
            f.rejected(&path, 100, NO_END);
        }
    }

    #[test]
    fn duplicate_names_do_not_overwrite_staged_contents() {
        let f = Fixture::new();
        let path = f.archive(&[("a.sldprt", b"first"), ("b.sldprt", b"second")]);
        patch(&path, b"PK\x01\x02", 46, b"a.sldprt");
        patch(&path, b"PK\x03\x04", 30, b"a.sldprt");
        // The zip reader resolves identical names to one member, so this remains one design.
        assert!(matches!(plan(&f.st, &path, 100), Plan::Whole));
        f.clean();
    }

    #[test]
    fn corrupt_payload_and_unsupported_compression() {
        let f = Fixture::new();
        let path = f.archive(&[("a.sldprt", b"part")]);
        patch(&path, b"PK\x01\x02", 16, &0u32.to_le_bytes());
        patch(&path, b"PK\x03\x04", 14, &0u32.to_le_bytes());
        f.rejected(&path, 100, "The zip was not split into designs: Could not read the ZIP entry header.");
        let path = f.archive(&[("a.sldprt", b"part")]);
        patch(&path, b"PK\x01\x02", 10, &99u16.to_le_bytes());
        patch(&path, b"PK\x03\x04", 8, &99u16.to_le_bytes());
        f.rejected(&path, 100, "The zip was not split into designs: The ZIP is damaged, encrypted, or uses unsupported compression. The original zip is kept.");
    }

    #[test]
    fn symlink_member_is_rejected() {
        let f = Fixture::new();
        let path = f.archive(&[("link.sldprt", b"target")]);
        // Mark the central directory as Unix with a symlink file type.
        patch(&path, b"PK\x01\x02", 5, &[3]);
        patch(&path, b"PK\x01\x02", 38, &(0o120777u32 << 16).to_le_bytes());
        f.rejected(&path, 100, UNSAFE);
    }

    #[test]
    fn same_basename_in_separate_folders_keeps_both_designs() {
        let f = Fixture::new();
        let path = f.archive(&[("left/part.sldprt", b"left"), ("right/part.sldprt", b"right")]);
        let p = plan(&f.st, &path, 9);
        assert_eq!(p.designs(), 2);
        assert_eq!(p.bytes(), 9);
        let Plan::Many { entries, designs, .. } = &p else { panic!("expected split") };
        let contents: Vec<_> = designs.iter().map(|d| std::fs::read(&entries[d.set.native].file.path).unwrap()).collect();
        assert_eq!(contents, vec![b"left".to_vec(), b"right".to_vec()]);
        drop(p);
        f.clean();
    }

    #[test]
    fn excessive_entry_count_is_rejected_before_extraction() {
        let f = Fixture::new();
        let path = f.archive(&[]);
        patch(&path, b"PK\x05\x06", 8, &5001u16.to_le_bytes());
        patch(&path, b"PK\x05\x06", 10, &5001u16.to_le_bytes());
        f.rejected(&path, u64::MAX, "The zip was not split into designs: A bundle may contain at most 5000 entries.");
    }

    #[test]
    fn admin_retry_reports_missing_non_zip_and_missing_storage() {
        let f = Fixture::new();
        assert_eq!(expand_existing(&f.st, 123, true), Err("pair #123 does not exist".into()));
        let c = f.st.conn().unwrap();
        c.execute("INSERT INTO pairs(source,discord_user_id,program,native_ext,native_sha256,native_size,native_name,created,updated) VALUES('discord','12345678901234567','SolidWorks','sldprt','hash',1,'part.sldprt',1,1)", []).unwrap();
        let id = c.last_insert_rowid();
        drop(c);
        assert_eq!(expand_existing(&f.st, id, true), Err(format!("pair #{id} is not a zip upload")));
        f.st.conn().unwrap().execute("UPDATE pairs SET native_ext='zip' WHERE id=?1", [id]).unwrap();
        assert_eq!(expand_existing(&f.st, id, false), Err(format!("pair #{id} has no stored zip")));
    }

    #[test]
    fn terminal_truncates_unicode_reason_and_sets_status() {
        let f = Fixture::new();
        let c = f.st.conn().unwrap();
        c.execute("INSERT INTO pairs(source,discord_user_id,program,native_ext,native_sha256,native_size,native_name,created,updated) VALUES('discord','12345678901234567','SolidWorks','zip','hash',1,'input.zip',1,1)", []).unwrap();
        let id = c.last_insert_rowid();
        terminal(&c, id, &"界".repeat(301)).unwrap();
        let (status, reason, checked): (String, String, Option<i64>) = c.query_row("SELECT status,reason,checked_at FROM pairs WHERE id=?1", [id], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?))).unwrap();
        assert_eq!(status, "unknown");
        assert_eq!(reason, "界".repeat(300));
        assert!(checked.is_some());
    }
}
