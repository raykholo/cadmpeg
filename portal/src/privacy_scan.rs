//! The inflate-aware privacy scan for every CAD file the portal receives.
//!
//! A CAD file keeps the author's profile path (`C:\Users\<name>\...`, `/home/<name>/`, a OneDrive or share
//! folder) inside compressed streams, so a plain byte check misses it. This looks at the raw bytes, at every
//! zlib or raw-deflate stream that starts at any offset, and at the members of a zip (nested up to a depth),
//! in ascii and utf-16. It ports `privacy/inflate_scan.py`.
//!
//! The scan is bounded: it stops at a deadline, at a total of decompressed bytes, and at a per-stream cap, so
//! a hostile file (a huge one, a decompression bomb, a zip of a million members) cannot hang the server or
//! fill its memory. A scan that stops early reports `complete: false`; the caller keeps such a file private
//! (fail closed). The scanner never panics and never returns, stores or logs the text it matched: the result
//! is only a flag.
use flate2::{Decompress, FlushDecompress, Status};
use regex::bytes::Regex;
use std::io::Read;
use std::path::Path;
use std::sync::OnceLock;
use std::time::{Duration, Instant};

/// What the neutral note on the uploader's page says when a file holds a folder path.
pub(crate) const PATH_NOTE: &str = "This file contains a folder path from your computer, so we keep it private. A newer Fixture Builder avoids this.";
/// What it says when the scan could not finish (a very large or hostile file).
pub(crate) const INCOMPLETE_NOTE: &str =
    "We could not finish checking this file for private information, so we keep it private.";

/// `privacy_scan` column: 1 = the scan finished.
pub(crate) const SCAN_DONE: i64 = 1;
/// `privacy_scan` column: 2 = the scan stopped at its cap (the file is held private).
pub(crate) const SCAN_CAPPED: i64 = 2;

/// Limits for one scan.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Limits {
    /// Wall-clock time for the whole file (all streams and members).
    pub time: Duration,
    /// Decompressed bytes examined in total (streams and zip members).
    pub output: u64,
    /// Decompressed bytes examined for one stream or member.
    pub stream: u64,
    /// File bytes read; a longer file is scanned up to this and reported incomplete.
    pub input: u64,
    /// Zip members looked at per archive.
    pub members: usize,
    /// How deep zips inside zips are opened.
    pub depth: u8,
}

impl Limits {
    /// At upload: the request waits for this, so it is short.
    pub(crate) const INTAKE: Limits = Limits {
        time: Duration::from_secs(25),
        output: 1 << 30,
        stream: 128 << 20,
        input: 512 << 20,
        members: 20_000,
        depth: 3,
    };
    /// The backfill runs offline, one file at a time, so it may take longer.
    pub(crate) const BACKFILL: Limits = Limits {
        time: Duration::from_secs(90),
        ..Limits::INTAKE
    };
}

/// The result of a scan. `hit` never says what matched.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Scan {
    pub hit: bool,
    pub complete: bool,
}

impl Scan {
    /// The file stays private: a hit, or a scan that did not finish.
    pub(crate) fn hold(self) -> bool {
        self.hit || !self.complete
    }
    /// The `privacy_scan` column value.
    pub(crate) fn state(self) -> i64 {
        if self.complete {
            SCAN_DONE
        } else {
            SCAN_CAPPED
        }
    }
}

fn patterns() -> &'static [Regex] {
    static P: OnceLock<Vec<Regex>> = OnceLock::new();
    P.get_or_init(|| {
        // Constant patterns; a test checks that all four compile and match.
        [
            r"(?-u)(?i:[A-Za-z]:\\+Users\\+)",
            r"(?-u)/(?:home|Users)/[^/\x00]{1,64}/",
            r"(?-u)(?i:OneDrive)",
            r"(?-u)\\\\[A-Za-z0-9._-]{2,}\\",
        ]
        .into_iter()
        .filter_map(|p| Regex::new(p).ok())
        .collect()
    })
}

/// Whether `buf` holds a path, as ascii and as utf-16-le at either alignment.
fn text_hit(buf: &[u8]) -> bool {
    let p = patterns();
    if p.iter().any(|r| r.is_match(buf)) {
        return true;
    }
    // utf-16-le with the high byte zero, at both alignments (a stream may start on an odd byte).
    for start in 0..2 {
        let narrow: Vec<u8> = buf
            .get(start..)
            .unwrap_or_default()
            .chunks_exact(2)
            .filter(|c| c[1] == 0)
            .map(|c| c[0])
            .collect();
        if narrow.len() >= 4 && p.iter().any(|r| r.is_match(&narrow)) {
            return true;
        }
    }
    false
}

/// Text carried from the end of one chunk to the start of the next, so a path split across them is seen.
const OVERLAP: usize = 512;

struct State {
    started: Instant,
    limits: Limits,
    output: u64,
    hit: bool,
    complete: bool,
    out_buf: Vec<u8>,
}

impl State {
    fn expired(&self) -> bool {
        self.started.elapsed() >= self.limits.time
    }
    fn stop(&mut self) {
        self.complete = false;
    }
    fn spent(&self) -> bool {
        self.hit || self.output >= self.limits.output || self.expired()
    }
}

/// Scans a buffer: its raw bytes, every deflate stream in it, and the zip members when it is a zip.
fn scan_buffer(s: &mut State, data: &[u8], depth: u8) {
    if text_hit(data) {
        s.hit = true;
        return;
    }
    scan_streams(s, data);
    if !s.hit && looks_like_zip(data) {
        scan_zip(s, data, depth);
    }
}

/// A zip starts with PK, or (a self-extractor, a prefix) ends with its end-of-directory record.
fn looks_like_zip(data: &[u8]) -> bool {
    data.starts_with(b"PK")
        || data
            .get(data.len().saturating_sub(70_000)..)
            .is_some_and(|t| t.windows(4).any(|w| w == b"PK\x05\x06"))
}

/// Does a zlib header start here (CM 8, window at most 32 KiB, a valid check)?
fn zlib_header(b: &[u8]) -> bool {
    match b {
        [a, c, ..] => {
            let (a, c) = (*a, *c);
            a & 0x0f == 8 && a >> 4 <= 7 && ((u16::from(a) << 8) | u16::from(c)) % 31 == 0 && c & 0x20 == 0
        }
        _ => false,
    }
}

/// Could a raw deflate block start at `b[0]`? Rules out the reserved block type and a stored block whose
/// length does not match its complement.
fn raw_header(b: &[u8]) -> bool {
    let Some(first) = b.first() else { return false };
    match (first >> 1) & 3 {
        3 => false,
        0 => match b {
            [_, l0, l1, n0, n1, ..] => *l0 == !*n0 && *l1 == !*n1,
            _ => false,
        },
        _ => true,
    }
}

fn scan_streams(s: &mut State, data: &[u8]) {
    let n = data.len();
    let mut i = 0usize;
    let mut tick = 0u32;
    let mut raw = Decompress::new(false);
    let mut zl = Decompress::new(true);
    while i + 2 < n {
        tick = tick.wrapping_add(1);
        if tick & 0x3ff == 0 && s.spent() {
            if !s.hit {
                s.stop();
            }
            return;
        }
        let window = &data[i..];
        let mut advance = 1usize;
        for zlib in [true, false] {
            let ok = if zlib { zlib_header(window) } else { raw_header(window) };
            if !ok {
                continue;
            }
            let d = if zlib { &mut zl } else { &mut raw };
            d.reset(zlib);
            if let Some(used) = inflate_scan(s, d, window) {
                advance = used.max(1);
                break;
            }
            if s.hit {
                return;
            }
        }
        i += advance;
    }
}

/// Inflates one candidate stream at the start of `input`, scanning its output in chunks. Returns how many input
/// bytes the stream used when it is a real stream (so the caller skips past it), `None` when it is not one.
fn inflate_scan(s: &mut State, d: &mut Decompress, input: &[u8]) -> Option<usize> {
    const CHUNK: usize = 1 << 20;
    let mut buf = std::mem::take(&mut s.out_buf);
    let mut tail: Vec<u8> = Vec::new();
    let mut total_out = 0u64;
    let mut accepted = false;
    let mut consumed = 0usize;
    let result = loop {
        buf.clear();
        buf.reserve(CHUNK);
        let status = d.decompress_vec(input.get(consumed..).unwrap_or_default(), &mut buf, FlushDecompress::None);
        consumed = usize::try_from(d.total_in()).unwrap_or(input.len()).min(input.len());
        total_out += buf.len() as u64;
        s.output = s.output.saturating_add(buf.len() as u64);
        let end = matches!(status, Ok(Status::StreamEnd));
        if !accepted {
            // As the reference scanner: the stream must end with 16 bytes or more, or give more than 256.
            if status.is_err() || total_out < 16 || !(end || total_out > 256) {
                break None;
            }
            accepted = true;
        }
        let mut joined = std::mem::take(&mut tail);
        joined.extend_from_slice(&buf);
        if text_hit(&joined) {
            s.hit = true;
            break Some(consumed);
        }
        let keep = joined.len().saturating_sub(OVERLAP);
        tail = joined.split_off(keep);
        let more_output_waits = buf.len() == buf.capacity() && !end && status.is_ok();
        if !more_output_waits {
            break Some(consumed);
        }
        if total_out >= s.limits.stream || s.spent() {
            s.stop();
            break Some(consumed);
        }
    };
    s.out_buf = buf;
    result
}

fn scan_zip(s: &mut State, data: &[u8], depth: u8) {
    let Ok(mut zip) = zip::ZipArchive::new(std::io::Cursor::new(data)) else {
        return;
    };
    // A zip inside zips inside zips: not opened further than the depth limit, and the scan says so.
    if depth == 0 {
        s.stop();
        return;
    }
    let count = zip.len();
    if count > s.limits.members {
        s.stop();
    }
    for index in 0..count.min(s.limits.members) {
        if s.spent() {
            if !s.hit {
                s.stop();
            }
            return;
        }
        let Ok(member) = zip.by_index(index) else {
            continue;
        };
        if member.is_dir() {
            continue;
        }
        // A member's name is user data too: the folder it was zipped from can be in it.
        if text_hit(member.name_raw()) {
            s.hit = true;
            return;
        }
        let allowed = s.limits.stream.min(s.limits.output.saturating_sub(s.output));
        let mut body = Vec::new();
        if member.take(allowed + 1).read_to_end(&mut body).is_err() && body.is_empty() {
            continue;
        }
        if body.len() as u64 > allowed {
            body.truncate(allowed as usize);
            s.stop();
        }
        s.output = s.output.saturating_add(body.len() as u64);
        scan_buffer(s, &body, depth - 1);
        if s.hit {
            return;
        }
    }
}

/// Scans bytes already in memory.
pub(crate) fn scan_bytes(data: &[u8], limits: Limits) -> Scan {
    let mut s = State {
        started: Instant::now(),
        limits,
        output: 0,
        hit: false,
        complete: true,
        out_buf: Vec::new(),
    };
    let cut = (limits.input as usize).min(data.len());
    if cut < data.len() {
        s.stop();
    }
    scan_buffer(&mut s, &data[..cut], limits.depth);
    Scan {
        hit: s.hit,
        // A hit is a hit however far the scan got.
        complete: s.complete || s.hit,
    }
}

/// Scans a file on disk. A file that cannot be read is reported incomplete (held private).
pub(crate) fn scan_file(path: &Path, limits: Limits) -> Scan {
    let read = std::fs::File::open(path).and_then(|f| {
        let mut buf = Vec::new();
        f.take(limits.input.saturating_add(1)).read_to_end(&mut buf)?;
        Ok(buf)
    });
    match read {
        Ok(buf) => scan_bytes(&buf, limits),
        Err(_) => Scan {
            hit: false,
            complete: false,
        },
    }
}

/// Scans several files (a design with its companions, or every file of a pair); the result holds if any does.
pub(crate) fn scan_files<'a>(paths: impl IntoIterator<Item = &'a Path>, limits: Limits) -> Scan {
    let mut all = Scan {
        hit: false,
        complete: true,
    };
    for p in paths {
        let one = scan_file(p, limits);
        all.hit |= one.hit;
        all.complete &= one.complete;
        if all.hit {
            break;
        }
    }
    all
}

/// Scans several in-memory files the same way.
pub(crate) fn scan_all<'a>(parts: impl IntoIterator<Item = &'a [u8]>, limits: Limits) -> Scan {
    let mut all = Scan {
        hit: false,
        complete: true,
    };
    for b in parts {
        let one = scan_bytes(b, limits);
        all.hit |= one.hit;
        all.complete &= one.complete;
        if all.hit {
            break;
        }
    }
    all
}

/// Builders for the tests of this module and of the backfill.
#[cfg(test)]
pub(crate) mod fixtures {
    use std::io::Write;

    /// Deterministic noise that neither inflates nor holds a path.
    pub(crate) fn noise(len: usize, seed: u64) -> Vec<u8> {
        let mut x = seed.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
        (0..len)
            .map(|_| {
                x = x.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
                ((x >> 33) as u8) | 0x80
            })
            .collect()
    }

    /// Document text of more than 256 bytes that holds `inner`.
    pub(crate) fn document(inner: &str) -> Vec<u8> {
        let mut t = String::new();
        for i in 0..40 {
            t.push_str(&format!("property {i}: value {} / ", i * 7919));
        }
        t.push_str(inner);
        t.push_str(" end of document");
        t.into_bytes()
    }

    pub(crate) fn raw_deflate(data: &[u8]) -> Vec<u8> {
        let mut e = flate2::write::DeflateEncoder::new(Vec::new(), flate2::Compression::default());
        e.write_all(data).expect("write to a vec");
        e.finish().expect("finish")
    }

    pub(crate) fn zlib(data: &[u8]) -> Vec<u8> {
        let mut e = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        e.write_all(data).expect("write to a vec");
        e.finish().expect("finish")
    }

    /// A file shaped like a CAD container: noise, then the stream, then noise.
    pub(crate) fn wrapped(stream: &[u8]) -> Vec<u8> {
        let mut f = noise(900, 1);
        f.extend_from_slice(stream);
        f.extend(noise(700, 2));
        f
    }

    /// A zip with the given (name, bytes) members, deflated or stored.
    pub(crate) fn zip_of(members: &[(&str, Vec<u8>)], stored: bool) -> Vec<u8> {
        let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let method = if stored {
            zip::CompressionMethod::Stored
        } else {
            zip::CompressionMethod::Deflated
        };
        let options = zip::write::SimpleFileOptions::default().compression_method(method);
        for (name, body) in members {
            w.start_file(*name, options).expect("start file");
            w.write_all(body).expect("write member");
        }
        w.finish().expect("finish zip").into_inner()
    }
}

#[cfg(test)]
mod tests {
    use super::fixtures::*;
    use super::*;

    const WIN: &str = "C:\\Users\\alice\\Documents\\bracket.ipt";

    fn scan(data: &[u8]) -> Scan {
        scan_bytes(data, Limits::INTAKE)
    }

    #[test]
    fn all_four_patterns_compile_and_match() {
        assert_eq!(patterns().len(), 4);
        for sample in [
            &b"c:\\\\USERS\\\\x"[..],
            b"/home/bob/file",
            b"/Users/bob/file",
            b"my onedrive - Acme",
            b"\\\\fileserver\\share",
        ] {
            assert!(text_hit(sample), "{}", String::from_utf8_lossy(sample));
        }
        assert!(!text_hit(b"nothing to see: /usr/lib/x and C:\\Program Files"));
    }

    #[test]
    fn a_path_in_the_raw_bytes_or_in_utf16_is_found() {
        assert!(scan(&wrapped(WIN.as_bytes())).hit);
        let wide: Vec<u8> = WIN.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        assert!(scan(&wrapped(&wide)).hit);
        // At an odd offset too.
        let mut odd = vec![7u8];
        odd.extend(&wide);
        assert!(scan(&odd).hit);
    }

    #[test]
    fn a_path_inside_a_raw_deflate_stream_is_found() {
        let file = wrapped(&raw_deflate(&document(WIN)));
        // The plain bytes are clean: only inflating finds it.
        assert!(!text_hit(&file));
        let r = scan(&file);
        assert!(r.hit && r.complete);
        // A posix home folder, and a utf-16 path inside the stream.
        assert!(scan(&wrapped(&raw_deflate(&document("/home/alice/parts/")))).hit);
        let wide: Vec<u8> = WIN.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        let mut text = document("");
        text.extend(&wide);
        assert!(scan(&wrapped(&raw_deflate(&text))).hit);
    }

    #[test]
    fn a_path_inside_a_zlib_stream_is_found() {
        let file = wrapped(&zlib(&document("OneDrive - Acme Corp")));
        assert!(!text_hit(&file));
        assert!(scan(&file).hit);
    }

    #[test]
    fn a_path_in_a_zip_member_or_its_name_is_found() {
        let deflated = zip_of(&[("a.txt", b"clean".to_vec()), ("b.bin", document(WIN))], false);
        assert!(scan(&deflated).hit);
        let stored = zip_of(&[("b.bin", raw_deflate(&document(WIN)))], true);
        assert!(scan(&stored).hit);
        let named = zip_of(&[("C:\\Users\\alice\\x.txt", b"clean".to_vec())], false);
        assert!(scan(&named).hit);
        // A zip inside a zip.
        let inner = zip_of(&[("m.bin", raw_deflate(&document(WIN)))], false);
        let outer = zip_of(&[("inner.zip", inner)], true);
        assert!(scan(&outer).hit);
    }

    #[test]
    fn a_clean_file_is_not_flagged() {
        let clean = wrapped(&raw_deflate(&document("a part named bracket")));
        let r = scan(&clean);
        assert_eq!((r.hit, r.complete), (false, true));
        assert!(!r.hold());
        let zipped = zip_of(&[("a.txt", document("nothing here"))], false);
        assert!(!scan(&zipped).hold());
        assert!(!scan(&noise(50_000, 9)).hold());
        assert!(!scan(b"").hold());
        assert!(!scan(b"x").hold());
    }

    #[test]
    fn a_decompression_bomb_hits_the_cap_without_a_panic() {
        // 64 MiB of zeros deflates to about 64 KiB.
        let zeros = vec![0u8; 64 << 20];
        let bomb = wrapped(&raw_deflate(&zeros));
        let tight = Limits {
            stream: 2 << 20,
            output: 8 << 20,
            time: Duration::from_secs(20),
            ..Limits::INTAKE
        };
        let r = scan_bytes(&bomb, tight);
        assert!(!r.hit);
        assert!(!r.complete, "the cap was reached and the scan says so");
        assert!(r.hold(), "an unfinished scan keeps the file private");
        // A zip whose member is the same bomb.
        let zipped = zip_of(&[("big.bin", zeros.clone())], false);
        let r = scan_bytes(&zipped, tight);
        assert!(!r.hit && !r.complete);
        // A path before the cap is still found.
        let mut text = document(WIN);
        text.extend(&zeros);
        let r = scan_bytes(&wrapped(&raw_deflate(&text)), tight);
        assert!(r.hit);
    }

    #[test]
    fn the_time_and_size_caps_stop_a_huge_or_hostile_file() {
        let big = noise(2 << 20, 3);
        let none = Limits {
            time: Duration::ZERO,
            ..Limits::INTAKE
        };
        let r = scan_bytes(&big, none);
        assert!(!r.complete && !r.hit);
        let short = Limits {
            input: 1000,
            ..Limits::INTAKE
        };
        let r = scan_bytes(&big, short);
        assert!(!r.complete);
        // Many members: more than the cap is looked at, and the scan says it stopped.
        let names: Vec<String> = (0..30).map(|i| format!("m{i}.txt")).collect();
        let members: Vec<(&str, Vec<u8>)> = names.iter().map(|n| (n.as_str(), b"x".to_vec())).collect();
        let few = Limits {
            members: 5,
            ..Limits::INTAKE
        };
        assert!(!scan_bytes(&zip_of(&members, false), few).complete);
        // Zips nested deeper than the limit.
        let mut z = zip_of(&[("a", b"x".to_vec())], false);
        for _ in 0..6 {
            z = zip_of(&[("z.zip", z)], true);
        }
        assert!(!scan(&z).complete);
    }

    #[test]
    fn hostile_input_never_panics() {
        for seed in 0..20u64 {
            let mut data = noise(5000, seed);
            // Plant stream-like and zip-like headers everywhere.
            for i in (0..data.len().saturating_sub(8)).step_by(97) {
                data[i] = 0x78;
                data[i + 1] = 0x9c;
            }
            data[..4].copy_from_slice(b"PK\x03\x04");
            let n = data.len();
            data[n - 22..n - 18].copy_from_slice(b"PK\x05\x06");
            let _ = scan(&data);
            let _ = scan(&data[..(seed as usize) % 40]);
        }
        // A real stream cut short, and a corrupted one.
        let stream = raw_deflate(&document(WIN));
        let _ = scan(&stream[..stream.len() / 2]);
        let mut bad = stream.clone();
        let mid = bad.len() / 2;
        bad[mid] ^= 0xff;
        let _ = scan(&bad);
    }

    #[test]
    fn a_file_on_disk_is_scanned_and_an_unreadable_one_is_held() {
        let dir = std::env::temp_dir().join(format!("privscan-{}", std::process::id()));
        std::fs::create_dir_all(&dir).expect("dir");
        let file = dir.join("a.bin");
        std::fs::write(&file, wrapped(&raw_deflate(&document(WIN)))).expect("write");
        assert!(scan_file(&file, Limits::INTAKE).hit);
        let clean = dir.join("b.bin");
        std::fs::write(&clean, noise(2000, 5)).expect("write");
        assert!(!scan_files([file.as_path(), clean.as_path()].into_iter().skip(1), Limits::INTAKE).hold());
        let missing = scan_file(&dir.join("none"), Limits::INTAKE);
        assert!(!missing.complete && missing.hold());
        let _ = std::fs::remove_dir_all(&dir);
    }
}
