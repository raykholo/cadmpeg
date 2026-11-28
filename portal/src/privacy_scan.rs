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

/// Limits for one scan. The time, bytes, attempts and files are shared by every file of the scan, so a pair of many
/// files cannot take N times the time.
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
    /// Candidate stream starts tried (an inflate attempt each) in one scan.
    pub attempts: u64,
    /// Files one scan covers (a pair's files share these limits and one clock); more than this is held.
    pub files: usize,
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
        attempts: 60_000_000,
        files: 64,
    };
    /// The backfill runs offline, one file at a time, so it may take longer.
    pub(crate) const BACKFILL: Limits = Limits {
        time: Duration::from_secs(90),
        attempts: 240_000_000,
        files: 256,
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

/// A pattern, and the folder names (compared without case when `fold`) that are not a person.
struct Pattern {
    re: Regex,
    not_a_person: &'static [&'static str],
    fold: bool,
}

fn patterns() -> &'static [Pattern] {
    static P: OnceLock<Vec<Pattern>> = OnceLock::new();
    P.get_or_init(|| {
        // Constant patterns; a test checks that all four compile and match. The first two capture the folder name
        // after /Users/ or /home/ so the names that are not a person can be skipped (the regex crate has no
        // look-ahead).
        let defs: [(&str, &[&str], bool); 4] = [
            // \Users\<name>\ with or without a drive letter, either slash.
            (
                r#"(?-u)(?i:(?:[A-Za-z]:)?[\\/]+Users[\\/]+([^\\/\x00"<>|:*?\r\n]{2,255})[\\/])"#,
                &["public", "default", "all users", "shared"],
                true,
            ),
            (
                r"(?-u)/(?:home|Users)/([^/\x00]{1,255})/",
                &["shared", "public"],
                true,
            ),
            (r"(?-u)(?i:OneDrive)", &[], false),
            (r"(?-u)\\\\[A-Za-z0-9._-]{2,}\\", &[], false),
        ];
        defs.into_iter()
            .filter_map(|(p, not_a_person, fold)| {
                Some(Pattern {
                    re: Regex::new(p).ok()?,
                    not_a_person,
                    fold,
                })
            })
            .collect()
    })
}

impl Pattern {
    fn found(&self, buf: &[u8]) -> bool {
        if self.not_a_person.is_empty() {
            return self.re.is_match(buf);
        }
        // Matches may overlap (`\Users\Public\Users\bob\`): after one that names no person, the search resumes one
        // byte after its start, not after its end.
        let mut at = 0usize;
        while at <= buf.len() {
            let Some(c) = self.re.captures_at(buf, at) else {
                return false;
            };
            let Some(whole) = c.get(0) else {
                return true;
            };
            let person = match c.get(1).map(|g| g.as_bytes()) {
                None => true,
                Some(name) => !self.not_a_person.iter().any(|n| {
                    if self.fold {
                        name.eq_ignore_ascii_case(n.as_bytes())
                    } else {
                        name == n.as_bytes()
                    }
                }),
            };
            if person {
                return true;
            }
            at = whole.start() + 1;
        }
        false
    }
}

/// Whether `buf` holds a path, as ascii and as utf-16-le at either byte alignment (a stream, a member or a
/// string table may start on an odd byte). Callers hand it at most one slice (`SLICE` plus the overlap), so one
/// call is short; `State::text` cuts a bigger buffer and watches the clock between slices.
fn text_hit(buf: &[u8]) -> bool {
    let p = patterns();
    if p.iter().any(|r| r.found(buf)) {
        return true;
    }
    // utf-16-le at both byte alignments, decoded to UTF-8 so a name in any script (Cyrillic, CJK, ...) matches the
    // same patterns as it does in UTF-8 bytes. A broken pair becomes U+FFFD, which a name may hold.
    for start in 0..2 {
        let rest = buf.get(start..).unwrap_or_default();
        let units = (0..rest.len() / 2).map(|k| u16::from_le_bytes([rest[2 * k], rest[2 * k + 1]]));
        let text: String = char::decode_utf16(units)
            .map(|r| r.unwrap_or('\u{FFFD}'))
            .collect();
        if text.len() >= 4 && p.iter().any(|r| r.found(text.as_bytes())) {
            return true;
        }
    }
    false
}

/// Bytes of a buffer matched in one go; the clock is read between slices.
const SLICE: usize = 1 << 20;
/// Bytes carried into the next slice (and chunk), so a path split across the cut is seen. Even, so the utf-16
/// alignment of a slice is the same as in the whole buffer.
const OVERLAP: usize = 1024;
/// Most bytes of one stream's output kept to scan the streams inside it; a longer one is held.
const NEST_CAP: usize = 64 << 20;

struct State {
    started: Instant,
    limits: Limits,
    output: u64,
    attempts: u64,
    hit: bool,
    complete: bool,
    /// Looking only for whether a stream sits inside the output of a stream at the deepest level (then the scan
    /// stops, held) instead of scanning it.
    probing: bool,
    out_buf: Vec<u8>,
}

impl State {
    fn new(limits: Limits) -> State {
        State {
            started: Instant::now(),
            limits,
            output: 0,
            attempts: 0,
            hit: false,
            complete: true,
            probing: false,
            out_buf: Vec::new(),
        }
    }
    /// `text_hit` over a buffer of any size, in slices, with the clock checked between them.
    fn text(&mut self, buf: &[u8]) -> bool {
        if buf.len() <= SLICE + OVERLAP {
            return text_hit(buf);
        }
        let mut at = 0usize;
        while at < buf.len() {
            if self.expired() {
                self.stop();
                return false;
            }
            let end = (at + SLICE).min(buf.len());
            if text_hit(&buf[at..(end + OVERLAP).min(buf.len())]) {
                return true;
            }
            at = end;
        }
        false
    }
    fn expired(&self) -> bool {
        self.started.elapsed() >= self.limits.time
    }
    fn stop(&mut self) {
        self.complete = false;
    }
    fn spent(&self) -> bool {
        self.hit
            || self.output >= self.limits.output
            || self.attempts >= self.limits.attempts
            || self.expired()
    }
}

/// Scans a buffer: its raw bytes, every deflate stream in it (and the streams inside those, to `depth` levels),
/// and the zip members when it is a zip.
fn scan_buffer(s: &mut State, data: &[u8], depth: u8) {
    if s.text(data) {
        s.hit = true;
        return;
    }
    scan_nested(s, data, depth);
}

/// The streams and zip members of a buffer whose own bytes were already matched.
fn scan_nested(s: &mut State, data: &[u8], depth: u8) {
    scan_streams(s, data, depth);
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
            a & 0x0f == 8
                && a >> 4 <= 7
                && ((u16::from(a) << 8) | u16::from(c)) % 31 == 0
                && c & 0x20 == 0
        }
        _ => false,
    }
}

/// Up to 16 bytes of `b` from byte `at`, little-endian, zero-padded.
fn load(b: &[u8], at: usize) -> u128 {
    let mut raw = [0u8; 16];
    let part = b.get(at..).unwrap_or_default();
    let n = part.len().min(16);
    raw[..n].copy_from_slice(&part[..n]);
    u128::from_le_bytes(raw)
}

/// Reads `n` (at most 16) bits starting at bit `pos`, first bit read first (deflate packs bits from the low end
/// of each byte). None when the slice is too short.
fn bits_lsb(b: &[u8], pos: usize, n: usize) -> Option<u32> {
    if (pos + n).div_ceil(8) > b.len() {
        return None;
    }
    let v = load(b, pos / 8) >> (pos % 8);
    Some((v & ((1u128 << n) - 1)) as u32)
}

/// The same bits as a Huffman code is read: the first bit read is the most significant.
fn bits_msb(b: &[u8], pos: usize, n: usize) -> Option<u32> {
    let v = bits_lsb(b, pos, n)?;
    Some(v.reverse_bits() >> (32 - n))
}

/// Could a raw deflate stream start at `b[0]`? Only offsets whose first block header is valid are tried, which
/// is most of the speed: a random offset passes about one time in thirty, not three in four.
/// - type 3 is reserved;
/// - a stored block's length must match its complement;
/// - a fixed-Huffman block cannot begin with a match (nothing to copy yet), the unused codes 286 and 287, or an
///   end of block (the stream must give at least 16 bytes);
/// - a dynamic block needs at most 286 literal codes and 30 distance codes, and a code-length code that is
///   complete (zlib's rule), which random bytes seldom form.
fn raw_header(b: &[u8]) -> bool {
    let Some(first) = b.first() else { return false };
    match (first >> 1) & 3 {
        0 => match b {
            [_, l0, l1, n0, n1, ..] => *l0 == !*n0 && *l1 == !*n1,
            _ => false,
        },
        1 => fixed_header(b),
        2 => dynamic_header(b),
        _ => false,
    }
}

const LEN_BASE: [u32; 29] = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131,
    163, 195, 227, 258,
];
const LEN_EXTRA: [usize; 29] = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE: [u32; 30] = [
    1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537,
    2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA: [usize; 30] = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13,
    13,
];

/// Decodes the first symbols of a fixed-Huffman block and checks they can be real: no end of block before 16 bytes
/// of output, no unused code (286, 287, distance 30, 31), and no copy from before the start. Random bytes fail
/// within a few symbols, real streams pass. When the bits run out the candidate is kept.
fn fixed_header(b: &[u8]) -> bool {
    let mut pos = 3usize;
    let mut out = 0u32;
    for _ in 0..14 {
        let Some(v7) = bits_msb(b, pos, 7) else {
            return true;
        };
        let sym = if v7 <= 0b001_0111 {
            pos += 7;
            256 + v7
        } else {
            let Some(v8) = bits_msb(b, pos, 8) else {
                return true;
            };
            if (0x30..=0xBF).contains(&v8) {
                pos += 8;
                out += 1;
                continue;
            } else if (0xC0..=0xC7).contains(&v8) {
                pos += 8;
                280 + (v8 - 0xC0)
            } else {
                let Some(v9) = bits_msb(b, pos, 9) else {
                    return true;
                };
                if v9 < 0x190 {
                    return false;
                }
                pos += 9;
                out += 1;
                continue;
            }
        };
        match sym {
            256 => {
                if out < 16 {
                    return false;
                }
                return true;
            }
            286 | 287 => return false,
            _ => {}
        }
        let li = (sym - 257) as usize;
        let Some(extra) = bits_lsb(b, pos, LEN_EXTRA[li]) else {
            return true;
        };
        pos += LEN_EXTRA[li];
        let len = LEN_BASE[li] + extra;
        let Some(d) = bits_msb(b, pos, 5) else {
            return true;
        };
        if d > 29 {
            return false;
        }
        pos += 5;
        let di = d as usize;
        let Some(dextra) = bits_lsb(b, pos, DIST_EXTRA[di]) else {
            return true;
        };
        pos += DIST_EXTRA[di];
        if DIST_BASE[di] + dextra > out {
            return false;
        }
        out += len;
    }
    true
}

/// Canonical Huffman code description: how many codes of each length, and the symbols by code order. On the stack:
/// this runs for a large share of the offsets of a file, so it must not allocate.
struct Canon {
    count: [u16; 16],
    symbol: [u16; 320],
}

/// zlib's rules for a set of code lengths (at most 320 of them): not over-subscribed, and complete unless it is one
/// code of length 1 (or none at all). None when the set is not acceptable.
fn canon(lengths: &[u8]) -> Option<Canon> {
    let mut count = [0u16; 16];
    for l in lengths {
        count[usize::from(*l)] += 1;
    }
    let used = lengths.len() as u16 - count[0];
    let mut left: i32 = 1;
    for c in &count[1..] {
        left = (left << 1) - i32::from(*c);
        if left < 0 {
            return None;
        }
    }
    if left > 0 && used > 0 && !(used == 1 && count[1] == 1) {
        return None;
    }
    let mut offs = [0u16; 16];
    for len in 1..15 {
        offs[len + 1] = offs[len] + count[len];
    }
    let mut symbol = [0u16; 320];
    for (sym, l) in lengths.iter().enumerate() {
        if *l != 0 {
            symbol[usize::from(offs[usize::from(*l)])] = sym as u16;
            offs[usize::from(*l)] += 1;
        }
    }
    Some(Canon { count, symbol })
}

/// Decodes one symbol at bit `pos` (codes are read most significant bit first). Err(()) when the bits run out,
/// Ok(None) for a code that is not in the set.
fn decode(b: &[u8], pos: &mut usize, c: &Canon, max: usize) -> Result<Option<u16>, ()> {
    let (mut code, mut first, mut index) = (0i32, 0i32, 0i32);
    for len in 1..=max {
        code |= bits_lsb(b, *pos, 1).ok_or(())? as i32;
        *pos += 1;
        let count = i32::from(c.count[len]);
        if code - count < first {
            return Ok(c.symbol.get((index + (code - first)) as usize).copied());
        }
        index += count;
        first += count;
        first <<= 1;
        code <<= 1;
    }
    Ok(None)
}

/// A dynamic block header, read as far as its code lengths: the same checks zlib makes (no repeat with nothing to
/// repeat, no run past the end, an end-of-block code, codes that are not over-subscribed or incomplete). Random
/// bytes pass about one time in a thousand. When the bits run out the candidate is kept.
fn dynamic_header(b: &[u8]) -> bool {
    const ORDER: [usize; 19] = [
        16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
    ];
    let Some(head) = bits_lsb(b, 3, 14) else {
        return false;
    };
    let (nlen, ndist, ncode) = (
        257 + (head & 31) as usize,
        1 + ((head >> 5) & 31) as usize,
        4 + ((head >> 10) & 15) as usize,
    );
    if nlen > 286 || ndist > 30 {
        return false;
    }
    // The code-length code must be complete (zlib's rule), which random bytes seldom form: a cheap test that
    // rejects most offsets before anything is decoded.
    let v = load(b, 0);
    if (17 + 3 * ncode).div_ceil(8) > b.len() {
        return false;
    }
    let mut count = [0i32; 8];
    for k in 0..ncode {
        count[((v >> (17 + 3 * k)) & 7) as usize] += 1;
    }
    let mut left: i32 = 1;
    for c in &count[1..] {
        left = (left << 1) - c;
        if left < 0 {
            return false;
        }
    }
    if left != 0 {
        return false;
    }
    let mut cl = [0u8; 19];
    for (k, sym) in ORDER.iter().take(ncode).enumerate() {
        cl[*sym] = ((v >> (17 + 3 * k)) & 7) as u8;
    }
    let Some(code) = canon(&cl) else { return false };
    let mut pos = 17 + 3 * ncode;
    let mut lengths = [0u8; 316];
    let mut index = 0usize;
    while index < nlen + ndist {
        let sym = match decode(b, &mut pos, &code, 7) {
            Err(()) => return true,
            Ok(None) => return false,
            Ok(Some(sym)) => sym,
        };
        if sym < 16 {
            lengths[index] = sym as u8;
            index += 1;
            continue;
        }
        let (value, bits, base) = match sym {
            16 => {
                if index == 0 {
                    return false;
                }
                (lengths[index - 1], 2, 3)
            }
            17 => (0, 3, 3),
            _ => (0, 7, 11),
        };
        let Some(extra) = bits_lsb(b, pos, bits) else {
            return true;
        };
        pos += bits;
        let run = base + extra as usize;
        if index + run > nlen + ndist {
            return false;
        }
        lengths[index..index + run].fill(value);
        index += run;
    }
    lengths[256] != 0
        && canon(&lengths[..nlen]).is_some()
        && canon(&lengths[nlen..nlen + ndist]).is_some()
}

fn scan_streams(s: &mut State, data: &[u8], depth: u8) {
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
            let ok = if zlib {
                zlib_header(window)
            } else {
                raw_header(window)
            };
            if !ok {
                continue;
            }
            let d = if zlib { &mut zl } else { &mut raw };
            s.attempts += 1;
            if s.attempts > s.limits.attempts {
                s.stop();
                return;
            }
            d.reset(zlib);
            if let Some(used) = inflate_scan(s, d, window, depth) {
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

/// Inflates one candidate stream at the start of `input`, scanning its output in chunks, and then the streams
/// inside that output (`depth` more levels). Returns how many input bytes the stream used when it is a real
/// stream (so the caller skips past it), `None` when it is not one.
fn inflate_scan(s: &mut State, d: &mut Decompress, input: &[u8], depth: u8) -> Option<usize> {
    const CHUNK: usize = 1 << 20;
    let mut buf = std::mem::take(&mut s.out_buf);
    let mut tail: Vec<u8> = Vec::new();
    // The whole output, to scan what is nested in it (until it is longer than NEST_CAP).
    let mut acc: Vec<u8> = Vec::new();
    let mut nest_over = false;
    let mut total_out = 0u64;
    let mut accepted = false;
    let mut consumed = 0usize;
    let result = loop {
        buf.clear();
        buf.reserve(CHUNK);
        let before = d.total_in();
        let status = d.decompress_vec(
            input.get(consumed..).unwrap_or_default(),
            &mut buf,
            FlushDecompress::None,
        );
        consumed = usize::try_from(d.total_in())
            .unwrap_or(input.len())
            .min(input.len());
        total_out += buf.len() as u64;
        s.output = s.output.saturating_add(buf.len() as u64);
        if !nest_over {
            if acc.len() + buf.len() <= NEST_CAP {
                acc.extend_from_slice(&buf);
            } else {
                nest_over = true;
                acc = Vec::new();
            }
        }
        let end = matches!(status, Ok(Status::StreamEnd));
        let progressed = !buf.is_empty() || d.total_in() > before;
        if !accepted {
            // As the reference scanner: the stream must end with 16 bytes or more, or give more than 256.
            if status.is_err() || (end && total_out < 16) {
                break None;
            }
            if total_out <= 256 && !end {
                if progressed {
                    tail.extend_from_slice(&buf);
                    continue;
                }
                break None;
            }
            accepted = true;
        }
        let mut joined = std::mem::take(&mut tail);
        joined.extend_from_slice(&buf);
        if !s.probing && s.text(&joined) {
            s.hit = true;
            break Some(consumed);
        }
        if s.probing && total_out >= 1024 {
            // A stream inside a stream at the deepest level: not scanned, so the file is held.
            s.stop();
            break Some(consumed);
        }
        let keep = joined.len().saturating_sub(OVERLAP);
        tail = joined.split_off(keep);
        // Keep going while the decoder makes progress (it may return before its buffer is full); stop at the end of
        // the stream, on an error, or when it can go no further (a truncated stream).
        let more_output_waits = !end && status.is_ok() && progressed;
        if !more_output_waits {
            break Some(consumed);
        }
        if total_out >= s.limits.stream || s.spent() {
            s.stop();
            break Some(consumed);
        }
    };
    s.out_buf = buf;
    if accepted && !s.hit && !s.probing && total_out >= 1024 {
        if nest_over {
            // Too long to look inside for more streams: held.
            s.stop();
        } else if depth > 0 {
            scan_nested(s, &acc, depth - 1);
        } else {
            s.probing = true;
            scan_streams(s, &acc, 0);
            s.probing = false;
        }
    }
    // A tiny "stream" is easily chance (a handful of random bytes can form a valid block), and skipping past it
    // could skip the start of a real stream that begins inside it. Only a stream with real output is skipped.
    result.map(|used| if total_out < 1024 { 1 } else { used })
}

fn scan_zip(s: &mut State, data: &[u8], depth: u8) {
    // Something that looks like a zip but whose directory cannot be read (a damaged central directory) is
    // unscanned content: held, not clean.
    let Ok(mut zip) = zip::ZipArchive::new(std::io::Cursor::new(data)) else {
        s.stop();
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
        // A member that cannot be opened (a method or encryption this build cannot decode, a corrupt entry) is
        // unscanned content: the scan did not finish and the file is held private. Methods decoded: stored,
        // deflate, and zstd (method 93, which Fusion .f3d members use).
        let Ok(member) = zip.by_index(index) else {
            s.stop();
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
        let allowed = s
            .limits
            .stream
            .min(s.limits.output.saturating_sub(s.output));
        let mut body = Vec::new();
        if member.take(allowed + 1).read_to_end(&mut body).is_err() {
            // Decoding failed part way: what was read is scanned below, and the rest is unscanned.
            s.stop();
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

/// Scans one buffer with a state already running.
fn scan_into(s: &mut State, data: &[u8]) {
    let cut = usize::try_from(s.limits.input)
        .unwrap_or(usize::MAX)
        .min(data.len());
    if cut < data.len() {
        s.stop();
    }
    let depth = s.limits.depth;
    scan_buffer(s, &data[..cut], depth);
}

fn finish(s: &State) -> Scan {
    Scan {
        hit: s.hit,
        // A hit is a hit however far the scan got.
        complete: s.complete || s.hit,
    }
}

/// The scan did not run to the end because it stopped unexpectedly: the file is held, never clean.
const UNFINISHED: Scan = Scan {
    hit: false,
    complete: false,
};

/// Scans bytes already in memory. A panic inside the scan holds the file (and is logged without the content).
pub(crate) fn scan_bytes(data: &[u8], limits: Limits) -> Scan {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let mut s = State::new(limits);
        scan_into(&mut s, data);
        finish(&s)
    }))
    .unwrap_or_else(|_| {
        eprintln!("privacy scan stopped unexpectedly; the content is held private");
        UNFINISHED
    })
}

/// Scans a file on disk. A file that cannot be read is reported incomplete (held private).
#[cfg(test)]
pub(crate) fn scan_file(path: &Path, limits: Limits) -> Scan {
    scan_files([path], limits)
}

fn read_capped(path: &Path, limit: u64) -> std::io::Result<Vec<u8>> {
    let mut buf = Vec::new();
    std::fs::File::open(path)?
        .take(limit.saturating_add(1))
        .read_to_end(&mut buf)?;
    Ok(buf)
}

/// Scans several files (a design with its companions, or every file of a pair) under ONE set of limits and one
/// clock: the result holds if any file hits, any is unreadable, any scan stops at a cap, or there are more files
/// than `limits.files`. A panic inside the scan holds the files and is logged without the content.
pub(crate) fn scan_files<'a>(paths: impl IntoIterator<Item = &'a Path>, limits: Limits) -> Scan {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let mut s = State::new(limits);
        for (n, p) in paths.into_iter().enumerate() {
            if n >= limits.files {
                s.stop();
                break;
            }
            #[cfg(test)]
            if p.to_string_lossy().contains("panic-poison") {
                panic!("a poison file, for the test of the panic guard");
            }
            // Out of time: stop here, before reading another file, and hold.
            if s.expired() {
                s.stop();
                break;
            }
            match read_capped(p, limits.input) {
                Ok(buf) => scan_into(&mut s, &buf),
                Err(_) => s.stop(),
            }
            if s.hit {
                break;
            }
        }
        finish(&s)
    }))
    .unwrap_or_else(|_| {
        eprintln!("privacy scan stopped unexpectedly; the files are held private");
        UNFINISHED
    })
}

/// `scan_files` off the async threads. A task that fails to finish (a panic that was not caught, a runtime that is
/// shutting down) holds the files; it is logged, never swallowed.
pub(crate) async fn scan_files_blocking(files: Vec<std::path::PathBuf>, limits: Limits) -> Scan {
    match tokio::task::spawn_blocking(move || scan_files(files.iter().map(|p| p.as_path()), limits))
        .await
    {
        Ok(scan) => scan,
        Err(e) => {
            eprintln!("privacy scan task failed: {e}; the files are held private");
            UNFINISHED
        }
    }
}

/// `scan_bytes` off the async threads, held on a failed task.
pub(crate) async fn scan_bytes_blocking(bytes: Vec<u8>, limits: Limits) -> Scan {
    match tokio::task::spawn_blocking(move || scan_bytes(&bytes, limits)).await {
        Ok(scan) => scan,
        Err(e) => {
            eprintln!("privacy scan task failed: {e}; the content is held private");
            UNFINISHED
        }
    }
}

/// Builders for the tests of this module and of the backfill.
#[cfg(test)]
pub(crate) mod fixtures {
    use std::io::Write;

    /// Deterministic noise that neither inflates nor holds a path.
    pub(crate) fn noise(len: usize, seed: u64) -> Vec<u8> {
        let mut x = seed
            .wrapping_mul(6364136223846793005)
            .wrapping_add(1442695040888963407);
        (0..len)
            .map(|_| {
                x = x
                    .wrapping_mul(6364136223846793005)
                    .wrapping_add(1442695040888963407);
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
        zip_with(
            members,
            if stored {
                zip::CompressionMethod::Stored
            } else {
                zip::CompressionMethod::Deflated
            },
        )
    }

    /// A zip whose members all use `method` (Zstd is method 93, as Fusion .f3d members).
    pub(crate) fn zip_with(members: &[(&str, Vec<u8>)], method: zip::CompressionMethod) -> Vec<u8> {
        let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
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
        assert!(!text_hit(
            b"nothing to see: /usr/lib/x and C:\\Program Files"
        ));
        // A driveless path, either slash, and the folders that are not a person.
        assert!(text_hit(b"\\Users\\bob\\Desktop\\x"));
        assert!(text_hit(b"/Users/bob/Desktop"));
        assert!(text_hit(b"D:/Users/bob/x"));
        for not_a_person in [
            &b"C:\\Users\\Public\\Documents\\x"[..],
            b"\\Users\\Default\\x",
            b"C:\\Users\\All Users\\x",
            b"c:/users/shared/x",
            b"/Users/Shared/x",
            b"/home/Public/x",
        ] {
            assert!(
                !text_hit(not_a_person),
                "{}",
                String::from_utf8_lossy(not_a_person)
            );
        }
        // Public first, a person after it.
        assert!(text_hit(b"C:\\Users\\Public\\x C:\\Users\\bob\\y"));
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
    fn an_odd_offset_utf16_path_inside_a_deflate_stream_is_found() {
        let wide: Vec<u8> = WIN.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        // One byte of padding puts every unit on an odd offset, inside the inflated stream.
        let mut text = document("");
        text.push(b'x');
        text.extend(&wide);
        let file = wrapped(&raw_deflate(&text));
        assert!(!text_hit(&file));
        assert!(scan(&file).hit);
        // The same in a zip member and in a driveless form.
        let member = zip_of(&[("m.bin", text.clone())], false);
        assert!(scan(&member).hit);
        let driveless: Vec<u8> = "\\Users\\alice\\x\\"
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect();
        let mut t2 = document("");
        t2.push(b'x');
        t2.extend(&driveless);
        assert!(scan(&wrapped(&raw_deflate(&t2))).hit);
    }

    #[test]
    fn a_non_latin_name_is_found_in_utf8_and_in_utf16_at_both_alignments() {
        let path = "C:\\Users\\\u{418}\u{432}\u{430}\u{43d}\\Documents\\a.ipt";
        let utf8 = wrapped(path.as_bytes());
        assert!(scan(&utf8).hit);
        let wide: Vec<u8> = path.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        assert!(scan(&wrapped(&wide)).hit);
        let mut odd = vec![1u8];
        odd.extend(&wide);
        assert!(scan(&odd).hit);
        // Driveless, CJK, and inside deflate streams in each form.
        let cjk = "/home/\u{5f20}\u{4f1f}/x";
        assert!(scan(&wrapped(cjk.as_bytes())).hit);
        for bytes in [
            path.as_bytes().to_vec(),
            wide.clone(),
            [vec![1u8], wide.clone()].concat(),
        ] {
            let mut text = document("");
            text.extend(&bytes);
            assert!(scan(&wrapped(&raw_deflate(&text))).hit);
        }
        let driveless: Vec<u8> = "\\Users\\\u{418}\u{432}\u{430}\u{43d}\\"
            .encode_utf16()
            .flat_map(|u| u.to_le_bytes())
            .collect();
        assert!(scan(&wrapped(&driveless)).hit);
        // Not a person, in a non-latin spelling of nothing: the exempt names stay exempt.
        assert!(!scan(&wrapped("C:\\Users\\Public\\x".as_bytes())).hold());
    }

    #[test]
    fn every_cap_holds_the_file_including_the_candidate_count() {
        // Many places that look like the start of a zlib stream: each is a candidate.
        let mut data = Vec::new();
        for i in 0..400u64 {
            data.extend_from_slice(&[0x78, 0x9c]);
            data.extend(noise(30, i));
        }
        assert!(scan(&data).complete, "within the default caps");
        let few = Limits {
            attempts: 10,
            ..Limits::INTAKE
        };
        let r = scan_bytes(&data, few);
        assert!(
            !r.hit && !r.complete && r.hold(),
            "the candidate cap holds the file private"
        );
        // The same for each other cap: time, output, stream, input, members, depth.
        let big = zip_of(&[("a", vec![7u8; 4096])], false);
        for capped in [
            Limits {
                time: Duration::ZERO,
                ..Limits::INTAKE
            },
            Limits {
                output: 1,
                ..Limits::INTAKE
            },
            Limits {
                stream: 100,
                ..Limits::INTAKE
            },
            Limits {
                input: 10,
                ..Limits::INTAKE
            },
            Limits {
                members: 0,
                ..Limits::INTAKE
            },
            Limits {
                depth: 0,
                ..Limits::INTAKE
            },
        ] {
            let r = scan_bytes(&big, capped);
            assert!(r.hold(), "{capped:?}");
        }
    }

    #[test]
    fn zstd_zip_members_are_decoded_and_scanned() {
        let zstd = zip::CompressionMethod::Zstd;
        let hit = zip_with(
            &[("a.txt", b"clean".to_vec()), ("b.bin", document(WIN))],
            zstd,
        );
        // The members are compressed, so the path is in no plain byte of the file.
        assert!(!text_hit(&hit));
        let r = scan(&hit);
        assert!(r.hit, "a path inside a zstd member is found");
        // A UTF-16 path at an odd offset in a zstd member, and a non-latin name.
        let wide: Vec<u8> = WIN.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        let mut odd = document("");
        odd.push(b'x');
        odd.extend(&wide);
        assert!(scan(&zip_with(&[("w.bin", odd)], zstd)).hit);
        assert!(
            scan(&zip_with(
                &[(
                    "n.bin",
                    document("C:\\Users\\\u{418}\u{432}\u{430}\u{43d}\\x")
                )],
                zstd
            ))
            .hit
        );
        // A clean zstd zip is complete and clean; a zstd bomb hits the cap and is held.
        let clean = zip_with(&[("c.bin", document("a bracket"))], zstd);
        let r = scan(&clean);
        assert_eq!((r.hit, r.complete), (false, true));
        let bomb = zip_with(&[("z.bin", vec![0u8; 64 << 20])], zstd);
        let tight = Limits {
            stream: 2 << 20,
            output: 8 << 20,
            ..Limits::INTAKE
        };
        let r = scan_bytes(&bomb, tight);
        assert!(!r.hit && !r.complete && r.hold());
        // A member that cannot be decoded is held: corrupt the zstd frame of a clean member.
        let mut broken = zip_with(&[("c.bin", document("a bracket"))], zstd);
        let at = broken
            .windows(4)
            .position(|w| w == [0x28, 0xb5, 0x2f, 0xfd])
            .expect("zstd frame");
        for b in &mut broken[at + 4..at + 12] {
            *b = 0xff;
        }
        let r = scan(&broken);
        assert!(
            !r.hit && !r.complete && r.hold(),
            "an undecodable member is held, never clean"
        );
    }

    #[test]
    fn a_stream_inside_a_stream_is_scanned_to_the_depth_limit_and_deeper_is_held() {
        // Compressed twice, three times: the path is two or three levels down, behind an outer stream whose
        // output is itself a deflate stream.
        let once = raw_deflate(&document(WIN));
        let twice = raw_deflate(&[document("nothing"), once.clone()].concat());
        assert!(scan(&wrapped(&twice)).hit, "found in a stream in a stream");
        let thrice = raw_deflate(&[document("nothing"), twice.clone()].concat());
        assert!(scan(&wrapped(&thrice)).hit, "found three levels down");
        // Beyond the limit nothing is looked at, so the file is held, never clean.
        let shallow = Limits {
            depth: 1,
            ..Limits::INTAKE
        };
        let r = scan_bytes(&wrapped(&thrice), shallow);
        assert!(r.hold(), "a stream below the depth limit holds the file");
        // The same with a zlib stream inside a zip member.
        let member = zip_of(
            &[(
                "m.bin",
                zlib(&[document("x"), raw_deflate(&document(WIN))].concat()),
            )],
            false,
        );
        assert!(scan(&member).hit);
        // A clean stream in a stream stays clean and complete.
        let clean = raw_deflate(&[document("a"), raw_deflate(&document("b"))].concat());
        let r = scan(&wrapped(&clean));
        assert_eq!((r.hit, r.complete), (false, true));
    }

    #[test]
    fn a_damaged_zip_is_held_never_clean() {
        let zstd = zip::CompressionMethod::Zstd;
        let good = zip_with(&[("a.bin", document(WIN))], zstd);
        assert!(scan(&good).hit);
        // Damage the central directory (the end record and the directory before it are cut off).
        let end = good
            .windows(4)
            .rposition(|w| w == b"PK\x05\x06")
            .expect("end record");
        let cd = good
            .windows(4)
            .rposition(|w| w == b"PK\x01\x02")
            .expect("central directory");
        let mut damaged = good.clone();
        damaged.truncate(cd + 10);
        damaged.extend_from_slice(&good[end..]);
        let r = scan(&damaged);
        assert!(
            !r.complete && r.hold(),
            "a zip whose directory cannot be read is unscanned: held"
        );
        // Cut off the end record: still looks like a zip (it starts with PK), cannot be opened, held.
        let cut = good[..end].to_vec();
        let r = scan(&cut);
        assert!(!r.complete && r.hold());
        // A clean zip is complete.
        let clean = zip_with(&[("a.bin", document("a bracket"))], zstd);
        assert_eq!((scan(&clean).hit, scan(&clean).complete), (false, true));
    }

    #[test]
    fn matching_watches_the_clock_between_slices() {
        // 40 MiB of text with no path: a zero time budget stops it at the first slice boundary and holds it.
        let text = vec![b'a'; 40 << 20];
        let none = Limits {
            time: Duration::ZERO,
            ..Limits::INTAKE
        };
        let started = Instant::now();
        let r = scan_bytes(&text, none);
        assert!(!r.complete && r.hold());
        assert!(
            started.elapsed() < Duration::from_secs(5),
            "stopped early, not after matching all of it"
        );
        // With time, the same buffer is scanned to the end, and a path past the first slice is found.
        let mut with_path = text.clone();
        with_path.extend_from_slice(WIN.as_bytes());
        // A generous budget: this checks matching to the end, not the speed of a busy CI runner (an unoptimized
        // 40 MiB scan can outlast the 25 s intake budget there; CI run 864).
        let plenty = Limits {
            time: Duration::from_secs(600),
            ..Limits::INTAKE
        };
        let r = scan_bytes(&with_path, plenty);
        assert!(r.complete && r.hit);
        // A path split across two slices (the cut is at 1 MiB) is still found: the slices overlap.
        let mut split = vec![b'a'; (1 << 20) - 6];
        split.extend_from_slice(WIN.as_bytes());
        split.extend(vec![b'a'; 3 << 20]);
        assert!(scan(&split).hit);
        // And in utf-16 at an odd offset across the cut.
        let wide: Vec<u8> = WIN.encode_utf16().flat_map(|u| u.to_le_bytes()).collect();
        let mut split16 = vec![b'a'; (1 << 20) - 11];
        split16.extend_from_slice(&wide);
        split16.extend(vec![b'a'; 3 << 20]);
        assert!(scan(&split16).hit);
    }

    #[test]
    fn the_files_of_one_scan_share_one_clock_and_a_cap_on_how_many() {
        let dir = std::env::temp_dir().join(format!(
            "privscan-files-{}-{:x}",
            std::process::id(),
            rand::random::<u64>()
        ));
        std::fs::create_dir_all(&dir).expect("dir");
        let mut paths = Vec::new();
        for n in 0..5 {
            let p = dir.join(format!("f{n}.bin"));
            std::fs::write(&p, noise(2000, n)).expect("write");
            paths.push(p);
        }
        let all = || paths.iter().map(|p| p.as_path());
        assert!(!scan_files(all(), Limits::INTAKE).hold());
        // More files than the cap: held.
        let few = Limits {
            files: 3,
            ..Limits::INTAKE
        };
        assert!(scan_files(all(), few).hold());
        // One clock: with no time left, the scan stops before it reads the first file, and holds.
        let none = Limits {
            time: Duration::ZERO,
            ..Limits::INTAKE
        };
        assert!(scan_files(all(), none).hold());
        // One total of output bytes shared by the files: five zip members, each fine alone, hit the shared cap.
        let member = zip_of(&[("a", vec![7u8; 100_000])], true);
        let mut zips = Vec::new();
        for n in 0..5 {
            let p = dir.join(format!("z{n}.zip"));
            std::fs::write(&p, &member).expect("write");
            zips.push(p);
        }
        let one = Limits {
            output: 250_000,
            ..Limits::INTAKE
        };
        assert!(!scan_files(zips.iter().take(2).map(|p| p.as_path()), one).hold());
        assert!(
            scan_files(zips.iter().map(|p| p.as_path()), one).hold(),
            "the output cap is shared"
        );
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn exempt_folders_match_without_case_and_overlapping_names_are_seen() {
        for exempt in [
            &b"/Users/shared/x"[..],
            b"/Users/SHARED/x",
            b"/home/Public/x",
            b"C:\\USERS\\public\\x",
        ] {
            assert!(!text_hit(exempt), "{}", String::from_utf8_lossy(exempt));
        }
        // An exempt folder first, a person's right after it, sharing the "Users" word.
        assert!(text_hit(b"C:\\Users\\Public\\Users\\bob\\x"));
        assert!(text_hit(b"/Users/Shared/Users/bob/x"));
        assert!(text_hit(b"\\Users\\All Users\\Users\\bob\\x"));
        assert!(!text_hit(b"C:\\Users\\Public\\Users\\Default\\x"));
    }

    #[test]
    fn a_path_inside_a_zlib_stream_is_found() {
        let file = wrapped(&zlib(&document("OneDrive - Acme Corp")));
        assert!(!text_hit(&file));
        assert!(scan(&file).hit);
    }

    #[test]
    fn a_path_in_a_zip_member_or_its_name_is_found() {
        let deflated = zip_of(
            &[("a.txt", b"clean".to_vec()), ("b.bin", document(WIN))],
            false,
        );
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
        let members: Vec<(&str, Vec<u8>)> =
            names.iter().map(|n| (n.as_str(), b"x".to_vec())).collect();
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
        assert!(!scan_files(
            [file.as_path(), clean.as_path()].into_iter().skip(1),
            Limits::INTAKE
        )
        .hold());
        let missing = scan_file(&dir.join("none"), Limits::INTAKE);
        assert!(!missing.complete && missing.hold());
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// Prints how long the scan takes on files of real size. Run by hand:
    /// `cargo test --release -- --ignored --nocapture measure_scan_time`
    #[test]
    #[ignore]
    fn measure_scan_time() {
        use std::io::Write;
        let uniform = |len: usize, seed: u64| -> Vec<u8> {
            let mut x = seed;
            (0..len)
                .map(|_| {
                    x = x
                        .wrapping_mul(6364136223846793005)
                        .wrapping_add(1442695040888963407);
                    (x >> 40) as u8
                })
                .collect()
        };
        for mb in [50usize, 200] {
            let n = mb << 20;
            // Uniform random bytes: the worst case, every offset is a candidate and nothing inflates.
            let random = uniform(n, 11);
            let t = Instant::now();
            let r = scan_bytes(&random, Limits::INTAKE);
            println!(
                "{mb} MB uniform random: {:.1}s hit={} complete={}",
                t.elapsed().as_secs_f64(),
                r.hit,
                r.complete
            );
            // A container of 64 KiB deflated text blocks, like a CAD archive.
            let mut cad = Vec::with_capacity(n);
            let mut k = 0u64;
            while cad.len() < n {
                let mut text = String::new();
                for i in 0..2000 {
                    text.push_str(&format!(
                        "node {} attr {} = {}\n",
                        i,
                        k,
                        (i as u64 * 7919 + k * 31) % 100003
                    ));
                }
                let mut e =
                    flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::fast());
                e.write_all(text.as_bytes()).expect("write");
                cad.extend(e.finish().expect("finish"));
                cad.extend(uniform(2000, k));
                k += 1;
            }
            let t = Instant::now();
            let r = scan_bytes(&cad, Limits::INTAKE);
            println!(
                "{mb} MB deflated CAD-like: {:.1}s hit={} complete={}",
                t.elapsed().as_secs_f64(),
                r.hit,
                r.complete
            );
        }
    }
}
