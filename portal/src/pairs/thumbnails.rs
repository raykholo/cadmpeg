//! Best-effort embedded previews. No renderer, external process, or upload failure.
use super::{Temporary, MAX_PREVIEW_BYTES};
use std::{
    cell::Cell,
    fs::File,
    io::{self, Cursor, Read, Seek, SeekFrom, Write},
    path::{Path, PathBuf},
    rc::Rc,
};

const MAX_ENTRIES: usize = 2000;
const MAX_COMPRESSED: u64 = 4 * 1024 * 1024;
const MAX_ENTRY: usize = 16 * 1024 * 1024;
// Bound CFB metadata allocation too; larger OLE documents are skipped.
const MAX_OLE: usize = 32 * 1024 * 1024;
const MAX_READ: u64 = 64 * 1024 * 1024;
static WORKER: tokio::sync::Semaphore = tokio::sync::Semaphore::const_new(1);

// Register synchronously so tests can join even jobs still waiting for WORKER.
#[cfg(test)]
static TEST_JOBS: std::sync::Mutex<Vec<(PathBuf, tokio::task::JoinHandle<()>)>> =
    std::sync::Mutex::new(Vec::new());

#[cfg(test)]
pub(crate) async fn wait_for_tests(data: &Path) {
    let jobs = {
        let mut pending = TEST_JOBS.lock().unwrap();
        let mut jobs = Vec::new();
        let mut i = 0;
        while i < pending.len() {
            if pending[i].0 == data {
                jobs.push(pending.swap_remove(i).1);
            } else {
                i += 1;
            }
        }
        jobs
    };
    for job in jobs {
        job.await.unwrap();
    }
}

pub(super) fn schedule(data: PathBuf, id: i64, ext: String) {
    let dir = data.join("pairs").join(id.to_string());
    if let Ok(runtime) = tokio::runtime::Handle::try_current() {
        let job = runtime.spawn(async move {
            let Ok(_permit) = WORKER.acquire().await else {
                return;
            };
            let _ = tokio::task::spawn_blocking(move || run(&dir, &ext)).await;
        });
        #[cfg(test)]
        TEST_JOBS.lock().unwrap().push((data, job));
        #[cfg(not(test))]
        drop(job);
    } else {
        // Synchronous bundle tests; production bundle processing has a Tokio handle.
        run(&dir, &ext);
    }
}

pub(crate) fn run(dir: &Path, ext: &str) {
    let dest = dir.join("preview.png");
    if dest.exists() || dir.join("embedded-preview.txt").exists() {
        return;
    }
    // Create staging before reading. If bundle recovery removes/reuses this pair ID,
    // its staging directory disappears too, so an old job cannot publish into it.
    let temp = Temporary(dir.join(format!(".embedded-{:032x}", rand::random::<u128>())));
    if std::fs::create_dir(&temp.0).is_err() {
        return;
    }
    let result = std::panic::catch_unwind(|| extract(&dir.join(format!("native.{ext}")), ext))
        .ok()
        .flatten();
    let status = match result {
        Some(bytes) => {
            // Publish a complete file without replacing a checker preview that won the race.
            let publish = || -> io::Result<()> {
                use std::os::unix::fs::OpenOptionsExt;
                let path = temp.0.join("preview.png");
                let mut out = std::fs::OpenOptions::new()
                    .write(true)
                    .create_new(true)
                    .mode(0o600)
                    .open(&path)?;
                out.write_all(&bytes)?;
                out.flush()?;
                std::fs::hard_link(path, &dest)
            };
            if publish().is_ok() || dest.exists() {
                "embedded thumbnail saved\n"
            } else {
                "no embedded thumbnail\n"
            }
        }
        None => "no embedded thumbnail\n",
    };
    // Diagnostic only: never change pair/check status or make an upload fail.
    let outcome = temp.0.join("outcome");
    if std::fs::write(&outcome, status).is_ok() {
        let _ = std::fs::hard_link(outcome, dir.join("embedded-preview.txt"));
    }
}

fn extract(path: &Path, ext: &str) -> Option<Vec<u8>> {
    let bytes = match ext {
        "fcstd" | "f3d" | "f3z" => {
            let file = File::open(path).ok()?;
            let mut input = Budget::new(file).ok()?;
            let mut remaining = MAX_ENTRIES;
            zip_thumbnail(&mut input, ext, &mut remaining)??
        }
        "sldprt" | "sldasm" | "slddrw" | "ipt" | "iam" | "idw" => {
            let file = File::open(path).ok()?;
            if file.metadata().ok()?.len() > MAX_OLE as u64 {
                return None;
            }
            let bytes = bounded(file, MAX_OLE)?;
            // Reject impossible sector counts before the CFB reader allocates tables.
            let sector = match u16_at(&bytes, 30)? {
                9 => 512usize,
                12 => 4096usize,
                _ => return None,
            };
            let sectors = bytes.len() / sector;
            for offset in [40, 44, 64, 72] {
                if u32_at(&bytes, offset)? as usize > sectors {
                    return None;
                }
            }
            let input = Budget::new(Cursor::new(bytes)).ok()?;
            let mut ole = cfb::CompoundFile::open(input).ok()?;
            let inventor = matches!(ext, "ipt" | "iam" | "idw");
            let name = if inventor {
                "/\u{5}SummaryInformation"
            } else {
                "/PreviewPNG"
            };
            let stream = ole.open_stream(name).ok()?;
            let bytes = bounded(stream, MAX_ENTRY)?;
            if inventor {
                summary_thumbnail(&bytes)?
            } else {
                bytes
            }
        }
        _ => return None,
    };
    valid_png(&bytes).then_some(bytes)
}

fn bounded(reader: impl Read, cap: usize) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    reader.take(cap as u64 + 1).read_to_end(&mut bytes).ok()?;
    (bytes.len() <= cap).then_some(bytes)
}

/// Both total I/O and seek offsets are bounded, including parser retries on malformed ZIPs.
struct Budget<R> {
    inner: R,
    len: u64,
    left: u64,
    mask_before: Rc<Cell<u64>>,
}
impl<R: Read + Seek> Budget<R> {
    fn new(mut inner: R) -> io::Result<Self> {
        let len = inner.seek(SeekFrom::End(0))?;
        inner.seek(SeekFrom::Start(0))?;
        Ok(Self {
            inner,
            len,
            left: MAX_READ,
            mask_before: Rc::new(Cell::new(0)),
        })
    }
}
impl<R: Read + Seek> Read for Budget<R> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        if self.left == 0 {
            return Err(io::Error::other("thumbnail read budget"));
        }
        let len = buf.len().min(self.left as usize);
        let pos = self.inner.stream_position()?;
        let n = if pos < self.mask_before.get() {
            let n = len.min((self.mask_before.get() - pos) as usize);
            buf[..n].fill(0);
            self.inner.seek(SeekFrom::Current(n as i64))?;
            n
        } else {
            self.inner.read(&mut buf[..len])?
        };
        self.left -= n as u64;
        Ok(n)
    }
}
impl<R: Read + Seek> Seek for Budget<R> {
    fn seek(&mut self, pos: SeekFrom) -> io::Result<u64> {
        let offset = match pos {
            SeekFrom::Start(n) => i128::from(n),
            SeekFrom::End(n) => i128::from(self.len) + i128::from(n),
            SeekFrom::Current(n) => i128::from(self.inner.stream_position()?) + i128::from(n),
        };
        if offset < 0 || offset > i128::from(self.len) {
            return Err(io::Error::other("thumbnail seek budget"));
        }
        self.inner.seek(SeekFrom::Start(offset as u64))
    }
}

/// Preflight ZIP32 directory counts and bytes BEFORE zip allocates its directory.
/// ZIP64 and self-extracting archives are deliberately unsupported for thumbnails.
fn directory<R: Read + Seek>(input: &mut Budget<R>, remaining: &mut usize) -> Option<u64> {
    let tail_len = input.len.min(65557) as usize;
    input.seek(SeekFrom::End(-(tail_len as i64))).ok()?;
    let mut tail = vec![0; tail_len];
    input.read_exact(&mut tail).ok()?;
    let pos = tail.windows(4).rposition(|s| s == b"PK\x05\x06")?;
    let end = tail.get(pos..)?;
    if end.len() != 22 + usize::from(u16_at(end, 20)?)
        || u32_at(end, 4)? != 0
        || u16_at(end, 8)? != u16_at(end, 10)?
    {
        return None;
    }
    let count = usize::from(u16_at(end, 10)?);
    if count == 0 || count > *remaining {
        return None;
    }
    *remaining -= count;
    let size = u32_at(end, 12)? as usize;
    let start = u64::from(u32_at(end, 16)?);
    if size > 2 * 1024 * 1024 || start + size as u64 != input.len - end.len() as u64 {
        return None;
    }
    input.seek(SeekFrom::Start(start)).ok()?;
    let mut cd = vec![0; size];
    input.read_exact(&mut cd).ok()?;
    // No alternative EOCD/ZIP64 records for zip's error recovery to interpret.
    if cd
        .windows(4)
        .chain(end[4..].windows(4))
        .any(|s| s == b"PK\x05\x06" || s == b"PK\x06\x06" || s == b"PK\x06\x07")
    {
        return None;
    }
    let mut at = 0usize;
    for _ in 0..count {
        let h = cd.get(at..at.checked_add(46)?)?;
        if &h[..4] != b"PK\x01\x02" || u16_at(h, 34)? != 0 {
            return None;
        }
        let name = usize::from(u16_at(h, 28)?);
        let extra = usize::from(u16_at(h, 30)?);
        let comment = usize::from(u16_at(h, 32)?);
        at = at.checked_add(46 + name + extra + comment)?;
        // Reject ZIP64 extra fields, which can override the preflighted counts/sizes.
        let mut fields = cd.get(at.checked_sub(extra + comment)?..at.checked_sub(comment)?)?;
        while !fields.is_empty() {
            if u16_at(fields, 0)? == 1 {
                return None;
            }
            fields = fields.get(4 + usize::from(u16_at(fields, 2)?)..)?;
        }
        cd.get(..at)?;
    }
    (at == size).then_some(start)
}

fn zip_thumbnail<R: Read + Seek>(
    input: &mut Budget<R>,
    ext: &str,
    remaining: &mut usize,
) -> Option<Option<Vec<u8>>> {
    let start = directory(input, remaining)?;
    // During directory parsing, hide file data from zip's EOCD error recovery.
    // Only the preflighted directory/footer can supply parser metadata.
    let mask = Rc::clone(&input.mask_before);
    mask.set(start);
    let config = zip::read::Config {
        archive_offset: zip::read::ArchiveOffset::Known(0),
    };
    let mut archive = zip::ZipArchive::with_config(config, &mut *input).ok()?;
    mask.set(0);
    let mut largest = None;
    let mut nested = None;
    for i in 0..archive.len() {
        let f = archive.by_index(i).ok()?;
        let name = f.name().to_ascii_lowercase();
        if ext == "f3z" && nested.is_none() && name.ends_with(".f3d") {
            nested = Some(i);
        }
        let candidate = if ext == "fcstd" {
            name == "thumbnails/thumbnail.png"
        } else {
            name.ends_with(".png") && (name.contains("thumb") || name.contains("preview"))
        };
        if candidate && largest.is_none_or(|(_, size)| f.size() > size) {
            largest = Some((i, f.size()));
        }
    }
    let read_entry = |archive: &mut zip::ZipArchive<&mut Budget<R>>, i| {
        let f = archive.by_index(i).ok()?;
        if f.compressed_size() > MAX_COMPRESSED || f.size() > MAX_ENTRY as u64 {
            return None;
        }
        bounded(f, MAX_ENTRY)
    };
    let mut best = match largest {
        Some((i, _)) => Some(read_entry(&mut archive, i)?),
        None => None,
    };
    if let Some(i) = nested {
        let bytes = read_entry(&mut archive, i)?;
        let mut nested = Budget::new(Cursor::new(bytes)).ok()?;
        if let Some(bytes) = zip_thumbnail(&mut nested, "f3d", remaining)? {
            if best.as_ref().is_none_or(|b| bytes.len() > b.len()) {
                best = Some(bytes);
            }
        }
    }
    Some(best)
}

fn valid_png(bytes: &[u8]) -> bool {
    if bytes.len() > MAX_PREVIEW_BYTES || !bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        return false;
    }
    let mut decoder = png::Decoder::new(bytes);
    decoder.set_limits(png::Limits { bytes: MAX_ENTRY });
    let Ok(mut reader) = decoder.read_info() else {
        return false;
    };
    let info = reader.info();
    if !(1..=4096).contains(&info.width) || !(1..=4096).contains(&info.height) {
        return false;
    }
    // Decode row by row (small memory) so a body that is truncated or corrupt is refused too,
    // not just one whose header is fine.
    loop {
        match reader.next_row() {
            Ok(Some(_)) => {}
            Ok(None) => break,
            Err(_) => return false,
        }
    }
    reader.finish().is_ok()
}

fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        bytes.get(at..at.checked_add(2)?)?.try_into().ok()?,
    ))
}
fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        bytes.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn summary_thumbnail(bytes: &[u8]) -> Option<Vec<u8>> {
    // MS-OLEPS: property set header, FMTID_SummaryInformation, section table.
    const FMTID: [u8; 16] = [
        0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27, 0xb3,
        0xd9,
    ];
    if u16_at(bytes, 0)? != 0xfffe {
        return None;
    }
    let sets = u32_at(bytes, 24)? as usize;
    if sets > 16 {
        return None;
    }
    for i in 0..sets {
        let entry = 28 + i * 20;
        if bytes.get(entry..entry + 16)? != FMTID {
            continue;
        }
        let offset = u32_at(bytes, entry + 16)? as usize;
        let size = u32_at(bytes, offset)? as usize;
        let section = bytes.get(offset..offset.checked_add(size)?)?;
        let count = u32_at(section, 4)? as usize;
        if count > 2000 || 8 + count * 8 > section.len() {
            return None;
        }
        for j in 0..count {
            let entry = 8 + j * 8;
            if u32_at(section, entry)? != 17 {
                continue;
            }
            let offset = u32_at(section, entry + 4)? as usize;
            let value = section.get(offset..)?;
            if u32_at(value, 0)? != 71 {
                return None; // VT_CF
            }
            let size = u32_at(value, 4)? as usize;
            let clip = value.get(8..8usize.checked_add(size)?)?;
            // ClipboardData includes the four-byte format; -1 means a Windows format ID.
            let (format, payload) = if u32_at(clip, 0)? == u32::MAX {
                (Some(u32_at(clip, 4)?), clip.get(8..)?)
            } else {
                (None, clip.get(4..)?)
            };
            if payload.starts_with(b"\x89PNG\r\n\x1a\n") {
                return Some(payload.to_vec());
            }
            if matches!(format, Some(2 | 8)) || matches!(u32_at(clip, 0)?, 2 | 8) {
                return dib_png(payload);
            }
            return None;
        }
    }
    None
}

/// Uncompressed Windows BITMAPINFOHEADER/V4/V5, indexed or BGR/BGRX pixels.
/// Other clipboard formats and compressed/bitfield DIBs are safely skipped.
fn dib_png(dib: &[u8]) -> Option<Vec<u8>> {
    let header = u32_at(dib, 0)? as usize;
    if !matches!(header, 40 | 108 | 124) || u16_at(dib, 12)? != 1 || u32_at(dib, 16)? != 0 {
        return None;
    }
    let width = u32_at(dib, 4)? as i32;
    let signed_height = u32_at(dib, 8)? as i32;
    let height = signed_height.checked_abs()?;
    if !(1..=4096).contains(&width) || !(1..=4096).contains(&height) {
        return None;
    }
    let (width, height) = (width as usize, height as usize);
    let bits = usize::from(u16_at(dib, 14)?);
    if !matches!(bits, 1 | 4 | 8 | 24 | 32) {
        return None;
    }
    let used = u32_at(dib, 32)? as usize;
    let colors = if bits <= 8 {
        if used == 0 {
            1 << bits
        } else {
            used
        }
    } else {
        used
    };
    if colors > 256 || (bits <= 8 && colors > 1 << bits) {
        return None;
    }
    let palette = dib.get(header..header + colors * 4)?;
    let stride = (width * bits).div_ceil(32) * 4;
    let start = header + colors * 4;
    let pixels = dib.get(start..start.checked_add(stride * height)?)?;
    // At most 48 MiB, one worker at a time; no image decompression is needed.
    let mut rgb = vec![0; width * height * 3];
    for y in 0..height {
        let source_y = if signed_height > 0 { height - 1 - y } else { y };
        let row = &pixels[source_y * stride..(source_y + 1) * stride];
        for x in 0..width {
            let bgr = if bits <= 8 {
                let index = match bits {
                    1 => (row[x / 8] >> (7 - x % 8)) & 1,
                    4 => (row[x / 2] >> (4 * (1 - x % 2))) & 15,
                    _ => row[x],
                } as usize;
                palette.get(index * 4..index * 4 + 3)?
            } else {
                let offset = x * (bits / 8);
                row.get(offset..offset + 3)?
            };
            rgb[(y * width + x) * 3..(y * width + x + 1) * 3]
                .copy_from_slice(&[bgr[2], bgr[1], bgr[0]]);
        }
    }
    let mut out = CappedPng(Vec::new());
    {
        let mut encoder = png::Encoder::new(&mut out, width as u32, height as u32);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().ok()?;
        writer.write_image_data(&rgb).ok()?;
    }
    valid_png(&out.0).then_some(out.0)
}

struct CappedPng(Vec<u8>);
impl Write for CappedPng {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.len() > MAX_PREVIEW_BYTES.saturating_sub(self.0.len()) {
            return Err(io::Error::other("thumbnail PNG size limit"));
        }
        self.0.extend_from_slice(bytes);
        Ok(bytes.len())
    }
    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(test)]
pub(crate) fn fixture_png(width: u32, height: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut bytes, width, height);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer
            .write_image_data(&vec![42; width as usize * height as usize * 3])
            .unwrap();
    }
    bytes
}

#[cfg(test)]
pub(crate) fn fixture_zip(files: &[(&str, &[u8])]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in files {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(bytes).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn temp() -> Temporary {
        let t = Temporary(
            std::env::temp_dir().join(format!("thumb-test-{:032x}", rand::random::<u128>())),
        );
        std::fs::create_dir(&t.0).unwrap();
        t
    }

    /// Runs `run` on a pair directory holding `native.<ext>`; returns the saved preview, if any,
    /// and the diagnostic line.
    fn case(ext: &str, native: &[u8]) -> (Option<Vec<u8>>, String) {
        let dir = temp();
        std::fs::write(dir.0.join(format!("native.{ext}")), native).unwrap();
        run(&dir.0, ext);
        let status = std::fs::read_to_string(dir.0.join("embedded-preview.txt")).unwrap();
        // The staging directory never outlives the job.
        let leftovers = std::fs::read_dir(&dir.0)
            .unwrap()
            .filter_map(|e| e.ok())
            .filter(|e| e.file_name().to_string_lossy().starts_with(".embedded-"))
            .count();
        assert_eq!(leftovers, 0);
        (std::fs::read(dir.0.join("preview.png")).ok(), status)
    }

    fn found(ext: &str, native: &[u8]) -> Option<Vec<u8>> {
        case(ext, native).0
    }

    /// Incompressible RGB noise, so the PNG is bigger than the 2 MiB preview cap.
    fn noisy_png(side: u32) -> Vec<u8> {
        let mut state = 0x2545_f491_4f6c_dd1d_u64;
        let pixels: Vec<u8> = (0..side as usize * side as usize * 3)
            .map(|_| {
                state ^= state << 13;
                state ^= state >> 7;
                state ^= state << 17;
                (state >> 32) as u8
            })
            .collect();
        let mut bytes = Vec::new();
        {
            let mut encoder = png::Encoder::new(&mut bytes, side, side);
            encoder.set_color(png::ColorType::Rgb);
            encoder.set_depth(png::BitDepth::Eight);
            encoder.set_compression(png::Compression::Fast);
            encoder
                .write_header()
                .unwrap()
                .write_image_data(&pixels)
                .unwrap();
        }
        bytes
    }

    fn crc32(data: &[u8]) -> u32 {
        let mut crc = !0u32;
        for &b in data {
            crc ^= u32::from(b);
            for _ in 0..8 {
                crc = if crc & 1 == 1 { (crc >> 1) ^ 0xedb8_8320 } else { crc >> 1 };
            }
        }
        !crc
    }

    /// A PNG whose IHDR claims these dimensions, with a correct header checksum.
    fn claiming(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = fixture_png(1, 1);
        bytes[16..20].copy_from_slice(&width.to_be_bytes());
        bytes[20..24].copy_from_slice(&height.to_be_bytes());
        let crc = crc32(&bytes[12..29]);
        bytes[29..33].copy_from_slice(&crc.to_be_bytes());
        bytes
    }

    fn ole(name: &str, bytes: &[u8]) -> Vec<u8> {
        let mut ole = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        ole.create_stream(name).unwrap().write_all(bytes).unwrap();
        ole.into_inner().into_inner()
    }

    /// A SummaryInformation stream holding one thumbnail property.
    fn summary(vt: u32, format: u32, payload: &[u8]) -> Vec<u8> {
        let mut bytes = vec![0; 48];
        bytes[..2].copy_from_slice(&0xfffeu16.to_le_bytes());
        bytes[24..28].copy_from_slice(&1u32.to_le_bytes());
        bytes[28..44].copy_from_slice(&[
            0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27,
            0xb3, 0xd9,
        ]);
        bytes[44..48].copy_from_slice(&48u32.to_le_bytes());
        for n in [
            32 + payload.len() as u32,
            1,
            17,
            16,
            vt,
            8 + payload.len() as u32,
            u32::MAX,
            format,
        ] {
            bytes.extend(n.to_le_bytes());
        }
        bytes.extend(payload);
        bytes
    }

    /// A 40-byte BITMAPINFOHEADER followed by `tail` (palette, then pixels).
    fn dib(width: i32, height: i32, bits: u16, used: u32, tail: &[u8]) -> Vec<u8> {
        let mut bytes = vec![0; 40];
        bytes[..4].copy_from_slice(&40u32.to_le_bytes());
        bytes[4..8].copy_from_slice(&width.to_le_bytes());
        bytes[8..12].copy_from_slice(&height.to_le_bytes());
        bytes[12..14].copy_from_slice(&1u16.to_le_bytes());
        bytes[14..16].copy_from_slice(&bits.to_le_bytes());
        bytes[32..36].copy_from_slice(&used.to_le_bytes());
        bytes.extend(tail);
        bytes
    }

    fn pixels_of(png_bytes: &[u8]) -> ((u32, u32), Vec<u8>) {
        let mut reader = png::Decoder::new(png_bytes).read_info().unwrap();
        let mut pixels = vec![0; reader.output_buffer_size()];
        let info = reader.next_frame(&mut pixels).unwrap();
        ((info.width, info.height), pixels)
    }

    #[test]
    fn png_check_enforces_signature_dimensions_and_size() {
        assert!(valid_png(&fixture_png(1, 1)));
        assert!(valid_png(&fixture_png(4096, 1)));
        assert!(valid_png(&fixture_png(1, 4096)));
        assert!(!valid_png(&fixture_png(4097, 1)));
        assert!(!valid_png(&fixture_png(1, 4097)));
        assert!(!valid_png(&claiming(u32::MAX >> 1, 1)));
        assert!(!valid_png(&claiming(1, u32::MAX >> 1)));
        assert!(!valid_png(&claiming(0, 1)));
        assert!(!valid_png(&claiming(1, 0)));
        assert!(!valid_png(b""));
        assert!(!valid_png(b"\x89PNG\r\n\x1a\n"));
        assert!(!valid_png(b"GIF89a not a png at all, but long enough"));
        let png = fixture_png(2, 2);
        for end in [4, 8, 16, 24, 32] {
            assert!(!valid_png(&png[..end]), "{end}");
        }
        // A good header over a body that is cut short or damaged is not a picture.
        let big = noisy_png(40);
        for end in [big.len() - 1, big.len() - 13, big.len() / 2, 60] {
            assert!(!valid_png(&big[..end]), "{end}");
        }
        let mut damaged = big.clone();
        let middle = damaged.len() / 2;
        damaged[middle] ^= 0xff;
        assert!(!valid_png(&damaged));
        assert!(valid_png(&big));
        let mut bad_crc = png.clone();
        bad_crc[29] ^= 1;
        assert!(!valid_png(&bad_crc));
        // Bytes over the preview cap are refused even though the picture is small.
        let noisy = noisy_png(1000);
        assert!(noisy.len() > MAX_PREVIEW_BYTES);
        assert!(!valid_png(&noisy));
        let mut padded = png;
        padded.resize(MAX_PREVIEW_BYTES, 0);
        assert!(valid_png(&padded));
        padded.push(0);
        assert!(!valid_png(&padded));
    }

    #[test]
    fn run_saves_one_preview_and_records_the_outcome() {
        let png = fixture_png(3, 2);
        let zip = fixture_zip(&[("thumbnails/Thumbnail.png", &png)]);
        let (preview, status) = case("fcstd", &zip);
        assert_eq!(preview, Some(png));
        assert_eq!(status, "embedded thumbnail saved\n");
        let (preview, status) = case("fcstd", b"not a zip");
        assert!(preview.is_none());
        assert_eq!(status, "no embedded thumbnail\n");
    }

    #[test]
    fn run_skips_finished_pairs_missing_files_and_unknown_formats() {
        let png = fixture_png(2, 2);
        let zip = fixture_zip(&[("preview.png", &png)]);
        // An outcome already recorded means the job ran before: nothing is touched.
        let dir = temp();
        std::fs::write(dir.0.join("native.f3d"), &zip).unwrap();
        std::fs::write(dir.0.join("embedded-preview.txt"), "earlier\n").unwrap();
        run(&dir.0, "f3d");
        assert!(!dir.0.join("preview.png").exists());
        assert_eq!(
            std::fs::read_to_string(dir.0.join("embedded-preview.txt")).unwrap(),
            "earlier\n"
        );
        // A second run after a saved preview leaves the first one alone.
        let dir = temp();
        std::fs::write(dir.0.join("native.f3d"), &zip).unwrap();
        run(&dir.0, "f3d");
        let saved = std::fs::read(dir.0.join("preview.png")).unwrap();
        run(&dir.0, "f3d");
        assert_eq!(std::fs::read(dir.0.join("preview.png")).unwrap(), saved);
        // No native file at all.
        let dir = temp();
        run(&dir.0, "f3d");
        assert!(!dir.0.join("preview.png").exists());
        assert_eq!(
            std::fs::read_to_string(dir.0.join("embedded-preview.txt")).unwrap(),
            "no embedded thumbnail\n"
        );
        // A pair directory that is gone: no panic, nothing created.
        let gone = temp();
        let missing = gone.0.join("nope");
        run(&missing, "f3d");
        assert!(!missing.exists());
        // Formats with no embedded picture to read.
        for ext in ["step", "stp", "dxf", "pdf", "", "F3D"] {
            assert!(found(ext, &zip).is_none(), "{ext}");
        }
    }

    #[test]
    fn schedule_without_a_runtime_runs_in_place() {
        let data = temp();
        let dir = data.0.join("pairs").join("7");
        std::fs::create_dir_all(&dir).unwrap();
        let png = fixture_png(2, 2);
        std::fs::write(
            dir.join("native.fcstd"),
            fixture_zip(&[("thumbnails/thumbnail.png", &png)]),
        )
        .unwrap();
        schedule(data.0.clone(), 7, "fcstd".into());
        assert_eq!(std::fs::read(dir.join("preview.png")).unwrap(), png);
    }

    #[test]
    fn freecad_takes_only_its_own_thumbnail_entry() {
        let png = fixture_png(2, 2);
        let named = |name: &str| fixture_zip(&[(name, &png)]);
        assert_eq!(found("fcstd", &named("Thumbnails/THUMBNAIL.PNG")), Some(png.clone()));
        for name in [
            "preview.png",
            "thumbnails/thumbnail.png.bak",
            "other/thumbnails/thumbnail.png",
            "thumbnails/thumbnail.jpg",
        ] {
            assert!(found("fcstd", &named(name)).is_none(), "{name}");
        }
    }

    #[test]
    fn fusion_picks_the_largest_matching_png() {
        let small = noisy_png(4);
        let medium = noisy_png(16);
        let large = noisy_png(40);
        assert!(small.len() < medium.len() && medium.len() < large.len());
        let zip = fixture_zip(&[
            ("a/Thumb_small.png", &small),
            ("b/preview_big.png", &large),
            ("c/thumbnail.png", &medium),
            // Not candidates: wrong extension, or no thumb/preview in the name.
            ("d/thumb.jpg", &fixture_png(64, 64)),
            ("e/picture.png", &fixture_png(64, 64)),
            ("notes.txt", &fixture_png(64, 64)),
        ]);
        assert_eq!(found("f3d", &zip), Some(large.clone()));
        assert!(found("f3d", &fixture_zip(&[("notes.txt", b"hello")])).is_none());
    }

    #[test]
    fn fusion_archive_prefers_the_bigger_of_outer_and_nested() {
        let small = noisy_png(4);
        let large = noisy_png(40);
        let inner_large = fixture_zip(&[("preview.png", &large)]);
        let inner_small = fixture_zip(&[("preview.png", &small)]);
        let outer = |outer_png: &[u8], inner: &[u8]| {
            fixture_zip(&[("thumbnail.png", outer_png), ("Design.F3D", inner)])
        };
        assert_eq!(found("f3z", &outer(&small, &inner_large)), Some(large.clone()));
        assert_eq!(found("f3z", &outer(&large, &inner_small)), Some(large.clone()));
        // A design with no thumbnails inside still yields the outer one.
        let bare = fixture_zip(&[("model.dat", b"x")]);
        assert_eq!(found("f3z", &outer(&small, &bare)), Some(small));
    }

    #[test]
    fn corrupt_oversized_and_truncated_archives_leave_no_preview() {
        let png = fixture_png(2, 2);
        let zip = fixture_zip(&[("preview.png", &png)]);
        // Every truncation of a good archive is skipped without a panic.
        for end in 0..zip.len() {
            assert!(found("f3d", &zip[..end]).is_none(), "{end}");
        }
        // Garbage in front of, or after, the archive is not interpreted.
        let mut trailing = zip.clone();
        trailing.extend(b"junk");
        assert!(found("f3d", &trailing).is_none());
        let mut leading = b"junk".to_vec();
        leading.extend(&zip);
        assert!(found("f3d", &leading).is_none());
        // A second end-of-directory record hidden in a comment.
        let mut comment = zip.clone();
        let end = comment.len() - 2;
        comment[end..].copy_from_slice(&22u16.to_le_bytes());
        comment.extend(&zip[zip.len() - 22..]);
        assert!(found("f3d", &comment).is_none());
        // Dimensions beyond the limit, and bytes beyond the cap, inside a real entry.
        for bytes in [claiming(5000, 5000), claiming(u32::MAX >> 1, u32::MAX >> 1), noisy_png(1000)] {
            assert!(found("f3d", &fixture_zip(&[("preview.png", &bytes)])).is_none());
        }
        // An empty file and an empty archive.
        assert!(found("f3d", b"").is_none());
        assert!(found("f3d", &fixture_zip(&[])).is_none());
    }

    #[test]
    fn ole_documents_must_be_sane_and_hold_a_png() {
        let png = fixture_png(2, 2);
        let good = ole("/PreviewPNG", &png);
        assert_eq!(found("sldprt", &good), Some(png.clone()));
        // No such stream, or a stream that is not a picture.
        assert!(found("sldprt", &ole("/Other", &png)).is_none());
        assert!(found("sldprt", &ole("/PreviewPNG", b"not a png")).is_none());
        assert!(found("sldprt", &ole("/PreviewPNG", &claiming(5000, 5000))).is_none());
        // Bad sector size, bad table counts, truncation and noise.
        let mut sector = good.clone();
        sector[30] = 10;
        assert!(found("sldprt", &sector).is_none());
        for offset in [40, 44, 64, 72] {
            let mut forged = good.clone();
            forged[offset..offset + 4].fill(255);
            assert!(found("sldprt", &forged).is_none(), "{offset}");
        }
        assert!(found("sldprt", &good[..31]).is_none());
        assert!(found("sldprt", &vec![0xd0; 4096]).is_none());
        // Over the OLE size cap: skipped, not read.
        let mut huge = good;
        huge.resize(MAX_OLE + 1, 0);
        assert!(found("sldprt", &huge).is_none());
    }

    #[test]
    fn inventor_summary_thumbnails() {
        let png = fixture_png(2, 2);
        let wrap = |bytes: &[u8]| ole("/\u{5}SummaryInformation", bytes);
        for ext in ["ipt", "iam", "idw"] {
            assert_eq!(found(ext, &wrap(&summary(71, 0xc001, &png))), Some(png.clone()));
        }
        // Right property, wrong type; or a payload that is neither PNG nor a DIB.
        assert!(found("ipt", &wrap(&summary(30, 0xc001, &png))).is_none());
        assert!(found("ipt", &wrap(&summary(71, 0xc001, b"GIF89a"))).is_none());
        assert!(found("ipt", &wrap(&summary(71, 0xc001, b""))).is_none());
        let mut bad_bom = summary(71, 0xc001, &png);
        bad_bom[0] ^= 1;
        assert!(found("ipt", &wrap(&bad_bom)).is_none());
        let mut many_sets = summary(71, 0xc001, &png);
        many_sets[24..28].copy_from_slice(&17u32.to_le_bytes());
        assert!(found("ipt", &wrap(&many_sets)).is_none());
        // Property sizes that point past the end of the stream.
        let mut section = summary(71, 0xc001, &png);
        section[48..52].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(found("ipt", &wrap(&section)).is_none());
        let mut long = summary(71, 0xc001, &png);
        long[64..68].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(found("ipt", &wrap(&long)).is_none());
        assert!(summary_thumbnail(&[]).is_none());
        assert!(summary_thumbnail(&[0xfe, 0xff]).is_none());
        // A Solidworks-style name is not read for Inventor and the reverse.
        assert!(found("ipt", &ole("/PreviewPNG", &png)).is_none());
        assert!(found("sldprt", &wrap(&summary(71, 0xc001, &png))).is_none());
    }

    #[test]
    fn dib_conversion_handles_each_depth_and_row_order() {
        // 24-bit, 1 pixel wide, two rows padded to 4 bytes: BGR on disk.
        let rows = [1, 2, 3, 0, 4, 5, 6, 0];
        let (size, pixels) = pixels_of(&dib_png(&dib(1, 2, 24, 0, &rows)).unwrap());
        assert_eq!(size, (1, 2));
        assert_eq!(pixels, [6, 5, 4, 3, 2, 1], "bottom-up");
        let (_, pixels) = pixels_of(&dib_png(&dib(1, -2, 24, 0, &rows)).unwrap());
        assert_eq!(pixels, [3, 2, 1, 6, 5, 4], "top-down");
        // 32-bit BGRX.
        let (_, pixels) = pixels_of(&dib_png(&dib(1, 1, 32, 0, &[10, 20, 30, 255])).unwrap());
        assert_eq!(pixels, [30, 20, 10]);
        // 1-bit with a two-colour palette: black, then red (BGRA).
        let mut tail = vec![0, 0, 0, 0, 0, 0, 255, 0];
        tail.extend([0b1010_0000, 0, 0, 0]);
        let (size, pixels) = pixels_of(&dib_png(&dib(3, 1, 1, 2, &tail)).unwrap());
        assert_eq!(size, (3, 1));
        assert_eq!(pixels, [255, 0, 0, 0, 0, 0, 255, 0, 0]);
        // 4-bit and 8-bit indexed.
        let mut tail = vec![0, 0, 255, 0, 255, 0, 0, 0];
        tail.extend([0x01, 0, 0, 0]);
        let (_, pixels) = pixels_of(&dib_png(&dib(2, 1, 4, 2, &tail)).unwrap());
        assert_eq!(pixels, [255, 0, 0, 0, 0, 255]);
        let mut tail = vec![1, 2, 3, 0];
        tail.extend([0, 0, 0, 0]);
        let (_, pixels) = pixels_of(&dib_png(&dib(1, 1, 8, 1, &tail)).unwrap());
        assert_eq!(pixels, [3, 2, 1]);
    }

    #[test]
    fn dib_conversion_refuses_malformed_headers_and_sizes() {
        let good = dib(1, 1, 24, 0, &[1, 2, 3, 0]);
        assert!(dib_png(&good).is_some());
        let patched = |at: usize, bytes: &[u8]| {
            let mut d = good.clone();
            d[at..at + bytes.len()].copy_from_slice(bytes);
            d
        };
        for (name, bad) in [
            ("header size", patched(0, &12u32.to_le_bytes())),
            ("planes", patched(12, &2u16.to_le_bytes())),
            ("compressed", patched(16, &1u32.to_le_bytes())),
            ("16-bit", patched(14, &16u16.to_le_bytes())),
            ("zero bits", patched(14, &0u16.to_le_bytes())),
            ("zero width", patched(4, &0i32.to_le_bytes())),
            ("negative width", patched(4, &(-1i32).to_le_bytes())),
            ("wide", patched(4, &4097i32.to_le_bytes())),
            ("tall", patched(8, &4097i32.to_le_bytes())),
            ("zero height", patched(8, &0i32.to_le_bytes())),
            ("min height", patched(8, &i32::MIN.to_le_bytes())),
            ("huge palette", patched(32, &u32::MAX.to_le_bytes())),
            ("short pixels", good[..good.len() - 1].to_vec()),
        ] {
            assert!(dib_png(&bad).is_none(), "{name}");
        }
        // Palette count beyond the depth, a palette that is cut off, and an index outside it.
        assert!(dib_png(&dib(1, 1, 4, 17, &vec![0; 17 * 4 + 4])).is_none());
        assert!(dib_png(&dib(1, 1, 8, 257, &vec![0; 257 * 4 + 4])).is_none());
        assert!(dib_png(&dib(1, 1, 8, 2, &[0, 0, 0])).is_none());
        assert!(dib_png(&dib(1, 1, 8, 1, &[1, 2, 3, 0, 9, 0, 0, 0])).is_none());
        // The biggest allowed picture converts.
        let big = dib(4096, 4096, 24, 0, &vec![7; 4096 * 4096 * 3]);
        assert!(dib_png(&big).is_some());
        assert!(dib_png(&[]).is_none());
        assert!(dib_png(&[40, 0, 0, 0]).is_none());
    }

    #[test]
    fn little_endian_readers_stop_at_the_end() {
        assert_eq!(u16_at(&[1, 2, 3], 1), Some(0x0302));
        assert_eq!(u16_at(&[1, 2, 3], 2), None);
        assert_eq!(u32_at(&[1, 0, 0, 0], 0), Some(1));
        assert_eq!(u32_at(&[1, 0, 0, 0], 1), None);
        assert_eq!(u32_at(&[1, 0, 0, 0], usize::MAX), None);
        assert_eq!(u16_at(&[], 0), None);
    }

    #[test]
    fn bounded_reads_stop_one_past_the_cap() {
        assert_eq!(bounded(&[1u8, 2, 3][..], 3), Some(vec![1, 2, 3]));
        assert_eq!(bounded(&[1u8, 2, 3, 4][..], 3), None);
        assert_eq!(bounded(&[][..], 0), Some(vec![]));
    }

    #[test]
    fn budget_refuses_out_of_range_seeks_and_spent_reads() {
        let mut b = Budget::new(Cursor::new(vec![7u8; 10])).unwrap();
        assert!(b.seek(SeekFrom::Start(11)).is_err());
        assert!(b.seek(SeekFrom::End(1)).is_err());
        assert!(b.seek(SeekFrom::End(-11)).is_err());
        assert_eq!(b.seek(SeekFrom::End(-4)).unwrap(), 6);
        assert!(b.seek(SeekFrom::Current(-7)).is_err());
        assert_eq!(b.seek(SeekFrom::Start(10)).unwrap(), 10);
        b.left = 0;
        assert!(b.read(&mut [0; 4]).is_err());
        // Masked bytes read as zeros without touching the data.
        let mut m = Budget::new(Cursor::new(vec![7u8; 10])).unwrap();
        m.mask_before.set(4);
        let mut buf = [1u8; 10];
        assert_eq!(m.read(&mut buf).unwrap(), 4);
        assert_eq!(buf[..4], [0; 4]);
        assert_eq!(m.read(&mut buf).unwrap(), 6);
        assert_eq!(buf[..6], [7; 6]);
    }

    #[test]
    fn capped_writer_stops_at_the_preview_limit() {
        let mut out = CappedPng(Vec::new());
        assert_eq!(out.write(&[0; 10]).unwrap(), 10);
        assert!(out.write(&vec![0; MAX_PREVIEW_BYTES]).is_err());
        assert_eq!(out.0.len(), 10);
        // A large flat image whose PNG would exceed the cap yields no preview.
        let mut big = dib(4096, 4096, 24, 0, &[]);
        let mut state = 1u32;
        big.extend((0..4096usize * 4096 * 3).map(|_| {
            state = state.wrapping_mul(1664525).wrapping_add(1013904223);
            (state >> 24) as u8
        }));
        assert!(dib_png(&big).is_none());
    }

    #[test]
    fn ole_rejects_bad_sector_shifts_and_oversized_documents() {
        let png = fixture_png(2, 2);
        let mut ole = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        ole.create_stream("/PreviewPNG")
            .unwrap()
            .write_all(&png)
            .unwrap();
        let good = ole.into_inner().into_inner();
        let dir = temp();
        let path = dir.0.join("native.sldprt");
        std::fs::write(&path, &good).unwrap();
        assert_eq!(extract(&path, "sldprt"), Some(png));
        let mut shift = good.clone();
        shift[30] = 10;
        std::fs::write(&path, &shift).unwrap();
        assert!(extract(&path, "sldprt").is_none());
        // A stream that is not a PNG is dropped by the final check.
        let mut ole = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        ole.create_stream("/PreviewPNG")
            .unwrap()
            .write_all(b"not an image")
            .unwrap();
        std::fs::write(&path, ole.into_inner().into_inner()).unwrap();
        assert!(extract(&path, "sldprt").is_none());
        // Larger than the OLE cap: skipped on length alone.
        let file = File::create(&path).unwrap();
        file.set_len(MAX_OLE as u64 + 1).unwrap();
        assert!(extract(&path, "sldprt").is_none());
    }

    #[test]
    fn dib_converts_indexed_and_top_down_and_rejects_the_rest() {
        let decode = |png: &[u8]| {
            let mut r = png::Decoder::new(png).read_info().unwrap();
            let mut px = vec![0; r.output_buffer_size()];
            let info = r.next_frame(&mut px).unwrap();
            (info.width, info.height, px)
        };
        // 8-bit, 2 palette entries (BGRA), 2x1 top-down (negative height), row padded to 4.
        let mut head = dib(2, -1, 8, 0, &[]);
        head[32..36].copy_from_slice(&2u32.to_le_bytes());
        head.extend([255, 0, 0, 0, 0, 0, 255, 0]); // blue, red
        head.extend([0, 1, 0, 0]);
        let (w, h, px) = decode(&dib_png(&head).unwrap());
        assert_eq!((w, h, px), (2, 1, vec![0, 0, 255, 255, 0, 0]));
        // 1-bit default palette of 2 colours.
        let mut one = dib(8, 1, 1, 0, &[]);
        one.extend([0, 0, 0, 0, 255, 255, 255, 0]);
        one.extend([0b1010_1010, 0, 0, 0]);
        assert!(dib_png(&one).is_some());
        // 32-bit pixels.
        let mut thirty = dib(1, 1, 32, 0, &[]);
        thirty.extend([1, 2, 3, 0]);
        assert_eq!(decode(&dib_png(&thirty).unwrap()).2, vec![3, 2, 1]);

        let pixels = [0u8; 16];
        assert!(dib_png(&dib(2, 2, 24, 0, &pixels)).is_some());
        // Not a supported header, plane count, compression, depth or size.
        let mut wrong = dib(2, 2, 24, 0, &pixels);
        wrong[..4].copy_from_slice(&12u32.to_le_bytes());
        assert!(dib_png(&wrong).is_none());
        let mut planes = dib(2, 2, 24, 0, &pixels);
        planes[12] = 2;
        assert!(dib_png(&planes).is_none());
        let mut compressed = dib(2, 2, 24, 0, &pixels);
        compressed[16] = 1;
        assert!(dib_png(&compressed).is_none());
        assert!(dib_png(&dib(2, 2, 16, 0, &pixels)).is_none());
        for (w, h) in [(0, 2), (2, 0), (-2, 2), (4097, 1), (1, 4097), (i32::MIN, 1), (1, i32::MIN)] {
            assert!(dib_png(&dib(w, h, 24, 0, &pixels)).is_none(), "{w}x{h}");
        }
        // Pixel data shorter than the header promises, and too many palette colours.
        assert!(dib_png(&dib(2, 2, 24, 0, &pixels[..15])).is_none());
        let mut palette = dib(1, 1, 8, 0, &[0; 2000]);
        palette[32..36].copy_from_slice(&257u32.to_le_bytes());
        assert!(dib_png(&palette).is_none());
        let mut too_many = dib(1, 1, 1, 0, &[0; 2000]);
        too_many[32..36].copy_from_slice(&3u32.to_le_bytes());
        assert!(dib_png(&too_many).is_none());
        // An out-of-palette index is skipped, not a panic.
        let mut index = dib(1, 1, 8, 0, &[]);
        index[32..36].copy_from_slice(&1u32.to_le_bytes());
        index.extend([0, 0, 0, 0, 5, 0, 0, 0]);
        assert!(dib_png(&index).is_none());
        assert!(dib_png(&[]).is_none());
    }
}
