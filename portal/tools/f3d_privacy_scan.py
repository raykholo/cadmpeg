#!/usr/bin/env python3
"""Offline, fail-closed ZIP identity scanner. No matched text in diagnostics.
Stripping is experimental: ZIP validity is checked, native Fusion validity is not.
"""
import argparse
from compression import zstd
import json
from pathlib import Path
import re
import struct
import sys
import zipfile
import zlib

MAX_BYTES = 64 * 1024 * 1024
MAX_TOTAL = 256 * 1024 * 1024
MAX_DEPTH = 8


class ScanError(Exception):
    pass


def identity_terms(identity, generic=None, ignored=None):
    """Yield unique field/text/match-kind triples; never report term contents."""
    seen, dropped = set(), set()
    def visit(value, field=''):
        if isinstance(value, dict):
            for key, child in value.items():
                yield from visit(child, field+'.'+key if field else key)
        elif isinstance(value, list):
            for i, child in enumerate(value):
                yield from visit(child, field+'.'+str(i))
        elif value is not None and str(value).strip():
            term = str(value).strip()
            candidates = [(term, False)]
            candidates += [(p, True) for p in re.split(r'[ ._]+', term) if len(p) >= 3]
            if 'name' in field.lower():
                candidates += [(p, True) for p in re.findall(r'[^\W_]+', term, re.UNICODE) if len(p) >= 3]
            for text, part in candidates:
                key = (field, text.lower(), part)
                if key in seen:
                    continue
                seen.add(key)
                if generic is not None and text.lower() in generic:
                    dropped.add((field, text.lower()))
                else:
                    yield field, text, part
    yield from visit(identity)
    if ignored is not None:
        for field, _ in dropped:
            ignored[field] = ignored.get(field, 0)+1


# A real-looking address: valid local part, valid domain labels, and a top-level label of 2+ letters only
# (shapes like a@a.a, a@a.a-a, a9@aaa.a are not addresses).
EMAIL_ADDRESS = re.compile(r"[a-z0-9.!#$%&'*+/=?^_`{|}~-]{1,64}@(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}(?![a-z0-9-])", re.I)


def term_pattern(text, part):
    # Underscores are separators; only letters and digits block a part match.
    pattern = re.escape(text)
    if part:
        pattern = r'(?<![^\W_])' + pattern + r'(?![^\W_])'
    return re.compile(pattern, re.I)


def identity_patterns(identity, generic=None, ignored=None):
    patterns = [(field, term_pattern(text, part))
                for field, text, part in identity_terms(identity, generic, ignored)]
    patterns.extend([
        ('local_path', re.compile(r"(?:[a-z]:[\\/]Users[\\/][^\s\x00<>\"']+|/(?:Users|home)/[^/\s\x00<>\"']+(?:/[^\s\x00<>\"']*)?)", re.I)),
        ('email_address', EMAIL_ADDRESS),
    ])
    return patterns


def decoded_texts(data):
    for encoding, shift in [('utf-8', 0), ('utf-16le', 0), ('utf-16le', 1)]:
        chunk = data[shift:]
        if encoding == 'utf-16le':
            chunk = chunk[:len(chunk)//2*2]
        errors = 'surrogateescape' if encoding == 'utf-8' else 'surrogatepass'
        yield encoding, shift, errors, chunk.decode(encoding, errors=errors)


def generic_corpus(directories):
    """Decode each other-account archive once, including embedded streams."""
    texts = []
    files = set()
    for directory in directories:
        if not directory.is_dir():
            raise ScanError('invalid_generic_directory')
        files.update(directory.rglob('*.f3d'))
    if not files:
        raise ScanError('no_generic_archives')
    for path in sorted(files):
        budget, seen = [0], set()
        def collect(data, depth=0):
            if depth > MAX_DEPTH or len(data) > MAX_BYTES:
                raise ScanError('scan_limit')
            if data in seen:
                return
            seen.add(data)
            budget[0] += len(data)
            if budget[0] > MAX_TOTAL:
                raise ScanError('scan_limit')
            texts.extend(text.lower() for _, _, _, text in decoded_texts(data))
            for _, _, _, inflated in embedded_streams(data):
                collect(inflated, depth+1)
        with zipfile.ZipFile(path) as archive:
            for info in archive.infolist():
                if info.file_size > MAX_BYTES:
                    raise ScanError('scan_limit')
                collect(info.filename.encode('utf-8'))
                collect(archive.read(info))
    return '\x00'.join(texts)


def report_ignored(ignored):
    if ignored:
        print('generic terms ignored: '+', '.join(f'{field}={count}' for field, count in sorted(ignored.items())))


def spans(data, patterns):
    hits = []
    for encoding, shift, errors, text in decoded_texts(data):
        for field, pattern in patterns:
            if field == 'email_address' and '@' not in text:
                continue
            for match in pattern.finditer(text):
                start = shift + len(text[:match.start()].encode(encoding, errors=errors))
                end = shift + len(text[:match.end()].encode(encoding, errors=errors))
                hits.append((start, end, field, encoding))
    return hits


def redact(data, hits):
    value = bytearray(data)
    for start, end, _, encoding in hits:
        fill = b'#\x00' if encoding == 'utf-16le' else b'#'
        value[start:end] = (fill*((end-start)//len(fill)))
    return bytes(value)


def safe_label(value, patterns):
    # Names themselves can contain identity. Apply text patterns before reporting.
    for _, pattern in patterns:
        value = pattern.sub('[redacted]', value)
    return value.encode('unicode_escape').decode('ascii')


def embedded_streams(data):
    """Yield bounded complete embedded frames, never exception text or contents."""
    view = memoryview(data)
    offset = 0
    while offset < len(data)-1:
        first, second = data[offset:offset+2]
        wrapped = (first & 15 == 8 and first >> 4 <= 7 and ((first<<8)+second)%31 == 0)
        modes = (['zstd'] if data[offset:offset+4] == b'\x28\xb5\x2f\xfd' else [])
        modes += ([15] if wrapped else []) + ([-15] if (first >> 1) & 3 != 3 else [])
        for mode in modes:
            decoder = zstd.ZstdDecompressor() if mode == 'zstd' else zlib.decompressobj(mode)
            chunks, cursor, size = [], offset, 0
            try:
                while not decoder.eof:
                    if mode == 'zstd' and not decoder.needs_input:
                        chunk = b''
                    elif cursor < len(data):
                        stop = min(cursor+1024, len(data))
                        chunk = view[cursor:stop]
                        cursor = stop
                    else:
                        break
                    part = decoder.decompress(chunk, MAX_BYTES-size+1)
                    chunks.append(part)
                    size += len(part)
                    if size > MAX_BYTES:
                        raise ScanError('scan_limit')
            except (zlib.error, zstd.ZstdError):
                continue
            if decoder.eof and size:
                end = cursor-len(decoder.unused_data)
                yield offset, end, mode, b''.join(chunks)
                # Real framed streams cannot contain independent sibling streams.
                if mode != -15:
                    offset = end-1
                break
        offset += 1


PNG_SIGNATURE = b'\x89PNG\r\n\x1a\n'


def png_view(data):
    """Decode a strictly valid PNG into (data with its IDAT payload bytes zeroed, inflated raster), else None.

    The previews in a Fusion archive are PNGs. Probing one byte by byte for embedded streams reads the compressed
    IDAT bytes as text (a coincidental "1@ab.c" in deflate output is an email-like hit, E03d) and re-expands the
    4 MB raster at every offset (143k garbage streams, 200 MB of budget, P05d). A PNG that checks out exactly
    (signature, every chunk length and CRC, IHDR first, consecutive IDATs, IEND last with nothing after it, the
    IDAT zlib stream complete with nothing left over) is decoded the way a PNG reader does: every byte that is not
    IDAT payload is scanned as before, and the raster the IDAT payload encodes is scanned for text. Anything that
    does not check out returns None and gets the full byte-by-byte scan, so malformed data is never trusted.
    """
    if not data.startswith(PNG_SIGNATURE) or len(data) > MAX_BYTES:
        return None
    masked = bytearray(data)
    offset, idat, first, last_end = len(PNG_SIGNATURE), [], True, None
    previous = None
    while offset + 12 <= len(data):
        length, kind = struct.unpack('>I4s', data[offset:offset+8])
        end = offset + 12 + length
        if end > len(data) or length > 0x7fffffff:
            return None
        body = data[offset+8:offset+8+length]
        if zlib.crc32(kind + body) != struct.unpack('>I', data[end-4:end])[0]:
            return None
        if first and (kind != b'IHDR' or length != 13):
            return None
        first = False
        if kind == b'IDAT':
            if previous not in (b'IDAT',) and idat:
                return None   # IDAT chunks must be consecutive
            idat.append(body)
            masked[offset+8:offset+8+length] = bytes(length)
        previous = kind
        offset = end
        if kind == b'IEND':
            last_end = end
            break
    if last_end != len(data) or length != 0 or not idat:
        return None
    decoder = zlib.decompressobj()
    try:
        raster = decoder.decompress(b''.join(idat), MAX_BYTES + 1)
    except zlib.error:
        return None
    if not decoder.eof or decoder.unused_data or decoder.unconsumed_tail or len(raster) > MAX_BYTES:
        return None
    return bytes(masked), raster


def inspect_png(data, view, patterns, strip, depth, budget):
    """The PNG branch of inspect_blob. Returns (result, fields) or None to use the byte-by-byte scan."""
    masked, raster = view
    budget[0] += len(raster)
    if budget[0] > MAX_TOTAL:
        raise ScanError('scan_limit')
    hits = spans(masked, patterns) + spans(raster, patterns)
    fields = {h[2] for h in hits}
    if strip and (hits or any(True for _ in embedded_streams(masked))):
        return None   # something to edit: leave it to the general path, which refuses what it cannot edit safely
    # A chunk can carry its own stream (iCCP, zTXt, iTXt): those are found in the bytes outside IDAT.
    for _, _, _, inflated in embedded_streams(masked):
        _, found = inspect_blob(inflated, patterns, False, depth+1, budget)
        fields.update(found)
    return data, fields


def inspect_blob(data, patterns, strip=False, depth=0, budget=None):
    if budget is None:
        budget = [0, {}]
    cache_key = (data, strip)
    if cache_key in budget[1]:
        cached, fields = budget[1][cache_key]
        return cached, set(fields)
    budget[0] += len(data)
    if len(data) > MAX_BYTES or budget[0] > MAX_TOTAL or depth > MAX_DEPTH:
        raise ScanError('scan_limit')
    view = png_view(data)
    if view is not None:
        done = inspect_png(data, view, patterns, strip, depth, budget)
        if done is not None:
            budget[1][cache_key] = (done[0], set(done[1]))
            return done[0], set(done[1])
    hits = spans(data, patterns)
    fields = {h[2] for h in hits}
    edits = []
    for offset, end, mode, inflated in embedded_streams(data):
        child, found = inspect_blob(inflated, patterns, strip, depth+1, budget)
        fields.update(found)
        if strip and child != inflated:
            if mode == 'zstd':
                try:
                    from .f3d_strip import zstd_exact
                except ImportError:
                    from f3d_strip import zstd_exact
                packed = zstd_exact(child, data[offset:end])
            else:
                compressor = zlib.compressobj(wbits=mode)
                packed = compressor.compress(child)+compressor.flush()
            edits.append((offset, end, packed))
    if strip:
        result = redact(data, hits)
        outer = []
        for edit in edits:
            if outer and edit[0] >= outer[-1][0] and edit[1] <= outer[-1][1]:
                continue
            if outer and outer[-1][1] > edit[0]:
                raise ScanError('overlapping_stream_edits')
            outer.append(edit)
        edits = outer
        for start, end, replacement in reversed(edits):
            result = result[:start]+replacement+result[end:]
        budget[1][cache_key] = (result, set(fields))
        return result, fields
    budget[1][cache_key] = (data, set(fields))
    return data, fields


def _scan_archive(path, patterns, destination=None, label_patterns=None):
    findings = []
    entries = []
    budget = [0, {}]
    with zipfile.ZipFile(path) as archive:
        if archive.comment:
            _, fields = inspect_blob(archive.comment, patterns, budget=budget)
            if fields:
                findings.append(('[archive comment]', fields))
        for info in archive.infolist():
            if info.file_size > MAX_BYTES:
                raise ScanError('scan_limit')
            name_bytes = info.filename.encode('utf-8')
            _, names = inspect_blob(name_bytes, patterns, budget=budget)
            payload = archive.read(info)
            cleaned, fields = inspect_blob(payload, patterns, destination is not None, budget=budget)
            # Extra fields and comments are private metadata too. In strip output discard them.
            for metadata in (info.extra, info.comment):
                _, extra = inspect_blob(metadata, patterns, budget=budget)
                fields.update(extra)
            fields.update(names)
            if fields:
                findings.append((safe_label(info.filename, label_patterns if label_patterns is not None else patterns), fields))
            if destination is not None:
                # Renaming a native member could break references. Refuse that case.
                if names:
                    raise ScanError('member_name_requires_manual_review')
                entries.append((info, cleaned))
    if destination is not None:
        if path.resolve() == destination.resolve() or destination.exists():
            raise ScanError('output_exists_or_in_place')
        try:
            try:
                from .f3d_strip import FrameZipFile, frame_options, compressed_member
            except ImportError:
                from f3d_strip import FrameZipFile, frame_options, compressed_member
            with FrameZipFile(destination, 'x') as archive:
                for info, cleaned in entries:
                    if info.compress_type == zipfile.ZIP_ZSTANDARD:
                        archive.zstd_options = frame_options(compressed_member(path, info))
                    info.extra = b''
                    info.comment = b''
                    archive.writestr(info, cleaned)
            # Mandatory rescan; a failed candidate must never look like a clean result.
            remaining = scan_archive(destination, patterns)
            if remaining:
                raise ScanError('strip_rescan_failed')
        except Exception:
            destination.unlink(missing_ok=True)
            raise
        return []
    return findings


# Mechanical memory cap (11-22: eight parallel scans at ~1.15 GB each took the host down to 4 GB free and
# got another session's watchers OOM-killed). Every archive scan on this host, from any caller or pool,
# holds one of SCAN_SLOTS flock slots; extra callers wait. Override with F3D_SCAN_SLOTS (max 3).
import fcntl as _fcntl, os as _os, time as _time
SCAN_SLOTS = max(1, min(3, int(_os.environ.get('F3D_SCAN_SLOTS', '2') or 2)))
_SLOT_DIR = Path(_os.environ.get('XDG_RUNTIME_DIR') or '/tmp') / 'f3d-scan-slots'

_HELD = {}   # pid -> [slot file, depth]: re-entrant within one process (strip calls scan; main holds for its lifetime)


class _Slot:
    def __init__(self, fh): self.fh = fh
    def close(self):
        h = _HELD.get(_os.getpid())
        if h is None: return
        h[1] -= 1
        if h[1] <= 0:
            _HELD.pop(_os.getpid(), None); h[0].close()


def _acquire_slot():
    """One of SCAN_SLOTS host-wide memory slots, shared by f3d_privacy_scan and f3d_strip (11-22)."""
    h = _HELD.get(_os.getpid())
    if h is not None:
        h[1] += 1
        return _Slot(h[0])
    fh = _acquire_raw()
    _HELD[_os.getpid()] = [fh, 1]
    return _Slot(fh)


def hold_slot_for_process():
    """Take a slot for the rest of this process (corpus building is the big memory use)."""
    _acquire_slot()


def _acquire_raw():
    _SLOT_DIR.mkdir(mode=0o700, exist_ok=True)
    while True:
        for i in range(SCAN_SLOTS):
            fh = open(_SLOT_DIR / f'slot{i}', 'a')
            try:
                _fcntl.flock(fh, _fcntl.LOCK_EX | _fcntl.LOCK_NB)
                return fh
            except OSError:
                fh.close()
        _time.sleep(1)

def scan_archive(path, patterns, destination=None, label_patterns=None):
    slot = _acquire_slot()
    try:
        return _scan_archive(path, patterns, destination, label_patterns)
    finally:
        slot.close()


def main(argv=None):
    hold_slot_for_process()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--identity', type=Path)
    parser.add_argument('--no-identity', action='store_true',
                        help='no known account: check only the shapes every identity shares (local paths, email addresses)')
    parser.add_argument('--generic', action='append', type=Path, default=[],
                        help='other-account .f3d corpus directory (repeatable)')
    parser.add_argument('--strip', metavar='OUTPUT_DIR', type=Path)
    parser.add_argument('paths', nargs='+', type=Path)
    args = parser.parse_args(argv)
    try:
        if args.no_identity:
            if args.identity or args.generic or args.strip:
                raise ScanError('no_identity_alone')
            identity = {}
        else:
            if not args.identity:
                raise ScanError('invalid_identity')
            identity = json.loads(args.identity.read_text())
            if not isinstance(identity, dict) or not identity:
                raise ScanError('invalid_identity')
        generic = generic_corpus(args.generic) if args.generic else None
        ignored = {}
        patterns = identity_patterns(identity, generic, ignored)
        report_ignored(ignored)
        # Diagnostics redact all identity substrings, even ignored generic terms.
        labels = [(field, term_pattern(text, False))
                  for field, text, _ in identity_terms(identity)] + identity_patterns({})
        files = sorted(set(f for p in args.paths for f in (p.rglob('*.f3d') if p.is_dir() else [p])))
        if not files:
            raise ScanError('no_archives')
        if args.strip:
            args.strip.mkdir(parents=True, exist_ok=True)
            if len({p.name for p in files}) != len(files):
                raise ScanError('duplicate_output_names')
        failed = False
        for path in files:
            label = safe_label(path.name, labels)
            try:
                findings = scan_archive(path, patterns, args.strip/path.name if args.strip else None, labels)
                if findings:
                    failed = True
                    print(label + ' FAIL')
                    for member, fields in findings:
                        # Identity field names are schema keys, never their values.
                        print('  '+member+': '+', '.join(sorted(fields)))
                else:
                    print(label + ' PASS')
            except Exception as exc:
                failed = True
                print(label + ' FAIL '+type(exc).__name__)
        return int(failed)
    except Exception as exc:
        print('FAIL '+type(exc).__name__, file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
