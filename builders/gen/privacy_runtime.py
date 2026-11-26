# ---------------------------------------------------------------- privacy: scrub, scan, refuse (shared text)
# This block is embedded verbatim by emit_freecad.py and emit_fusion.py (one source, so the two builders cannot drift).
# Python standard library only. Nothing here ever prints or stores matched text: only counts, kinds and file names.
# Rule of the block: fail closed. A file that cannot be read, scanned or cleaned is treated as leaking and is not kept.
import io
import sys
import time as _privacy_time
import traceback
import zlib

PRIVACY_REASON = 'a file still contains your user folder path; it was not kept'
PRIVACY_TEXT_EXT = ('.step', '.stp', '.log', '.json', '.txt', '.dxf', '.xml', '.svg', '.csv', '.ini', '.config', '.html', '.table')
PRIVACY_ZIP_EXT = ('.fcstd', '.f3d', '.f3z', '.zip')
PRIVACY_NEUTRAL = 'Fixture Builder'
# document properties that hold a person's name (FreeCAD: CreatedBy, LastModifiedBy, Company; Fusion metadata: author and account fields)
PRIVACY_NAME_PROPS = ('CreatedBy', 'LastModifiedBy', 'Company', 'Author', 'Creator', 'Owner', 'LastSavedBy', 'ModifiedBy', 'UserName',
                      'AccountName', 'Manager')
# folders every account shares (C:\Users\Public, /Users/Shared): never one person's own, so never scrubbed, refused or counted
PRIVACY_EXEMPT_NAMES = ('public', 'shared', 'default', 'all users')
# words too common to count as a user name inside a longer folder name (D:\work-files is not a leak for a user called "work")
PRIVACY_COMMON_WORDS = frozenset(('user', 'users', 'admin', 'administrator', 'test', 'tester', 'root', 'work', 'home', 'data', 'temp',
                                  'guest', 'owner', 'demo', 'build', 'cad', 'design', 'model', 'models', 'parts', 'part', 'files',
                                  'file', 'local', 'student', 'engineer', 'office', 'laptop', 'desktop', 'person', 'default'))
_P_CHARS = r"[^\\/\s'\"<>:*?|]"                        # one character of a folder name
_P_END = r"(?=[.,;:!?)\]]*(?:[\\/\s'\"<>]|$))"         # a name ends at a slash, a space, a quote, or punctuation that ends a sentence
_P_SHARED = r"(?:Public|Default|All Users|Shared)(?![\w~-])"


def privacy_identity():
    """The account facts the scrub and the scan look for: home folder, user name (only when 3+ characters), platform."""
    import getpass
    try:
        user = getpass.getuser() or ''
    except Exception:
        user = ''
    if len(user) < 3 or user.lower() in PRIVACY_EXEMPT_NAMES:
        user = ''
    return {'home': str(Path.home()), 'user': user, 'windows': sys.platform.startswith('win')}


def privacy_default_parent(ident, posix_default):
    """Windows: C:\\Users\\Public\\FixtureOut (no user name in it). Mac and Linux: the existing default inside the home folder."""
    if ident['windows']:
        return Path(os.environ.get('PUBLIC') or 'C:\\Users\\Public') / 'FixtureOut'
    return posix_default


def privacy_name_in_components(ident):
    """True when the user name is long and uncommon enough to count inside a longer folder name (ray-work, alice2023)."""
    user = ident.get('user') or ''
    return len(user) >= 4 and user.lower() not in PRIVACY_COMMON_WORDS


def privacy_check_output(parent, ident, safe_default):
    """Refuse (RuntimeError) a chosen output folder whose path carries the user name (as a word or inside a folder name) or
    OneDrive. C:\\Users\\Public and /Users/Shared are exempt. On Mac and Linux the home folder itself is the safe default, so
    only the part below it is checked there. The message never repeats the path."""
    text = str(parent)
    home = ident['home']
    if not ident['windows'] and home and (text == home or text.startswith(home.rstrip('/') + '/')):
        text = text[len(home):]
    text = re.sub(r'^[A-Za-z]:[\\/]+Users[\\/]+Public(?![\w~-])', '', text, flags=re.I)
    text = re.sub(r'^/Users/Shared(?![\w~-])', '', text)
    user = ident['user']
    bad = bool(re.search('onedrive', text, re.I))
    if user:
        bad = bad or bool(re.search(privacy_word(user), text, re.I))
        bad = bad or (privacy_name_in_components(ident) and user.lower() in text.lower())
    if ident['windows'] and home and text.lower().startswith(home.lower()):
        bad = True
    if bad:
        raise RuntimeError('The output folder you chose has your user name or a cloud-synced folder in its path, so every file written there '
                           'would carry it. Nothing was started. Unset FIXTURE_OUTPUT to use the safe default, ' + str(safe_default)
                           + ', or choose a folder whose path has neither.')


def _privacy_home_forms(home):
    forms = {home, home.replace('\\', '/'), home.replace('/', '\\'), home.replace('\\', '\\\\')}
    return sorted((f for f in forms if f), key=len, reverse=True)


def privacy_scrub_text(text, ident):
    """Replace the home or profile path with %USERPROFILE% (Windows) or ~ (posix), and every other C:\\Users\\<name> (8.3 short
    names too) and /home/<name>, /Users/<name>; name any OneDrive folder neutrally; replace the user name where it stands as
    a word and, for a long uncommon name, inside a folder name. C:\\Users\\Public and /Users/Shared stay."""
    token = '%USERPROFILE%' if ident['windows'] else '~'
    flags = re.I if ident['windows'] else 0
    for form in _privacy_home_forms(ident['home']):
        text = re.sub(re.escape(form), lambda m: token, text, flags=flags)
    text = re.sub(r'(?<![A-Za-z0-9])(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!' + _P_SHARED + ')' + _P_CHARS + '+?' + _P_END, lambda m: token, text, flags=re.I)
    text = re.sub(r'/(?:home|Users)/(?!' + _P_SHARED + ')' + _P_CHARS + '+?' + _P_END, lambda m: token, text)
    text = re.sub(r"(?<=[\\/])OneDrive[^\\/'\"<>\r\n]*", 'cloud-folder', text, flags=re.I)
    text = re.sub(r'OneDrive', 'cloud-folder', text, flags=re.I)
    user = ident['user']
    if user:
        if privacy_name_in_components(ident):
            text = re.sub(r'(?<=[\\/])' + _P_CHARS + '*' + re.escape(user) + _P_CHARS + '*', 'user-folder', text, flags=re.I)
        text = re.sub(privacy_word(user), 'user', text, flags=re.I)
    return text


def privacy_neutral_properties(text):
    """Set the properties that hold a person's name to 'Fixture Builder' (FreeCAD's Company to empty): XML elements and attributes
    and JSON members named CreatedBy, LastModifiedBy, Company, Author, Owner, UserName and so on."""
    names = '|'.join(PRIVACY_NAME_PROPS)

    def value(name):
        return '' if name == 'Company' else PRIVACY_NEUTRAL
    text = re.sub(r'(name="(' + names + r')"[^>]*>\s*<String value=")([^"]*)(")',
                  lambda m: m.group(1) + value(m.group(2)) + m.group(4), text)
    text = re.sub(r'(<(' + names + r')(?:\s[^>]*)?>)([^<]*)(</\2>)', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    text = re.sub(r'(\b(' + names + r')=")([^"]*)(")', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    text = re.sub(r'("(' + names + r')"\s*:\s*")([^"]*)(")', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    return text


def privacy_scrub_bytes(data, ident, props=False):
    """privacy_scrub_text on bytes (utf-8 or ascii, or utf-16 with a BOM), byte-exact where nothing changes. props: also set
    the name properties to the neutral value."""
    fix = (lambda t: privacy_neutral_properties(privacy_scrub_text(t, ident))) if props else (lambda t: privacy_scrub_text(t, ident))
    if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
        try:
            text = data.decode('utf-16')
        except Exception:
            return data
        new = fix(text)
        if new == text:
            return data
        return data[:2] + new.encode('utf-16-le' if data[:2] == b'\xff\xfe' else 'utf-16-be')
    try:
        text, enc = data.decode('utf-8'), 'utf-8'
    except UnicodeDecodeError:
        text, enc = data.decode('latin-1'), 'latin-1'
    new = fix(text)
    return data if new == text else new.encode(enc)


def _privacy_profile_value(value, ident):
    return privacy_scrub_text(value, ident) != value or bool(re.search('onedrive', value, re.I))


def privacy_bare_paths(text, ident):
    """XML: the document's own FileName becomes a bare file name, and so does any attribute value that is a path into the
    user's profile (links, templates). Everything else is left exactly as it was."""
    def bare(value):
        parts = [p for p in re.split(r'[\\/]+', value) if p]
        return parts[-1] if parts else ''
    text = re.sub(r'(\bFileName=")([^"]*)(")', lambda m: m.group(1) + bare(m.group(2)) + m.group(3), text)
    text = re.sub(r'(name="FileName"[^>]*>\s*<String value=")([^"]*)(")', lambda m: m.group(1) + bare(m.group(2)) + m.group(3), text)

    def attr(m):
        value = m.group(2)
        return m.group(1) + (bare(value) if re.search(r'[\\/]', value) and _privacy_profile_value(value, ident) else value) + m.group(3)
    return re.sub(r'(\b[A-Za-z_][\w:.-]*=")([^"]*)(")', attr, text)


def _privacy_is_text(name, data):
    if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
        return True
    return name.lower().endswith(PRIVACY_TEXT_EXT) and b'\0' not in data


def privacy_clean_zip(path, ident, fcstd=False):
    """Rewrite a zip (an .FCStd, .f3d, .f3z or a zip of exports) with its text members scrubbed and their name properties
    neutral; members that need no change keep their bytes, order, dates and compression. A member this Python cannot read
    stops the rewrite (the scan then decides). FCStd: Document.xml's FileName and any profile-path attribute become bare file
    names first. Returns True when rewritten."""
    path = Path(path)
    try:
        src = zipfile.ZipFile(path)
    except Exception:
        return False
    changed, items = False, []
    with src:
        for info in src.infolist():
            try:
                data = b'' if info.is_dir() else src.read(info)
            except Exception:
                return False
            new = data
            if not info.is_dir() and _privacy_is_text(info.filename, data):
                if fcstd and info.filename.lower().endswith('.xml'):
                    text = data.decode('utf-8', errors='surrogateescape')
                    new = privacy_bare_paths(text, ident).encode('utf-8', errors='surrogateescape')
                new = privacy_scrub_bytes(new, ident, props=True)
            name = privacy_scrub_text(info.filename, ident)
            changed = changed or new != data or name != info.filename
            items.append((info, name, new))
    if not changed:
        return False
    tmp = path.with_name(path.name + '.privacy.tmp')
    try:
        with zipfile.ZipFile(tmp, 'w') as dst:
            for info, name, data in items:
                out = zipfile.ZipInfo(name, info.date_time)
                out.compress_type = info.compress_type
                out.external_attr = info.external_attr
                out.create_system = info.create_system
                if info.is_dir():
                    dst.writestr(out, b'')
                else:
                    try:
                        dst.writestr(out, data, info.compress_type)
                    except Exception:
                        dst.writestr(out, data, zipfile.ZIP_DEFLATED)
        tmp.replace(path)
    finally:
        privacy_remove(tmp)
    return True


def privacy_clean_file(path, ident, fcstd=False):
    """Scrub one kept file: a text file in place, a zip member by member."""
    path = Path(path)
    low = path.name.lower()
    if low.endswith(PRIVACY_ZIP_EXT):
        privacy_clean_zip(path, ident, fcstd=fcstd or low.endswith('.fcstd'))
    elif low.endswith(PRIVACY_TEXT_EXT):
        data = path.read_bytes()
        new = privacy_scrub_bytes(data, ident, props=low.endswith(('.xml', '.json')) and path.name != 'results.json')
        if new != data:
            path.write_bytes(new)


def privacy_remove(path):
    """Make sure a file does not stay: unlink, retry (a virus scanner may hold it for a moment), then empty it. True when it is gone
    or empty. Never raises."""
    path = Path(path)
    for attempt in range(4):
        try:
            path.unlink(missing_ok=True)
        except Exception:
            _privacy_time.sleep(0.05 * (attempt + 1))
        try:
            if not path.exists():
                return True
        except Exception:
            pass
    try:
        with open(path, 'wb'):
            pass
        return True
    except Exception:
        return False


def privacy_word(name):
    return r'(?<![^\W_])' + re.escape(name) + r'(?![^\W_])'


def _privacy_variants(literal):
    """Every byte form a text value can take in a file: UTF-8, UTF-16 little and big endian, and the legacy ANSI code pages when the
    text fits them (a name that cannot be written in a legacy code page cannot appear in it), each in its own case. An encode
    error is never skipped: it raises, and the file counts as a leak."""
    out = set()
    for text in {literal, literal.lower(), literal.upper(), literal.title()}:
        for enc in ('utf-8', 'utf-16-le', 'utf-16-be'):
            out.add(text.encode(enc, 'surrogatepass'))
        for enc in ('cp1252', 'latin-1'):
            try:
                out.add(text.encode(enc))
            except UnicodeEncodeError:
                pass
    return sorted((v for v in out if v), key=len, reverse=True)


def privacy_patterns(ident):
    """[(kind, needles, regex, exact)]: patterns built from TEXT, so non-latin names and folders match as UTF-8 and UTF-16 bytes at
    any alignment. A regex runs only on data that holds one of its literal needles (lowercase for ASCII ones), so a big file costs a
    few memory scans, not a regex pass per pattern. An ASCII user name counts as a word only with printable text around it (three
    letters inside compressed or binary data are not a name); inside a folder name only when long and uncommon."""
    pats = []
    homes = [v for form in _privacy_home_forms(ident['home']) for v in _privacy_variants(form)]
    if homes:
        pats.append(('home', homes, re.compile(b'|'.join(re.escape(h) for h in homes), re.I), True))
    pats.append(('win-users', [b'users'], re.compile(
        rb'(?<![A-Za-z0-9])(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!(?:Public|Default|All Users|Shared)(?![\w~-]))[^\\/\0\s]', re.I), False))
    pats.append(('posix-home', [b'/home/', b'/users/'], re.compile(
        rb'/home/(?!(?:Public|Default|All Users|Shared)(?![\w~-]))[^/\0\s]{1,64}'), False))
    pats.append(('onedrive', [b'onedrive'], re.compile(rb'OneDrive', re.I), False))
    user = ident['user']
    if user and user.isascii():
        u = user.encode('ascii')
        pats.append(('user-name', [u.lower()], re.compile(
            rb'(?<=[\x20-\x7e]{3})(?<![A-Za-z0-9])' + re.escape(u) + rb'(?![A-Za-z0-9])(?=[\x20-\x7e\0\r\n])', re.I), False))
        if privacy_name_in_components(ident):
            pats.append(('user-folder', [u.lower()], re.compile(rb'[\\/][^\\/\0\s]*' + re.escape(u) + rb'[^\\/\0\s]*', re.I), False))
    elif user:
        names = _privacy_variants(user)
        pats.append(('user-name', names, re.compile(b'|'.join(re.escape(n) for n in names)), True))
    return pats


def privacy_kinds(buf, pats):
    """Which pattern kinds occur in buf, as ascii and as utf-16 (little or big endian, any alignment: the NULs are dropped)."""
    out = set()
    views = [buf]
    if b'\0' in buf:
        views.append(buf.replace(b'\0', b''))
    for view in views:
        low = view.lower()
        for kind, needles, pat, exact in pats:
            if kind in out:
                continue
            if any(n in (view if exact else low) for n in needles) and pat.search(view):
                out.add(kind)
    return out


_ZLIB_HEADER = re.compile(rb'\x78[\x01\x5e\x9c\xda]')
PRIVACY_RAW_MAX = 2 << 20          # headerless deflate is hunted in blobs up to this size; a bigger binary blob is a scan cap
PRIVACY_OUT_MAX = 1 << 23          # inflated bytes read from one stream; a stream with more is a scan cap
PRIVACY_SECONDS = 240              # time one file's scan may take; longer is a scan cap


def _privacy_texty(data):
    """Mostly printable text (NULs count: utf-16): no hidden deflate stream worth hunting."""
    sample = data[:65536] + data[len(data) // 2:len(data) // 2 + 65536]
    if not sample:
        return True
    ok = sum(1 for b in sample if 32 <= b < 127 or b in (0, 9, 10, 13) or b >= 128)
    return ok >= 0.97 * len(sample) and sum(1 for b in sample if b >= 128) <= 0.3 * len(sample)


def privacy_streams(data, state, limit=1 << 22):
    """Yield the output of every zlib stream (found by its header; never capped) and every raw deflate stream inside data (tried
    at each byte that can start a block, only in blobs up to PRIVACY_RAW_MAX that are not mostly text). Slices are views, never
    copies; a found stream is skipped over. Anything left unchecked is recorded as state['capped'] (a scan cap), which the caller
    reports as a hit: too big a binary blob for the raw hunt, a stream that inflates past PRIVACY_OUT_MAX, or the time running out."""
    view = memoryview(data)
    n = len(data)
    zl = [m.start() for m in _ZLIB_HEADER.finditer(data)]
    raw = True
    if _privacy_texty(data):
        raw = False                      # text holds no hidden deflate stream (utf-16 text is text too)
    elif n > PRIVACY_RAW_MAX and not data.startswith(b'%PDF'):
        state['capped'] = True           # a big binary blob: the raw hunt would not finish, so say so
        raw = False
    i = 0
    zl_i = 0
    steps = 0
    while i < n - 2:
        found = False
        while zl_i < len(zl) and zl[zl_i] < i:
            zl_i += 1
        if not raw:
            if zl_i >= len(zl):
                break
            i = zl[zl_i]
        steps += 1
        if steps % 4096 == 0 and _privacy_time.monotonic() > state['deadline']:
            state['capped'] = True
            break
        attempts = []
        if zl_i < len(zl) and zl[zl_i] == i:
            attempts.append(15)
        b0 = data[i]
        if raw and (b0 & 6) != 6:
            if (b0 & 6) == 4:
                bits = b0 | (data[i + 1] << 8)
                if ((bits >> 3) & 31) <= 29 and ((bits >> 8) & 31) <= 29:
                    attempts.append(-15)
            elif (b0 & 7) == 3:
                attempts.append(-15)
        for wbits in attempts:
            try:
                d = zlib.decompressobj(wbits)
                head = view[i:i + 512]
                out = d.decompress(head)
                fed = len(head)
                if not d.eof and len(head) == 512:
                    tail = view[i + 512:i + limit]
                    out += d.decompress(tail, PRIVACY_OUT_MAX)
                    fed += len(tail)
                    if len(out) >= PRIVACY_OUT_MAX or (len(tail) == limit - 512 and not d.eof):
                        state['capped'] = True
                if len(out) >= 16 and (d.eof or len(out) > 256):
                    yield out
                    i += max(fed - len(d.unused_data), 1)
                    found = True
                    break
            except Exception:
                pass
        if not found:
            i += 1


def _privacy_scan_blob(data, pats, depth, state):
    hit = privacy_kinds(data, pats)
    for stream in privacy_streams(data, state):
        hit |= privacy_kinds(stream, pats)
    if data[:2] == b'PK':
        if depth >= 3:
            state['capped'] = True
            return hit
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
        except Exception:
            return hit
        hit |= _privacy_scan_zip(z, pats, depth + 1, state)
    return hit


def _privacy_scan_zip(z, pats, depth, state):
    hit = set()
    with z:
        for info in z.infolist():
            hit |= privacy_kinds(info.filename.encode('utf-8', 'surrogatepass'), pats)
            if info.is_dir():
                continue
            if info.file_size > (1 << 28):
                state['capped'] = True
                continue
            try:
                data = z.read(info)
            except Exception:
                state['unread'] += 1
                continue
            hit |= _privacy_scan_blob(data, pats, depth, state)
    return hit


def privacy_scan_file(path, ident):
    """(kinds, unread): the pattern kinds found in the file's raw bytes, in every inflated stream inside it and in every zip
    member (nested zips too), and how many zip members could not be read here (a compression this Python lacks). A scan that hit a
    cap and so did not look at everything reports the kind 'scan-cap': a cap is a hit, never clean. Only kinds and counts come
    back, never the matched text."""
    pats = privacy_patterns(ident)
    state = {'unread': 0, 'capped': False, 'deadline': _privacy_time.monotonic() + PRIVACY_SECONDS}
    data = Path(path).read_bytes()
    hit = _privacy_scan_blob(data, pats, 1, state)
    if state['capped']:
        hit = hit | {'scan-cap'}
    return hit, state['unread']


def _privacy_check_file(path, ident):
    """Scrub then scan one file. (leaks, unread). Any error counts as a leak: a file this builder cannot vouch for is not kept."""
    try:
        privacy_clean_file(path, ident)
    except Exception:
        pass
    try:
        kinds, unread = privacy_scan_file(path, ident)
        return bool(kinds), unread
    except Exception:
        return True, 0


def privacy_finish(out, results, ident=None):
    """Run before the zip is made. Sweep EVERY file in the run folder (rows' files, partial exports, temp files, logs, json):
    scrub it, then byte-scan it (raw, inflated streams, zip members, ascii and utf-16). A row whose file still holds the user's
    folder path, name or OneDrive, or whose file could not be checked, fails (all its files removed); a file no row lists is
    removed. A file that cannot be unlinked is emptied. The whole list is always finished. results.json is written last, scrubbed
    and scanned like the rest. Returns the number of rows failed. Never raises for one bad file."""
    ident = ident or privacy_identity()
    out = Path(out)
    rel = lambda p: p.relative_to(out).as_posix()
    try:
        files = sorted(p for p in out.rglob('*') if p.is_file() and rel(p) not in ('run.log', 'results.json'))
    except Exception:
        files = []
    bad, unread = set(), {}
    for path in files:
        try:
            leaks, miss = _privacy_check_file(path, ident)
        except Exception:
            leaks, miss = True, 0
        if leaks:
            bad.add(rel(path))
        elif miss:
            unread[rel(path)] = miss
    failed = 0
    for row in results:
        names = [n.replace('\\', '/') for n in row.get('files') or [] if isinstance(n, str)]
        if row.get('status') == 'ok' and any(n in bad for n in names):
            failed += 1
            for n in names:
                privacy_remove(out / n)
                bad.discard(n)
            row.update(status='failed', error=PRIVACY_REASON, files=[])
            row.pop('observations', None)
        elif row.get('status') == 'ok' and any(n in unread for n in names):
            count = sum(unread[n] for n in names if n in unread)
            row.setdefault('observations', []).append('privacy scan: %d archive member(s) use a compression this Python cannot read, '
                                                      'so they were checked only in their packed form' % count)
    for name in sorted(bad):
        privacy_remove(out / name)      # not listed by a row, or listed by a row that had already failed
    results_path = out / 'results.json'
    try:
        results_path.write_text(json.dumps(results, indent=2) + '\n', encoding='utf-8')
        leaks, _ = _privacy_check_file(results_path, ident)
    except Exception:
        leaks = True
    if leaks:
        privacy_remove(results_path)
    return failed


def privacy_guard(func, *args, **kwargs):
    """Run the entry point; an uncaught error prints a traceback with the home folder, user name and OneDrive scrubbed, and is
    raised again with a scrubbed message and no traceback of its own (so nothing unscrubbed reaches the console or Fusion)."""
    try:
        return func(*args, **kwargs)
    except Exception as exc:
        try:
            ident = privacy_identity()
            sys.stderr.write(privacy_scrub_text(traceback.format_exc(), ident))
            message = privacy_scrub_text(str(exc), ident)
        except Exception:
            message = 'the run stopped with an error'
        try:
            new = type(exc)(message)
        except Exception:
            new = RuntimeError(message)
        raise new.with_traceback(None) from None
