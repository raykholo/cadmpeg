# ---- Shared hand-off, run-in-parts, time budget and preflight block (embedded verbatim in the Python builders).
# Needs the names json, os, re, sys, time, zipfile, shutil and Path from the builder's own imports. Everything here runs
# inside the CAD program's Python: no separate script, terminal or shell window is started to pack, copy or probe
# anything. The zip is written with Python's zipfile and checked with its CRC test before it is handed over.
HO_BUDGET_SECONDS = 120   # per recipe, checked between steps
HO_PART_SIZE = 20         # recipes per part when the run is split


class PreflightStop(RuntimeError):
    """A precondition is broken: the run stops once, before recipe 1, with one message that says what to change."""


class BudgetExceeded(Exception):
    """One recipe used up its time budget; it is skipped and recorded, the run goes on."""


class HoBudget:
    """A per-recipe time budget. check(step) is called between steps; a step that hangs inside the CAD program cannot be
    interrupted from a script, so this only stops the recipe at the next boundary."""

    def __init__(self, seconds=HO_BUDGET_SECONDS, clock=None):
        self.seconds = seconds
        self.clock = clock or time.monotonic
        self.started = self.clock()

    def check(self, step=''):
        if self.clock() - self.started > self.seconds:
            raise BudgetExceeded(step or 'a step')


HO_ACTIVE = {'budget': None}


def budget_start(seconds=None, clock=None):
    HO_ACTIVE['budget'] = HoBudget(seconds or HO_BUDGET_SECONDS, clock)
    return HO_ACTIVE['budget']


def budget_step(step=''):
    """Called between steps of a recipe. A no-op outside a recipe."""
    budget = HO_ACTIVE['budget']
    if budget is not None:
        budget.check(step)


def budget_stop():
    HO_ACTIVE['budget'] = None


def budget_row(row, exc, seconds=HO_BUDGET_SECONDS):
    """Record a skipped recipe in its results row: a failed row with skipped=true and a plain reason."""
    row.update(status='failed', skipped=True,
               error='skipped: over the %d s time budget (at step: %s)' % (seconds, str(exc)[:60]))
    return row


# ---------------------------------------------------------------- run in parts
def ho_part_request(script_file=None, env=None, injected=None, constant=''):
    """Which part to run: None (the whole run) or a part number. Order: the value a queue job injects, the FIXTURE_PART
    environment variable, a part.txt beside the script, the RUN_PART line at the top of the script."""
    env = os.environ if env is None else env
    raw = injected if injected not in (None, '') else env.get('FIXTURE_PART', '')
    if raw in (None, '') and script_file:
        try:
            path = Path(script_file).resolve().parent / 'part.txt'
            if path.is_file():
                raw = '\n'.join(line.split('#', 1)[0] for line in path.read_text(encoding='utf-8-sig').splitlines())
        except OSError:
            raw = ''
    if raw in (None, ''):
        raw = constant
    raw = str(raw).strip().lower()
    if raw in ('', 'all', '0'):
        return None
    if not re.fullmatch(r'[0-9]{1,3}', raw):
        raise PreflightStop('The part to run must be a number such as 1 (or the word all), not "%s". Fix the part setting '
                            '(part.txt, FIXTURE_PART or the RUN_PART line) and run again.' % re.sub(r'[^\w .-]', '?', raw)[:20])
    return int(raw)


def ho_part_size(env=None, injected=None):
    env = os.environ if env is None else env
    raw = str(injected if injected not in (None, '') else env.get('FIXTURE_PART_SIZE', '')).strip()
    if not raw:
        return HO_PART_SIZE
    if not re.fullmatch(r'[0-9]{1,3}', raw) or int(raw) < 1:
        raise PreflightStop('FIXTURE_PART_SIZE must be a whole number of recipes per part, such as 20.')
    return int(raw)


def ho_split(items, size=HO_PART_SIZE, is_work=None):
    """Split into parts of about `size` recipes that do work. Items that need no work (not scripted) ride along in part 1.
    The order of the items is kept inside each part. Always at least one part."""
    is_work = is_work or (lambda item: True)
    work = [i for i, item in enumerate(items) if is_work(item)]
    count = max(1, -(-len(work) // size))
    part_of = {}
    for position, index in enumerate(work):
        part_of[index] = position // size
    parts = [[] for _ in range(count)]
    for index, item in enumerate(items):
        parts[part_of.get(index, 0)].append(item)
    return parts


def ho_select_part(items, request, size=HO_PART_SIZE, is_work=None):
    """(selected items, part number or 0, part count). request None runs everything as one run (part number 0)."""
    if request is None:
        return list(items), 0, 1
    parts = ho_split(items, size, is_work)
    if request > len(parts):
        raise PreflightStop('This run has %d part%s, so part %d does not exist. Use a number from 1 to %d, or all.'
                            % (len(parts), '' if len(parts) == 1 else 's', request, len(parts)))
    return parts[request - 1], request, len(parts)


def ho_part_label(number, count):
    return 'part %d of %d' % (number, count)


def ho_part_suffix(number, count):
    return '-part-%d-of-%d' % (number, count) if number else ''


def ho_stamp_row(row, number, count):
    """Put 'part k of N' in a results.json row. Nothing is added for a whole run."""
    if number:
        row.update(part=ho_part_label(number, count), part_number=number, part_count=count)
    return row


# ---------------------------------------------------------------- the zip: written by zipfile, checked by its CRC test
def ho_write_zip(zip_path, members, folder_name):
    """members: iterable of Paths. Files go under <folder_name>/ in the archive. Never overwrites."""
    with zipfile.ZipFile(zip_path, 'x', zipfile.ZIP_DEFLATED) as archive:
        for path in members:
            archive.write(path, folder_name + '/' + path.name)
    return Path(zip_path)


def ho_verify_zip(path):
    """'' when the zip opens and every member's CRC-32 is right, else the reason."""
    try:
        with zipfile.ZipFile(path) as archive:
            if not archive.namelist():
                return 'the zip is empty'
            bad = archive.testzip()
            if bad is not None:
                return 'a file in the zip failed its CRC check'
    except (OSError, zipfile.BadZipFile) as exc:
        return 'the zip cannot be opened (%s)' % exc.__class__.__name__
    return ''


# ---------------------------------------------------------------- the Desktop hand-off
def _desktop_windows():
    import ctypes
    from ctypes import wintypes

    class GUID(ctypes.Structure):
        _fields_ = [('a', wintypes.DWORD), ('b', wintypes.WORD), ('c', wintypes.WORD), ('d', ctypes.c_ubyte * 8)]

    folder_id = GUID(0xB4BFCC3A, 0xDB2C, 0x424C, (ctypes.c_ubyte * 8)(0xB0, 0x29, 0x7F, 0xE9, 0x9A, 0x87, 0xC6, 0x41))
    pointer = ctypes.c_wchar_p()
    shell, ole = ctypes.windll.shell32, ctypes.windll.ole32
    if shell.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None, ctypes.byref(pointer)) != 0:
        return None
    try:
        return pointer.value
    finally:
        ole.CoTaskMemFree(pointer)


def _desktop_by_tool(args):
    import subprocess
    done = subprocess.run(args, capture_output=True, text=True, timeout=15)
    return done.stdout.strip() if done.returncode == 0 else None


def _desktop_mac():
    return _desktop_by_tool(['osascript', '-e', 'POSIX path of (path to desktop folder)'])


def _desktop_linux():
    return _desktop_by_tool(['xdg-user-dir', 'DESKTOP'])


def ho_desktop(platform=None, windows=None, mac=None, linux=None):
    """The Desktop folder as the operating system resolves it (the shell's known-folder call on Windows, the system's own
    answer on macOS and Linux). Never built from environment variables. None when it cannot be found."""
    platform = platform or sys.platform
    if platform.startswith('win'):
        resolver = windows or _desktop_windows
    elif platform == 'darwin':
        resolver = mac or _desktop_mac
    else:
        resolver = linux or _desktop_linux
    try:
        found = resolver()
    except Exception:
        return None
    if not found:
        return None
    folder = Path(found)
    return folder if folder.is_dir() else None


def ho_copy_to_desktop(zip_path, desktop):
    """Copy only the finished, CRC-checked zip to the Desktop (never overwriting) and check the copy. Returns (path, '') or
    (None, reason). The run folder keeps the original."""
    problem = ho_verify_zip(zip_path)
    if problem:
        return None, problem
    if desktop is None:
        return None, 'the Desktop folder could not be found'
    zip_path = Path(zip_path)
    for number in range(1, 1000):
        target = Path(desktop) / (zip_path.name if number == 1 else '%s-%d%s' % (zip_path.stem, number, zip_path.suffix))
        if not target.exists():
            break
    else:
        return None, 'the Desktop has too many copies of this zip'
    try:
        shutil.copyfile(zip_path, target)
    except OSError as exc:
        return None, 'the copy to the Desktop failed (%s)' % exc.__class__.__name__
    problem = ho_verify_zip(target)
    if problem:
        return None, 'the copy on the Desktop is not good: ' + problem
    return target, ''


def ho_reveal(path):
    """Show the file: Explorer (Windows), Finder (macOS), the file manager (Linux). Never raises, never waits."""
    try:
        import subprocess
        if sys.platform == 'darwin':
            subprocess.Popen(['open', '-R', str(path)])
        elif sys.platform.startswith('win'):
            subprocess.Popen(['explorer', '/select,' + str(path)])
        else:
            subprocess.Popen(['xdg-open', str(Path(path).parent)])
    except Exception:
        pass


def ho_hand_off(zip_path, desktop_resolver=None, reveal=None):
    """Copy the zip to the Desktop and show it. Returns (path to attach, note). When there is no Desktop the zip stays in the
    run folder and the note says why."""
    desktop = (desktop_resolver or ho_desktop)()
    final, why = ho_copy_to_desktop(zip_path, desktop)
    if final is None:
        return Path(zip_path), why
    (reveal or ho_reveal)(final)
    return final, ''


def ho_finish_message(results, attach, number=0, count=1, note='', log_name='FixtureBuilder.log'):
    """The outcome and the one next step. `attach` is the full path of the file to send (shown only to the person)."""
    tally = lambda status: sum(1 for r in results if r.get('status') == status)
    skipped = [r['id'] for r in results if r.get('skipped')]
    lines = ['%d recipe%s: %d built, %d failed, %d not scripted (details in %s).'
             % (len(results), '' if len(results) == 1 else 's', tally('ok'), tally('failed'), tally('not_scripted'), log_name)]
    if number:
        lines[0] = ho_part_label(number, count).capitalize() + ': ' + lines[0]
    if skipped:
        lines.append('Skipped, over the %d s budget: %s.' % (HO_BUDGET_SECONDS, ', '.join(skipped[:12]) + (' ...' if len(skipped) > 12 else '')))
    if note:
        lines.append('The zip stayed in the run folder because ' + note + '.')
    lines.append('Attach this file in the DM:')
    lines.append(str(attach))
    if number and number < count:
        lines.append('Then run %s: set the part to %d and run the builder again.' % (ho_part_label(number + 1, count), number + 1))
    elif number:
        lines.append('That was the last part.')
    return '\n'.join(lines)


# ---------------------------------------------------------------- preflight
def ho_preflight(checks):
    """Run the checks once, in order, before recipe 1. A check returns '' when fine, or the message to stop with (or raises
    PreflightStop). The first problem stops the whole run with that one message."""
    for check in checks:
        message = check()
        if message:
            raise PreflightStop(message)


def ho_output_probe(folder, hint='Choose another output folder.'):
    """'' when files can be written into the run folder, else why not."""
    probe = Path(folder) / '.preflight'
    try:
        probe.write_text('ok', encoding='utf-8')
        probe.unlink()
    except OSError as exc:
        return 'The output folder cannot be written to (%s). %s Nothing was started.' % (exc.__class__.__name__, hint)
    return ''


# ---------------------------------------------------------------- a template or default file: the resolution chain
def ho_bounded_find(roots, filename, max_depth=6, max_entries=5000):
    """Case-insensitive search for filename under the roots, bounded by depth and by the number of entries looked at."""
    wanted, seen = filename.lower(), [0]

    def walk(folder, depth):
        try:
            entries = list(os.scandir(folder))
        except OSError:
            return None
        for entry in entries:
            seen[0] += 1
            if seen[0] > max_entries:
                return None
            if entry.is_file() and entry.name.lower() == wanted:
                return Path(entry.path)
        if depth < max_depth:
            for entry in entries:
                if seen[0] > max_entries:
                    return None
                if entry.is_dir(follow_symlinks=False):
                    found = walk(entry.path, depth + 1)
                    if found:
                        return found
        return None

    for root in roots:
        if root and Path(root).is_dir():
            found = walk(str(root), 0)
            if found:
                return found
    return None


def ho_resolve_chain(steps):
    """steps: [(name, callable returning a path or None)], tried in order. Returns (path, name of the step that found it) or
    (None, ''). A step that raises counts as not found."""
    for name, step in steps:
        try:
            found = step()
        except Exception:
            found = None
        if found:
            return found, name
    return None, ''
