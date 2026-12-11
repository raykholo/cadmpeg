"""One version rule for the Fixture Builders (our rule, 2026-11-21).

A builder version is YYYY.MM.DD.N. The date is max(today UTC, last published date) and never in the
future. On the last published date the counter is last + 1; on a later date it restarts at 1. Versions
never go backwards. Each generator keeps its own BUILDER_VERSION and LAST_PUBLISHED and passes them in.
"""
import datetime


def parse_version(version):
    parts = version.split('.')
    if len(parts) != 4 or not all(p.isdigit() for p in parts):
        raise ValueError('builder version must be YYYY.MM.DD.N: ' + version)
    return datetime.date(int(parts[0]), int(parts[1]), int(parts[2])), int(parts[3])


def today_utc():
    return datetime.datetime.now(datetime.timezone.utc).date()


def next_version(last_published, today=None):
    """date = max(today, last published date); counter = last + 1 on that same date, else 1."""
    last_date, last_n = parse_version(last_published)
    date = max(today or today_utc(), last_date)
    n = last_n + 1 if date == last_date else 1
    return '%04d.%02d.%02d.%d' % (date.year, date.month, date.day, n)


def check_version_date(version, last_published, today=None):
    """Refuse a version dated after max(today UTC, last published date), or one behind the last published."""
    built, n = parse_version(version)
    last_date, last_n = parse_version(last_published)
    today = today or today_utc()
    if built > max(today, last_date):
        raise ValueError('builder version %s is dated in the future (today is %s UTC, last published %s); next is %s'
                         % (version, today.isoformat(), last_published, next_version(last_published, today)))
    if (built, n) < (last_date, last_n):
        raise ValueError('builder version %s goes backwards from the last published %s' % (version, last_published))
    return built


def check_committed_dist(repo, base=None, head='HEAD', today=None):
    """Compare committed trees only; never import or execute either tree's emitters."""
    import ast
    import os
    import subprocess

    def git(*args):
        return subprocess.check_output(['git', '-C', str(repo), *args], stderr=subprocess.DEVNULL).decode()

    candidates = [base] if base else [os.environ.get('BASE_SHA'), 'refs/remotes/ci/base', 'origin/main']
    comparison = None
    for candidate in filter(None, candidates):
        try:
            git('rev-parse', '--verify', candidate + '^{commit}')
            try:
                comparison = git('merge-base', candidate, head).strip()
            except subprocess.CalledProcessError:
                # Shallow CI checkouts may have the base tree but no shared history.
                comparison = candidate
            break
        except subprocess.CalledProcessError:
            continue
    if comparison is None:
        print('builder version guard: skipped; no base commit is available')
        return []

    def constants(ref, app):
        source = git('show', f'{ref}:builders/gen/emit_{app}.py')
        values = {}
        for node in ast.parse(source).body:
            if isinstance(node, ast.Assign) and isinstance(node.value, ast.Constant):
                for target in node.targets:
                    if isinstance(target, ast.Name):
                        values[target.id] = node.value.value
        return values

    paths = git('diff', '--no-renames', '--name-only', '-z', comparison, head, '--', 'builders/dist/').split('\0')
    apps = sorted({p.split('/')[2] for p in paths if len(p.split('/')) > 3})
    errors = []
    for app in apps:
        try:
            current = constants(head, app)
            version = current['BUILDER_VERSION']
            try:
                previous = constants(comparison, app)['BUILDER_VERSION']
            except subprocess.CalledProcessError:
                print(f'{app}: new builder, version {version}')
                continue
            expected = next_version(previous, today)
            valid = parse_version(version) > parse_version(previous)
            if app in ('solidworks', 'solidedge'):
                expected = next_version(current['LAST_PUBLISHED'], today)
                valid = valid and version == expected
            if not valid:
                errors.append(f'{app}: changed dist; base={previous}, head={version}; '
                              f'expected next_version()={expected} and head greater than base')
        except (subprocess.CalledProcessError, KeyError, ValueError, SyntaxError) as exc:
            errors.append(f'{app}: cannot validate changed dist version: {exc}')
    for error in errors:
        print(error)
    print(f'builder version guard: checked {len(apps)} changed apps against {comparison}')
    return errors


if __name__ == '__main__':
    import argparse
    from pathlib import Path
    parser = argparse.ArgumentParser(description='Check committed builder versions against the base tree')
    parser.add_argument('--base')
    args = parser.parse_args()
    raise SystemExit(bool(check_committed_dist(Path(__file__).resolve().parents[2], args.base)))
