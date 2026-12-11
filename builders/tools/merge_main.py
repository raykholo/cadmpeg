#!/usr/bin/env python3
"""Merge origin/main, regenerate owned outputs, and report release work. Never commit."""
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))


def git(root, *args, check=True):
    return subprocess.run(['git', *args], cwd=root, check=check,
                          stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)


def paths(root, *args):
    return [p for p in git(root, *args).stdout.split('\0') if p]


def report(root):
    from builders.gen import core, version_guard
    changed = paths(root, 'diff', '--name-only', '-z', 'origin/main', '--', 'builders/dist')
    apps = sorted({Path(p).parts[2] for p in changed if len(Path(p).parts) > 3})
    for app in apps:
        emitter = core.load_emitter(app.replace('-', '_'))
        version = getattr(emitter, 'BUILDER_VERSION', None)
        next_fn = getattr(emitter, 'next_version', None)
        previous = getattr(emitter, 'LAST_PUBLISHED', version)
        following = next_fn() if next_fn else (
            version_guard.next_version(previous) if previous else 'unavailable')
        print(f'{app}: BUILDER_VERSION={version or "unavailable"}; next_version()={following}')
    vb_changed = any(p.startswith('builders/dist/solidedge/') and p.endswith('.vb') for p in changed)
    print('Solid Edge FixtureBuilder-SolidEdge.zip: Windows exe recompilation ' +
          ('required (.vb source changed)' if vb_changed else 'not required'))


def merge_main(root=ROOT):
    from builders.gen.generate import output_locations
    # Refuse unrelated local edits and pre-existing merge state before touching the index.
    if git(root, 'status', '--porcelain').stdout:
        raise RuntimeError('start with a clean worktree and index')
    git(root, 'fetch', 'origin')
    merge = git(root, 'merge', '--no-commit', '--no-ff', 'origin/main', check=False)
    conflicts = paths(root, 'diff', '--name-only', '--diff-filter=U', '-z')
    if merge.returncode and not conflicts:
        raise RuntimeError(merge.stderr or merge.stdout)
    roots = [p.relative_to(ROOT) for p in output_locations()]

    def generated(path):
        return any(Path(path) == owned or owned in Path(path).parents for owned in roots)

    remaining = [p for p in conflicts if not generated(p)]
    for path in conflicts:
        if not generated(path):
            continue
        # A stage may be absent in a modify/delete conflict. Prefer ours, else theirs.
        stage = '2' if git(root, 'cat-file', '-e', ':2:' + path, check=False).returncode == 0 else '3'
        git(root, 'checkout', '--ours' if stage == '2' else '--theirs', '--', path)
        git(root, 'add', '--', path)
    if remaining:
        print('Hand-written conflicts; resolve these and rerun the generator:')
        print('\n'.join(remaining))
        return 1
    subprocess.run([sys.executable, 'builders/gen/generate.py'], cwd=root, check=True)
    present = [str(p) for p in roots if os.path.exists(os.path.join(root, str(p)))]
    if present:
        git(root, 'add', '--', *present)
    remaining = paths(root, 'diff', '--name-only', '--diff-filter=U', '-z')
    if remaining:
        print('Remaining conflicts:\n' + '\n'.join(remaining))
        return 1
    report(root)
    print('Generated outputs staged; merge left uncommitted for review.')
    return 0


def main():
    try:
        return merge_main()
    except (RuntimeError, subprocess.CalledProcessError) as error:
        print(getattr(error, 'stderr', None) or str(error), file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
