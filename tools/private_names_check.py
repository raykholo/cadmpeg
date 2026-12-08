#!/usr/bin/env python3
"""Fail when a tracked text file names private infrastructure (tailnet ids and hosts, LAN addresses, home folders,
machine names, secret folders). The repository is public: deployment values live in operators' private notes and
reach the code through environment variables (see portal/DEPLOY.md, "Deployment settings kept out of the repository").

    python3 tools/private_names_check.py            scan every tracked file (CI runs this)
    python3 tools/private_names_check.py --selftest check that each rule fires and spares what it should

The rules are written in pieces so this file does not contain the names it forbids and passes its own scan.
"""
import re
import subprocess
import sys

J = ''.join
RULES = [
    ('tailnet id', r'\b' + J(['tai', 'l']) + r'[0-9a-f]{6}\b'),
    ('tailnet host', r'[a-z0-9-]\.' + J(['ts', r'\.', 'net'])),
    ('LAN address of ours', J(['192', r'\.168\.', '1', r'\.', '236'])),
    ('home folder', J(['/ho', 'me/', 'ray']) + r'\b'),
    ('Windows home folder', r'\\{1,4}Users\\{1,4}' + J(['r', 'ay']) + r'\b|/Users/' + J(['r', 'ay']) + r'\b'),
    ('secrets folder', r'[~/"\']\.' + J(['sec', 'rets'])),
    ('login at a host', r'\b' + J(['r', 'ay']) + '@'),
    ('machine name', r'\b(?:' + '|'.join([J(['z', '87']), J(['aur', 'ora']), J(['gd', '90']) + r'(?:-1)?', J(['x', 'ps']), J(['r', 'og']),
                                          J(['mini', '256']), J(['mini', '512']), J(['ultra', 'book']), J(['fly', 'er']),
                                          J(['o', 'mv']), J(['fle', 'et'])]) + r')\b'),
]
COMPILED = [(name, re.compile(rx, re.I)) for name, rx in RULES]


def tracked_files():
    out = subprocess.run(['git', 'ls-files', '-z'], capture_output=True, check=True).stdout
    return [p.decode() for p in out.split(b'\0') if p]


def scan_text(text):
    """Yield (line number, rule name) for every hit in text."""
    for number, line in enumerate(text.split('\n'), 1):
        for name, rx in COMPILED:
            if rx.search(line):
                yield number, name


def selftest():
    hit = {
        'tailnet id': J(['tai', 'lb5574c']),
        'tailnet host': 'https://fixtures.example' + J(['.ts', '.net']),
        'LAN address of ours': J(['192', '.168.', '1.', '236']),
        'home folder': J(['/var/ho', 'me/', 'ray/x']),
        'Windows home folder': 'C:\\\\Users\\\\' + J(['r', 'ay']),
        'secrets folder': J(['~/.', 'sec', 'rets/token']),
        'login at a host': J(['r', 'ay@host']),
        'machine name': 'measured on ' + J(['z', '87']),
    }
    bad = []
    for name, sample in hit.items():
        if name not in {n for _, n in scan_text(sample)}:
            bad.append('rule did not fire: ' + name)
    for sample in ('array of secrets', 'this.secrets.some()', 'progress', 'drogue', 'fixtures.example', 'C:\\Users\\Public',
                   'contains(concat!(".ts", ".net"))', 'tailored', 'fleeting'):
        if list(scan_text(sample)):
            bad.append('rule fired on innocent text: ' + sample)
    if bad:
        sys.exit('\n'.join(bad))
    print('private-names check: self-test ok')


def main():
    if '--selftest' in sys.argv:
        return selftest()
    problems = []
    for path in tracked_files():
        try:
            data = open(path, 'rb').read()
        except OSError:
            continue
        if b'\0' in data:
            continue
        for number, name in scan_text(data.decode('utf-8', 'replace')):
            problems.append('%s:%d: %s' % (path, number, name))
    if problems:
        sys.exit('private names in tracked files (use a variable or a neutral word instead):\n' + '\n'.join(problems[:200]))
    print('private-names check: no private names in tracked files')


if __name__ == '__main__':
    main()
