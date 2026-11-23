"""The common-recipe files the Onshape builder makes (P recipes, one per file), written to
portal/src/onshape-files.txt so the portal's Onshape step list follows the builder instead of a copy.

  python3 builders/gen/onshape_recipes.py           # rewrite the file
  python3 builders/gen/onshape_recipes.py --check   # exit 1 when the file is out of date
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402
import emit_onshape  # noqa: E402

TARGET = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'portal', 'src', 'onshape-files.txt')


def text():
    ids = [d['id'] for d in emit_onshape.designs(core.load_spec('onshape'))
           if d['id'].startswith('P') and 'not_scripted' not in d]
    return '\n'.join(ids) + '\n'


if __name__ == '__main__':
    want = text()
    if '--check' in sys.argv:
        have = open(TARGET).read() if os.path.exists(TARGET) else ''
        if have != want:
            print('portal/src/onshape-files.txt is out of date; run python3 builders/gen/onshape_recipes.py')
            sys.exit(1)
    else:
        open(TARGET, 'w').write(want)
