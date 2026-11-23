"""The recipe ids the Solid Edge builder makes (its own spec plus the common recipes it shares), written to
portal/src/solidedge-recipes.txt so the portal's Solid Edge step list follows the builder instead of a copy.

  python3 builders/gen/solidedge_recipes.py           # rewrite the file
  python3 builders/gen/solidedge_recipes.py --check   # exit 1 when the file is out of date
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import core  # noqa: E402
import emit_solidedge  # noqa: E402

TARGET = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'portal', 'src', 'solidedge-recipes.txt')


def text():
    ids = sorted({d['recipe_id'] for d in emit_solidedge.designs(core.load_spec('solidedge'))})
    return '\n'.join(ids) + '\n'


if __name__ == '__main__':
    want = text()
    if '--check' in sys.argv:
        have = open(TARGET).read() if os.path.exists(TARGET) else ''
        if have != want:
            print('portal/src/solidedge-recipes.txt is out of date; run python3 builders/gen/solidedge_recipes.py')
            sys.exit(1)
    else:
        open(TARGET, 'w').write(want)
