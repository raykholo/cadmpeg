# CC0-1.0. Copy new recipe renders into the publisher's own folder. Usage: install_thumbs.py THUMBS_OUT DEST EXISTING_DIR SCORE_JSON
# Only recipes without a render get one. Companions of a part (drawings, CAM setups) show the public reference part they are about.
import json, os, shutil, sys
src, dest, theirs, score = sys.argv[1:5]
os.makedirs(dest, exist_ok=True)
recipes = [r['id'] for r in json.load(open(score))['recipes']]
have = {f[:-4] for f in os.listdir(theirs) if f.endswith('.png')}
ALIAS = {}
for i in ['D01a','D01b','D01c','D01d','D01e','D01f','D01g','D01h','D02a']: ALIAS[i] = 'F01a'
for i in ['D03a','D03b','D03c','D10a']: ALIAS[i] = 'F04a'
for i in ['A08a','A08b']: ALIAS[i] = 'A01a'   # master state shows every part
for i in ['D05a','D11a']: ALIAS[i] = 'D04a'
for i in ['D07a','D12a']: ALIAS[i] = 'D06a'
for i in ['D08a','D08b','D19a']: ALIAS[i] = 'F10a'
ALIAS.update({'D13a':'P03a','D14a':'P03b','D15a':'P07a','D16a':'P08a','D17a':'P06a','D18a':'P06b'})
for i in ['M01b','M01c','M01d','M01e','M01f','M02a','M02b','M03a','M03b','M04a','M04b','M05a','M05b','M06a','M06b','M10a','M11a','M11b']: ALIAS[i] = 'M01a'
for i in ['M07b','M08a','M08b','M09a','M09b']: ALIAS[i] = 'M07a'
def find(i):
    for d in (src, theirs, dest):
        p = os.path.join(d, i + '.png')
        if os.path.isfile(p): return p
n = a = 0
for i in recipes:
    if i in have: continue
    p = os.path.join(src, i + '.png')
    if os.path.isfile(p): shutil.copyfile(p, os.path.join(dest, i + '.png')); n += 1
for i in recipes:
    if i in have or os.path.isfile(os.path.join(src, i + '.png')) or i not in ALIAS: continue   # re-runs overwrite earlier copies
    p = find(ALIAS[i])
    if p: shutil.copyfile(p, os.path.join(dest, i + '.png')); a += 1
print('own renders', n, 'companion renders', a)
