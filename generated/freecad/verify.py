"""CC0-1.0. Reopen, recompute, and exercise the saved native fixtures.

This does not save edited documents or change the generated sets.
"""
import json
import math
import sys

import gen
from gen import App, Gui

Gui.showMainWindow()
Gui.getMainWindow().hide()
sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
manifest = json.loads((gen.OUT / 'manifest.json').read_text())
wanted_ids = {r+v for r, variants in gen.twins().items() if r != 'P14' for v in variants}
assert {f['id'] for f in manifest['fixtures']} == wanted_ids
assert {p.stem for p in gen.OUT.glob('*.FCStd')} == wanted_ids
assert manifest['freecad']['build'] == ' '.join(App.Version())
by_id = {f['id']: f for f in manifest['fixtures']}
for fixture in manifest['fixtures']:
    ident = fixture['id']
    d = App.openDocument(str(gen.OUT / fixture['file']), hidden=True)
    assert d.License == 'CC0-1.0', ident + ': license metadata'
    assert d.LicenseURL == 'https://creativecommons.org/publicdomain/zero/1.0/'
    d.recompute(None, True)
    measured = gen.measure(d)
    assert measured == fixture['measured'], ident + ': saved measurement differs from manifest'
    assert not gen.checks(d, measured, gen.KEY[ident], ident), ident
    bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
    assert len(bodies) == 1, ident
    for o in bodies[0].Group:
        if o.isDerivedFrom('PartDesign::Feature'):
            assert o.TypeId != 'PartDesign::Feature', ident + ': static feature'
    if fixture['twin_of']:
        a = by_id[fixture['twin_of']]['measured']
        assert a['features'] == measured['features'], ident + ': twin feature tree differs'
        assert a['sketches'] == measured['sketches'], ident + ': twin sketch structure differs'
    if ident == 'P04c':
        assert d.getObject('Fillet').Radius.Value == 2
        assert len(d.getObject('Fillet').Base[1]) == 2
    if ident == 'P12a':
        d.getObject('Parameters').set('B1', '26 mm')
        d.recompute(None, True)
        box = bodies[0].Shape.copy().cleaned().BoundBox
        assert abs(box.XLength - 26) < 1e-7
        assert abs(box.ZLength - 13) < 1e-7
        assert abs(bodies[0].Shape.Volume - 10140) < 1e-6
    if ident == 'P07a':
        d.getObject('LinearPattern').Occurrences = 5
        d.recompute(None, True)
        assert abs(bodies[0].Shape.Volume - (12000 - 10*math.pi*2**2*5)) < 1e-6
        assert bodies[0].Tip.State == ['Up-to-date']
    App.closeDocument(d.Name)
print(gen.VERSION + ': saved files, twin trees, face colours, spreadsheet edits, and pattern edits verified', flush=True)
