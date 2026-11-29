import json
import os
import sys
import zipfile
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'mock'))
import core
import emit_nx
import nx_api


def load():
    source = emit_nx.emit(core.load_spec('nx'))['builders/dist/nx/FixtureBuilderNX.py']
    scope = {'__name__': 'nx_test', '__file__': 'FixtureBuilderNX.py'}
    exec(compile(source, scope['__file__'], 'exec'), scope)
    return scope


def test_generated():
    assert (core.BUILDERS/'dist/nx/FixtureBuilderNX.py').read_text() == emit_nx.emit(core.load_spec('nx'))['builders/dist/nx/FixtureBuilderNX.py']


def test_run(tmp_path):
    scope = load()
    modules, session = nx_api.install()
    with patch.dict(sys.modules, modules), patch.dict(os.environ, {'FIXTURE_UNATTENDED': '1', 'FIXTURE_OUTPUT': str(tmp_path)}):
        out, rows = scope['main']()
        second, _ = scope['main']()
    assert second.name == out.name + '-2'
    assert session.closed == 10
    assert [r['id'] for r in rows if r['status'] == 'ok'] == ['P01a','P01b','P13a','P13b','P16a']
    assert json.loads((out/'results.json').read_text()) == rows
    assert rows[0]['volume'] == 6000
    assert rows[0]['bbox'] == [-10,-15,0,10,15,10]
    assert all(set(r) == {'id','status','volume','bbox','error'} for r in rows)
    assert all(r['error'] for r in rows if r['status'] == 'not_scripted')
    with zipfile.ZipFile(next(tmp_path.glob('*.zip'))) as z:
        assert 'P01a.prt' in z.namelist()
        assert 'P01a.stp' in z.namelist()


def test_privacy(tmp_path):
    scope = load()
    modules, session = nx_api.install()
    secret = 'VolunteerPrivateName'
    ident = dict(home='/home/'+secret, roots=[], user=secret, names=[secret], host='PrivateMachine', windows=False)
    session.planted = secret.encode()
    with patch.dict(sys.modules, modules):
        out, rows = scope['run'](session, tmp_path, ident)
    assert (out.with_name(out.name+'-private')/'P01a.prt').exists()
    assert not list(out.glob('*.prt'))
    assert all(r['status'] == 'failed' for r in rows if r['id'] in ('P01a','P01b','P13a','P13b','P16a'))
    assert secret not in (out/'FixtureBuilder.log').read_text()
    assert secret not in (out/'results.json').read_text()
    with zipfile.ZipFile(next(tmp_path.glob('*.zip'))) as z:
        assert not any(n.endswith('.prt') for n in z.namelist())


def test_unreadable_is_held(tmp_path):
    scope = load()
    out = tmp_path/'run'; out.mkdir()
    (out/'unexpected.stp').write_text('private original')
    scope['privacy_scan_file'] = lambda *a: (_ for _ in ()).throw(OSError('private detail'))
    held = set()
    assert scope['sweep'](out, {}, held) == {'unread'}
    assert held == {'unexpected.stp'}
    assert (tmp_path/'run-private/unexpected.stp').read_text() == 'private original'
