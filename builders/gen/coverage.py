"""Coverage from generated Python execution against the recording app mocks."""
from __future__ import annotations
import contextlib
import importlib.util
import io
import os
import json
import subprocess
from pathlib import Path
import sys
import tempfile
import types
from unittest.mock import patch

try:
    from . import core
except ImportError:
    import core


def neutral_temp_root():
    """An explicit TMPDIR outside the user's home, else /var/tmp or /tmp, else the platform default."""
    home = os.path.realpath(os.path.expanduser('~'))
    # A caller may confine recording artifacts with TMPDIR, but never inside the home folder:
    # the builders refuse output there, because files made there would carry the user's name.
    explicit = os.environ.get('TMPDIR')
    if explicit and os.path.isdir(explicit) and os.access(explicit, os.W_OK):
        real = os.path.realpath(explicit)
        if real != home and not real.startswith(home + os.sep):
            return real
    for candidate in ('/var/tmp', '/tmp', tempfile.gettempdir()):
        real = os.path.realpath(candidate)
        if os.path.isdir(real) and os.access(real, os.W_OK) and not (real + os.sep).startswith(home + os.sep):
            return real
    return None


REPORT_APPS = core.APPS + ('freecad', 'creo', 'catia')


def all_results(specs):
    # Recording mocks may write inside a lane under the real home directory.
    # Give only this mock batch a synthetic home; volunteer runtime guards stay intact.
    with patch.object(Path, 'home', return_value=Path(neutral_temp_root()) / 'mock-home'):
        return {app: {row['id']: row for row in mock_results(app, specs if app == 'freecad' else specs.get(app))}
                for app in REPORT_APPS}


def additional_results(app, spec):
    emitter = core.load_emitter(app)
    if app == 'catia' and emitter is not None:
        return emitter.results()
    if emitter is None:
        ids = ([d['id'] for s in spec.values() for d in core.iter_recipes(s)]
               if app == 'freecad' else [d['id'] for d in core.iter_recipes(core.load_spec('alibre'))])
        return [dict(id=did, status='not_scripted', error='emitter pending') for did in dict.fromkeys(ids)]
    if app == 'freecad':
        module_spec = importlib.util.spec_from_file_location('freecad_recording', core.BUILDERS/'mock/freecad_fake.py')
        mock = importlib.util.module_from_spec(module_spec)
        module_spec.loader.exec_module(mock)
        rows = mock.record_source(emitter.emit(spec)['builders/dist/freecad/build_freecad.py'])
        if [row['id'] for row in rows] != list(emitter.capability(spec)):
            raise ValueError('FreeCAD mock coverage omitted or reordered designs')
        if any(row['status'] not in ('ok', 'not_scripted') or
               (row['status'] == 'not_scripted' and not row['error'].strip()) for row in rows):
            raise ValueError('FreeCAD mock execution failed')
        return rows
    with tempfile.TemporaryDirectory(prefix='coverage-creo-', dir=neutral_temp_root()) as folder:
        folder = Path(folder)
        outputs = emitter.emit()
        page = folder/'build_creo.html'
        page.write_text(outputs['builders/dist/creo/build_creo.html'], encoding='utf-8')
        scenario = folder/'scenario.json'
        scenario.write_text(json.dumps(dict(options=dict(useExisting=False),
                            recipes=outputs['builders/dist/creo/creo_recipes.creojs'])), encoding='utf-8')
        done = subprocess.run(['node', str(core.BUILDERS/'mock/creo_js.js'), str(page), str(scenario)],
                              check=True, capture_output=True, text=True)
        rows = json.loads(json.loads(done.stdout)['result']['results'])
    if [r['id'] for r in rows] != [d['id'] for d in emitter.designs()]:
        raise ValueError('Creo mock coverage omitted or reordered designs')
    if any(r['status'] not in ('ok', 'not_scripted') or
           (r['status'] == 'not_scripted' and not r['error'].strip()) for r in rows):
        raise ValueError('Creo mock execution failed: '+str(rows))
    return rows


def mock_results(app, spec):
    """Use the app contract tests' topology, dependencies and execution order.

    Inventor runs each design independently with seeded native dependencies;
    SolidWorks and Fusion run a full batch, preserving their dependency checks.
    A failed mock execution is a regression, never evidence of scripted support.
    """
    if app in ('freecad', 'creo', 'catia'):
        return additional_results(app, spec)
    emitter = core.load_emitter(app)
    if emitter is None:
        return [dict(id=d['id'], status='not_scripted', error='emitter pending')
                for d in core.iter_recipes(spec)]
    if app == 'nx':
        mock_spec = importlib.util.spec_from_file_location('nx_mock', core.BUILDERS/'mock/nx_api.py')
        mock = importlib.util.module_from_spec(mock_spec)
        mock_spec.loader.exec_module(mock)
        with tempfile.TemporaryDirectory(prefix='coverage-nx-', dir=neutral_temp_root()) as folder:
            rows = mock.run_source(emitter.emit(spec)['builders/dist/nx/FixtureBuilderNX.py'], folder,
                                   ident=dict(home=str(Path(folder) / 'mock-home'), roots=[],
                                              user='', names=[], windows=False, host=''))
        if any(row['status'] == 'failed' for row in rows):
            raise ValueError('NX mock execution failed')
        return rows
    mock_path = core.BUILDERS/'mock'/('fusion_api.py' if app == 'fusion' else app+'_com.py')
    module_spec = importlib.util.spec_from_file_location('coverage_mock_'+app, mock_path)
    mock = importlib.util.module_from_spec(module_spec)
    module_spec.loader.exec_module(mock)
    if app in ('solidedge', 'alibre'):
        with tempfile.TemporaryDirectory(prefix='coverage-solidedge-', dir=neutral_temp_root()) as folder:
            # Coverage certifies dispatch, not mock stand-in geometry.
            rows = mock.run([dict(d, expect={}) for d in emitter.designs(spec)], mock.Application(), folder)
        if any(r['status'] in ('failed', 'fail') for r in rows):
            raise ValueError(app+' mock plan failed: '+str(rows))
        return rows
    outputs = emitter.emit(spec)
    relative = ('fusion/FixtureBuilder/FixtureBuilder.py' if app == 'fusion'
                else f'{app}/build_{app}.py')
    source = outputs['builders/dist/'+relative]
    scope = {'__name__': 'fixture_coverage'}
    # Builders refuse an output folder inside the user's home (a privacy rule for volunteers), and TMPDIR may sit under
    # the home folder (it does on our build machines), so the mock runs write under a system temp folder.
    with tempfile.TemporaryDirectory(prefix='coverage-'+app+'-', dir=neutral_temp_root()) as folder:
        if app == 'fusion':
            api, application, _, _ = mock.make_api()
            scope['FIXTURE_OUTPUT'] = folder
            exec(compile(source, relative, 'exec'), scope)
            # The recording batch uses a synthetic account, so its lane path is
            # permitted without changing the generated volunteer privacy guard.
            scope['privacy_identity'] = lambda: dict(
                home=str(Path(neutral_temp_root()) / 'mock-home'), roots=[],
                user='', names=[], windows=False, host='')
            rows = scope['main'](application, api)
        elif app == 'solidworks':
            with patch.dict(sys.modules, mock.install_pywin32()):
                exec(compile(source, relative, 'exec'), scope)
                # Corner Relief is documented from revision 30 (SolidWorks 2022).
                application = mock.Application('30.0.0')
                mock.prepare_topology(scope, application)
                rows = scope['run'](application, folder)
        else:
            exec(compile(source, relative, 'exec'), scope)
            if app == 'onshape':
                # Like Fusion's recording batch, use a synthetic account when
                # the caller confines artifacts to its lane under the real home.
                scope['home_dir'] = lambda: str(Path(neutral_temp_root()) / 'mock-home')
                scope['user_names'] = lambda: []
                scope['account_folders'] = lambda: []
            rows = []
            for design in scope['DESIGNS']:
                application = mock.Application(design)
                directory = Path(folder)/design['id']
                directory.mkdir()
                # The builder always writes to a fresh folder; seed assembly dependencies into it.
                hook = types.SimpleNamespace(new_output_folder=scope['new_output_folder'])
                mock.prepare_design(application, design, directory, hook)
                scope['new_output_folder'] = hook.new_output_folder
                with contextlib.redirect_stdout(io.StringIO()):
                    rows.extend(scope['run'](application, directory, [design]))
    expected = emitter.design_ids(spec) if hasattr(emitter, 'design_ids') else [d['id'] for d in core.iter_recipes(spec)]
    if [row['id'] for row in rows] != expected:
        raise ValueError(f'{app}: mock coverage omitted or reordered designs')
    for row in rows:
        if row['status'] not in ('ok', 'not_scripted'):
            raise ValueError(f"{app} {row['id']}: mock execution {row['status']}: {row['error']}")
        if row['status'] == 'not_scripted' and not row['error'].strip():
            raise ValueError(f"{app} {row['id']}: missing not_scripted reason")
    return rows


def coverage_table(specs, results=None):
    results = results if results is not None else all_results(specs)
    lines = ['# Fixture builder coverage', '',
             'Generated by `python3 builders/gen/generate.py --coverage-only`.',
             'Scripted means a generated front end or (Solid Edge) its shared emitted COM call plan completed against its recording mock; real CAD execution is not verified.',
             'Inventor uses the contract tests’ seeded per-design dependencies; SolidWorks and Fusion run complete batches.', '',
             'SolidWorks coverage uses revision 30 (2022); older installations retain explicit API version gates.', '',
             'FreeCAD capability declarations alone are not execution evidence; incomplete recording APIs remain not yet.', '',
             '| App | Designs | Scripted | Not yet |', '|---|---:|---:|---:|']
    labels = dict(inventor='Inventor', solidworks='SolidWorks', fusion='Fusion', solidedge='Solid Edge', onshape='Onshape', alibre='Alibre Design', nx='NX', freecad='FreeCAD', creo='Creo', catia='CATIA')
    for app, rows in results.items():
        count = sum(row['status'] == 'ok' for row in rows.values())
        lines.append(f'| {labels[app]} | {len(rows)} | {count} | {len(rows)-count} |')
    lines += ['', '| Recipe | '+' | '.join(labels[app] for app in REPORT_APPS)+' |', '|---'*(len(REPORT_APPS)+1)+'|']
    for did in dict.fromkeys(did for rows in results.values() for did in rows):
        cells = []
        for app in REPORT_APPS:
            row = results[app].get(did)
            if row is None:
                cell = '—'
            elif app == 'creo' and did in ('P01a', 'P01b'):
                cell = 'scripted (unverified: first Creo run reports what failed)'
            elif row['status'] == 'ok':
                cell = 'scripted'
            else:
                reason = ' '.join(row['error'].split())
                if len(reason) > 120:
                    reason = reason[:117].rstrip()+'…'
                cell = 'not yet: '+reason
            cells.append(cell.replace('|', r'\|'))
        lines.append('| '+did+' | '+' | '.join(cells)+' |')
    return '\n'.join(lines)+'\n'
