"""Coverage from generated Python execution against the recording app mocks."""
from __future__ import annotations
import contextlib
import importlib.util
import io
import os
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
    """A system temp folder outside the user's home: /var/tmp or /tmp, else the platform default."""
    home = os.path.realpath(os.path.expanduser('~'))
    for candidate in ('/var/tmp', '/tmp', tempfile.gettempdir()):
        real = os.path.realpath(candidate)
        if os.path.isdir(real) and os.access(real, os.W_OK) and not (real + os.sep).startswith(home + os.sep):
            return real
    return None


def mock_results(app, spec):
    """Use the app contract tests' topology, dependencies and execution order.

    Inventor runs each design independently with seeded native dependencies;
    SolidWorks and Fusion run a full batch, preserving their dependency checks.
    A failed mock execution is a regression, never evidence of scripted support.
    """
    emitter = core.load_emitter(app)
    if emitter is None:
        return [dict(id=d['id'], status='not_scripted', error='emitter pending')
                for d in core.iter_recipes(spec)]
    if app == 'nx':
        mock_spec = importlib.util.spec_from_file_location('nx_mock', core.BUILDERS/'mock/nx_api.py')
        mock = importlib.util.module_from_spec(mock_spec)
        mock_spec.loader.exec_module(mock)
        with tempfile.TemporaryDirectory(prefix='coverage-nx-', dir=neutral_temp_root()) as folder:
            rows = mock.run_source(emitter.emit(spec)['builders/dist/nx/FixtureBuilderNX.py'], folder)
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
            rows = scope['main'](application, api)
        elif app == 'solidworks':
            with patch.dict(sys.modules, mock.install_pywin32()):
                exec(compile(source, relative, 'exec'), scope)
                application = mock.Application()
                mock.prepare_topology(scope, application)
                rows = scope['run'](application, folder)
        else:
            exec(compile(source, relative, 'exec'), scope)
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
    results = results if results is not None else {app: {row['id']: row for row in mock_results(app, specs[app])} for app in core.APPS}
    lines = ['# Fixture builder coverage', '',
             'Generated by `python3 builders/gen/generate.py --coverage-only`.',
             'Scripted means a generated front end or (Solid Edge) its shared emitted COM call plan completed against its recording mock; real CAD execution is not verified.',
             'Inventor uses the contract tests’ seeded per-design dependencies; SolidWorks and Fusion run complete batches.', '',
             '| App | Designs | Scripted | Not yet |', '|---|---:|---:|---:|']
    labels = dict(inventor='Inventor', solidworks='SolidWorks', fusion='Fusion', solidedge='Solid Edge', onshape='Onshape', alibre='Alibre Design', nx='NX')
    for app, rows in results.items():
        count = sum(row['status'] == 'ok' for row in rows.values())
        lines.append(f'| {labels[app]} | {len(rows)} | {count} | {len(rows)-count} |')
    lines += ['', '| Recipe | '+' | '.join(labels[app] for app in core.APPS)+' |', '|---'*(len(core.APPS)+1)+'|']
    for did in dict.fromkeys(did for rows in results.values() for did in rows):
        cells = []
        for app in core.APPS:
            row = results[app].get(did)
            if row is None:
                cell = '—'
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
