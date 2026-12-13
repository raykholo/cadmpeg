"""Generate app front ends and the shared coverage matrix. No CAD imports."""
from __future__ import annotations
import argparse
import io
from pathlib import Path
import sys
import zipfile
try:
    from . import core
except ImportError:
    import core


def fusion_archive(outputs):
    """Package only emitted script files, with stable names, metadata and bytes."""
    buffer = io.BytesIO()
    prefix = 'builders/dist/fusion/'
    with zipfile.ZipFile(buffer, 'w', compression=zipfile.ZIP_STORED) as archive:
        for relative, content in sorted(outputs.items()):
            if relative.startswith(prefix+'FixtureBuilder/'):
                info = zipfile.ZipInfo(relative.removeprefix(prefix), (1980, 1, 1, 0, 0, 0))
                info.create_system = 3
                info.external_attr = 0o100644 << 16
                archive.writestr(info, content.encode('utf-8'))
    return buffer.getvalue()


def output_locations():
    """Generated file and directory roots, shared with merge tooling."""
    return core.BUILDERS / "COVERAGE.md", core.BUILDERS / "dist"


def generate(output_dir=None, coverage_only=False):
    specs = core.load_specs()
    written = []
    coverage_markdown, default_destination = output_locations()
    destination = Path(output_dir or default_destination).resolve()
    coverage = destination/'coverage.json'
    if coverage_only:
        core.write_coverage(path=coverage_markdown, specs=specs, json_path=coverage, capability_dir=destination)
        return [coverage] + [destination/app/'capability.json' for app in core.APPS + ('creo',)]
    for app, spec in specs.items():
        emitter = core.load_emitter(app)
        if emitter is None:
            print(f'warning: {app} emitter pending; skipped', file=sys.stderr)
            continue
        outputs = emitter.emit(spec)
        if app == 'solidworks':
            launcher = core.load_emitter('solidworks_launcher')
            outputs = {**outputs, **launcher.emit(outputs['builders/dist/solidworks/FixtureBuilder.bas'], emitter.BUILDER_VERSION)}
            # The optional drawings package (FixtureDrawings.bas and its Python twin) carries the same version.
            outputs = {**outputs, **core.load_emitter('solidworks_drawings').emit(spec)}
        for relative, content in outputs.items():
            path = Path(relative)
            # Existing emitters return repo-relative paths; also accept dist-relative.
            if path.parts[:2] == ('builders', 'dist'):
                path = Path(*path.parts[2:])
            target = (destination/path).resolve()
            if path.is_absolute() or not target.is_relative_to(destination) or target == destination:
                raise ValueError('unsafe emitter output path: '+relative)
            if not isinstance(content, str):
                raise ValueError('emitter output must be text: '+relative)
            target.parent.mkdir(parents=True, exist_ok=True)
            # Bytes, not write_text: latest.json's sha256 is of exactly these bytes (no newline translation).
            target.write_bytes(content.encode('utf-8'))
            written.append(target)
        guide = destination/app/'README.md'
        guide.write_bytes((core.BUILDERS/'docs'/(app+'.md')).read_bytes())
        written.append(guide)
        if app == 'fusion':
            archive = destination/app/'FixtureBuilder.zip'
            archive.write_bytes(fusion_archive(outputs))
            written.append(archive)
    # FreeCAD has no spec of its own: it is built from the Inventor and Fusion specs by a capability table.
    freecad = core.load_emitter('freecad')
    for relative, content in freecad.emit(specs).items():
        target = (destination/Path(relative).relative_to('builders/dist')).resolve()
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content.encode('utf-8'))
        written.append(target)
    guide = destination/'freecad'/'README.md'
    guide.write_bytes((core.BUILDERS/'docs'/'freecad.md').read_bytes())
    written.append(guide)
    catia = core.load_emitter('catia')
    for relative, content in {**catia.emit(), **core.load_emitter("catia_3dx").emit()}.items():
        target = destination/Path(relative).relative_to('builders/dist')
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content.encode('utf-8'))
        written.append(target)
    guide = destination/'catia'/'README.md'
    guide.write_bytes((core.BUILDERS/'docs'/'catia.md').read_bytes())
    written.append(guide)
    # Creo has no spec yet: only its probe and guide are published.
    creo = core.load_emitter('creo')
    for relative, content in creo.emit().items():
        target = (destination/Path(relative).relative_to('builders/dist')).resolve()
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content.encode('utf-8'))
        written.append(target)
    guide = destination/'creo'/'README.md'
    guide.write_bytes((core.BUILDERS/'docs'/'creo.md').read_bytes())
    written.append(guide)
    # Publish the macro kit unchanged from its reviewed source files.
    kit = destination/'solidworks-cam'
    kit.mkdir(parents=True, exist_ok=True)
    for name in ('FixtureBuilder-CAM.bas', 'CamApiProbe.bas', 'RUN-ME-FIRST.txt',
                 'controlled-pairs.json', 'SPEC.md', 'API-COVERAGE.md'):
        target = kit/name
        target.write_bytes((core.BUILDERS/'drafts'/'solidworks-cam'/name).read_bytes())
        written.append(target)
    guide = kit/'README.md'
    guide.write_bytes((core.BUILDERS/'docs'/'solidworks-cam.md').read_bytes())
    written.append(guide)
    core.write_coverage(path=coverage_markdown, specs=specs, json_path=coverage, capability_dir=destination)
    written.append(coverage)
    written += [destination/app/'capability.json' for app in core.APPS + ('creo',)]
    written.append(destination/'freecad'/'capability.json')
    return written


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output-dir', type=Path, help='override builders/dist')
    parser.add_argument('--coverage-only', action='store_true')
    args = parser.parse_args(argv)
    outputs = generate(args.output_dir, args.coverage_only)
    print(f'Validated all specs; wrote coverage and {len(outputs)} generated files.')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
