#!/usr/bin/python3
"""Compile an entire VBA module by invoking only an appended inert probe."""
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import time
import uuid
import uno
from com.sun.star.beans import PropertyValue


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def main(started):
    source = Path(sys.argv[1]).resolve()
    text = source.read_text(encoding='utf-8')
    # Export metadata is not Basic source. Preserve newlines for diagnostics.
    text = re.sub(r'^Attribute [^\n]*', '', text, flags=re.M)
    # LO 7.4 misbinds mixed numeric and named labels (reports duplicate Fatal).
    # The grammar gate checks the untouched numbered source; strip only numeric
    # diagnostic labels for this independent Basic compiler.
    text = re.sub(r'^\d+ +', '', text, flags=re.M)
    # Only the CAD type names are replaced. Strings/comments/other code survive.
    spans = re.split(r'("(?:[^"\n]|"")*"|\'[^\n]*)', text)
    for i in range(0, len(spans), 2):
        spans[i] = re.sub(r'\b(As|Is)\s+SldWorks\.\w+', r'\1 Object', spans[i], flags=re.I)
    text = ''.join(spans)
    probe = 'CICompileProbe' + uuid.uuid4().hex
    sentinel = uuid.uuid4().hex
    text = text.replace('Option Explicit', 'Option Explicit\nPrivate Application As Object', 1)
    text = 'Option VBASupport 1\n' + text + (
        f'\nPublic Function {probe}() As String\n'
        f'    {probe} = "{sentinel}"\nEnd Function\n')
    with tempfile.TemporaryDirectory(prefix='fixture-lo-', dir=os.environ.get('TMPDIR')) as work:
        # UNO named pipe is private to this process; no exposed TCP listener.
        pipe = 'fixture_' + uuid.uuid4().hex
        process = subprocess.Popen([
            'soffice', '--headless', '--nologo', '--nodefault', '--nofirststartwizard', '--norestore',
            '-env:UserInstallation=' + Path(work).as_uri(),
            f'--accept=pipe,name={pipe};urp;StarOffice.ComponentContext',
        ], stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
        doc = None
        try:
            local = uno.getComponentContext()
            resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
            deadline = time.monotonic() + 30
            while True:
                try:
                    context = resolver.resolve(f'uno:pipe,name={pipe};urp;StarOffice.ComponentContext')
                    break
                except Exception:
                    if process.poll() is not None or time.monotonic() > deadline:
                        raise RuntimeError('soffice did not start')
                    time.sleep(.1)
            desktop = context.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', context)
            doc = desktop.loadComponentFromURL('private:factory/swriter', '_blank', 0,
                (prop('Hidden', True), prop('MacroExecutionMode', 4)))
            libraries = doc.BasicLibraries
            if not libraries.hasByName('Standard'):
                libraries.createLibrary('Standard')
            libraries.getByName('Standard').insertByName('FixtureBuilder', text)
            # Resolving/invoking this method forces compilation of the WHOLE module.
            # No builder procedure is run. A void result is a failure too: Basic
            # can swallow a compile error rather than propagate a UNO exception.
            script = doc.getScriptProvider().getScript(
                f'vnd.sun.star.script:Standard.FixtureBuilder.{probe}?language=Basic&location=document')
            started[0] = True  # from here on, a failure is about the compiled module
            result, _, _ = script.invoke((), (), ())
            if result != sentinel:
                raise RuntimeError(f'Basic compilation/probe failed: expected sentinel, got {result!r}')
            print('PASS LibreOffice Basic compile (Option VBASupport 1):', source)
        finally:
            if doc is not None:
                try:
                    doc.close(True)
                except Exception:
                    pass  # never let teardown mask (or invent) the real result
            process.terminate()
            try:
                process.communicate(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.communicate()


ATTEMPTS = 3
# UNO-bridge failures of a just-started LibreOffice 7.4, raised while wiring or invoking the script:
# the corereflection race ("illegal object given!", stoc crefl.cxx) and the office process going away
# mid-call ("Binary URP bridge disposed during call", binaryurp bridge.cxx; a DisposedException).
# They are infrastructure errors, never Basic diagnostics (those name a Basic error and line). A real
# crash on one input still fails after ATTEMPTS tries.
INFRA_ERRORS = ('illegal object given', 'Binary URP bridge disposed')


def infrastructure_failure(error, started):
    text = str(error)
    return (not started or type(error).__name__ == 'DisposedException'
            or any(marker in text for marker in INFRA_ERRORS))


if __name__ == '__main__':
    # A headless soffice sometimes fails while starting or wiring UNO, or with "illegal object given!
    # at stoc/source/corereflection/crefl.cxx:363" or "Binary URP bridge disposed during call" even once the
    # probe is invoked (seen 3 times in 12 CI runs),
    # before any verdict on our module. Only those are retried, each in a fresh profile and office. A
    # compile error or wrong sentinel after the probe started fails at once, so the negative controls
    # (Dim close, malformed procedure) still fail.
    for attempt in range(1, ATTEMPTS + 1):
        started = [False]
        try:
            main(started)
            break
        except Exception as error:
            if attempt == ATTEMPTS or not infrastructure_failure(error, started[0]):
                print('FAIL LibreOffice Basic compile:', error, file=sys.stderr)
                sys.exit(1)
            print(f'retry LibreOffice ({attempt}/{ATTEMPTS}): {error}', file=sys.stderr)
            time.sleep(2)
