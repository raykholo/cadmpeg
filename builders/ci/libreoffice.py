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


def main():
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
            result, _, _ = script.invoke((), (), ())
            if result != sentinel:
                raise RuntimeError(f'Basic compilation/probe failed: expected sentinel, got {result!r}')
            print('PASS LibreOffice Basic compile (Option VBASupport 1):', source)
        finally:
            if doc is not None:
                doc.close(True)
            process.terminate()
            try:
                process.communicate(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.communicate()


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        print('FAIL LibreOffice Basic compile:', error, file=sys.stderr)
        sys.exit(1)
