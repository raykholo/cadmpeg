#!/usr/bin/env python3
"""pack_exe.py <FixtureBuilder-SolidEdge.exe>: write builders/dist/solidedge/FixtureBuilder-SolidEdge.zip, the download
volunteers get: the exe (built on Windows by compile_exe.ps1) and RUN-ME-FIRST.txt. The portal serves .zip, not .exe.
Deterministic: fixed entry times and order, so the same exe gives the same zip."""
import sys,zipfile
from pathlib import Path
ROOT=Path(__file__).resolve().parents[2]
RUN_ME_FIRST='''Solid Edge Fixture Builder: run it inside Solid Edge (no PowerShell, no terminal, no admin rights)

1. Extract this zip (right-click > Extract All...). Keep FixtureBuilder-SolidEdge.exe anywhere, Downloads is fine.
2. Start Solid Edge 2026. Save and close your own documents first: the builder opens and closes its own
   documents in this window.
3. In Solid Edge: Tools tab > Macros group > Run Macro. Pick FixtureBuilder-SolidEdge.exe and click Open.
   The program is not code-signed. If Windows shows "Windows protected your PC", click More info, then
   Run anyway. If it asks whether to run a downloaded program, choose Run.
4. A box asks how to run:
     Yes    = build every recipe (about 15 minutes on a fast PC, longer in a virtual machine)
     No     = build in short parts of about 20 recipes (about 5 minutes each); it asks which part and offers the next one
     Cancel = stop
   Use parts on a virtual machine that resets when it goes down: each part has its own folder and zip.
5. Leave Solid Edge alone while it builds. The last box says "Attach this file in the DM:" and shows the zip
   on your Desktop (it is also selected in Explorer).
6. Attach that zip in your Discord direct message to Dutchy. With parts: send each part's zip, then run the
   next part (step 3 again).

Optional executable arguments (skip this section when using the steps above)
Start Solid Edge and save and close your own documents first. Open Command Prompt in the folder containing
this exe, or add arguments after the exe path in a Windows shortcut's Target. Examples below use Command Prompt.

--part <k>: build only numbered part k (starting at 1), in its own folder and zip.
  FixtureBuilder-SolidEdge.exe --part 3
--part-size <n>: approximate recipes per part (default 20); variant families stay together, so parts can be larger.
Keep the same size across runs so the part numbers select the same recipes.
  FixtureBuilder-SolidEdge.exe --part-size 10
--whole: build every recipe in one run without asking which part. Choose either a numbered part or a whole run.
  FixtureBuilder-SolidEdge.exe --whole
--unattended: no questions, template pickers or message boxes; print the outcome and leave the zip in the output
location without copying to the Desktop or opening Explorer. With no part selection, build every recipe.
Solid Edge must already be running.
  FixtureBuilder-SolidEdge.exe --unattended
--output <folder>: choose the output parent (default C:\\Users\\Public\\FixtureOut), not the final run folder.
Quote paths containing spaces. If the location could expose your identity, build in the neutral default folder
and copy the finished zip to the chosen folder.
  FixtureBuilder-SolidEdge.exe --output "C:\\Users\\Public\\Fixture Output"

--visible-for-representations is not implemented in this executable; passing it has no effect. For view
representations, start Solid Edge with its window visible before running the builder. Example (after starting
Solid Edge visibly):
  FixtureBuilder-SolidEdge.exe

If something is missing (a template, a licence for sheet metal or assemblies), the builder says so before it
builds anything, with what to do. If a box does not tell you what to do, send a screenshot of it to Dutchy.
Your user and computer names are kept out of the zip and the log.
'''.replace('\n','\r\n')
def pack(exe,out=ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.zip'):
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED,compresslevel=9) as z:
        for name,data in (('FixtureBuilder-SolidEdge/RUN-ME-FIRST.txt',RUN_ME_FIRST.encode('utf-8')),('FixtureBuilder-SolidEdge/FixtureBuilder-SolidEdge.exe',Path(exe).read_bytes())):
            info=zipfile.ZipInfo(name,date_time=(2026,1,1,0,0,0));info.compress_type=zipfile.ZIP_DEFLATED;info.external_attr=0o644<<16
            z.writestr(info,data)
    return out
if __name__=='__main__':print(pack(sys.argv[1]))
