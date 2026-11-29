# NX Fixture Builder

Please use a licensed copy.

Download [FixtureBuilderNX.py](https://fixtures.dutchmancad.xyz/builders/nx/FixtureBuilderNX.py). In NX choose File > Execute > NX Open (Ctrl+U), select the Python journal, and run it once. Allow about 2–5 minutes. No extra Python packages are needed. This first version has been tested with a mock only; please note your NX release when returning results. NX (any listed release; note which). No release is refused.

The journal makes P01a/b, P13a/b and P16a as separate millimeter parts with fixed rectangle or circle sketches and positive distance extrusions. All other shared P, S and A twins appear as not_scripted with a reason; no approximate replacement features are made. It measures actual solid volume and bounding box (minimum XYZ followed by maximum XYZ). Fixing sketch geometry preserves size but does not add editable dimensional constraints.

Set FIXTURE_OUTPUT to a neutral output parent folder outside your home directory if needed. Windows defaults to C:\Users\Public\FixtureOut; Linux defaults to /var/tmp/FixtureOut. Each execution atomically creates FixtureBuilderNX-NX-<builder version>, then -2, -3 on collision. It never reuses an existing run folder. For unattended execution set FIXTURE_UNATTENDED=1 and launch the journal using your NX installation's journal runner; it shows no prompts in either mode.

Send back only the zip beside the run folder, whose name includes the NX release. It contains the scanned .prt and AP214 .stp files, results.json and the run log. Leave your other files private.

NX may store your account and machine in internal saved-by history. The journal sets neutral Author and Company attributes, but cannot promise to reset internal history. Every output is scanned with the shared privacy byte scanner, including compressed streams and UTF-16. A match or unreadable file is moved into a sibling -private folder, preserved there, and excluded from the zip. The matching field kind is logged, never its value. Those recipes are failed with privacy hold. Do not send the -private folder. Internal NX encodings are not fully documented; please inspect files before sharing. Unexpected NX failures are recorded with generic messages so local paths cannot enter the log.

The generated source is maintained in builders/gen/emit_nx.py and nx_runtime.py. Regenerate with python3 builders/gen/generate.py.
