# CATIA V5 first-run builder

Download FixtureBuilder.CATScript and run it with Tools → Macro → Macros in CATIA V5. Choose an existing empty output folder. No network service or extra Python installation is needed. Review the files before sharing them.

This is an unverified first-run prototype: P01a and P01b are attempted independently, with sketches and pads, volume, body count, face count and vertex bounding-box checks. Native CATPart files are saved only after checks pass. All other recipes are reported as not_scripted with reasons. No STEP or zip export is supplied yet.

results.json records each recipe's ok/failed/not_scripted status, failing call and error text. Send that report with any successful parts; it contains recipe ids and API error text, which you should review for private details. Failures continue to the next recipe. Do not run against an existing document: each attempt creates and closes its own Part.

There is no CATIA host available for validation. SPA measurement units, topology search and selection references are guarded but unverified. Coverage deliberately remains not yet until execution evidence exists. Pockets, shafts, holes, fillets and chamfers still need implementations and verified selection/read-back, as do the remaining advanced recipes.
