# OpenSCAD fixtures

These 191 public fixtures are purpose-made from CAD Fixture Recipes and dedicated
to the public domain under CC0 1.0
(https://creativecommons.org/publicdomain/zero/1.0/). OpenSCAD is used only as a tool;
no OpenSCAD source or third-party designs are included. Dimensions are millimeters,
volumes cubic millimeters, and angles degrees. Each standalone source exposes its
recipe dimensions and a named `$fn` parameter.

```sh
# The flatpak has its own private /tmp, so point TMPDIR at a folder it can see.
mkdir -p "$HOME/tmp-openscad"
OPENSCAD='flatpak run org.openscad.OpenSCAD' TMPDIR="$HOME/tmp-openscad" python builders/openscad/verify.py
python -m unittest builders.tests.test_openscad
```

The standard-library verifier respects TMPDIR and handles both ASCII and binary
STL. For every file it renders the default source, then the manifest's edit using
`-D param=value`. It measures volume with signed tetrahedra, prints a table row for
each rendering, and writes `verify-report.json` beside this guide. Rendering errors,
missing sources, and failed base or edit checks cause exit 1. Bounding coordinates
must agree within 0.001 mm. Curved solids allow 0.5% volume error for tessellation;
straight solids allow 0.0001% for floating point export and rounded reference values.

`expected.json` follows schema 1: `schema`, `units`, and a sorted `files` map.
Each entry has recipe/twin/revision, source filename, volume and provenance,
bounding min/max, every top-level parameter's evaluated default value, circle
resolution (null for straight solids), curvature status, and an exact analytic
expectation for a length edit. Parameter expressions remain expressions in the
sources; dependency definitions precede their uses. Edits change a real solid
length, rather than rescaling tessellation or moving the model to evade testing.

The sources use CSG equivalents for plain solids, including patterns, profile
selection, shell cavities, chamfers, sketch corner rounds, and sweeps made from
cylinders and a quarter torus. N-family analytic curves are sampled at high
resolution; B-spline poles/knots come only from the public recipe spec. These files
do not recreate another application's feature tree. Native-only states, assemblies,
sheet metal, drawings, CAM and true edge fillets are individually accounted for in
`NOT-EXPRESSIBLE.md`. Its 290 exclusions describe the native requirement or missing
kernel definition, not a claim that a similar silhouette cannot be approximated.

Regenerate with `python builders/openscad/exact_values.py` (or `generate.py`). Base
volumes and bounding boxes are exact closed-form values from `analytic.py` and
`additions.py` (`volume_source` `exact`; `derived` where `expect.json` has none;
`expect.json-rounded` is reserved for a fixture with no closed form and currently
unused). The generator checks each against the rounded `expect.json` reference (0.005
mm3 volume, 0.0005 mm bbox) and refuses to publish on any disagreement. N33b follows the booklet's
right center at x = -8: the left center is -16, giving x bounds -18 to -6; the older
machine-readable N spec's mirrored placement is not used.

Round 1 rendering on OpenSCAD 2021.01 passed 60 of the initial 61 files. O07a failed;
its dependency named `len` has been replaced with an explicitly ordered `length`
parameter (80), width (80), height (40), and thickness (10). Its edit sets length
to 81 and checks the exact cubic response. No OpenSCAD execution has been performed
in this lane; the expanded distribution and edits require rendering on the lead's
OpenSCAD machine.

## Derived references

Base volumes derived from recipe dimensions because expect.json has no volume (the
other 176 are exact analytic values checked against expect.json's rounding):
F32a, F33a, F33b, F34a, F35a, F35b, F35c, O03a, X11a, X11b, X12a, X12b, X12c,
X13a, X13b. Every edit volume
and bbox is derived analytically.

Base bounds derived where expect.json has no complete bbox:
F02a, F02b, F06b, F14c, F15a, F15b, F15f, F32a, F33a, F33b, F34a, F35a, F35b,
F35c, O04a, P02b, P10a, P10b, P12a, P12b, P16a, X11a, X11b, X12a, X12b,
X12c, X13a, X13b. F14c takes the permitted negative-Y extrusion direction;
F15's one-sided sweeps take the permitted positive rotation about Z.
