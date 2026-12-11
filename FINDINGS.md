# Fusion edge endpoint checks

The prebuilt main CLI at revision `2e57cad495` passes all 137 Fusion
files under `corpus/`. Each file was converted with `--full-decode` to
CADIR, then checked with `cadmpeg check --json`. Each conversion and check
returned exit 0. The census found no
`geometry_consistency.edge-curve-endpoints-miss-edge-vertex` failure.

The failure table by curve kind and endpoint miss is empty. No decoder
change or synthetic regression test follows from this result.

The shared ASM decoder converts `straight` edge parameters to millimetres
in `crates/cadmpeg-asm/src/brep/emit.rs`. It multiplies each parameter by
the direction magnitude, the optional explicit parameter scale, and
`LEN_TO_MM`. The synthetic test
`straight_parameter_scale_multiplies_direction_length_by_the_explicit_scale`
already checks direction magnitude and explicit scale separately.

A fix requires a CAD file that produces the reported endpoint failure,
or a synthetic record sequence that produces it. The task supplies no
exact failing recipe identifier or file path. An exact reproducer cannot
be named from the passing corpus census. No parameter or unit change is
supported by these results.
