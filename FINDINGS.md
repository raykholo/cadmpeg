<!-- SPDX-License-Identifier: CC-BY-4.0 -->

# F3D unclassified face census

The census of all 137 F3D/F3Z files under `corpus/` found zero
`topology.shell-omitted-unclassified-face` losses. All files converted to
CADIR and STEP with exit code 0. `cadmpeg check` on each CADIR decode
returned exit code 0. No current face had an unknown surface carrier or
unclassified loops.

The census used revision `d0e427b37af8f4ef1879f222bb6baca9fd31a31d`.
The STEP-enabled CLI was built from that revision with features `f3d,step`.
Each conversion used `--full-decode`; each input had a separate 600-second
timeout. The earlier baseline census used the supplied main CLI.

`ShellOmittedUnclassifiedFace` is a STEP writer loss. `emit_shell` in
`crates/cadmpeg-codec-step/src/export.rs` selects it when `emit_face`
returns no entity and the face loops are neither partial nor classified.
The loss alone does not identify an unknown native surface kind.

No decoder or layout change is established by this census. A layout change
waits on an exact reproducing file or recipe that charges this loss. No
such file or recipe was identified. Selecting a native surface kind without
that input would have no measured basis.

The requested rustfmt, clippy, and F3D library gates did not run. Buildq
refused the public gate job and required draft pull request CI.
