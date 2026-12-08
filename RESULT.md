PR: https://github.com/cadmpeg/cadmpeg/pull/3076 (draft, from the fork branch api-burn/sw-walk-parabola).

Proved (by hand, from the decompressed stream bytes of corpus/sldprt/Pair4/sketch_parabola.SLDPRT): the walk stopped after a line record whose gap to the next record leads with 6 zero bytes, not 10; the next record is a parabola; the zero run after it is 14 bytes before the dimension count. The code and spec now follow those readings.

Not proved: no build, test, clippy or fmt has run. Cargo is blocked on this host and buildq refuses this worktree path. CI on the PR is at action_required (fork run, needs a maintainer to approve; we do not approve it). The walk past the trailer (11 dimensions) is untraced. The meaning of the two f64 values and of the 14-zero split (10-byte ending present) is a guess that fits the bytes.

Left: get CI approved and read its result; run cargo fmt; fix any sldprt test failure; the DCO check may need a sign-off.
