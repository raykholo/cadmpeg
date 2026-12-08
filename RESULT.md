# RESULT — cadmpeg-sldprt-3 lane

PR: not opened yet. The lane runner publishes the draft PR from COMMIT_MSG.txt and LANE-PR-BODY.md (fork branch api-burn/cadmpeg-sldprt-3).

## Item

GC-49 "Signs of the cone half-angle fields" (position 14 in sldprt-open-items.md; 14 mod 4 = 2).

Items skipped before it in this lane (positions 2, 6, 10):
- BC-08 (complete identity in single-face selections), GC-04 (offset-surface admission) and GC-10 (normal sense of non-compact surface carriers) depend on native field meanings. The current corpus does not show these meanings, and the surface marker's meaning changes with loop linking. No reading is clearly the most likely one, so a synthetic test cannot settle them.
- No open PR claims any of the lane's items (checked the titles and bodies of the open sldprt PRs).

## What changed and what is shown

- A CONE node with a negative sin or cos field now decodes to a cone (stored frame and radius, half-angle atan2(sin*sgn(cos), |cos|), slope sin/cos) instead of being dropped. New loss `sldprt:geometry.cone-half-angle-sign-assumed` replaces `...-sign-unresolved`.
- Synthetic unit test `a_cone_node_with_a_negative_half_angle_field_reads_the_signed_slope_with_a_loss` covers all three sign pairs.
- The policy scripts pass: check-source-policy, check-codec-facade, check-doc-anchors, preflight_open_items and preflight_spec_wording. cargo fmt --check is clean.

## Not run

- cargo check/test/clippy: cargo is blocked on this host, and buildq refuses this worktree ("not a worktree under ~/Documents/GitHub"). The PR's GitHub CI must compile and run the test.

## Left

- GC-49 stays open: only a stored part with a negative field can choose between this reading and the cos-on-axis reading (the two readings differ in natural normal when cos < 0).
- Next lane items: CM-02 (18), CM-14 (22), CM-18 (26), AL-06 (30).
