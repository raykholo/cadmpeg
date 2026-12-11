# STEP patch diagnosis

Side: undetermined. The installed converter does not reproduce the stated eight-body case. No codec change is justified by this run.

The private input stayed on aurora. Returned data contains counts and structure only. The installed commands report cadmpeg 0.6.1 and solidcraft-cli 0.61.0.

| Measure | Installed converter | After change |
| --- | ---: | ---: |
| STEP manifold solids | 2 | Unmeasured |
| Rational B-spline surfaces | 2 | Unmeasured |
| Imported bodies | 3 | Unmeasured |
| Closed imported bodies | 1 | Unmeasured |
| Imported faces per body | 102, 1, 24 | Unmeasured |
| Dropped blend faces | Undetermined | Unmeasured |

The two rational surfaces have degrees (1, 2), weights present, and faces #5571 and #5992. Both have u endpoint multiplicities (2, 2). Their v endpoint multiplicities are 3 and their interior multiplicities are 2. They are segmented surfaces, rather than four single Bezier patches.

The import warning identifies face #3805 as an open surface of revolution with one bound. It also reports 204 edges against same_sense, 85 faces with loop orientation against same_sense, and an inward shell. The warning truncates 13 additional messages. The evaluation JSON exposes the same shortened timeline warning; it has no separate diagnostic collection.

The STEP writer in `crates/cadmpeg-codec-step/src/geometry.rs` emits rational surfaces as complex B-spline instances with a weight grid. This source check does not establish the validity of the four reported patches. Their identity and structure remain unconfirmed.

The lane converter build is queued as buildq job `1797026834.634737-a6b4e52d`. Command: `cargo build -q -p cadmpeg --no-default-features --features sldprt,step`, with the private input declared through `--needs`. Its exit result is pending. The lane instructions require completion without waiting for a build slot.

Remaining work: use the rebuilt converter on aurora; identify the four dropped faces; check their entity rules, knots, weights, and boundaries; select the defect owner; then implement and test the applicable branch of the brief. No synthetic reproducer, before/after measurement, changelog, specification change, or SolidCraft report is complete.
