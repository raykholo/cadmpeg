# Dutchman cadmpeg fork

This branch carries cadmpeg 0.7.7 plus changes that Dutchman needs until upstream includes them. When an upstream merge contains a carried change, it drops out of this list on the next update. The goal is zero carried changes.

| Carried change | Upstream | Owner |
| --- | --- | --- |
| Solid Edge patterns, assemblies and assembly relations (merged at c57280ab4a, which also brings cadmpeg main up to d3f944d6a4) | #2055, #2056, #2558 (open) | cadmpeg solid edge |

History: the first version of this branch carried 8 commits backported from the old fork pin; they did not compile against 0.7.7's IR and were removed in favor of the current upstream stack. The Inventor result-slot backports were dropped earlier: upstream #2712 removed the validator they corrected.
