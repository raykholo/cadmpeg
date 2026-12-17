### XX-TBD. Rollback positions outside the partition-mark join

**Question.** Which stored record places the rollback bar when the partition's current mark has no feature holder, follows the last feature mark, or leaves an intervening feature without a mark?

**Known.** The partition deltas transmit stores a PARTITION node whose `current_pmark` points to the current PMARK. A feature's `moPMarkRecord_c` head stores its mark identifier, form and form word. The configuration object stream declares the class token used in `ResolvedFeatures`. The enclosing named object supplies the feature holder. These records determine a position only when the current mark joins to a holder and the later records and timeline members agree. An unrecorded feature between that holder and the first unsuppressed unbuilt feature leaves two possible bar positions. A valid head and a known mark do not supply an absent holder. The head layout is in `sldprt.md` §3.4 and `docs/layouts/sldprt.toml`, record `pmark_record_head`.

**Need.** Save one feature tree with the bar before and after a sketch that sets no mark, at the end, and before a body feature. Repeat each save across save versions. Compare the configuration object stream, `ResolvedFeatures`, partition current mark and named-object ownership. Repeat with a suppressed feature next to the bar. Establish a field that changes with the bar independently of the current partition state.

**Note.** Retain the native records and `history.rollback-unread` when this join does not determine a position. Keep every decoded feature and stored evaluation.
