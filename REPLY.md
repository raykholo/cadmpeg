The output check now uses each feature's delta body records. It adds resolved-state bodies only when held-body evidence assigns Role::Result to that feature. An inherited body thus gives no output credit to a later feature.

The synthetic tests beside omissions.rs cover the three inputs:

- inherited_body_does_not_credit_later_dressup_features checks an unchanged sole body after a fillet, chamfer, and hole. Each pair receives feature.output-not-stated with the specified note text.
- sole_body_result_keeps_resolved_state_credit checks Role::Result credit for an inherited sole body.
- delta_body_keeps_feature_credit checks credit when the feature's delta contains the body.
