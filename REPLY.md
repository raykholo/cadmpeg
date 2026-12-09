geometry.rs:438-506: Added the later-curve boundary flag to both 13-element flag arrays and its selection count to `assumptions()`. The successful-selection test checks the assumption count and the inferred result from `assuming()`.

profile_select.rs:6240-6252: The shared boundary resolver tries arc bridges before later-curve boundaries. The closing-arc test checks `feature.profile-arc-bridge-assumed` and excludes `feature.profile-later-curve-boundary-assumed`. DR-1076 states this precedence.
