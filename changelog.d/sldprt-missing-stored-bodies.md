### Fixed

- Transfer the untouched imported bodies of a SolidWorks part whose `LocalBodies` entries state a body count. The state flag of such an entry follows the count.
- Compare the state flag of an imported SolidWorks body with its stored body and face identities, and withhold a body where they disagree.
- Report `geometry.imported-bodies-not-transferred` for each imported SolidWorks body that is not transferred and is not known to be replaced, also where the entry framing is not read.
- Report the count of stored face-bearing SolidWorks body identities that have no transferred body in a decoded partition site.
- Bind the imported bodies of a SolidWorks part to their Imported feature through the stored feature name.
