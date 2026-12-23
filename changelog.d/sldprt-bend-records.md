### Fixed

- State a SolidWorks bend that a base flange, a mitered flange, an edge flange, a hem, a sketched bend, a Convert to Sheet Metal, or a body copy makes as a record of that step's bend, with the marker `bend_record` and the owner's feature in the source setting `sldprt:bend_owner`, so a consumer that replays the history builds nothing for it.
- State each flattened bend of a SolidWorks flat pattern as a record of the bend that it flattens, with the bend's feature in the source setting `sldprt:flattened_bend`. It does not change the folded body.
