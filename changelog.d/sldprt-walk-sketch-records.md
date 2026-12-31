### Fixed

- Count the empty face list behind the thickness of a shell in SolidWorks parts before version 10000, so the archive walk reads the sketch texts and references after it.
- Read a class tag past index 32,766 in a SolidWorks part whose archive walk passed uncounted objects, as the walk reads a short class tag, and name a sketch handle class by the tag of another handle of that class.
- Read the lists of neighbour relations in a SolidWorks sketch and report their relations, and read the in-context references of sketches in parts before version 9000 whose group count follows two zero bytes.
