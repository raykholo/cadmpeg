### Fixed

- Count the empty face list behind the thickness of a shell in SolidWorks parts before version 10000, so the archive walk reads the sketch texts and references after it.
- Read a class tag past index 32,766 in a SolidWorks part whose archive walk passed uncounted objects, as the walk reads a short class tag, and name a sketch handle class by the tag of another handle of that class.
- Read the lists of neighbour relations in a SolidWorks sketch and report their relations, and read the in-context references of sketches in parts before version 9000 whose group count follows two zero bytes.
- Read the spline tangent magnitude dimensions of a SolidWorks sketch in parts before version 7000.
- Read the relations that bind the members of a polygon or circular pattern in SolidWorks sketches before version 5000, and the relations on splines whose helper data starts with a word above 16.
- Read the lines of a SolidWorks sketch before version 11000 that have no second endpoint and whose first endpoint has an index above 255.
- Read a linear sketch pattern whose direction starts at a coordinate with zero low bytes in SolidWorks parts.
- Read a parabola whose first point is the sixty-fifth record of a SolidWorks sketch, which the walk took for a style spline, and splines whose flag word is 32.
- Read the silhouette edges that a SolidWorks sketch projects in parts before version 9000.
- Read the slot handles of SolidWorks sketches before version 7000, and the sketch chains that hold a word among their last zero bytes.
- Read a face that a SolidWorks 3D sketch names where its handle block closes with -1.
