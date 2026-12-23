### Fixed

- SolidWorks Move/Copy Body: the shift, the rotation and the copy mode of the step are read from its stored transform. The reader no longer takes a point of the body as the shift. A step whose mates store no placement keeps its motion unread, and a step whose mates store one states `design.body-move-placement-assumed`.
