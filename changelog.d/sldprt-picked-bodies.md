### Fixed

- SolidWorks Move/Copy Body and Delete Body: the bodies of the step are read from its body list, and each one resolves to the body of the state before the step that carries its identity. The reader no longer takes the earlier identities of one body as further bodies.
