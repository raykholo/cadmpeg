### Fixed

- Read the profile of a Fusion Extrude whose picked hole crosses the outline as the area inside the outline and outside the hole, and read a part of the outline that runs along a line and back as a part without area, with `feature.profile-ring-spur-assumed`. A picked line that lies on another picked line and was shortened later no longer blocks the profile (`feature.profile-ring-overlap-assumed`).
