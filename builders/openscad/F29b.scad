// recipe F29b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
radius = 20;
notch_radius = 6;
spacing = 20;
thickness = 10;

translate([0,0,0]) linear_extrude(thickness) intersection(){circle(r=radius);translate([0,-spacing]) circle(r=notch_radius);}
