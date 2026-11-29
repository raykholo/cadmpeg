// recipe N36a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
center = [-6, 2];
radius = 3;
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) translate(center) circle(r=radius);
