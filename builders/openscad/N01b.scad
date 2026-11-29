// recipe N01b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
major_radius = 20;
minor_radius = 10;
center = [0, 0];
angle = 29.999999999999996;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) translate(center) rotate(angle) scale([major_radius,minor_radius]) circle(r=1);
