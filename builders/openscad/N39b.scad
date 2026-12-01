// recipe N39b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
major_radius = 6;
minor_radius = 3;
center = [5.196152423, -3];
angle = -30;
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) translate(center) rotate(angle) scale([major_radius,minor_radius]) circle(r=1);
