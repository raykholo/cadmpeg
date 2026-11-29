// recipe N33b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
radius = 2;
spacing = 8;
left_center = -16;
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) translate([left_center,0]) hull(){circle(r=radius);translate([spacing,0]) circle(r=radius);}
