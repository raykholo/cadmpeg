// recipe F15a r2, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
inner_radius = 20;
outer_radius = 30;
height = 40;
angle = 90;

rotate([0,0,0]) rotate_extrude(angle=angle) translate([inner_radius,0]) square([outer_radius-inner_radius,height]);
