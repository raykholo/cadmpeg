// recipe P13a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 5;
height = 5;
offset = 15;

translate([0,0,offset]) linear_extrude(height) circle(r=radius);
