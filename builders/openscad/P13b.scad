// recipe P13b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 5;
height = 5;
offset = 20;

translate([0,0,offset]) linear_extrude(height) circle(r=radius);
