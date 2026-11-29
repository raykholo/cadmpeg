// recipe P16a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 2.5;
height = 20;
offset = 0;

translate([0,0,offset]) linear_extrude(height) circle(r=radius);
