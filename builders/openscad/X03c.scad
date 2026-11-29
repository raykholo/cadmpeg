// recipe X03c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
thickness = 5;

linear_extrude(thickness) union(){square([30,20]);translate([20,10]) square([30,20]);}
