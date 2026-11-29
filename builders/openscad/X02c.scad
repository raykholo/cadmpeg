// recipe X02c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
height = 30;
thickness = 5;
radius = 5;

linear_extrude(thickness) square([width,height],center=true);
