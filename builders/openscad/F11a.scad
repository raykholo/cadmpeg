// recipe F11a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
length = 30;
thickness = 10;

translate([0,0,0]) linear_extrude(thickness) color("red") square([width,length],center=true);
