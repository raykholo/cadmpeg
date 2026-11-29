// recipe X01b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 10;
thickness = 5;
spacing = 30;

for(i=[0:1]) translate([i*spacing,0,0]) cube([width,height,thickness]);
