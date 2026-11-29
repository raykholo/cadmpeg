// recipe D04a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
height = 30;
wall = 5;
depth = 30;
hole_diameter = 6;

translate([0,depth,0]) {difference(){rotate([90,0,0]) linear_extrude(depth) polygon([[0,0],[width,0],[width,wall],[wall,wall],[wall,height],[0,height]]); translate([25,-15,-1]) cylinder(d=hole_diameter,h=wall+2);}}
