// recipe F20d r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
height = 30;
wall = 2;
thickness = 10;

translate([0,0,0]) linear_extrude(thickness) difference(){square([width+wall,height+wall],center=true);square([width-wall,height-wall],center=true);}
