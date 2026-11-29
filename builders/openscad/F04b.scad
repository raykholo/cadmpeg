// recipe F04b r2, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
hole_diameter = 5;
hole_depth = 10;
counterbore_diameter = 9;
counterbore_depth = 3;

difference(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);translate([0,0,thickness-hole_depth]) cylinder(d=hole_diameter,h=hole_depth+1);
translate([0,0,thickness-counterbore_depth]) cylinder(d=counterbore_diameter,h=counterbore_depth+1);}
