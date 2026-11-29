// recipe F05a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 60;
height = 40;
thickness = 5;
hole_diameter = 4;
x_count = 3;
y_count = 2;
spacing = 10;
margin = 5;

difference(){linear_extrude(thickness) square([width,height]); for(i=[0:x_count-1],j=[0:y_count-1]) translate([margin+i*spacing,margin+j*spacing,-1]) cylinder(d=hole_diameter,h=thickness+2);}
