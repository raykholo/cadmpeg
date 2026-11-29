// recipe X12c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 60;
height = 40;
spacing = 10;
x_direction = 1;
y_direction = -1;
hole_diameter = 4;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) difference(){square([width,height],center=true);for(i=[0:2],j=[0:1]) translate([i*spacing*x_direction,j*spacing*y_direction]) circle(d=hole_diameter);}
