// recipe N06b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
focal_length = 4;
half_height = 8;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) polygon([for(i=[0:$fn]) let(y=-half_height+2*half_height*i/$fn) [y*y/(4*focal_length),y]]);
