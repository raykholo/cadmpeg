// recipe N03a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
control_height = 20;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) polygon([for(i=[0:$fn]) let(u=i/$fn) [width*u,2*control_height*u*(1-u)]]);
