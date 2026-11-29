// recipe N05b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
major_radius = 10;
minor_radius = 5;
limit = 1.0986122886681098;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) polygon([for(i=[0:$fn]) let(u=-limit+2*limit*i/$fn) [major_radius*(exp(u)+exp(-u))/2,minor_radius*(exp(u)-exp(-u))/2]]);
