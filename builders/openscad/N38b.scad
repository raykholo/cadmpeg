// recipe N38b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
radius = 4;
direction = -1;
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(concat([[0,0]],[for(i=[0:$fn]) [radius*cos(90*i/$fn),direction*radius*sin(90*i/$fn)]]));
