// recipe N07a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
major_radius = 20;
minor_radius = 10;
start_angle = -90;
end_angle = 90;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) polygon(concat([for(i=[0:$fn]) [major_radius*cos(start_angle+(end_angle-start_angle)*i/$fn),minor_radius*sin(start_angle+(end_angle-start_angle)*i/$fn)]],[[-20, 10], [-20, -10], [0, -10]]));
