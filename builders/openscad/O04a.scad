// recipe O04a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
height = 30;
foot_height = 5;
inner_radius = 10;
outer_radius = 30;
wall_radius = 15;
second_inner_radius = 40;
second_outer_radius = 50;
second_height = 10;
angle = 90;

rotate_extrude() polygon([[inner_radius,0],[outer_radius,0],[outer_radius,foot_height],[wall_radius,foot_height],[wall_radius,height],[inner_radius,height]]);rotate_extrude(angle=angle) translate([second_inner_radius,0]) square([second_outer_radius-second_inner_radius,second_height]);
