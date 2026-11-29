// recipe P09a r3, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
boss_width = 5;
boss_height = 5;
boss_depth = 5;

union(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);for(s=[-1,1]) scale([1,s,1]) translate([-boss_width/2,height/2,(thickness-boss_height)/2]) cube([boss_width,boss_depth,boss_height]);}
