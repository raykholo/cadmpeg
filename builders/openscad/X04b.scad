// recipe X04b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
boss_width = 10;
boss_height = 10;
boss_depth = 3;

difference(){translate([-width/2,-height/2,0]) cube([width,height,thickness]);translate([-boss_width/2,5,thickness-boss_depth]) cube([boss_width,boss_height,boss_depth]);}
