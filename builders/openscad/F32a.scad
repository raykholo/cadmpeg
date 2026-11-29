// recipe F32a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
length = 40;
height = 30;
flange_width = 10;
flange_height = 3;

translate([-width/2,-length/2,0]) cube([width,length,height]);for(s=[-1,1]) scale([s,1,1]) translate([width/2,-length/2,0]) cube([flange_width,length,flange_height]);
