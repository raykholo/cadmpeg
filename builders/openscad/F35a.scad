// recipe F35a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
length = 40;
height = 10;
hole_diameter = 5;
countersink_diameter = 10;
depth = 6;
tip_angle = 118;
hole_points = [[-10, -10], [-10, 10], [10, -10], [10, 10]];

difference(){translate([-width/2,-length/2,0]) cube([width,length,height]);for(p=hole_points) translate([p[0],p[1],height-depth]) {cylinder(d=hole_diameter,h=depth+1);translate([0,0,depth-(countersink_diameter-hole_diameter)/2]) cylinder(d1=hole_diameter,d2=countersink_diameter,h=(countersink_diameter-hole_diameter)/2);rotate([180,0,0]) cylinder(d1=hole_diameter,d2=0,h=hole_diameter/2/tan(tip_angle/2));}}
