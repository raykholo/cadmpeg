// recipe D06a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
thickness = 10;
hole_diameter = 10;

difference(){linear_extrude(thickness) polygon([[0,0],[60,0],[60,20],[40,40],[0,40]]);translate([20,20,-1]) cylinder(d=hole_diameter,h=thickness+2);}
