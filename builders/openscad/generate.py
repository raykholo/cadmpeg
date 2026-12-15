"""CC0 purpose-made source generator; run from any directory."""
import json
from analytic import evaluate
from additions import additional
import re
import math
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from builders.gen.core import iter_recipes, load_spec
from builders.tests.test_spec import Booklet

OUT = Path(__file__).resolve().parent
VOLUME_ROUNDING = 0.005   # expect.json volumes are rounded to 0.01 mm3
BBOX_ROUNDING = 0.0005    # expect.json bbox coordinates are rounded to 0.001 mm
# Fixtures whose closed form is impractical keep the rounded expect.json value:
# {fixture id: reason}. Empty: every fixture has an analytic expression.
ROUNDED = {}

def clean(v):
    """Strip float noise: round to 1e-9 mm (so libm differences near zero, e.g. 3e-11
    from a cosine, can't change expected.json between machines), then 15 significant
    digits; integral values become ints."""
    v = round(float(v), 9) + 0.0
    v = float('%.15g' % v)
    return int(v) if v == int(v) else v

def clean_deep(v):
    """clean() every float inside parameter values (lists of points, numbers); others unchanged."""
    if isinstance(v, bool) or not isinstance(v, (int, float, list, tuple)):
        return v
    if isinstance(v, (list, tuple)):
        return [clean_deep(x) for x in v]
    return clean(v) if isinstance(v, float) else v

def parameter_values(params):
    values={}
    pending=dict(params)
    while pending:
        progress=False
        for key,value in list(pending.items()):
            if isinstance(value,str):
                try:value=eval(value,{'__builtins__':{},'tan':lambda x:math.tan(math.radians(x))},values)
                except NameError:continue
            values[key]=value
            del pending[key]
            progress=True
        if not progress:raise ValueError('cyclic parameter expressions')
    return values

def exclusion(rid,twin,text):
    if rid[0]=='A' or rid in ('F10','F12','F26','F28','F30','F37'):
        return 'assemblies: native components, ownership, visibility, links or joint state cannot be represented by an OpenSCAD solid.'
    if rid[0]=='S' or rid in ('F07','F08','F09','F38','F39','F40','F41'):
        return 'sheet metal: native bend rules, reliefs and flat-pattern state are unavailable.'
    if rid[0]=='D':return 'drawings: native sheets, projected views and annotations are unavailable.'
    if rid[0]=='M':return 'CAM: native setups, tool libraries and machining operations are unavailable.'
    if rid=='P04' and twin in 'fgh':
        return 'history-only: a suppressed feature left in the tree (the fillet of P04a, b or c) is native feature history; OpenSCAD keeps only the resulting solid.'
    if rid in ('P04','F03','X14','X15','F27','F36','O05','O09') or (rid=='F32' and twin in 'bc'):
        return 'true fillets: native edge fillet surfaces/continuity are required; hull or offset replacement is not authorized.'
    if rid in { 'P'+str(n) for n in range(21,33) }:
        return 'history-only: an Inventor-only isolation recipe distinguishes one native feature setting; OpenSCAD keeps only the resulting solid.'
    reasons={
        'P33':'native split-face topology and sketch/plane tools cannot be represented by an OpenSCAD solid.',
        'E02':'overlapping independent bodies must retain separate volumes; OpenSCAD STL unions the overlap.',
        'E03':'native Split Solid/Split Face or a zero-thickness surface tool is the distinguishing feature; STL discards that topology.',
        'P18':'a feature pattern whose seed cut is made after a second body exists is native history (feature order, seed and pattern scope); OpenSCAD keeps only the resulting solids.',
        'P19':'a cut that ends at a selected terminal face (To / Up to Surface) keeps that face reference in native feature history; OpenSCAD keeps only the resulting solid.',
        'P20':'the cut Feature scope (all bodies, or one selected body) is native history; OpenSCAD keeps only the resulting solids.',
        'F48':'revolving one of two sketch regions that share an edge tests which region the program picks in a sketch; OpenSCAD has no sketch regions and keeps only the resulting solid.',
        'F51':'a two-sided extrude with both extents All, a taper on each side and empty participant bodies is native feature history; OpenSCAD keeps only the resulting solid.',
        'F11':'a face-specific appearance override cannot be stored on a CSG solid without splitting the face/body.',
        'P15':'a face-specific appearance override cannot be stored on a CSG solid without splitting the face/body.',
        'F52':'a sheet-metal Face from an L profile or a profile with a hole, with the rule K-factor, is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F53':'the Edge Flange Height Datum choice (outer, inner, tangent to side faces) is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F54':'the Edge Flange Bend Position and part-width settings are native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F55':'one Edge Flange holding two edges, against two separate Edge Flange features, is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F56':'Unfold and Refold of sheet-metal bends are native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F57':'a sheet-metal Bend made from a sketch line is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F58':'a sheet-metal Flat Pattern feature is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F59':'a sheet-metal rule with its own values, used by the part, is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F60':'the corner settings of an Edge Flange and the Corner Closure feature are native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F61':'a sheet-metal Hem and its type, gap and length are native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F62':'a Contour Flange from an open sketch is native sheet-metal history; OpenSCAD keeps only the resulting solid.',
        'F44':'a sheet-metal Face feature and the side its material goes to are native sheet-metal rules; OpenSCAD keeps only the resulting solid.',
        'F49':'a Split Body whose upper half a later chamfer picks is native feature history; OpenSCAD keeps only the resulting solid.',
        'F47':'assembly constraints between existing occurrences are native joint state; OpenSCAD keeps only the resulting solid.',
        'F43':'three levels of linked external designs, each placed with its own rotation and offset, are native component links; OpenSCAD keeps only the resulting solid.',
        'F46':'the body attributes left by the last of three geometry features are native body state; OpenSCAD keeps only the resulting solid.',
        'F50':'whether a sketch has its own timeline entry is native feature history; OpenSCAD keeps only the resulting solid.',
        'P38':'native feature patterns and suppressed occurrences require a saved feature tree; OpenSCAD keeps only the resulting solid.',
        'P34':'native Round feature operand counts require a saved feature tree; OpenSCAD keeps only the resulting solid.',
        'P35':'native Chamfer feature operand counts require a saved feature tree; OpenSCAD keeps only the resulting solid.',
        'P36':'native Hole feature operand counts require a saved feature tree; OpenSCAD keeps only the resulting solid.',
        'P37':'editing an upstream extrusion while retaining its Round requires native feature history; OpenSCAD keeps only the resulting solid.',
        'P17':'an ANSI Unified thread is chosen from the native thread table by designation and class (1/4-20 UNC 2A), cosmetic or modeled; OpenSCAD has no thread feature and keeps only the resulting solid.',
        'F45':'native To Object face references and cross-component ownership cannot be stored in OpenSCAD CSG history.',
        'F13':'native Coil sweep and section orientation are required; OpenSCAD has no native helix/sweep feature.',
        'X10':'native Coil (including spiral and end options) is required; no native helix/sweep feature exists.',
        'W01':'native Helix/Spiral and swept-section/end options are required; no native helix/sweep feature exists.',
        'W02':'the pairs differ only in their native pattern feature records; an STL carries no feature history to compare.',
        'W03':'the twins differ in native chamfer form settings (which face carries a distance, Flip, a vertex chamfer); an STL carries no feature history to compare.',
        'W04':'the Wrap feature record (Emboss or Deboss wrapped from a sketch onto a face) is native history; OpenSCAD has no wrap and keeps only the resulting solid.',
        'W07':'construction sketch entities are native sketch history; OpenSCAD keeps only the resulting solid.',
        'W06':'sketch visibility is native feature history; OpenSCAD keeps only the resulting solid.',
        'W05':'the Insert Part feature (its link to the source part file and its Transfer choices) is native history; OpenSCAD keeps only the resulting solid.',
        'P14':'native 3D path Sweep corner transition is kernel-defined; a hull of cylinders does not reproduce it.',
        'P11':'native square-to-circle Loft correspondence is kernel-defined; hull is not the specified loft.',
        'O08':'native square-to-circle Loft correspondence is kernel-defined; hull is not the specified loft.',
        'X09':'interpolating spline degree, knots and closure tangents are app-defined; four points do not specify an exact OpenSCAD curve.',
        'F16':'the distinguishing construction plane object/type cannot be stored in OpenSCAD.',
        'F18':'native Joint Origins and their saved types/offsets cannot be stored in OpenSCAD.',
        'F63':'the twins differ in the native Thin Extrude wall side and extent settings; OpenSCAD keeps only the resulting solid.',
        'F64':'an open-profile Thin Extrude and its wall side are native feature settings; OpenSCAD keeps only the resulting solid.',
        'F65':'the twins differ in native Revolve extent types (two sides, symmetric, to a plane); OpenSCAD keeps only the resulting solid.',
        'F66':'Extrude To Object targets (a cylindrical face, a vertex, a body) are native history references; OpenSCAD keeps only the resulting solid.',
        'F67':'Through All and its cut, join and new-body operations are native extent and operation settings; OpenSCAD keeps only the resulting solid.',
        'F68':'the Move feature record (translate, rotate, its order after a cut) is native history; OpenSCAD keeps only the resulting solid.',
        'F69':'the Remove feature record is native history; OpenSCAD keeps only the remaining body.',
        'F70':'a projected-edge sketch profile is a native history reference; OpenSCAD keeps only the resulting solid.',
        'F42':'the required native split-face topology and face-supported pocket cannot be preserved in OpenSCAD CSG.',
        'F17':'native ISO thread-library designation/class and cosmetic or modeled thread state cannot be reproduced from the supplied dimensions alone.',
        'F21':'Emboss text uses an unspecified native font and kerning; no exact outline or analytic expectation is supplied.',
        'N36':'the twin distinguishes native Lock from Block constraints; OpenSCAD has neither solver constraint object.',
        'O01':'a standalone constrained sketch with no solid, including an app-defined interpolation spline, cannot be validated as a volume STL.',
        'O06':'the ISO M6 tapped-hole library defines the missing pilot/drill-point dimensions and native tap semantics; the recipe supplies no exact profile.'}
    if rid not in reasons:raise ValueError('unclassified recipe '+rid+twin)
    return 'history-only: '+reasons[rid]

def main():
    booklet = Booklet()
    booklet.feed((ROOT / 'recipes.html').read_text())
    expected = json.loads((ROOT / 'expect.json').read_text())['files']
    designs = {}
    for app in ('inventor', 'fusion', 'onshape'):
        for row in iter_recipes(load_spec(app)):
            designs.setdefault(row['id'], row)
    made, skipped, disagreements = {}, {}, []
    for section, rid, rev, text, twins in booklet.rows:
        for letter in ['a'] + re.findall(r'(?:^|\s·\s)([b-z]):\s*', twins):
            did = rid + letter
            params = {'$fn': 128}
            curved = False
            def p(name, value):
                params[name] = value
                return name
            def block(w=20,h=30,t=10):
                p('width',w); p('height',h); p('thickness',t)
                return 'translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);'
            code = None
            if rid in ('P01','F01','P12','F02'):
                code = block(25 if letter=='b' and rid in ('P12','F02') else 20,30,12.5 if letter=='b' and rid in ('P12','F02') else 12 if letter=='b' else 10)
                if rid in ('P12','F02'):
                    p('plate_w',params['width']);params['width']='plate_w';params['thickness']='plate_w/2'
            elif rid in ('P02','F06'):
                p('inner_radius',20);p('outer_radius',30);p('height',40);p('angle',270 if letter=='b' else 360)
                code='rotate_extrude(angle=angle) translate([inner_radius,0]) square([outer_radius-inner_radius,height]);';curved=True
            elif rid in ('P03','F04') and letter in 'abcde' and not (rid=='P03' and letter not in 'ab'):
                base=block();p('hole_diameter',5);p('hole_depth',6 if letter in 'ce' else 10)
                cut='translate([0,0,thickness-hole_depth]) cylinder(d=hole_diameter,h=hole_depth+1);'
                if letter=='b':
                    p('counterbore_diameter',9);p('counterbore_depth',3)
                    cut+='\ntranslate([0,0,thickness-counterbore_depth]) cylinder(d=counterbore_diameter,h=counterbore_depth+1);'
                if letter=='e': cut+='translate([0,0,thickness-hole_depth]) rotate([180,0,0]) cylinder(d1=hole_diameter,d2=0,h=hole_diameter/2/tan(59));'
                code='difference(){'+base+cut+'}';curved=True
            elif rid in ('P05','F25'):
                letter_mode = {'a':'c','b':'d','c':'e','d':'f'}[letter] if rid=='F25' else letter
                base=block();p('distance',1.5 if letter_mode=='b' else 2 if letter_mode in 'ef' else 1)
                p('other_distance',2 if letter_mode in 'cd' else 'distance*tan(30)' if letter_mode in 'ef' else 'distance')
                a,b=('other_distance','distance') if letter_mode in 'df' else ('distance','other_distance')
                code='difference(){'+base+f'\ntranslate([-width/2-1,height/2,thickness]) rotate([90,0,90]) linear_extrude(width+2) polygon([[0,0],[-{a},0],[0,-{b}]]);'+'}'
            elif rid == 'P06':
                base=block();p('wall',2 if letter=='b' else 1.5)
                code='difference(){'+base+'translate([-width/2+wall,-height/2+wall,wall]) cube([width-2*wall,height-2*wall,thickness]);}'
            elif rid in ('P07','F05','F23'):
                p('width',60);p('height',40);p('thickness',5);p('hole_diameter',4);p('x_count',4 if letter=='b' else 3);p('y_count',2);p('spacing',10);p('margin',5)
                code='difference(){linear_extrude(thickness) square([width,height]); for(i=[0:x_count-1],j=[0:y_count-1]) translate([margin+i*spacing,margin+j*spacing,-1]) cylinder(d=hole_diameter,h=thickness+2);}';curved=True
            elif rid=='P08':
                p('radius',30);p('thickness',5);p('hole_diameter',6);p('pitch_radius',20);p('count',8 if letter=='b' else 6)
                code='difference(){cylinder(r=radius,h=thickness); for(i=[0:count-1]) rotate([0,0,i*360/count]) translate([pitch_radius,0,-1]) cylinder(d=hole_diameter,h=thickness+2);}';curved=True
            elif rid=='P09':
                base=block();p('boss_width',6 if letter=='b' else 5);p('boss_height',5);p('boss_depth',5)
                code='union(){'+base+'for(s=[-1,1]) scale([1,s,1]) translate([-boss_width/2,height/2,(thickness-boss_height)/2]) cube([boss_width,boss_depth,boss_height]);}'
            elif rid in ('P13','P16'):
                p('radius',2.5 if rid=='P16' else 5);p('height',20 if rid=='P16' else 5);p('offset',0 if rid=='P16' else 20 if letter=='b' else 15)
                code='translate([0,0,offset]) linear_extrude(height) circle(r=radius);';curved=True
            elif rid=='E02' and letter!='a':
                base=block();p('radius',8);p('cylinder_height',15)
                op='union' if letter=='b' else 'intersection' if letter=='d' else 'difference'
                code=op+'(){'+base+'cylinder(r=radius,h=cylinder_height); }';curved=True
            elif rid=='D06':
                p('thickness',10);p('hole_diameter',10)
                code='difference(){linear_extrude(thickness) polygon([[0,0],[60,0],[60,20],[40,40],[0,40]]);translate([20,20,-1]) cylinder(d=hole_diameter,h=thickness+2);}';curved=True
            elif rid=='E01' and letter!='f':
                code=block(t=12 if letter=='d' else 15 if letter=='e' else 14 if letter=='c' else 10)
                if letter in 'bce':
                    p('z_min',-5 if letter=='b' else -4 if letter=='c' else -3)
                    code='translate([0,0,z_min]) {'+code+'}'
            elif rid=='F14' and letter in 'abd':
                if letter in 'ab':
                    p('width',20);p('height',30);p('thickness',10);p('x',5 if letter=='b' else 0);p('y',-7 if letter=='b' else 0)
                    code='translate([x,y,0]) cube([width,height,thickness]);'
                else:
                    p('diameter',8);p('height',12);p('x',5);p('y',-7);p('z',3)
                    code='translate([x,y,z]) cylinder(d=diameter,h=height);';curved=True
            elif rid in ('X01','X02','X03','X05','X07'):
                if rid=='X01':
                    p('width',20);p('height',10);p('thickness',5);p('spacing',30)
                    code=('for(i=[0:1]) translate([i*spacing,0,0]) ' if letter!='c' else 'translate([spacing,0,0]) ')+'cube([width,height,thickness]);'
                elif rid=='X02':
                    p('width',40);p('height',30);p('thickness',5);p('radius',5);curved=letter!='c'
                    code='linear_extrude(thickness) '+('circle(r=radius);' if letter=='b' else 'square([width,height],center=true);' if letter=='c' else 'difference(){square([width,height],center=true);circle(r=radius);}')
                elif rid=='X03':
                    p('thickness',5)
                    code='linear_extrude(thickness) '+('translate([20,10]) square([10,10]);' if letter=='a' else 'square([30,20]);' if letter=='b' else 'union(){square([30,20]);translate([20,10]) square([30,20]);}')
                elif rid=='X05':
                    p('width',20);p('height',20);p('left_depth',5);p('right_depth',15 if letter=='b' else 10);p('spacing',30)
                    code='cube([width,height,left_depth]);translate([spacing,0,0]) cube([width,height,right_depth]);'
                else: code=block()
            elif rid=='D04':
                p('width',40);p('height',30);p('wall',5);p('depth',30);p('hole_diameter',6)
                code='difference(){rotate([90,0,0]) linear_extrude(depth) polygon([[0,0],[width,0],[width,wall],[wall,wall],[wall,height],[0,height]]); translate([25,-15,-1]) cylinder(d=hole_diameter,h=wall+2);}'
                code='translate([0,depth,0]) {'+code+'}';curved=True
            elif rid=='O02':
                base=block(60,40,10);p('blind_diameter',10);p('blind_depth',5);p('through_diameter',6)
                code='difference(){'+base+'translate([15,10,thickness-blind_depth]) cylinder(d=blind_diameter,h=blind_depth+1);translate([-15,-10,-1]) cylinder(d=through_diameter,h=thickness+2);}';curved=True
            elif rid=='O07':
                p('length',80);p('width','length');p('height','length/2');p('thickness','length/8');code='translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);'
            elif rid=='X06':
                p('radius',5 if letter=='c' else 10);p('thickness',5)
                if letter=='c':
                    p('half_spacing',10)
                    code='linear_extrude(thickness) hull(){translate([-half_spacing,0]) circle(r=radius);translate([half_spacing,0]) circle(r=radius);}'
                else:code='linear_extrude(thickness) intersection(){circle(r=radius);translate([-radius,0]) square([2*radius,radius]);}'
                curved=True
            elif rid=='X13':
                p('inner_radius',20);p('outer_radius',30);p('height',40);p('angle',270)
                code=('mirror([0,1,0]) ' if letter=='b' else '')+'rotate_extrude(angle=angle) translate([inner_radius,0]) square([outer_radius-inner_radius,height]);';curved=True
            elif rid=='E03' and letter in 'bc':
                p('split_x',30);p('width',100);p('height',60);p('thickness',10)
                code='cube([split_x,height,thickness]);' if letter=='b' else 'translate([split_x,0,0]) cube([width-split_x,height,thickness]);'
            reason = None
            if code is None:
                reason=None
            extra = additional(did) if code is None else None
            if extra:
                params,code,curved,base_exact,edit_exact=extra
                reason=None
            entry=expected.get(did,{})
            if code is not None:
                if extra:
                    volume,bbox=base_exact
                    edit_param,edit_value,edit_volume,edit_bbox=edit_exact
                else:
                    volume,bbox,edit_param=evaluate(did,params)
                    edit_value=params[edit_param]+1
                    edited=dict(params,**{edit_param:edit_value})
                    edit_volume,edit_bbox,_=evaluate(did,edited)
                reference_volume=entry.get('volume')
                volume=clean(volume);edit_volume=clean(edit_volume)
                bbox=[[clean(x) for x in row] for row in bbox]
                edit_bbox=[[clean(x) for x in row] for row in edit_bbox]
                source='derived'
                if reference_volume is not None:
                    if did in ROUNDED:
                        source='expect.json-rounded';volume=reference_volume
                    else:
                        source='exact'
                        if abs(volume-reference_volume)>VOLUME_ROUNDING:
                            disagreements.append(f'{did} volume: exact {volume!r} vs expect.json {reference_volume!r}')
                reference_bbox=entry.get('bbox')
                if reference_bbox and all(x is not None for row in reference_bbox for x in row):
                    if any(abs(a-b)>BBOX_ROUNDING+1e-12 for actual,wanted in zip(bbox,reference_bbox) for a,b in zip(actual,wanted)):
                        disagreements.append(f'{did} bbox: exact {bbox!r} vs expect.json {reference_bbox!r}')
                    if did in ROUNDED:bbox=reference_bbox
                header=f'// recipe {did} r{rev}, CAD Fixture Recipes, CC0 1.0, purpose-made\n'
                params={k:clean_deep(v) for k,v in params.items()}
                definitions=''.join(f'{k} = {json.dumps(v) if isinstance(v,(list,bool)) else v};\n' for k,v in ((k,params[k]) for k in parameter_values(params)))
                (OUT/(did+'.scad')).write_text(header+definitions+'\n'+code+'\n')
                made[did]={'recipe':rid,'twin':letter,'rev':rev,'scad':did+'.scad',
                    'volume_mm3':volume,
                    'volume_source':source,
                    'bbox_mm':{'min':bbox[0],'max':bbox[1]},'params':parameter_values(params),'fn':params.get('$fn') if curved else None,'curved':curved,
                    'edit':{'param':edit_param,'value':edit_value,'volume_mm3':edit_volume,'bbox_mm':{'min':edit_bbox[0],'max':edit_bbox[1]}}}
            else: skipped[did]=exclusion(rid,letter,text)
    if disagreements:
        raise SystemExit('exact value disagrees with expect.json rounding:\n'+'\n'.join(disagreements))
    (OUT/'expected.json').write_text(json.dumps({'schema':1,'units':{'length':'mm','volume':'mm3','angle':'deg'},'files':dict(sorted(made.items()))},indent=2)+'\n')
    (OUT/'NOT-EXPRESSIBLE.md').write_text('# Coverage exclusions\n\nThese exclusions concern the required native feature semantics or unspecified kernel geometry; they do not claim that every similar silhouette is impossible to approximate.\n\n'+''.join(f'- {did}: {reason}\n' for did,reason in sorted(skipped.items())))
    print('written',len(made),'excluded',len(skipped))

if __name__=='__main__':main()
