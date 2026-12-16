"""Strict recording COM model. Executes the emitter's exact straight-line plan.

This validates dispatch shape, not proprietary COM marshalling or CAD geometry.
"""
import copy
import re as _re
import math
import itertools
import hashlib
import json
from pathlib import Path
import re
import time
import zipfile

# Receiver types -> member -> (argument count, returned type, array positions).
SIGNATURES = {
 'Documents': {'Add': (1, 'Document', ())},
 'RefPlanes': {'Item': (1, 'Plane', ()), 'AddParallelByDistance': (3, 'Plane', ())},
 'ProfileSets': {'Add': (0, 'ProfileSet', ())},
 'Profiles': {'Add': (1, 'Profile', ())},
 'Lines2d': {'AddBy2Points': (4, 'Line', ())},
 'Circles2d': {'AddByCenterRadius': (3, 'Circle', ())},
 'Relations2d': {'AddKeypoint': (4, 'Relation', ()), 'AddFix': (1, 'Relation', ()), 'AddHorizontal': (1, 'Relation', ()), 'AddVertical': (1, 'Relation', ())},
 'Dimensions': {'AddLength': (1, 'Dimension', ()), 'AddCircularDiameter': (1, 'Dimension', ())},
 'Profile': {'End': (1, None, ()), 'ToggleConstruction': (1, None, ()), 'ProjectEdge': (1, 'Geometry', ())},
 'Models': {'AddFiniteExtrudedProtrusion': (8, 'Model', (1,))},
 'Document': {'SaveAs': (1, None, ()), 'Close': (3, None, ())},
 'PropertySets': {'Item': (1, 'PropertySet', ())},
 'PropertySet': {'Item': (1, 'Property', ())},
}
CHILDREN = {
 'Application': {'Documents': 'Documents'},
 'Document': {'RefPlanes': 'RefPlanes', 'ProfileSets': 'ProfileSets', 'Models': 'Models', 'Properties': 'PropertySets', 'SummaryInfo': 'SummaryInfo'},
 'ProfileSet': {'Profiles': 'Profiles'},
 'Profile': {'Lines2d': 'Lines2d', 'Circles2d': 'Circles2d', 'Relations2d': 'Relations2d', 'Dimensions': 'Dimensions'},
}
SETTERS = {'Application': {'DisplayAlerts'}, 'Document': {'ModelingMode'},
           'Profile': {'Visible'}, 'Dimensions': {'Constraint'},
           'Dimension': {'Value'}, 'SummaryInfo': {'Author', 'Company', 'Manager'}, 'Property': {'Value'}}


# Expected ordered API signatures; official Siemens links are in solidedge-api.md.
# Counts include optional tails; MIN_ARGUMENTS below records legal omissions.
SIGNATURES.update({
 'Models': {'AddFiniteExtrudedProtrusion': (8,'Model',(1,)), 'AddFiniteRevolvedProtrusion': (7,'Model',(1,)), 'AddSweptProtrusion': (15,'Model',(1,2,4,5,6)), 'AddLoftedProtrusion': (18,'Model',(1,2,3)), 'AddFiniteBaseHelix': (17,'Model',(3,)), 'AddBody': (2,None,())},
 'ExtrudedProtrusions': {'Item': (1,'ExtrudedProtrusion',()), 'AddFinite': (4,'ExtrudedProtrusion',()), 'AddThroughAll': (3,'ExtrudedProtrusion',()), 'AddFromTo': (4,'ExtrudedProtrusion',())},
 'ExtrudedCutouts': {'AddFinite': (4,'ExtrudedCutout',()), 'AddThroughAll': (3,'ExtrudedCutout',()), 'AddFromTo': (4,'ExtrudedCutout',())},
 'RevolvedProtrusions': {'Item': (1,'RevolvedProtrusion',()), 'AddFinite': (5,'RevolvedProtrusion',())},
 'RevolvedCutouts': {'AddFinite': (5,'RevolvedCutout',())},
 'SweptProtrusions': {'Item': (1,'SweptProtrusion',())},
 'LoftedProtrusions': {'Item': (1,'LoftedProtrusion',())},
 'Arcs2d': {'AddByCenterStartEnd': (6,'Arc',())},
 'Points2d': {'Add': (2,'Point',())}, 'Holes2d': {'Add': (2,'Point',())},
 'HoleDataCollection': {'Add': (21,'HoleData',())},
 'Holes': {'AddFinite': (4,'Hole',()), 'AddThroughAll': (3,'Hole',()), 'AddFromTo': (4,'Hole',())},
 'Rounds': {'Add': (7,'Round',(1,2)), 'AddVariable': (9,'Round',(1,3,4))},
 'Chamfers': {'AddEqualSetback': (3,'Chamfer',(1,)), 'AddUnequalSetback': (5,'Chamfer',(2,)), 'AddSetbackAngle': (5,'Chamfer',(2,))},
 'Thinwalls': {'Add': (3,'Thinwall',(2,))},
 'Patterns': {'AddByFill': (12,'Pattern',(1,3)), 'AddByRectangular': (10,'Pattern',(1,)), 'AddByCircular': (9,'Pattern',(1,5))},
 'MirrorCopies': {'Add': (3,'MirrorCopy',(2,))},
 'helpers': {'BasePlane': (2,'Plane',()), 'FaceAt': (7,'Face',()), 'EdgeAt': (5,'Edge',()), 'VertexAt': (4,'Vertex',()), 'ChamferFace': (3,'Face',()), 'OtherFace': (3,'Face',())},
})
# Measured pattern overloads, including routes not currently emitted.
SIGNATURES['Patterns'].update({
    'AddByCurve':(25,'Pattern',(1,4,12)), 'AddByCurveEx':(25,'Pattern',(1,4,12)),
    'AddByCurveSync':(13,'Pattern',(1,3)), 'AddByCurveSyncEx':(14,'Pattern',(1,3)),
    'AddByFill':(12,'Pattern',(1,3)), 'AddByFillEx':(15,'Pattern',(1,3)),
    'AddByRectangularEx':(11,'Pattern',(1,)), 'AddByCircularEx':(10,'Pattern',(1,5)),
})
SIGNATURES['Models'].update({'Item':(1,'Model',()),'AddBaseTab':(2,'Model',())})
SIGNATURES['helpers'].update({'Path3D':(2,'Path3D',()),'Sweep3D':(3,'Model',()),'SpiralCoil':(9,'Model',())})
SIGNATURES['Document'].update({'SetGlobalParameter':(2,None,()),'CreateReference':(2,'Reference',())})
SIGNATURES['Occurrences']={'AddByFilename':(1,'Occurrence',())}
SIGNATURES['Occurrence']={'PutTransform':(6,None,())}
SIGNATURES['Relations3d']={'AddGround':(1,'Ground',()),'AddPlanar':(5,'PlanarRelation',(3,4)),'AddAngular':(10,'AngularRelation',())}
SIGNATURES['Relations3d'].update({'AddAxial':(3,'AxialRelation',()),'AddTangent':(6,'TangentRelation',(2,3))})
SIGNATURES['Relations3d'].update({'AddRigidSet':(2,'RigidSetRelation',(1,)), 'AddPlanarCam':(2,'CamFollowerRelation',(1,)), 'AddBarrelCam':(2,'CamFollowerRelation',(1,)), 'AddPath':(2,'PathRelation',(1,))})
SIGNATURES['Ground']={'Delete':(0,None,())}
SIGNATURES['Flanges']={'Add':(16,'Flange',())}
SIGNATURES['Models'].update({'AddBaseContourFlange':(18,'Model',())})
SIGNATURES['ContourFlanges']={'Add':(22,'ContourFlange',()),'AddEx':(28,'ContourFlange',(27,))}
SIGNATURES['Unbends']={'Add':(2,'Unbend',())}
SIGNATURES['Rebends']={'Add':(1,'Rebend',())}
SIGNATURES['MultiEdgeFlanges']={'Add':(26,'Flange',())}
SIGNATURES['helpers'].update({'ApplyAppearance':(4,None,()),'MultiFlange':(6,'CloseCorner',()),'MakeHem':(8,'Hem',()),'PartialFlange':(5,None,()),'MakeFlatPattern':(2,None,()),'ParametricPlate':(6,'Model',()),'FlangeRelief':(4,None,()),'CheckJoint':(5,None,()),'CheckAssembly':(4,None,()),'CurvedEdgeAt':(7,'Edge',()),'SuppressOccurrence':(2,None,()),'AssemblyState':(5,None,(1,)),'ValidateLoftSections':(2,None,(0,1)),'ExtrudeTwoSided':(4,'Model',()),'NewBody':(2,None,()),'SurfaceBody':(4,'Surface',()),'TrimBody':(3,None,()),'SplitFaceBy':(3,None,()),'CheckPatternOccurrences':(2,None,()),'CheckHolePattern':(6,None,()),'IntersectBodies':(3,None,()),'SplitBody':(3,None,()),'FromToFace':(6,'ExtrudedProtrusion',()),'TaperExtrusion':(4,None,()),'BodyVolume':(1,'Double',()),'CheckContourBase':(7,None,()),'BendFace':(1,'Face',()),'FlatBendFace':(2,'Face',()),'CheckFeature':(6,None,()),'FlangeDiagnostic':(8,None,()),'FlangeExtent':(2,'Int32',()),'FlangeWidth1':(4,'Double',()),'FlangeWidth2':(4,'Double',()),'Dependency':(1,'String',()),'ClearInitialRelations':(1,None,()),'ComponentFile':(2,'String',()),'LockedAngleJoint':(5,None,()),'FusionJoint':(5,None,()),'DriveJoint':(4,None,())})
# Assemblies A11 and up: the emitted helpers wrap the measured Solid Edge routes (subassembly files, family members,
# mirror and pattern of occurrences, flexible subassemblies, base-plane and point relations, free-motion and placement checks).
SIGNATURES['helpers'].update({'SubAssemblyFile':(3,'String',()),'FamilyPartFile':(6,'String',()),'PlaceFamilyMember':(3,'Occurrence',()),
    'CopyPartFile':(2,'String',()),'EditPartHeight':(3,None,()),'MirroredPartFile':(4,'String',()),'MirrorOccurrence':(4,'Occurrence',()),
    'PatternOccurrence':(6,None,()),'SetFlexible':(2,None,()),'MoveSubOccurrence':(5,None,()),'SuppressRelation':(1,None,()),
    'AxialZ':(4,'AxialRelation',()),'PlaneAlign':(10,'PlanarRelation',()),'BallJoint':(9,None,()),'CheckFree':(4,None,()),
    'CheckPlacements':(2,None,(1,)),'CardNote':(1,None,()),'CheckFreeInSub':(6,None,()),'CheckProbes':(2,None,(1,)),'CheckDistinctOccurrences':(2,None,())})
CHILDREN['Document'].update({'Occurrences':'Occurrences','Relations3d':'Relations3d'})
CHILDREN['Occurrence']={'OccurrenceDocument':'Document'}
SETTERS.update({'Occurrence':{'Visible'},'PlanarRelation':{'FixedOffset','Offset','NormalsAligned'},'AxialRelation':{'NormalsAligned'}})
SIGNATURES['RefPlanes']['AddAngularByAngle']=(5,'Plane',())
SIGNATURES['Profile']['SetAxisOfRevolution']=(1,'Axis',())
CHILDREN['Document']['HoleDataCollection']='HoleDataCollection'
CHILDREN['Profile'].update({x:x for x in ('Arcs2d','Points2d','Holes2d','BSplineCurves2d')})
SIGNATURES['BSplineCurves2d']={'AddByPointsWithCloseOption':(4,'BSpline',(2,))}
CHILDREN['Model']={x:x for x in ('Threads','ContourFlanges','Unbends','Rebends','ExtrudedProtrusions','ExtrudedCutouts','RevolvedProtrusions','RevolvedCutouts','Holes','Rounds','Chamfers','Thinwalls','Patterns','MirrorCopies','SweptProtrusions','LoftedProtrusions','Flanges','MultiEdgeFlanges')}

# P04f-h (Round.Suppress), P17 (Threads.AddEx and HoleData thread data), P18 / P20 (multi-body cuts that choose their design bodies).
SIGNATURES['ExtrudedCutouts'].update({'AddThroughAllMultiBody':(6,'ExtrudedCutout',(1,5)),'AddFiniteMultiBody':(7,'ExtrudedCutout',(1,6))})
SIGNATURES['Threads']={'AddEx':(7,'Thread',(2,3))}
SIGNATURES['helpers'].update({'BodyOf':(2,'Body',()),'CheckBodyScope':(3,None,()),'FaceCount':(1,None,()),'CheckBodyFaces':(2,None,(1,)),'SuppressRound':(3,None,()),'EditRoundBase':(2,None,()),
                              'ThreadData':(9,'HoleData',()),'CheckThread':(8,None,())})
# The standard-table rows the oracle knows (designation -> nominal diameter, mm), like the installed table.
THREAD_TABLE={'1/4-20 UNC':6.35,'M6x1':6.0,'#10-32 UNF':4.826}


# Full reflected arities, with the optional tails used by the builder.
# SIGNATURES describes the installed API; MIN_ARGUMENTS describes legal omissions.
MIN_ARGUMENTS = {
    ('Models', 'AddFiniteExtrudedProtrusion'): 4,
    ('Models', 'AddFiniteRevolvedProtrusion'): 5,
    ('Models', 'AddLoftedProtrusion'): 16,
    ('Models', 'AddFiniteBaseHelix'): 9,
    ('HoleDataCollection', 'Add'): 7,
    ('Rounds', 'Add'): 3,
    ('Rounds', 'AddVariable'): 5,
}


def _mismatch(text):
    ex=RuntimeError(text);ex.expectation_mismatch=True;return ex


def _face_count(doc):
    return sum(m.values.get('face_count',len(m.values.get('faces',[])) or 3) for m in doc.values.get('models',[]))


class DispatchTypeMismatch(TypeError):
    """COM dispatch rejected an array before invoking the member."""
    hresult = -2147352571  # 0x80020005

    def __init__(self, member):
        super().__init__(member + ": DISP_E_TYPEMISMATCH (0x80020005): typed array required")


class TypedArray(tuple):
    def __new__(cls, element, items):
        result=super().__new__(cls,items);result.element=element
        for v in items:
            if element in ('Double','Int32'):
                if not isinstance(v,(int,float)):raise TypeError('numeric typed array required')
            elif element in ('Object','FeaturePropertyConstants'):
                pass
            elif not isinstance(v,Node) or (v.kind!=element and not (element=='MultiEdgeFlange' and v.kind=='Flange')):raise TypeError('interface typed array mismatch: '+element)
        return result

class DoubleMatrix(tuple):
    """Rank-two Double[n,2] shape in the recording oracle."""

class ShapeDispatchError(Exception):
    """Only E_INVALIDARG / DISP_E_TYPEMISMATCH permit another shape."""

def section_shapes(member,original):
    section=4 if member=='AddSweptProtrusion' else 1
    origin=section+2
    for pk,tk,ok,mk,tpk,ttk in itertools.product(range(2),range(3),range(3),range(2),range(2 if section==4 else 1),range(3 if section==4 else 1)):
        args=list(original)
        for profile_index,type_index,p_kind,t_kind in [(section,section+1,pk,tk)]+([(1,2,tpk,ttk)] if section==4 else []):
            args[profile_index]=TypedArray(('Profile','Object')[p_kind],original[profile_index])
            args[type_index]=TypedArray(('Int32','Object','FeaturePropertyConstants')[t_kind],original[type_index])
        args[origin]=(original[origin],DoubleMatrix(original[origin]),None)[ok]
        args[origin+1]=None if mk==0 else TypedArray('Object',[])
        yield (pk,tk,ok,mk,tpk,ttk),args

def try_section_shapes(member,args,invoke,log):
    last=None
    for shape,candidate in section_shapes(member,args):
        try:
            result=invoke(*candidate)
        except ShapeDispatchError as error:
            log('rejected',shape)
            last=error
            continue
        log('accepted',shape)
        return result
    raise ShapeDispatchError('exhausted argument shapes') from last

# Non-measured enum values remain symbolic; the runtime resolves the installed enum.
ENUM_NAMES={
 'FlangeFeatureConstants': {'seFlangeBendReliefRound','seFlangeBendReliefSquare'},
 'FeaturePropertyConstants': {'igToEndOfEdge','igRectangularBendRelief','igBendOnlyCornerRelief','igNFType','igFlangeCenterOfEdge','igFlangeStartFromEndEdge','igFlangeEndFromEndEdge','igFlangeFromBothEndsOfEdge','igOutsideDimension','igInsideDimension','igFlangeFullEdge','igInside','igOutside','igFinite','igNormal','igReverseNormal','igLeft','igRight','igSymmetric','igRegularHole','igCounterboreHole','igCountersinkHole','igNone','igProfileBasedCrossSection','igStart','igEnd'},
 'SheetMetalGlobalConstants': {'seSheetMetalGlobalMaterialThickness','seSheetMetalGlobalBendRadius','seSheetMetalGlobalNeutralFactor'},
 'ReferenceElementConstants': {'igReverseNormalSide','igNormalSide','igPivotStart'},
 'FillPatternMethodConstants': {'seRectangularFillMethod'},
 'PatternOffsetTypeConstants': {'sePatternFixedOffset'},
 'PatternCurveAnchorSideConstants': {'sePatternCurveLeftSide'},
}
MEASURED_FEATURE_CONSTANTS={'igLeft':1,'igRight':2,'igSymmetric':3,'igFinite':13,'igNormal':20,'igReverseNormal':192}

def constant(group,name):
    if name not in ENUM_NAMES[group]:raise TypeError('unknown enum '+group+'.'+name)
    if group=='FeaturePropertyConstants' and name in MEASURED_FEATURE_CONSTANTS:return MEASURED_FEATURE_CONSTANTS[name]
    if name in ('igLeft','igRight','igSymmetric','igNormalSide','igReverseNormalSide'):return {'igLeft':1,'igRight':2,'igSymmetric':3,'igNormalSide':2,'igReverseNormalSide':1}[name]
    return group+'.'+name

# Array type/count contracts are separate from generator descriptors.
ARRAY_TYPES={
 ('Relations3d','AddRigidSet'):{1:'Occurrence'},
 ('Relations3d','AddPlanarCam'):{1:'Face'}, ('Relations3d','AddBarrelCam'):{1:'Edge'}, ('Relations3d','AddPath'):{1:'Edge'},
 ('Threads','AddEx'):{2:'Face',3:'Face'},
 ('ExtrudedCutouts','AddThroughAllMultiBody'):{1:'Profile',5:'Body'},
 ('ExtrudedCutouts','AddFiniteMultiBody'):{1:'Profile',6:'Body'},
 ('Relations3d','AddTangent'):{2:'Double',3:'Double'},
 ('helpers','AssemblyState'):{1:'Occurrence'},
 ('helpers','ValidateLoftSections'):{0:'Profile',1:'Object'}, ('helpers','Path3D'):{1:'Double'},
 ('Models','AddFiniteExtrudedProtrusion'):{1:'Profile'}, ('Models','AddFiniteBaseHelix'):{3:'Profile'}, ('Models','AddFiniteRevolvedProtrusion'):{1:'Profile'},
 ('Models','AddSweptProtrusion'):{1:'Profile',2:'Int32',4:'Profile',5:'Int32',6:'Object'},
 ('Models','AddLoftedProtrusion'):{1:'Profile',2:'Int32',3:'Object'},
 ('Rounds','Add'):{1:'Edge',2:'Double'}, ('Rounds','AddVariable'):{1:'Edge',3:'Vertex',4:'Double'},
 ('Chamfers','AddEqualSetback'):{1:'Edge'}, ('Chamfers','AddUnequalSetback'):{2:'Edge'}, ('Chamfers','AddSetbackAngle'):{2:'Edge'},
 ('Patterns','AddByFill'):{3:'Profile'}, ('Thinwalls','Add'):{2:'Face'}, ('Relations3d','AddPlanar'):{3:'Double',4:'Double'}, ('Patterns','AddByCircular'):{5:'Double'},
}
ARRAY_TYPES[('BSplineCurves2d','AddByPointsWithCloseOption')]={2:'Double'}
ARRAY_TYPES[('helpers','CheckPlacements')]={1:'Double'}
ARRAY_TYPES[('helpers','CheckBodyFaces')]={1:'Int32'}
ARRAY_TYPES[('helpers','CheckProbes')]={1:'Double'}
for member in ('AddByCurve','AddByCurveEx'):
    ARRAY_TYPES[('Patterns',member)]={4:'Edge',12:'Edge'}
for member in ('AddByCurveSync','AddByCurveSyncEx'):
    ARRAY_TYPES[('Patterns',member)]={3:'Edge'}
for member in ('AddByFill','AddByFillEx'):
    ARRAY_TYPES[('Patterns',member)]={3:'Profile'}
ARRAY_TYPES[('Patterns','AddByCircularEx')]={5:'Double'}
FEATURE_TYPES={'MultiEdgeFlange','ContourFlange','Unbend','Rebend','CloseCorner','Hem','Flange','Tab','Hole','ExtrudedProtrusion','ExtrudedCutout','RevolvedProtrusion','RevolvedCutout','Round','Chamfer','Thinwall','Pattern','MirrorCopy','SweptProtrusion','LoftedProtrusion'}
# Zero-based count/array argument pairs. Only input arrays are included;
# GetBodyArray returns its count and array through output parameters.
COUNT_ARRAY_PAIRS = {
    ('Rounds', 'Add'): ((0, 1), (0, 2)),
    ('Rounds', 'AddVariable'): ((0, 1), (2, 3), (2, 4)),
    ('Chamfers', 'AddEqualSetback'): ((0, 1),),
    ('Chamfers', 'AddUnequalSetback'): ((1, 2),),
    ('Chamfers', 'AddSetbackAngle'): ((1, 2),),
    ('Relations3d', 'AddRigidSet'): ((0, 1),),
    ('Models', 'AddFiniteExtrudedProtrusion'): ((0, 1),),
    ('Models', 'AddFiniteRevolvedProtrusion'): ((0, 1),),
    ('Models', 'AddFiniteBaseHelix'): ((2, 3),),
    ('Models', 'AddSweptProtrusion'): ((0, 1), (0, 2), (3, 4), (3, 5)),
    ('Models', 'AddLoftedProtrusion'): ((0, 1), (0, 2)),
    ('ExtrudedCutouts', 'Add'): ((0, 1),),
    ('ExtrudedCutouts', 'AddThroughAllMultiBody'): ((0, 1), (4, 5)),
    ('ExtrudedCutouts', 'AddFiniteMultiBody'): ((0, 1), (5, 6)),
    ('MirrorCopies', 'Add'): ((1, 2),),
    ('Threads', 'Add'): ((1, 2), (1, 3)),
    ('Threads', 'AddEx'): ((1, 2), (1, 3)),
}
for member in SIGNATURES['Patterns']:
    if member.startswith('Add'):
        COUNT_ARRAY_PAIRS['Patterns', member] = ((0, 1),)
COUNT_ARRAY_PAIRS['Patterns', 'Add'] = ((0, 1),)
for member in ('AddByFill', 'AddByFillEx'):
    COUNT_ARRAY_PAIRS['Patterns', member] += ((2, 3),)
for member in ('AddByCurve', 'AddByCurveEx'):
    COUNT_ARRAY_PAIRS['Patterns', member] += ((3, 4), (11, 12))
for member in ('AddByCurveSync', 'AddByCurveSyncEx'):
    COUNT_ARRAY_PAIRS['Patterns', member] += ((2, 3),)
for kind in ('Intersects', 'Splits', 'Subtracts', 'Unions',
             '_IIntersectsAuto', '_ISplitsAuto', '_ISubtractsAuto', '_IUnionsAuto'):
    for member in (('Add', 'AddEx') if 'Subtracts' in kind else ('Add',)):
        COUNT_ARRAY_PAIRS[kind, member] = ((0, 1), (2, 3))
for kind in ('CopyConstructions', '_ICopyConstructionsAuto'):
    for member in ('Add', 'AddEx'):
        COUNT_ARRAY_PAIRS[kind, member] = ((11, 12),)


def validate_array_counts(kind, name, args):
    for count, index in COUNT_ARRAY_PAIRS.get((kind, name), ()):
        actual = len(args[index])
        if args[count] != actual:
            detail = ''
            if (kind, name) in (('Rounds', 'Add'), ('Chamfers', 'AddEqualSetback')):
                detail = ('; Solid Edge silently truncates a longer edge array '
                          'to the first edge when count is 1')
            raise TypeError(f'{kind}.{name}: count argument {count + 1} '
                            f'is {args[count]}, array argument {index + 1} '
                            f'has length {actual}{detail}')


def validate_call(kind,name,args):
    key=(kind,name)
    for index,want in ARRAY_TYPES.get(key,{}).items():
        arg=args[index]
        if kind=='Models' and name in ('AddSweptProtrusion','AddLoftedProtrusion'):
            origin=6 if name=='AddSweptProtrusion' else 3
            if index==origin:
                if arg is None or isinstance(arg,DoubleMatrix):continue
                if not isinstance(arg,TypedArray) or arg.element!='Object':raise TypeError('Origins array shape')
            elif want=='Profile':
                if arg.element not in ('Profile','Object') or any(not isinstance(v,Node) or v.kind!='Profile' for v in arg):raise TypeError('Profile array shape')
            elif want=='Int32':
                if arg.element not in ('Int32','Object','FeaturePropertyConstants') or any(not isinstance(v,int) for v in arg):raise TypeError('cross section enum array shape')
        elif arg.element!=want:raise DispatchTypeMismatch(kind+'.'+name)
    for index in SIGNATURES[kind][name][2]:
        if args[index] is None or isinstance(args[index],DoubleMatrix):continue
        element=args[index].element
        if (kind in ('Patterns','MirrorCopies')) and index in (1 if kind=='Patterns' else 2,):
            mixed=kind=='MirrorCopies' and element=='Object' and len({v.kind for v in args[index] if isinstance(v,Node)})>1 and all(isinstance(v,Node) and v.kind in FEATURE_TYPES for v in args[index])
            if element not in FEATURE_TYPES and not mixed:raise DispatchTypeMismatch(kind+'.'+name)
    validate_array_counts(kind, name, args)
    if key==('Patterns','AddByCircular'):
        if len(args[5])!=3:raise TypeError('AxisPoint requires three world coordinates')
        if args[3]<2 or args[4]==0:raise TypeError('invalid circular spacing/count')
    if kind=='Models' and name in ('AddSweptProtrusion','AddLoftedProtrusion'):
        origin=6 if name=='AddSweptProtrusion' else 3
        if args[origin] is not None and any(not isinstance(pair,TypedArray) or pair.element!='Double' or len(pair)!=2 for pair in args[origin]):raise TypeError('Origins requires Double pairs')
        if args[origin+1] is not None and not (isinstance(args[origin+1],TypedArray) and args[origin+1].element=='Object' and len(args[origin+1])==0):raise TypeError('SegmentMaps must be Nothing or empty Object array')
        if args[origin+2]!=1:raise TypeError('material side requires igLeft')
    if kind=='Models' and name.startswith('Add'):

        if name in ('AddFiniteExtrudedProtrusion','AddFiniteRevolvedProtrusion') and args[0]!=len(args[1]):raise TypeError('profile count mismatch')
        if name=='AddFiniteExtrudedProtrusion' and (args[2] not in (1,2,3) or args[3]<=0):raise TypeError('invalid finite extrusion parameters')
        if name=='AddSweptProtrusion' and (args[0]!=len(args[1]) or args[3]!=len(args[4]) or len(args[5])!=args[3]):raise TypeError('sweep count mismatch')
        if name=='AddLoftedProtrusion':
            if args[0]!=len(args[1]) or len(args[2])!=args[0]:raise TypeError('loft count mismatch')
            validate_loft_sections(args[1])
            if args[3] is not None:
                for profile,origin in zip(args[1],args[3]):
                    lines=profile.values.get('lines',[])
                    if lines and not any(point_on_segment(origin,line[:2],line[2:]) for line in lines):
                        raise RuntimeError('Loft traversal origin must lie on section boundary')
    references={
      ('Profiles','Add'):{0:('Plane',)},
      ('Profile','SetAxisOfRevolution'):{0:('Line',)},
      ('RefPlanes','AddParallelByDistance'):{0:('Plane','Face')},
      ('RefPlanes','AddAngularByAngle'):{0:('Plane','Face'),3:('Edge',)},
      ('Models','AddFiniteRevolvedProtrusion'):{2:('Axis',)},
      ('Holes','AddFinite'):{0:('Profile',),3:('HoleData',)},
      ('Holes','AddThroughAll'):{0:('Profile',),2:('HoleData',)},
      ('Holes','AddFromTo'):{0:('Profile',),1:('Face',),2:('Face',),3:('HoleData',)},
      ('Relations3d','AddGround'):{0:('Occurrence',)},
      ('Relations3d','AddPlanar'):{0:('Reference',),1:('Reference',)},
      ('Relations3d','AddAngular'):{0:('Reference',),1:('Reference',)},
      ('Relations3d','AddAxial'):{0:('Reference',),1:('Reference',)},
      ('Relations3d','AddTangent'):{0:('Reference',),1:('Reference',)},
      ('Document','CreateReference'):{0:('Occurrence',),1:('Face','Edge')},
    }
    for i,kinds in references.get(key,{}).items():
        if not isinstance(args[i],Node) or args[i].kind not in kinds:raise TypeError(name+': wrong interface at '+str(i))
    if kind=='Profile' and name=='End'  and args not in ((1,),(8,),(12,),(8193,)):raise TypeError('Profile.End requires closed=1 or open no-self-intersection=8/single-chain=12')
    if kind=='Relations2d' and name=='AddKeypoint':
        if args[0].kind=='Line' and args[1] not in (0,1) or args[2].kind=='Line' and args[3] not in (0,1):raise TypeError('line keypoints are 0/1')
    if kind in ('ExtrudedProtrusions','ExtrudedCutouts','RevolvedProtrusions','RevolvedCutouts','Holes') and name.startswith('Add') and not name.endswith('MultiBody'):
        if args[0].kind!='Profile':raise TypeError('Profile interface required')
    if kind=='Thinwalls' and args[0] not in ('FeaturePropertyConstants.igInside','FeaturePropertyConstants.igOutside'):raise TypeError('Thinwall thickness side requires igInside/igOutside')
    if kind in ('Patterns','MirrorCopies'):
        count,index=(1,2) if kind=='MirrorCopies' else (0,1)
        if args[count]!=len(args[index]):raise TypeError('feature count mismatch')



def profile_area(profile):
    """Area (m^2) of a profile drawn as one circle or as closed straight loops; None for anything else."""
    lines=profile.values.get('lines',[])
    if profile.values.get('circle') and not lines:return math.pi*profile.values['radius']**2
    if not lines or profile.values.get('circle') or any(getattr(segment,'kind',None)=='Arc' for segment in profile.values.get('segments',[])):return None
    left=[((a,b),(c,d)) for a,b,c,d in lines];total=0.0
    while left:
        start,end=left.pop(0);loop=[start,end]
        while end!=start:
            nxt=next((k for k,(a,b) in enumerate(left) if a==end),None)
            if nxt is None:return None
            end=left.pop(nxt)[1];loop.append(end)
        total+=abs(sum(loop[i][0]*loop[i+1][1]-loop[i+1][0]*loop[i][1] for i in range(len(loop)-1)))/2
    return total


def point_on_segment(point,a,b):
    ab=[y-x for x,y in zip(a,b)];ap=[y-x for x,y in zip(a,point)]
    length=sum(v*v for v in ab)
    t=sum(x*y for x,y in zip(ap,ab))/length if length else 0
    return -1e-7<=t<=1+1e-7 and all(abs(x-t*y)<1e-7 for x,y in zip(ap,ab))

def validate_loft_sections(profiles):
    for i,p in enumerate(profiles):
        if p.values.get('ended')!=1:raise RuntimeError('Loft section must use Profile.End(1)')
        for q in profiles[:i]:
            if p.values.get('profile_set') is q.values.get('profile_set'):
                raise RuntimeError('Loft sections share a ProfileSet')
            a,b=p.values['refplane'].values,q.values['refplane'].values
            if a['plane']==b['plane'] and abs(a.get('offset',0)-b.get('offset',0))<1e-7:
                raise RuntimeError('Coincident loft section planes')


def unique(matches,label):
    if len(matches)!=1:raise RuntimeError(label+' selector expected one match; found '+str(len(matches)))
    return matches[0]

def select_face(candidates,point,normal):
    return unique([f for f in candidates if all(lo-1e-7<=p<=hi+1e-7 for p,lo,hi in zip(point,f.values['low'],f.values['high'])) and sum(a*b for a,b in zip(normal,f.values['normal']))>.999999], 'face')

def select_edge(candidates,point,axis):
    return unique([e for e in candidates if e.values['high'][axis]-e.values['low'][axis]>1e-7 and all(lo-1e-7<=p<=hi+1e-7 and (k==axis or hi-lo<1e-7) for k,(p,lo,hi) in enumerate(zip(point,e.values['low'],e.values['high'])))], 'straight edge')

def box_topology(app,low,high):
    faces=[];edges=[]
    for axis in range(3):
        for sign in (-1,1):
            f=Node(app,'Face');lo=list(low);hi=list(high);lo[axis]=hi[axis]=low[axis] if sign==-1 else high[axis];normal=[0,0,0];normal[axis]=sign
            f.values.update(low=lo,high=hi,normal=normal,plane=['YZ','XZ','XY'][axis]);faces.append(f)
    for axis in range(3):
        other=[k for k in range(3) if k!=axis]
        for a in (0,1):
            for b in (0,1):
                e=Node(app,'Edge');lo=list(low);hi=list(high)
                for k,choice in zip(other,(a,b)):lo[k]=hi[k]=(high if choice else low)[k]
                e.values.update(low=lo,high=hi);edges.append(e)
    for index,e in enumerate(edges):e.values['ID']=index+1
    for index,f in enumerate(faces):
        f.values['ID']=index+1
        f.values['edges']=[e for e in edges if all(f.values['low'][k]-1e-7<=e.values['low'][k] and e.values['high'][k]<=f.values['high'][k]+1e-7 for k in range(3))]
    return faces,edges


def body_volume(doc):
    volumes=[m.values['volume'] for m in doc.values.get('models',[])]
    if any(not math.isfinite(v) or v<=0 for v in volumes):raise RuntimeError('Invalid body volume')
    return sum(volumes)


def adjacent_faces(model,edge):
    # Face edge IDs remain stable across wrappers; Edge has no Faces member.
    return [face for face in model.values['faces'] if any(e.values['ID']==edge.values['ID'] for e in face.values['edges'])]



class Node:
    def __init__(self, app, kind, label=None):
        self.app, self.kind, self.label = app, kind, label or kind
        self.values = {'Status': 1216476310} if kind in FEATURE_TYPES else {}
        self.parent=None
        self.children={}

    def child(self, name):
        if name not in self.children:
            child=Node(self.app,CHILDREN[self.kind][name]);child.parent=self;self.children[name]=child
        return self.children[name]

    def set(self, name, value):
        if name not in SETTERS.get(self.kind, set()):
            raise TypeError('invalid setter: '+self.kind+'.'+name)
        if self.kind == 'Document' and name == 'ModelingMode' and value != 2:
            raise TypeError('Ordered mode must be 2')
        self.app.record(self.kind+'.'+name, value)
        self.values[name] = value

    def created_feature(self,name,model,kind,delta):
        member=self.kind+'.'+name
        feature=Node(self.app,kind)
        feature.values['Status']=self.app.feature_status.get(member,1216476310)
        if feature.values['Status']!=1216476310:delta=0
        delta=self.app.volume_effect.get(member,delta)
        feature.values['volume_effect']=delta
        model.values.setdefault('features',[]).append(feature)
        model.values['volume']=model.values.get('volume',0)+delta
        if self.kind=='Models' and self.parent is not None:
            self.parent.values.setdefault('models',[]).append(model)
            model.values['thickness']=self.parent.values.get('seSheetMetalGlobalMaterialThickness',.002)
        return feature

    def call(self, name, *args):
        if name not in SIGNATURES.get(self.kind, {}):
            raise TypeError('invalid member: '+self.kind+'.'+name)
        count, result, arrays = SIGNATURES[self.kind][name]
        planes=None
        if self.kind=='Models' and name=='AddFiniteExtrudedProtrusion' and len(args)==8 and all(isinstance(p,Node) and p.kind=='Plane' for p in args[6:8]):
            # Measured on the test machine: the from and to planes come after the distance; the extent is the span between them.
            for plane in args[6:8]:
                if not isinstance(plane,Node) or plane.kind!='Plane':raise TypeError('from/to must be planes')
            planes=(args[6].values.get('offset',0),args[7].values.get('offset',0))
            args=(args[0],args[1],2,planes[1]-planes[0])+()
        if not MIN_ARGUMENTS.get((self.kind,name),count) <= len(args) <= count:
            raise TypeError(name+': argument count')
        for i in arrays:
            if self.kind=='Models' and name in ('AddSweptProtrusion','AddLoftedProtrusion') and i==(6 if name=='AddSweptProtrusion' else 3) and (args[i] is None or isinstance(args[i],DoubleMatrix)):continue
            if not isinstance(args[i], TypedArray):
                raise DispatchTypeMismatch(self.kind+'.'+name)
        validate_call(self.kind, name, args)
        self.app.record(self.kind+'.'+name, *args)
        if self.kind == 'helpers' and name == 'ValidateLoftSections':
            validate_loft_sections(args[0]);return None
        if self.kind=='helpers' and name=='MultiFlange':
            doc,model,payload,thickness,radius,neutral=args
            settings=json.loads(payload)
            width=model.values['high'][0]-model.values['low'][0]
            depth=model.values['high'][1]-model.values['low'][1]-radius-thickness
            area=thickness*(settings['height']/1000-2*(radius+thickness))+math.pi/2*(radius*thickness+thickness**2/2)
            model.values['high'][2]=settings['height']/1000
            collection=Node(self.app,'CloseCorners');collection.parent=model
            return collection.created_feature('Add',model,'CloseCorner',(width+depth)*area)
        if self.kind=='helpers' and name=='MakeHem':
            doc,model,kind,direction,gap,length,thickness,neutral=args
            radius=gap/2 if kind=='single' else thickness/2 if kind=='double' else 1.5*thickness
            straight=length-radius-thickness if kind=='single' else 4*thickness
            width=model.values['high'][0]-model.values['low'][0]
            # Independent open-hem cross-sectional area. Other hem shapes
            # are signature/health stand-ins, not geometry certificates.
            if kind=='single':
                delta=width*(thickness*(length-2*(radius+thickness))+math.pi/2*(2*radius*thickness+thickness**2))
            else:delta=1e-6
            collection=Node(self.app,'Hems');collection.parent=model
            return collection.created_feature('Add',model,'Hem',delta)
        if self.kind=='helpers' and name=='BodyOf':
            doc,index=args
            if not 1<=index<=len(doc.values.get('models',[])):raise RuntimeError('design body '+str(index)+' does not exist')
            body=Node(self.app,'Body');body.values['model']=doc.values['models'][index-1];return body
        if self.kind=='ExtrudedCutouts' and name in ('AddThroughAllMultiBody','AddFiniteMultiBody'):
            count,profiles,pside,plane_side=args[:4];bodies=args[-1];n=args[-2]
            if count!=len(profiles) or n!=len(bodies) or n<1:raise TypeError(name+': count differs from its array')
            if any(not isinstance(b,Node) or b.kind!='Body' for b in bodies):raise TypeError(name+': the body array holds bodies')
            if any(not isinstance(v,Node) or v.kind!='Profile' for v in profiles):raise TypeError(name+': the profile array holds profiles')
            if name=='AddFiniteMultiBody' and args[4]<=0:raise TypeError('finite depth must be positive')
            feature=self.created_feature(name,self.parent,'ExtrudedCutout',-1e-7)
            feature.values['bodies']=[b.values['model'] for b in bodies]
            # The cut lives in the model of its first body; it changes the volume of the bodies it was given.
            return feature
        if self.kind=='helpers' and name=='CheckBodyScope':
            doc,feature,expected=args
            bodies=feature.values.get('bodies',[]) if feature is not None else None
            if bodies is None:raise RuntimeError('multi-body cut: returned no feature')
            if not getattr(self.app,'body_array_unavailable',False) and len(bodies)!=expected and not (not bodies and expected==len(doc.values['models'])):raise _mismatch('cut body scope: '+str(len(bodies))+' bodies, expected '+str(expected))
            if getattr(self.app,'body_array_unavailable',False):
                self.app.record('CardNote','GetBodyArray unavailable; checking per-body faces and volumes')
                if any(m.values.get('volume',0)<=0 for m in doc.values['models']):raise _mismatch('body has no positive volume')
            self.app.record('CheckBodyScope',expected);return None
        if self.kind=='helpers' and name=='FaceCount':
            return _face_count(args[0])
        if self.kind=='helpers' and name=='CheckBodyFaces':
            doc,expected=args
            self.app.record('CheckBodyFaces',tuple(expected))
            # The mock's cuts are volume stand-ins, so the faces of a notched or perforated body are read by the real run;
            # the oracle checks that one count is given for each design body.
            if len(expected)!=len(doc.values.get('models',[])):raise _mismatch('faces per design body: '+str(len(doc.values.get('models',[])))+' bodies, '+str(len(expected))+' counts')
            doc.values.setdefault('readbacks',{})['body_faces']=[m.values.get('face_count',len(m.values.get('faces',[]))) for m in doc.values.get('models',[])]
            return None
        if self.kind=='helpers' and name=='SuppressRound':
            doc,model,feature=args
            if feature.kind!='Round':raise TypeError('SuppressRound takes a Round')
            before=body_volume(doc);feature.values['Suppress']=True
            doc.values.setdefault('readbacks',{})['round_suppressed']=feature.values['Suppress']
            model.values['volume']-=feature.values['volume_effect']   # the sharp edge comes back
            if body_volume(doc)<=before:raise _mismatch('the suppressed Round did not give the sharp edge back')
            self.app.record('Suppress',feature,True);return None
        if self.kind=='helpers' and name=='ThreadData':
            doc,designation,tolerance,nominal,diameter,internal,depth,offset,left=args
            if designation not in THREAD_TABLE:raise _mismatch('thread standard table: no row for designation '+designation)
            if not isinstance(internal,bool) or not isinstance(left,bool) or diameter<=0:raise TypeError('thread data arguments')
            data=Node(self.app,'HoleData');data.values.update(description=designation,nominal=0 if getattr(self.app,'zero_thread_nominal',False) else THREAD_TABLE[designation]/1000,left=left,offset=offset,depth=depth,internal=internal)
            if data.values['nominal']==0:self.app.record('CardNote','nominal diameter 0')
            self.app.record('ThreadData',designation,tolerance,round(nominal*1000,4),internal,depth,offset,left);return data
        if self.kind=='Threads' and name=='AddEx':
            data,count,cylinders,ends,physical=args[:5]
            if not isinstance(data,Node) or data.kind!='HoleData' or 'description' not in data.values:raise TypeError('Threads.AddEx takes thread HoleData')
            if count!=len(cylinders) or count!=len(ends):raise TypeError('cylinder count differs from its arrays')
            if cylinders.element!='Face' or ends.element!='Face' or not isinstance(physical,bool):raise TypeError('Threads.AddEx argument types')
            if getattr(self.app,'refuse_thread_face_arrays',False):
                raise _mismatch('Threads.AddEx Face arrays: E_INVALIDARG')
            feature=self.created_feature(name,self.parent,'Thread',-1e-9 if physical else 0)
            feature.values.update(physical=physical,description=data.values['description'])
            self.parent.values['threads']=self.parent.values.get('threads',0)+1
            if physical:self.parent.values['face_count']=self.parent.values.get('face_count',len(self.parent.values.get('faces',[])) or 3)+2   # the helical faces
            return feature
        if self.kind=='helpers' and name=='CheckThread':
            doc,model,feature,data,designation,physical,faces_before,volume_before=args
            if feature is None or model.values.get('threads',0)<1:raise _mismatch('Threads.Count is 0 after Threads.AddEx')
            after=_face_count(doc)
            if physical and (after<=faces_before or abs(body_volume(doc)-volume_before)<=abs(volume_before)*1e-9):raise _mismatch('modeled thread added no helical faces or changed no volume')
            if not physical and after!=faces_before:raise _mismatch('cosmetic thread changed the face count')
            doc.values.setdefault('readbacks',{})['thread']=dict(internal=data.values['internal'],description=data.values['description'],nominal_diameter=data.values['nominal']*1000,left_handed=data.values['left'],offset=data.values['offset']*1000,depth=None if data.values['depth']<0 else data.values['depth']*1000,modeled=physical,suppressed=feature.values.get('Suppress',False))
            self.app.record('CheckThread',designation,physical);return None
        if self.kind=='helpers' and name=='CheckHolePattern':
            self.app.record('CheckHolePattern',*args[1:]);return None
        if self.kind=='helpers' and name=='SplitFaceBy':
            self.app.record('SplitFaceBy');return None
        if self.kind=='helpers' and name=='TrimBody':
            model,plane,side=args;axis={'XY':2,'XZ':1,'YZ':0}[plane.values.get('plane','XY')];cut=plane.values.get('offset',0)
            low,high=model.values['low'],model.values['high'];share=(cut-low[axis])/(high[axis]-low[axis])
            if side==5:high[axis]=cut;model.values['volume']*=share
            else:low[axis]=cut;model.values['volume']*=1-share
            self.app.record('TrimBody',side);return None
        if self.kind=='helpers' and name=='SurfaceBody':
            doc,profile,side,depth=args;pts=profile.values.get('world_points',[])
            node=Node(self.app,'Surface');xs={round(q[0],9) for q in pts};ys={round(q[1],9) for q in pts}
            node.values.update(plane='YZ' if len(xs)==1 else 'XZ',offset=(list(xs)[0] if len(xs)==1 else list(ys)[0]))
            return node
        if self.kind=='helpers' and name=='NewBody':
            self.app.record('NewBody',args[1]);return None
        if self.kind=='helpers' and name=='IntersectBodies':
            doc,keep,tool=args;a,b=doc.values['models'][keep-1],doc.values['models'][tool-1]
            low=[max(x,y) for x,y in zip(a.values['low'],b.values['low'])];high=[min(x,y) for x,y in zip(a.values['high'],b.values['high'])]
            if any(l>=h for l,h in zip(low,high)):raise RuntimeError('intersect bodies do not overlap')
            # A cylinder lying inside the other body's plan: the overlap is the cylinder cut to the common height.
            cyl=b.values['volume']/(b.values['high'][2]-b.values['low'][2])*(high[2]-low[2])
            a.values.update(low=low,high=high,volume=cyl);a.values['features'][-1].values['volume_effect']=cyl-a.values['volume']
            doc.values['models'].remove(b);self.app.record('IntersectBodies',keep,tool);return None
        if self.kind=='helpers' and name=='SplitBody':
            doc,model,plane=args;axis={'XY':2,'XZ':1,'YZ':0}[plane.values.get('plane','XY')];cut=plane.values.get('offset',0)
            low,high=model.values['low'],model.values['high']
            if not low[axis]<cut<high[axis]:raise RuntimeError('split plane does not cross the body')
            share=(cut-low[axis])/(high[axis]-low[axis]);other=Node(self.app,'Model');other.values.update(low=list(low),high=list(high),volume=model.values['volume']*(1-share))
            model.values['volume']*=share;high2=list(high);high2[axis]=cut;low2=list(low);low2[axis]=cut
            other.values.update(low=low2);model.values.update(high=high2)
            doc.values['models'].append(other);self.app.record('SplitBody',cut);return None
        if self.kind=='helpers' and name=='FromToFace':
            model,collection,profile,plane,face,side=args
            return model.child(collection).call('AddFromTo',profile,1,plane,face)
        if self.kind=='helpers' and name=='ExtrudeTwoSided':
            doc,profile,up,down=args
            if not isinstance(profile,Node) or profile.kind!='Profile':raise TypeError('profile required')
            node=doc.child('Models').call('AddFiniteExtrudedProtrusion',1,TypedArray('Profile',[profile]),2,up)
            node.values['low'][2]-=down;area=sum(profile_area(profile) or 0 for _ in (0,))
            feature=node.values['features'][-1];feature.values['volume_effect']+=area*down;node.values['volume']+=area*down
            self.app.record('ExtrudeTwoSided',up,down)
            return node
        if self.kind=='helpers' and name=='TaperExtrusion':
            doc,feature,angle,inside=args
            model=doc.values['models'][-1];low,high=model.values['low'],model.values['high']
            w,h,d=high[0]-low[0],high[1]-low[1],high[2]-low[2];tan=math.tan(angle)*(1 if inside else -1)
            new=w*h*d-tan*d*d*(w+h)+4/3*tan*tan*d**3
            old=model.values['volume'];model.values['volume']=new
            if not inside:
                for k in (0,1):low[k]-=d*math.tan(angle);high[k]+=d*math.tan(angle)
            self.app.record('TaperExtrusion',angle,inside)
            return None
        if self.kind=='helpers' and name=='MakeFlatPattern':
            model=args[1];sizes=[(model.values['high'][k]-model.values['low'][k])*1000 for k in (0,1)]
            if model.values['high'][2]>.003:
                t=model.values['thickness'];r=args[0].values['seSheetMetalGlobalBendRadius'];k=args[0].values['seSheetMetalGlobalNeutralFactor']
                allowance=(model.values['high'][2]-2*(r+t)+(math.pi/2)*(r+k*t))*1000
                sizes=[v+allowance for v in sizes]
            args[0].values['flat']=sizes
        if self.kind=='helpers' and name=='ParametricPlate':
            doc,parameter,width,height,depth,expression=args
            if expression!=parameter+'/2':raise RuntimeError('Unsupported mock parameter expression')
            model=Node(self.app,'Model')
            low=[-width/2000,-height/2000,0];high=[width/2000,height/2000,depth/1000]
            model.values.update(low=low,high=high)
            model.values['faces'],model.values['edges']=box_topology(self.app,low,high)
            doc.child('Models').created_feature('AddFiniteExtrudedProtrusion',model,'ExtrudedProtrusion',width*height*depth/1e9)
            self.app.record('Parameter.binding',parameter,width,expression)
            return model
        if self.kind=='helpers' and name=='SuppressOccurrence':
            args[0].values['suppressed']=args[1]
        if self.kind=='helpers' and name=='AssemblyState':
            doc,occurrences,state,active,is_model=args
            for occurrence in occurrences:
                occurrence.values['suppressed' if is_model else 'Visible']=active==state if is_model else active=='Default'
            if not is_model:doc.values.setdefault('readbacks',{})['occurrence_visible']=[o.values['Visible'] for o in occurrences]
        if self.kind=='helpers' and name=='CheckAssembly':
            doc,components,relations,joints=args
            actual=sum(not o.values.get('suppressed',False) for o in doc.values.get('occurrences',[]))
            measured_relations=len(doc.values.get('relations',[]))
            if (components>=0 and actual!=components) or measured_relations!=relations:
                ex=RuntimeError(f'assembly components: measured {actual}, expected {components}; relationships: measured {measured_relations}, expected {relations}')
                ex.expectation_mismatch=True
                raise ex
        if self.kind == 'helpers' and name=='CheckJoint':
            self.app.record('Joint.measured',args[1],self.app.joint_status,self.app.joint_detailed_status,self.app.joint_references)
            if self.app.joint_status!=1 or self.app.joint_detailed_status!=1 or not self.app.joint_references:
                ex=RuntimeError('joint gate: measured status='+str(self.app.joint_status)+' detailed='+str(self.app.joint_detailed_status)+' references='+str(self.app.joint_references)+'; expected solved status=1, detailed=1, two references')
                ex.expectation_mismatch=True
                raise ex
        if self.kind=='helpers' and name=='Path3D':
            doc,points=args
            if len(points)%3 or len(points)<6 or any(not isinstance(v,(int,float)) or not math.isfinite(v) for v in points):raise TypeError('3D path needs finite XYZ triples, at least two points')
            node=Node(self.app,'Path3D');node.values['points']=[tuple(points[i:i+3]) for i in range(0,len(points),3)]
            return node
        if self.kind=='helpers' and name=='Sweep3D':
            doc,path,section=args
            if not isinstance(path,Node) or path.kind!='Path3D':raise TypeError('Sweep3D requires a 3D path')
            if not isinstance(section,Node) or section.kind!='Profile' or not section.values.get('radius'):raise TypeError('Sweep3D requires a circular profile')
            # Independent analytic oracle: a mitered/corner sweep of a circle has volume area x centreline length.
            length=sum(math.dist(a,b) for a,b in zip(path.values['points'],path.values['points'][1:]))
            node=Node(self.app,'Model')
            self.created_feature('Sweep3D',node,'SweptProtrusion',length*math.pi*section.values['radius']**2)
            doc.values.setdefault('models',[]).append(node)
            return node
        if self.kind=='helpers' and name=='SpiralCoil':
            doc,section,axis,cx,cy,cz,pitch,turns,right=args
            if axis!='Y':raise TypeError('SpiralCoil: only the Y axis is measured')
            if not isinstance(section,Node) or section.kind!='Profile' or not section.values.get('radius'):raise TypeError('SpiralCoil requires a circular profile')
            if not all(isinstance(v,(int,float)) and math.isfinite(v) for v in (cx,cy,cz,pitch,turns)) or pitch<=0 or turns<=0 or not isinstance(right,bool):raise TypeError('SpiralCoil: bad spiral numbers')
            # Independent analytic oracle: the Archimedean spiral r = r0 + pitch*theta/(2 pi), swept by the circle.
            r0=math.hypot(cx,cz);k=pitch/(2*math.pi);n=4000;end=2*math.pi*turns
            length=sum(math.hypot(r0+k*(i+0.5)*end/n,k)*end/n for i in range(n))
            node=Node(self.app,'Model')
            self.created_feature('SpiralCoil',node,'SweptProtrusion',length*math.pi*section.values['radius']**2)
            doc.values.setdefault('models',[]).append(node)
            return node
        if self.kind == 'helpers' and name == 'BodyVolume':
            return body_volume(args[0])
        if self.kind == 'helpers' and name == 'CheckFeature':
            doc,feature,before,effect,label,is_model=args
            if feature is None:raise RuntimeError(label+': returned no feature')
            if is_model:feature=feature.values['features'][-1]
            status=feature.values.get('Status')
            self.app.record('Feature.Status',feature,status)
            if status!=1216476310:raise RuntimeError(label+': feature Status='+str(status)+' (expected igFeatureOK)')
            after=body_volume(doc)
            tolerance=max(1e-15,abs(before)*1e-9)
            if abs(after-before)<=tolerance or effect=='add' and after<=before+tolerance:
                raise RuntimeError(label+': feature changed nothing or did not add material; volume before='+str(before)+' after='+str(after)+' m^3')
            if label in ('model.Flanges.Add','model.MultiEdgeFlanges.Add'):
                model=doc.values['models'][0];low,high,direction=self.app.flange_before
                if direction=='+Z' and model.values['high'][2]<=high[2]+1e-7 or direction=='-Z' and model.values['low'][2]>=low[2]-1e-7:
                    raise RuntimeError(label+': flange did not grow in requested direction '+direction)
            return None
        if self.kind == 'helpers' and name in ('FlangeExtent','FlangeWidth1','FlangeWidth2'):
            # Real test-machine run: this edge starts at its high end. The from-end types count from the edge's own start (138)
            # or end (139) vertex; the both-ends type (140) takes the start-vertex offset first.
            edge,kind=args[0],args[1];starts_low=edge.values.get('starts_low',False)
            if name=='FlangeExtent':return 140 if kind=='offset' else (138 if starts_low else 139)
            first,second=args[2],args[3]
            swap=kind=='offset' and not starts_low
            if name=='FlangeWidth1':return second if swap else first
            return first if swap else second
        if self.kind == 'helpers' and name == 'FlangeDiagnostic':
            model,direction,edge,side,height,radius,neutral,angle=args
            self.app.flange_before=(model.values['low'][:],model.values['high'][:],direction)
            self.app.flange_diagnostic='MultiEdgeFlanges.Add endpoints(m)='+str(edge.values['low'])+' -> '+str(edge.values['high'])+'; side='+str(side)+', length(m)='+str(height)+', radius and neutral factor taken from the document rules ('+str(radius)+', '+str(neutral)+'), angle(rad)='+str(angle)+', one edge'
            if height<=0:raise RuntimeError('FlangeLength must be positive metres')
            return None
        if self.kind=='Occurrences' and name=='AddByFilename':
            occurrence=Node(self.app,'Occurrence');occurrence.parent=self.parent
            occurrence.values['plain']=str(args[0]).lower().endswith('.par')
            self.parent.values.setdefault('occurrences',[]).append(occurrence)
            return occurrence
        if self.kind=='Relations3d' and name.startswith('Add'):
            relation=Node(self.app,result);relation.parent=self.parent
            self.parent.values.setdefault('relations',[]).append(relation)
            return relation
        if self.kind=='Ground' and name=='Delete':
            self.parent.values['relations'].remove(self)
        if self.kind == 'Documents':
            if args[0] not in ('SolidEdge.PartDocument','SolidEdge.AssemblyDocument','SolidEdge.SheetMetalDocument'):
                raise TypeError('unsupported document ProgID')
            doc = Node(self.app, result)
            doc.values['progid']=args[0]
            self.app.opened.append(doc)
            return doc
        if self.kind == 'helpers' and name == 'ComponentFile':
            # The emitted helper builds the component part (DBuildPart, with its STEP) beside the assembly.
            filename=self.app.folder/(args[1]+'.par')
            if not filename.exists():
                filename.write_text('recording fixture');filename.with_suffix('.step').write_text(step_text(1))
            return str(filename)
        if self.kind == 'helpers' and name in ('SubAssemblyFile','FamilyPartFile','MirroredPartFile','CopyPartFile'):
            # Built (or copied) beside the assembly: <name>.asm for a subassembly, <name>.par for a part.
            stem=args[2] if name in ('MirroredPartFile','SubAssemblyFile') else args[1]
            filename=self.app.folder/(stem+('.asm' if name=='SubAssemblyFile' else '.par'))
            if name=='CopyPartFile' and not Path(args[0]).is_file():raise RuntimeError('Missing source part '+str(args[0]))
            if not filename.exists():filename.write_text('recording fixture')
            return str(filename)
        if self.kind == 'helpers' and name in ('PlaceFamilyMember','MirrorOccurrence'):
            occurrence=Node(self.app,'Occurrence');occurrence.parent=args[0]
            args[0].values.setdefault('occurrences',[]).append(occurrence)
            return occurrence
        if self.kind == 'helpers' and name == 'PatternOccurrence':
            doc,occurrence,kind,count,step,direction=args
            if kind not in ('linear','circular') or count<2 or step<=0:raise TypeError('pattern '+str(kind)+' x'+str(count))
            # Measured on the test machine: Occurrences lists every pattern copy twice.
            for _ in range(2*(count-1)):
                copy=Node(self.app,'Occurrence');copy.parent=doc;doc.values.setdefault('occurrences',[]).append(copy)
            return None
        if self.kind == 'helpers' and name in ('AxialZ','PlaneAlign'):
            relation=Node(self.app,result);relation.parent=args[0]
            args[0].values.setdefault('relations',[]).append(relation)
            return relation
        if self.kind == 'helpers' and name == 'BallJoint':
            args[0].values.setdefault('relations',[]).extend(['point']*3)
            for _ in range(3):self.app.record('Joint.measured','point',self.app.joint_status,self.app.joint_detailed_status,self.app.joint_references)
            return None
        if self.kind=='Occurrence' and name=='PutTransform':
            self.values['pose']=tuple(args)
            return None
        if self.kind == 'helpers' and name == 'CheckPlacements':
            # Placement oracle for assemblies of plain part occurrences (no subassembly, pattern, mirror or family member):
            # each occurrence's last PutTransform as t (mm) and R (one turn about X, Y or Z), matched like the VB helper.
            doc,expected=args
            # Solid Edge lists no placement for a suppressed part (measured), so neither does the oracle.
            occurrences=[o for o in doc.values.get('occurrences',[]) if not o.values.get('suppressed')]
            if occurrences and all(o.values.get('plain') and 'pose' in o.values for o in occurrences):
                leaves=[]
                for o in occurrences:
                    x,y,z,ax,ay,az=o.values['pose']
                    if sum(1 for a in (ax,ay,az) if a)>1:return None
                    R=[[1,0,0],[0,1,0],[0,0,1]]
                    for k,a in enumerate((ax,ay,az)):
                        if a:
                            c,s_=math.cos(a),math.sin(a);i,j=[(1,2),(2,0),(0,1)][k]
                            R=[[1 if r==q else 0 for q in range(3)] for r in range(3)];R[i][i]=c;R[j][j]=c;R[i][j]=-s_;R[j][i]=s_
                    leaves.append([x*1000,y*1000,z*1000]+[v for row in R for v in row])
                values=list(expected);used=[False]*len(leaves);misses=[]
                for e in range(len(values)//14):
                    want=values[e*14:e*14+12];check_t,check_r=values[e*14+12],values[e*14+13]
                    hit=next((l for l,leaf in enumerate(leaves) if not used[l] and all((j<3 and not check_t) or (j>=3 and not check_r) or abs(leaf[j]-want[j])<=(0.01 if j<3 else 1e-5) for j in range(12))),None)
                    if hit is None:misses.append('no part placed at t='+str(want[:3]))
                    else:used[hit]=True
                if len(leaves)!=len(values)//14:misses.append(str(len(leaves))+' part placements, expected '+str(len(values)//14))
                if misses:
                    ex=RuntimeError('; '.join(misses));ex.expectation_mismatch=True;raise ex
            return None
        if self.kind == 'helpers' and name == 'LockedAngleJoint':
            doc,block,pin,offset,angle=args
            doc.values.setdefault('relations',[]).append('rigid')
            self.app.record('Joint.measured','rigid',self.app.joint_status,self.app.joint_detailed_status,self.app.joint_references)
            return None
        if self.kind == 'helpers' and name == 'FusionJoint':
            doc,block,pin,kind,offset=args
            if kind not in ('rigid','revolute','slider'):raise TypeError('joint kind '+str(kind))
            doc.values.setdefault('relations',[]).extend([kind]*{'rigid':3,'revolute':2,'slider':2}[kind])
            for _ in range({'rigid':3,'revolute':2,'slider':2}[kind]):self.app.record('Joint.measured',kind,self.app.joint_status,self.app.joint_detailed_status,self.app.joint_references)
            return None
        if self.kind == 'helpers' and name == 'DriveJoint':
            if args[1] not in ('slider','revolute'):raise TypeError('only a slider or a revolute is driven')
            return None
        if self.kind == 'helpers' and name == 'Dependency':
            filename=self.app.folder/(args[0]+'.par')
            if not filename.is_file():raise RuntimeError('Missing successful native dependency '+args[0])
            return str(filename)
        if self.kind == 'helpers' and name == 'FaceAt':
            if 'faces' in args[0].values:
                try:return select_face(args[0].values['faces'],args[1:4],args[4:7])
                except RuntimeError:
                    # The mock models boxes only; a stand-in face for a body built from joined or polygonal sections.
                    if not args[0].values.get('nonbox'):raise
                    node=Node(self.app,'Face');node.values.update(plane='XY' if args[-1] else 'XZ' if args[-2] else 'YZ',low=list(args[1:4]),high=list(args[1:4]),normal=list(args[4:7]));return node
            node=Node(self.app,'Face');node.values['plane']='XY' if args[-1] else 'XZ' if args[-2] else 'YZ';return node
        if self.kind == 'helpers' and name == 'EdgeAt' and 'edges' in args[0].values:
            try:return select_edge(args[0].values['edges'],args[1:4],args[4])
            except RuntimeError:
                if not args[0].values.get('nonbox'):raise
                node=Node(self.app,'Edge');node.values.update(low=list(args[1:4]),high=list(args[1:4]));return node
        if self.kind=='helpers' and name in ('ChamferFace','OtherFace') and 'faces' in args[0].values:
            faces=adjacent_faces(args[0],args[1])
            if len(faces)!=2:raise RuntimeError('Chamfer edge must have two adjacent faces')
            if name=='OtherFace':return unique([f for f in faces if f.values['ID']!=args[2].values['ID']], 'opposite face')
            faces.sort(key=lambda f: str(f.values['low'])+';'+str(f.values['high']))
            return faces[int(args[2])]
        if self.kind == 'helpers' and name == 'VertexAt' and 'low' in args[0].values:
            edge=args[0];vertices=[]
            for key in ('low','high'):
                if all(abs(x-y)<1e-7 for x,y in zip(edge.values[key],args[1:])):vertices.append(Node(self.app,'Vertex'))
            return unique(vertices,'vertex')
        if self.kind == 'Models' and name in ('AddFiniteExtrudedProtrusion','AddBaseTab'):
            profile=args[0] if name=='AddBaseTab' else args[1][0]
            side=args[1] if name=='AddBaseTab' else args[2]
            depth=self.parent.values['seSheetMetalGlobalMaterialThickness'] if name=='AddBaseTab' else args[3]
            profiles=[profile] if name=='AddBaseTab' else list(args[1])
            points=[q for each in profiles for q in each.values.get('world_points',[])]
            node=Node(self.app,'Model')
            arcs=any(getattr(segment,'kind',None)=='Arc' for each in profiles for segment in each.values.get('segments',[]))
            if len({tuple(q) for q in points})>4 and not arcs:node.values['nonbox']=True
            areas=[profile_area(each) for each in profiles]
            if name=='AddFiniteExtrudedProtrusion' and all(a is not None for a in areas) and (len(profiles)>1 or profile.values.get('circle') or node.values.get('nonbox')):
                # Planar profiles drawn as straight loops or one circle: the exact prism, so the answer keys can be checked.
                axis={'XY':2,'XZ':1,'YZ':0}[profile.values.get('plane','XY')]
                low=[min(q[k] for q in points) for k in range(3)];high=[max(q[k] for q in points) for k in range(3)]
                circle=[each for each in profiles if each.values.get('circle')]
                if circle:
                    c=points[0];r=circle[0].values['radius']
                    for k in range(3):
                        if k!=axis:low[k]=c[k]-r;high[k]=c[k]+r
                if side==1:low[axis]-=depth
                elif side==3:low[axis]-=depth/2;high[axis]+=depth/2
                else:high[axis]+=depth
                node.values.update(low=low,high=high,nonbox=True)
                self.created_feature(name,node,'ExtrudedProtrusion',sum(areas)*depth)
                return node
            if points and not profile.values.get('circle') and not arcs:
                low=[min(p[k] for p in points) for k in range(3)];high=[max(p[k] for p in points) for k in range(3)]
                axis={'XY':2,'XZ':1,'YZ':0}[profile.values.get('plane','XY')]
                if side==1:low[axis]-=depth
                elif side==3:low[axis]-=depth/2;high[axis]+=depth/2
                else:high[axis]+=depth
                node.values['faces'],node.values['edges']=box_topology(self.app,low,high)
                node.values.update(low=low,high=high)
                volume=math.prod(hi-lo for lo,hi in zip(low,high))
            else:volume=1e-5
            if planes is not None and 'low' in node.values:
                node.values['low']=[v+(planes[0] if k==2 else 0) for k,v in enumerate(node.values['low'])];node.values['high']=[v+(planes[0] if k==2 else 0) for k,v in enumerate(node.values['high'])]
            self.created_feature(name,node,'Tab' if name=='AddBaseTab' else 'ExtrudedProtrusion',volume)
            return node
        if self.kind=='ContourFlanges' and name=='AddEx':
            profile,extent,side,distance,edge,flags,radius,relief,width,depth,corner=args[:11]
            if args[27].element!='Edge' or list(args[27])!=[edge]:raise TypeError('expected typed chained Edge array')
            if flags!=0 or any(v is None for v in args[:11]):raise TypeError('missing required contour argument')
            model=self.parent
            if edge not in model.values['edges']:raise RuntimeError('contour edge is not on base body')
            # Recording approximation only; native geometry remains a live-CAD check.
            lines=profile.values['lines'];length=sum(math.hypot(x2-x1,y2-y1) for x1,y1,x2,y2 in lines)
            feature=self.created_feature(name,model,'ContourFlange',length*.1*model.values['thickness'])
            model.values['high'][2]=.022
            return feature
        if self.kind=='Models' and name=='AddBaseContourFlange':
            profile,thickness_side,extent,side,width,radius,neutral=args[:7]
            if profile.values.get('ended')!=12:raise RuntimeError('contour flange needs the open profile checked with End(12)')
            if thickness_side is None:raise TypeError('thickness side is required by the installed call')
            if extent!=13 or side not in (1,2) or width<=0:raise TypeError('contour flange needs a finite extent, a side and a positive width')
            if any(v is not None for v in args[7:]):raise TypeError('mitre arguments are left out')
            points=profile.values['world_points'];t=self.parent.values['seSheetMetalGlobalMaterialThickness']
            low=[min(p[k] for p in points) for k in range(3)];high=[max(p[k] for p in points) for k in range(3)]
            legs=[math.dist(g[:2],g[2:4]) for g in (seg.values['geometry'] for seg in profile.values['segments'])]
            low[1],high[1]=0.0,width
            node=Node(self.app,'Model');node.values['nonbox']=True;node.values.update(low=low,high=high)
            # independent cross section: the L is the outer face; two straight legs and a quarter bend on the centreline
            volume=width*t*((legs[0]-radius-t)+(legs[1]-radius-t)+(math.pi/2)*(radius+t/2))
            self.created_feature(name,node,'ContourFlange',volume)
            return node
        if self.kind=='Models' and name=='Item' and 'models' in (self.parent.values if self.parent else {}):
            return self.parent.values['models'][args[0]-1]
        if self.kind=='helpers' and name=='CheckContourBase':
            doc,model,leg_a,leg_b,width,t,radius=args
            measured=model.values['volume']
            expected=width*t*((leg_a-radius-t)+(leg_b-radius-t)+(math.pi/2)*(radius+t/2))
            if abs(measured-expected)>expected*1e-4:raise RuntimeError('Contour flange volume matches neither side of the L')
            return None
        if self.kind=='helpers' and name=='FlatBendFace':
            face=Node(self.app,'Face');face.values.update(plane='flat bend');return face
        if self.kind=='helpers' and name=='BendFace':
            face=Node(self.app,'Face');face.values.update(plane='bend');return face
        if self.kind=='Unbends' and name=='Add':
            model=self.parent;face,bend=args
            if face.kind!='Face' or bend.kind!='Face':raise TypeError('Unbends.Add takes a stationary face and a bend face')
            if model.values['high'][2]<=.003:raise RuntimeError('nothing to unfold')
            t=model.values['thickness'];r=.001;k=.44;h=model.values['high'][2]
            developed=model.values['high'][1]+(h-2*(r+t)+(math.pi/2)*(r+k*t))
            width=model.values['high'][0]-model.values['low'][0]
            model.values['bent']=(model.values['high'][:],model.values['volume'])
            model.values['high'][1]=developed;model.values['high'][2]=t
            delta=t*width*developed-model.values['volume']
            model.values['nonbox']=True
            return self.created_feature(name,model,'Unbend',delta)
        if self.kind=='Rebends' and name=='Add':
            model=self.parent
            if not isinstance(args[0],Node) or args[0].kind!='Face':raise TypeError('Rebends.Add takes one face of the unfolded bend zone')
            if 'bent' not in model.values:raise RuntimeError('nothing to refold')
            high,volume=model.values.pop('bent')
            model.values['high']=high
            return self.created_feature(name,model,'Rebend',volume-model.values['volume'])
        if self.kind=='Document' and name=='SetGlobalParameter':
            self.values[str(args[0]).split('.')[-1]]=args[1]
        if self.kind=='Models' and name.startswith('Add'):
            node=Node(self.app,'Model')
            kind={'AddFiniteBaseHelix':'RevolvedProtrusion','AddFiniteRevolvedProtrusion':'RevolvedProtrusion','AddSweptProtrusion':'SweptProtrusion','AddLoftedProtrusion':'LoftedProtrusion'}[name]
            volume=1e-5
            if name=='AddSweptProtrusion':
                path,section=args[1][0],args[4][0]
                segments=path.values.get('segments',[])
                if segments and section.values.get('radius'):
                    lengths=[]
                    for segment in segments:
                        g=segment.values['geometry']
                        if segment.kind=='Line':lengths.append(math.hypot(g[2]-g[0],g[3]-g[1]))
                        else:
                            a,b=(g[2]-g[0],g[3]-g[1]),(g[4]-g[0],g[5]-g[1])
                            angle=math.atan2(a[0]*b[1]-a[1]*b[0],a[0]*b[0]+a[1]*b[1])%(2*math.pi)
                            lengths.append(math.hypot(*a)*angle)
                    volume=sum(lengths if path.values.get('ended')==12 else lengths[:1])*math.pi*section.values['radius']**2
            self.created_feature(name,node,kind,volume)
            return node
        if self.kind=='Flanges' and name=='Add':
            model=self.parent;edge=args[0]
            if edge not in model.values.get('edges',[]):raise RuntimeError('Flange edge is not on the base body')
            if args[14]!='FeaturePropertyConstants.igNone' or args[15]!=0.0:raise TypeError('flange requires igNone offset and zero value')
            if args[13] not in ('FeaturePropertyConstants.igFlangeFullEdge','FeaturePropertyConstants.igFlangeStartFromEndEdge','FeaturePropertyConstants.igFlangeFromBothEndsOfEdge'):raise TypeError('unsupported flange extent')
            if args[1] not in (1,2) or args[2]<=0:raise TypeError('invalid flange side/length')
            # Real Solid Edge 2026 (test machine): a single-edge Flanges.Add in ordered mode makes a failed feature and no geometry.
            feature=self.created_feature(name,model,'Flange',0)
            feature.values.update(edge=edge,height=args[2],side=args[1],angle=args[12],Status=1216476311)
            return feature
        if self.kind=='MultiEdgeFlanges' and name=='Add':
            model=self.parent;count,edges,side,height=args[0],args[1],args[2],args[3]
            if len(args)!=26:raise TypeError('MultiEdgeFlanges.Add takes 26 arguments')
            if count!=len(edges) or count<1:raise TypeError('edge count differs from the edge array')
            if edges.element!='Object':raise TypeError('edges must be an Object array')
            for edge in edges:
                if edge not in model.values.get('edges',[]):raise RuntimeError('Flange edge is not on the base body')
            if side not in (1,2) or height<=0:raise TypeError('invalid flange side/length')
            extent,width,width2=args[16],args[17],args[18]
            full='FeaturePropertyConstants.igFlangeFullEdge'
            # Real test-machine run: the partial extents are the from-end types 138/139 (offset, width) and 140 (two offsets).
            if extent not in (full,138,139,140):raise TypeError('unsupported flange extent')
            if extent==full and (width is not None or width2 is not None):raise TypeError('full edge takes no width')
            if extent!=full and (width is None or width<0 or width2 is None or width2<0):raise TypeError('partial extent needs both numbers')
            if extent in (138,139) and width2<=0:raise TypeError('partial width needs a positive width')
            dim_side=args[6]
            if dim_side not in (None,'FeaturePropertyConstants.igOutsideDimension','FeaturePropertyConstants.igInsideDimension'):raise TypeError('DimSide takes the outside or inside dimension value')
            edge=edges[0]
            length=max(hi-lo for lo,hi in zip(edge.values['low'],edge.values['high']))
            fraction=1.0 if extent==full else (width2/length if extent in (138,139) else 1-(width+width2)/length)
            # Analytic flange using an outside height and 90 degree annular bend: subtract both base and upright
            # outside setbacks. Non-right angles have an approximate positive effect.
            thickness=model.values['thickness'];radius=.001;angle=args[15] if args[15] is not None else math.pi/2
            delta=fraction*length*(thickness*(height-2*(radius+thickness))+(math.pi/2)*(radius*thickness+thickness**2/2))
            feature=self.created_feature(name,model,'Flange',delta*count)
            feature.values.update(edge=edge,edges=list(edges),height=height,side=side,angle=angle,width=width,width2=width2,extent=extent,relief=args[7],dim_side=dim_side)
            if feature.values['volume_effect']>0:
                side=self.app.flange_side_override or side
                # The height is measured to the flange top; unless the outside dimension is chosen the top sits one
                # sheet thickness higher (real run: 20 on a 2 sheet rose to z 22).
                top=height if dim_side=='FeaturePropertyConstants.igOutsideDimension' else height+thickness
                if side==2:model.values['high'][2]=max(model.values['high'][2],top)
                else:model.values['low'][2]=min(model.values['low'][2],-top)
            return feature
        if self.parent is not None and self.parent.kind=='Model':
            if self.kind=='ExtrudedProtrusions' and name=='AddFinite' and profile_area(args[0]) is not None and args[0].values.get('world_points') and 'low' in self.parent.values:
                # A further protrusion drawn as straight loops or one circle: the exact prism, merged into the model's bounds.
                profile,_,side,depth=args;model=self.parent;points=profile.values['world_points']
                axis={'XY':2,'XZ':1,'YZ':0}[profile.values.get('plane','XY')]
                low=[min(q[k] for q in points) for k in range(3)];high=[max(q[k] for q in points) for k in range(3)]
                if profile.values.get('circle'):
                    r=profile.values['radius']
                    for k in range(3):
                        if k!=axis:low[k]=points[0][k]-r;high[k]=points[0][k]+r
                if side==1:low[axis]-=depth
                elif side==3:low[axis]-=depth/2;high[axis]+=depth/2
                else:high[axis]+=depth
                model.values['low']=[min(a,b) for a,b in zip(model.values['low'],low)];model.values['high']=[max(a,b) for a,b in zip(model.values['high'],high)]
                model.values['nonbox']=True
                return self.created_feature(name,model,'ExtrudedProtrusion',profile_area(profile)*depth)
            if self.kind in ('ExtrudedProtrusions',) and name.startswith('Add'):self.parent.values['nonbox']=True
            if name=='Item':return next(f for f in self.parent.values.get('features',[]) if f.kind==result)
            if name.startswith('Add') and result in FEATURE_TYPES:
                if self.kind=='Holes':self.parent.values['nonbox']=True   # a hole wall is a cylinder, not a box face
                delta=-1e-7 if self.kind in ('ExtrudedCutouts','RevolvedCutouts','Holes','Rounds','Chamfers','Thinwalls') else 1e-7
                return self.created_feature(name,self.parent,result,delta)
        if self.kind=='Relations2d' and name=='AddKeypoint':
            self.parent.values.setdefault('keypoints',[]).append(args)
        if self.kind in ('Lines2d','Arcs2d') and name.startswith('Add'):
            node=Node(self.app,result);node.values['geometry']=args
            self.parent.values.setdefault('segments',[]).append(node)
            if self.kind=='Lines2d':self.parent.values.setdefault('lines',[]).append(args)
            return node
        if self.kind=='Circles2d':self.parent.values.update(circle=True,radius=args[2])
        if self.kind=='Lines2d':self.parent.values.setdefault('lines',[]).append(args)
        if self.kind == 'RefPlanes' and name == 'AddParallelByDistance':
            node=Node(self.app,'Plane');node.values.update(args[0].values)
            node.values['offset']=args[0].values.get('offset',0)+args[1]*(1 if args[2]==2 else -1)
            return node
        if self.kind == 'helpers' and name == 'BasePlane':
            node=Node(self.app,'Plane');node.values['plane']=args[1];return node
        if self.kind == 'Profiles' and name == 'Add':
            node=Node(self.app,'Profile');node.values.update(plane=args[0].values.get('plane','XY'),refplane=args[0],profile_set=self.parent);return node
        if name == 'SaveAs':
            if self.app.alerts:
                raise RuntimeError('modal alerts enabled')
            if self.values.get('progid')!='SolidEdge.AssemblyDocument' and self.values.get('ModelingMode') != 2:
                raise RuntimeError('not Ordered')
            if str(args[0]).lower().endswith('.step') and self.values.get('progid')!='SolidEdge.AssemblyDocument':
                bodies=max(1,len(self.values.get('models',[])))
                Path(args[0]).write_text(step_text(1 if self.app.step_writes_one_body else bodies))
            elif self.values.get('progid')=='SolidEdge.AssemblyDocument' and str(args[0]).lower().endswith('.asm'):
                # A real assembly stores the absolute path of every part it places (measured on the test machine, 2026-11-25).
                Path(args[0]).write_bytes(b'recording fixture '+str(Path(args[0]).parent/'P01a.par').encode('utf-16-le'))
            else:
                Path(args[0]).write_text('recording fixture')
        if name == 'Close':
            self.app.closed.append(self)
        if name == 'End':
            self.values['ended']=args[0]
            if args[0]==12:
                segments=self.values.get('segments',[]);keys=self.values.get('keypoints',[])
                for a,b in zip(segments,segments[1:]):
                    if not any(k[0] is a and k[2] is b and k[1]==(2 if a.kind=='Arc' else 1) and k[3]==(1 if b.kind=='Arc' else 0) for k in keys):return -104
            return self.app.validation
        return Node(self.app, result, str(args[0]) if args else None) if result else None


class Application(Node):
    def __init__(self):
        super().__init__(self, 'Application')
        self.calls, self.opened, self.closed, self.snapshots = [], [], [], []
        self.visible = True
        self.unattended = False
        self.visible_for_representations = False
        self.alerts = True
        self.version = '226.00.01.04'
        self.validation = 0
        self.fail_member = None
        self.feature_status = {}
        self.volume_effect = {}
        self.flange_diagnostic = ''
        self.readback_override = {}
        self.flange_side_override = None
        self.joint_status=1
        self.joint_detailed_status=1
        self.joint_references=True
        self.machine_name=''
        self.user_profile='';self.user_name=''   # the Windows user folder and name; set by tests that run inside it
        self.step_writes_one_body=False   # Solid Edge 2026 on the test machine: the STEP of a split part holds only one of its bodies

    def record(self, member, *args):
        self.calls.append((member, *args))
        if member == self.fail_member:
            raise RuntimeError('injected dispatch failure')
        if member == 'Application.DisplayAlerts':
            self.alerts = args[0]


def blank_properties(doc):
    summary = doc.child('SummaryInfo')
    for name in ('Author', 'Company', 'Manager'):
        summary.set(name, '')
    sets = doc.child('Properties')
    for group, names in [('SummaryInformation', ('Author', 'Last Author')),
                         ('DocumentSummaryInformation', ('Manager', 'Company')),
                         ('ProjectInformation', ('Author', 'Company', 'Manager', 'Last Saved By')),
                         ('ExtendedSummaryInformation', ('Username',))]:
        props = sets.call('Item', group)
        for name in names:
            props.call('Item', name).set('Value', '')


def execute(commands, doc, trace):
    slots = {'doc': doc, 'helpers': Node(doc.app, 'helpers')}
    def value(arg):
        if isinstance(arg, dict):
            if 'missing' in arg:return None
            if 'side' in arg:
                plane,axis,side=arg['side'];plane=value(plane)
                normal=plane.values.get('normal',[0,0,1] if plane.values.get('plane')=='XY' else [0,1,0] if plane.values.get('plane')=='XZ' else [1,0,0])
                if abs(normal[axis])<.999999:raise TypeError('axis is not normal to plane')
                return 3-side if side!=3 and normal[axis]<0 else side
            if 'array' in arg:
                return TypedArray(arg['array'], [value(x) for x in arg['items']])
            if 'enum' in arg:
                result=constant(*arg['enum'])
                # Enum constants placed in an Int32 array are represented by a sentinel.
                return 100 if isinstance(result,str) and arg['enum'][1]=='igProfileBasedCrossSection' else result
            if 'coord' in arg:
                p,x,y,z,index=arg['coord'];profile=value(p)
                profile.values.setdefault('world_points',[]).append((x,y,z))
                return (x,z)[index] if profile.values.get('plane')=='XZ' else (y,z)[index] if profile.values.get('plane')=='YZ' else (x,y)[index]
        if isinstance(arg, list):raise TypeError('untyped array descriptor')
        return slots[arg[1:]] if isinstance(arg, str) and arg.startswith('@') else arg
    for line, command in enumerate(commands, 1):
        dest, receiver, member, args, action = command
        trace[:] = [receiver+'.'+member, line, getattr(command, 'operation', 'recipe setup')]
        path = receiver.split('.')
        target = slots[path[0]]
        for name in path[1:]:
            target = target.child(name)
        if action == 'set':
            target.set(member, value(args[0]))
        else:
            resolved=[value(a) for a in args]
            if member in ('AddSweptProtrusion','AddLoftedProtrusion'):
                result=try_section_shapes(member,resolved,lambda *candidate:target.call(member,*candidate),lambda status,shape:doc.app.record('shape '+status,member,shape))
            elif receiver in ('model.Flanges','model.MultiEdgeFlanges') and member=='Add':
                # Recording oracle for the imported MethodInfo binding used by emitted VB.
                doc.app.record('reflection '+receiver[6:]+'.Add', 'FeaturePropertyConstants', 'Double', *resolved)
                result=target.call(member,*resolved)
            else:result = target.call(member, *resolved)
            if dest:
                slots[dest] = result
            if action == 'validate' and result != 0:
                raise RuntimeError('Profile.End returned '+str(result))


def measure_part(doc):
    """Only box/flange geometry is analytic; other feature geometry is a stand-in."""
    models=doc.values.get('models',[])
    if not models:raise RuntimeError('Invalid measured solid volume')
    low=[min(m.values.get('low',[0,0,0])[k] for m in models)*1000 for k in range(3)]
    high=[max(m.values.get('high',[.01,.01,.01])[k] for m in models)*1000 for k in range(3)]
    return dict(vertex_fingerprint=hashlib.sha256(json.dumps([low,high]).encode()).hexdigest(),volume=body_volume(doc)*1e9,bbox=[low,high],size=[b-a for a,b in zip(low,high)],
                bodies=len(models),faces=sum(len(m.values.get('faces',[])) for m in models),edges=sum(len(m.values.get('edges',[])) for m in models))


def compare_expected(measured,expected):
    misses=[]
    def number(label,a,b,tolerance):
        if b is not None and (not math.isfinite(a) or abs(a-b)>tolerance):
            misses.append(f'{label}: measured {a}, expected {b}')
    if expected.get('volume') is not None:number('volume',measured['volume'],expected['volume'],abs(expected['volume'])*1e-4)
    for i,row in enumerate(expected.get('bbox') or []):
        for k,b in enumerate(row):number(f'bbox[{i}][{k}]',measured['bbox'][i][k],b,.01)
    for k,b in enumerate(expected.get('size') or []):number(f'size[{k}]',measured['size'][k],b,.01)
    for key in ('bodies','faces','edges'):
        if key in expected:number(key,measured[key],expected[key],0)
    if 'solids' in expected:number('solids',measured['bodies'],expected['solids'],0)
    if 'solidworks_sheet' in expected:
        if 'solidworks_sheet' not in measured:misses.append('sheet settings: measured missing, expected native sheet settings')
        else:
            for key,b in expected['solidworks_sheet'].items():number('sheet.'+key,measured['solidworks_sheet'][key],b,1e-8 if key=='k_factor' else .01)
    if expected.get('flat') is not None:
        if 'flat' not in measured:misses.append('flat: measured missing, expected flat dimensions')
        else:
            for k,b in enumerate(expected['flat']):number(f'flat[{k}]',measured['flat'][k],b,.01)
    return misses


def compare_twin(ident,measured,expected,accepted):
    base=ident[:-1]+expected['differs_from'] if expected.get('differs_from') else None
    if expected.get('manual') and ident in ('P05d','P05f'):base='P05c' if ident=='P05d' else 'P05e'
    if not base:return []
    if base not in accepted:return ['differs_from: measured missing successful '+base+', expected own base measurement']
    previous=accepted[base]
    same=previous['faces']==measured['faces'] and abs(previous['volume']-measured['volume'])<=abs(previous['volume'])*1e-4
    same=same and all(abs(previous['bbox'][i][k]-measured['bbox'][i][k])<=.01 for i in range(2) for k in range(3))
    same=same and previous['vertex_fingerprint']==measured['vertex_fingerprint']
    return [f"differs_from {base}: measured identical volume={measured['volume']}, faces={measured['faces']} and bounds/vertices; expected changed geometry"] if same else []


# The emitter's own constant (the mock is also loaded standalone, so read it from the source).
BUILDER_VERSION=_re.search(r"^BUILDER_VERSION = '([^']+)'",(Path(__file__).resolve().parents[1]/'gen'/'emit_solidedge.py').read_text(),_re.M).group(1)


def step_text(solids,first=10):
    """A minimal STEP file shaped like Solid Edge's: one shape representation listing its MANIFOLD_SOLID_BREP solids."""
    lines,ids=[],[]
    n=first+2
    for k in range(solids):
        brep,shell,face,pt=n,n+1,n+2,n+3;n+=4
        ids.append(brep)
        lines+=[f"#{brep}=MANIFOLD_SOLID_BREP('',#{shell});",f"#{shell}=CLOSED_SHELL('',(#{face}));",f"#{face}=ADVANCED_FACE('',(),#{pt},.T.);",f"#{pt}=CARTESIAN_POINT('',({k}.,0.,0.));"]
    head=[f"#{first}=ADVANCED_BREP_SHAPE_REPRESENTATION('',({','.join('#'+str(i) for i in ids)}),#{first+1});",f"#{first+1}=(GEOMETRIC_REPRESENTATION_CONTEXT(3)\nREPRESENTATION_CONTEXT('',''));"]
    return 'ISO-10303-21;\nHEADER;\nFILE_SCHEMA((\'AUTOMOTIVE_DESIGN\'));\nENDSEC;\nDATA;\n'+'\n'.join(head+lines)+'\nENDSEC;\nEND-ISO-10303-21;\n'


def step_solid_count(text):
    return len(re.findall(r'=\s*MANIFOLD_SOLID_BREP\s*\(',text))


def merge_step_solids(texts):
    """Python twin of the emitted MergeStepSolids: renumber every entity reachable from each further solid past the first
    file's numbers, append them, and list the solids in the first file's ADVANCED_BREP_SHAPE_REPRESENTATION."""
    entity=re.compile(r'#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)',re.S);ref=re.compile(r'#(\d+)')
    base=texts[0];max_id=max(int(m.group(1)) for m in entity.finditer(base));added=[];solids=[]
    for text in texts[1:]:
        ents={int(m.group(1)):m.group(2) for m in entity.finditer(text)}
        todo=[k for k,v in ents.items() if re.match(r'MANIFOLD_SOLID_BREP\s*\(',v)]
        if not todo:raise RuntimeError("a body's STEP holds no MANIFOLD_SOLID_BREP")
        offset=max_id;solids+=['#'+str(k+offset) for k in todo];keep=set()
        while todo:
            n=todo.pop()
            if n in keep:continue
            if n not in ents:raise RuntimeError(f"a body's STEP refers to #{n}, which it does not define")
            keep.add(n);todo+=[int(r.group(1)) for r in ref.finditer(ents[n])]
        for n in sorted(keep):added.append('#'+str(n+offset)+'='+ref.sub(lambda r:'#'+str(int(r.group(1))+offset),ents[n])+';\n')
        max_id=max(max_id,offset+max(ents))
    shape=re.compile(r"(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
    if len(shape.findall(base))!=1:raise RuntimeError('expected one ADVANCED_BREP_SHAPE_REPRESENTATION')
    merged=shape.sub(lambda m:m.group(1)+m.group(2)+','+','.join(solids)+m.group(3),base)
    end=merged.rindex('ENDSEC;')
    return merged[:end]+''.join(added)+merged[end:]


def complete_step_bodies(app,d,row,folder,doc):
    """Recording oracle for the emitted CompleteStepBodies."""
    bodies=row['measured'].get('bodies',1);path=folder/(d['id']+'.step')
    written=step_solid_count(path.read_text())
    if bodies<=1 or written>=bodies:return
    pieces=[]
    for i in range(1,bodies+1):
        app.record('Model.SaveBody',i);app.record('Documents.OpenWithTemplate',str(folder/f"{d['id']}-body{i}.x_t"));app.record('SaveAs',str(folder/f"{d['id']}-body{i}.step"))
        pieces.append(step_text(1,first=10))
    path.write_text(merge_step_solids(pieces))
    if step_solid_count(path.read_text())!=bodies:raise RuntimeError('the joined STEP holds the wrong number of solids')
    row['step_note']=f"Solid Edge's STEP export wrote {written} of the {bodies} bodies; the STEP joins each body's own Solid Edge STEP"


def readback(app,d,row,folder,doc):
    """Recording oracle for the emitted Readback: reopen the saved native file, then the STEP through a metric template."""
    suffix=d.get('suffix','.par');report={}
    measured=row['measured'] if suffix!='.asm' else dict(components=len(doc.values.get('occurrences',[])),relationships=len(doc.values.get('relations',[])))
    for s in (suffix,'.step'):
        kind='STEP' if s=='.step' else 'native';path=str(folder/(d['id']+s));misses=[]
        if s=='.step':app.record('Documents.OpenWithTemplate',path,'Template/ANSI Metric/ansi metric '+('assembly.asm' if suffix=='.asm' else 'part.par'),False)
        else:app.record('Documents.Open',path)
        if not (folder/(d['id']+s)).exists():raise RuntimeError('saved '+kind+' file is missing')
        got=app.readback_override.get(kind,lambda m:m)(copy.deepcopy(measured))
        if suffix=='.asm':
            if got['components']<measured['components']:misses.append(f"{d['id']} {kind} components: measured {got['components']}, expected at least {measured['components']}")
            if s!='.step' and got['relationships']!=measured['relationships']:misses.append(f"{d['id']} native relationships: measured {got['relationships']}, expected {measured['relationships']}")
            report[kind]={'components':got['components']}
        elif s=='.step' and measured.get('bodies',1)>1:
            solids=step_solid_count(Path(path).read_text())
            if solids!=measured['bodies']:misses.append(f"{d['id']} STEP solids: {solids} in the file, expected {measured['bodies']}")
            if got['volume']<=0 or got['volume']>measured['volume']*1.0001:misses.append(f"{d['id']} STEP volume: measured {got['volume']}, expected a solid of at most {measured['volume']}")
            report[kind]={'volume':got['volume'],'bbox':got['bbox'],'faces':got['faces'],'solids':solids}
        else:
            if abs(got['volume']-measured['volume'])>abs(measured['volume'])*1e-4:misses.append(f"{d['id']} {kind} volume: measured {got['volume']}, expected {measured['volume']}")
            for i in range(2):
                for k in range(3):
                    if abs(got['bbox'][i][k]-measured['bbox'][i][k])>.01:misses.append(f"{d['id']} {kind} bbox[{i}][{k}]: measured {got['bbox'][i][k]}, expected {measured['bbox'][i][k]}")
            if s!='.step' and got['faces']!=measured['faces']:misses.append(f"{d['id']} native faces: measured {got['faces']}, expected {measured['faces']}")
            report[kind]={key:got[key] for key in ('volume','bbox','faces')}
        app.record('readback.close',kind,path)
        if misses:raise RuntimeError('saved '+kind+' readback differs: '+'; '.join(misses))
    row['readback']=report


def draft_dimension_values(d):
    """The values the real builder reads back from each drawing dimension (mm, or degrees for an angle)."""
    values=[]
    for sheet in d['draft']['sheets']:
        for dim in sheet['dimensions']:
            values.append(float(dim['value']) if dim['type']=='angle' and dim.get('edges') and 'value' in dim else 135.0 if dim['type']=='angle' else float(dim['value']))
    return values


def draft_run(d, app, folder, row):
    """Recording oracle for the drawing path of the emitted builder: models, sheets, views, dimensions, saves and the reopen."""
    data=d['draft'];notes=[];files=[]
    for model in data['models']:
        for part in model['parts']:
            path=folder/(part['id']+'.par')
            if not path.exists():
                app.record('Documents.Add','SolidEdge.PartDocument');path.write_bytes(b'par '+part['id'].encode());app.record('SaveAs',str(path))
                path.with_suffix('.step').write_bytes(b'ISO-10303-21;');app.record('SaveAs',str(path.with_suffix('.step')))
        if model['kind']=='assembly':
            asm=folder/model['file']
            app.record('Documents.Add','SolidEdge.AssemblyDocument');asm.write_bytes(b'asm');app.record('SaveAs',str(asm))
            asm.with_suffix('.step').write_bytes(b'ISO-10303-21;');app.record('SaveAs',str(asm.with_suffix('.step')))
    app.record('Documents.Add','SolidEdge.DraftDocument')
    for n,sheet in enumerate(data['sheets'],1):
        app.record('Sheets.Add' if n>1 else 'Sheets.ActiveSheet',n)
        app.record('SheetSetup.SheetSizeOption',sheet['size'],sheet['orientation'])
        # DMatchBackground: the template's background of the sheet's size, else none
        app.record('Sheet.Background',sheet['size'] if sheet['orientation'].startswith('landscape') and sheet['size'].startswith('A') else None)
        base_scale=None
        for view in sheet['views']:
            app.record('DrawingViews.'+{'base':'AddPartView','projected':'AddByFold','section':'CuttingPlane.CreateView','detail':'AddDetailView','iso':'AddPartView'}[view['type']],n,view.get('scale'))
            if view['type']=='base' and base_scale is None:base_scale=view.get('scale') or '1:1'
            if view['type']=='projected' and view.get('direction') and view.get('scale') and view['scale']!=base_scale:
                app.record('ActiveSelectSet.Add','folded view');app.record('DrawingViews.Unalign');app.record('DrawingView.ScaleFactor',view['scale'])
        app.record('DFitViews',n,len(sheet['views']))
        for dim in sheet['dimensions']:
            # every dimension is built from the view objects' Reference, at points mapped with ViewToSheet
            app.record('DVObject.Reference');app.record('DrawingView.ViewToSheet')
            if dim['type']=='radius':
                app.record('Dimensions.DimInitData')
                app.record('DimInitData.ClearCreationData')
                app.record('DimInitData.SetType',2)
                app.record('DimInitData.SetNumberOfParents',1)
                app.record('DimInitData.SetParentByIndex',0,'view circle Reference',False,False,False,False,0.0,0.0,0.0)
                app.record('Dimensions.AddDimension','radial')
            if dim['type']=='diameter':app.record('Dimensions.AddCircularDiameter','view circle Reference')
            if dim['type']=='angle' and dim.get('edges') and 'value' in dim:app.record('Dimensions.AddAngleBetweenObjects','named edges',dim['value'])
            app.record('Dimensions.'+dim['type'],n,dim.get('value'))
        if sheet.get('note'):app.record('DVObject.Reference');app.record('Balloons.Add',n,sheet['note']['text']);app.record('Balloon.SetTerminator')
        if sheet.get('parts_list'):app.record('PartsLists.Add',n,len(sheet.get('balloons') or []))
    tb=data['title_block']
    app.record('SummaryInfo','Fixture Builder','Fixture Builder',tb if isinstance(tb,dict) else None)
    if data.get('edit'):
        part=folder/data['models'][0]['file']
        app.record('ExtrudedProtrusion.Depth',data['edit']['distance']);app.record('SaveAs',str(part.with_suffix('.step')));app.record('DraftDocument.UpdateAll',True)
    (folder/(d['id']+'.dft')).write_bytes(b'dft '+json.dumps(data['sheets']).encode());files.append(d['id']+'.dft')
    # DSavePdfAllSheets: the AllSheets PDF option is set for the export and the previous value put back.
    app.record('Application.GetGlobalParameter','seApplicationGlobalDraftSaveAsPDFSheetOptions')
    app.record('Application.SetGlobalParameter','seApplicationGlobalDraftSaveAsPDFSheetOptions','seDraftSaveAsPDFSheetOptionsConstantsAllSheets')
    pages=app.readback_override.get('pdf_pages',lambda n:n)(len(data['sheets']))
    body=b'%PDF-1.4\n1 0 obj << /Type /Pages /Count '+str(pages).encode()+b' >> endobj\n'+b''.join(b'%d 0 obj << /Type /Page /Parent 1 0 R >> endobj\n'%(k+2) for k in range(pages))
    (folder/(d['id']+'.pdf')).write_bytes(body+b'x'*700);files.append(d['id']+'.pdf')
    app.record('SaveAs',str(folder/(d['id']+'.pdf')))
    app.record('Application.SetGlobalParameter','seApplicationGlobalDraftSaveAsPDFSheetOptions','previous value')
    if data.get('export'):
        if len(data['sheets'])>1:
            with zipfile.ZipFile(folder/(d['id']+'.zip'),'w') as z:
                for n in range(1,len(data['sheets'])+1):z.writestr(f"{d['id']}-sheet{n}.dxf",'0\nSECTION')
            files.append(d['id']+'.zip')
        else:
            (folder/(d['id']+'.dxf')).write_text('0\nSECTION');files.append(d['id']+'.dxf')
    app.record('Documents.Open',str(folder/(d['id']+'.dft')))
    reread=app.readback_override.get('draft',lambda m:m)(dict(sheets=len(data['sheets']),views=[len(s['views']) for s in data['sheets']],dimensions=draft_dimension_values(d)))
    problems=[]
    if reread['sheets']!=len(data['sheets']):problems.append(f"sheets: read back {reread['sheets']}, expected {len(data['sheets'])}")
    for n,s in enumerate(data['sheets']):
        if n>=len(reread['views']) or reread['views'][n]!=len(s['views']):problems.append(f"sheet {n+1} views: read back {reread['views'][n] if n<len(reread['views']) else 'missing'}, expected {len(s['views'])}")
    if reread['dimensions']!=draft_dimension_values(d):problems.append(f"dimension values: read back {reread['dimensions']}, expected {draft_dimension_values(d)}")
    for n,off in enumerate(app.readback_override.get('off_sheet',lambda k:[])(len(data['sheets']))):
        problems.append(f"sheet {n+1} {off} lies off the sheet")
    if pages!=len(data['sheets']):problems.append(f"the exported PDF has {pages} page(s) for {len(data['sheets'])} sheet(s)")
    row['measured']=dict(reread,pdf_bytes=(folder/(d['id']+'.pdf')).stat().st_size,pdf_pages=pages)
    row['observations']=notes
    if problems:
        row['status']='fail';row['mismatches']=problems
        raise RuntimeError('; '.join(problems))
    for model in data['models']:
        for p in model['parts']:
            files.append(p['id']+'.par')
            if (folder/(p['id']+'.step')).exists():files.append(p['id']+'.step')
        if model['kind']=='assembly':
            files.append(model['file'])
            if (folder/model['file']).with_suffix('.step').exists():files.append(str(Path(model['file']).with_suffix('.step')))
    row['files']=files


def private_pattern(profile):
    r"""Get-PrivatePattern / PrivatePattern in the host: <drive>:\Users\<anyone but Public> with single, doubled or forward
    slashes, plus the profile folder itself when it is not under \Users."""
    sep=r'[\\/]{1,4}'
    parts=['(?:[a-z]:)?'+sep+'users'+sep+r'''(?!(?:public|default|all users|shared)(?=[\\/\s"'<>|;,\x00]|$))[^\\/:*?"<>|\r\n\x00]{1,80}''']
    profile=(profile or '').rstrip('\\')
    if len(profile)>3 and not re.match('(?i)^[a-z]:'+sep+'users'+sep,profile):
        parts+=[re.escape(f) for f in (profile,profile.replace('\\','\\\\'),profile.replace('\\','/'))]
    return re.compile('(?:'+'|'.join(parts)+')',re.I)


def redact_run_log(text, app):
    text = re.sub(private_pattern(app.user_profile).pattern + r'[^\r\n"<>|]*', '%USERPROFILE%', text, flags=re.I)
    for name in (app.user_name, app.machine_name):
        if name:
            text = re.sub(re.escape(name), '<private>', text, flags=re.I)
    return text


def checked_run_log(file, app):
    text = redact_run_log(file.read_text(), app)
    file.write_text(text)
    data = file.read_bytes()
    if private_pattern(app.user_profile).search(data.decode()) or any(
            name and name.lower() in data.decode().lower() for name in (app.user_name, app.machine_name)):
        raise RuntimeError('A log failed the final privacy check')
    return data


def user_path_in(file,profile,user=''):
    """The VB UserPathIn: the pattern in the file read as Latin-1 or UTF-16 (both alignments), and UTF-8 for a non-ASCII profile."""
    if not profile:return ''
    pattern=private_pattern(profile)
    data=Path(file).read_bytes() if Path(file).exists() else b''
    readings=[('text',data.decode('latin-1')),('UTF-16 text',data.decode('utf-16-le','ignore')),('UTF-16 text',data[1:].decode('utf-16-le','ignore'))]
    if not profile.isascii():readings.append(('UTF-8 text',data.decode('utf-8','ignore')))
    for kind,text in readings:
        if pattern.search(text):return 'as '+kind
    return ''


# ---- Run host twin (solidedge_host.vb and the builder module's template chain); test_solidedge_host.py keeps them in step.
PART_SIZE=20
KIND_SUFFIX={'SolidEdge.PartDocument':'.par','SolidEdge.SheetMetalDocument':'.psm','SolidEdge.AssemblyDocument':'.asm','SolidEdge.DraftDocument':'.dft'}


class TemplateStop(Exception):
    """ResolveTemplate's message: no template of this kind can be used; the preflight stops the run with it."""


def recipe_family(ident):
    """RecipeFamily: P05 for P05a..P05f."""
    return re.match(r'^[A-Z]+[0-9]+',ident).group(0)


def part_groups(designs,size=PART_SIZE):
    """PartGroups: the builder's order; a new part once the current one holds size recipes and the family changes."""
    groups,current,last=[],[],None
    for d in designs:
        family=recipe_family(d['id'])
        if len(current)>=max(1,size) and family!=last:groups.append(current);current=[]
        current.append(d);last=family
    if current:groups.append(current)
    return groups


def template_rank(file,progid):
    """TemplateRank: a file in a Template folder first, then ISO Metric (first for drafts), ANSI Metric, metric, Normal."""
    lower=file.lower().replace('/','\\');name=lower.rsplit('\\',1)[-1];rank=0 if '\\template\\' in lower else 100
    if progid=='SolidEdge.DraftDocument' and name.startswith('iso metric'):return rank
    for extra,word in ((1,'iso metric'),(2,'ansi metric'),(3,'metric')):
        if word in name:return rank+extra
    return rank+(4 if name.startswith('normal') else 10)


def neutral_template(template,profile=''):
    r"""NeutralTemplate: a template under a user folder is used from its copy in C:\Users\Public\FixtureOut\templates."""
    if not template or not private_pattern(profile).search(template):return template
    return 'C:\\Users\\Public\\FixtureOut\\templates\\'+template.replace('/','\\').rsplit('\\',1)[-1]


def resolve_template(progid,works,override='',files=(),iso_draft='',remembered='',found=(),picker=None,profile=''):
    """ResolveTemplate: (a) the named template, the ISO Metric draft for drafts, Solid Edge's default (''); the one chosen
    before; (b) the best five found by the search; (c) the picker (a person only); else stop. works(template) is the test
    document. Returns (template, tests made)."""
    tests=[]
    def proved(t):
        tests.append(t);return works(t)
    if override and override in files and proved(neutral_template(override,profile)):return neutral_template(override,profile),tests
    preferred=iso_draft if progid=='SolidEdge.DraftDocument' else ''
    if proved(preferred):return preferred,tests
    if preferred and proved(''):return '',tests
    if remembered and remembered in files and proved(remembered):return remembered,tests
    suffix=KIND_SUFFIX[progid]
    ranked=sorted((f for f in found if f.lower().endswith(suffix)),key=lambda f:(template_rank(f,progid),f.lower()))
    for f in ranked[:5]:
        if proved(neutral_template(f,profile)):return neutral_template(f,profile),tests
    picked=picker() if picker else ''
    if picked and proved(neutral_template(picked,profile)):return neutral_template(picked,profile),tests
    raise TemplateStop('Solid Edge has no template it can use. Fix: run the Solid Edge installer > Modify and add the templates')


def run(designs, app, output):
    """Lifecycle oracle for the PS/VB host; plan calls are shared with generation."""
    old = app.alerts
    version = app.version
    warning = "" if version.split(".")[0] == "226" else "Solid Edge "+version+" is unmeasured; this builder is measured only on Solid Edge 2026."
    stem='build_solidedge-SolidEdge-'+BUILDER_VERSION;n=1
    while True:
        folder=Path(output)/(stem if n==1 else stem+'-'+str(n))
        if not folder.exists() and not folder.with_suffix(folder.suffix+'.zip').exists():break
        n+=1
    folder.mkdir(parents=True)
    (folder/'FixtureBuilder.log').write_text('Output folder: '+str(folder.resolve())+'\n')
    if warning:
        with (folder/'FixtureBuilder.log').open('a') as log:log.write(warning+'\n')
    app.folder=folder
    rows = []
    accepted={}
    interrupted=False
    try:
        app.set('DisplayAlerts', False)
        for d in designs:
            if interrupted:
                with (folder/'FixtureBuilder.log').open('a') as log:log.write(d['id']+': not run: Solid Edge connection lost\n')
                continue
            start = time.monotonic()
            row_start=time.time()-2
            row = dict(id=d['id'], app='SolidEdge', version=version, build='.'.join(version.split('.')[2:]), output=folder.name,
                       status='not_scripted', error=d['why_not'], files=[], seconds=0)
            restore_hidden = False
            if warning:row.update(notes=[warning],limits=warning)
            doc, trace = None, ['Documents.Add', 1]
            try:
                representation = any(c[2]=='AssemblyState' and not c[3][-1] for c in d['plan'])
                if representation and (app.unattended or not app.visible):
                    if not app.visible_for_representations:
                        from builders.gen.emit_solidedge import _R_VISIBLE
                        row['error'] = _R_VISIBLE
                        skipped = RuntimeError(_R_VISIBLE)
                        skipped.not_scripted = True
                        raise skipped
                    restore_hidden = not app.visible
                    app.visible = True
                if d['scripted'] and 'draft' in d:
                    trace[:]=['draft',1]
                    draft_run(d,app,folder,row)
                    row.update(status='ok',error='')
                elif d['scripted']:
                    doc = app.child('Documents').call('Add', d.get('progid','SolidEdge.PartDocument'))
                    trace[:] = ['ModelingMode', 2]
                    if d.get('suffix')!='.asm':doc.set('ModelingMode', 2)
                    app.flange_diagnostic=''
                    execute(d['plan'], doc, trace)
                    if d.get('suffix')!='.asm':
                        trace[:]=['measure/expect',3]
                        measured=measure_part(doc)
                        measured.update(doc.values.get('readbacks',{}))
                        if d.get('suffix')=='.psm':
                            measured['solidworks_sheet']={key:doc.values[parameter]*scale for key,parameter,scale in [('thickness','seSheetMetalGlobalMaterialThickness',1000),('bend_radius','seSheetMetalGlobalBendRadius',1000),('k_factor','seSheetMetalGlobalNeutralFactor',1)]}
                            if 'flat' in doc.values:measured['flat']=sorted(doc.values['flat'],reverse=True)
                        row['measured']=measured
                        misses=compare_expected(measured,d.get('expect',{}))+compare_twin(d['id'],measured,d.get('expect',{}),accepted)
                        row['mismatches']=misses
                        if misses:
                            row['status']='fail'
                            raise RuntimeError('; '.join(misses))
                    if d.get('suffix')=='.asm':row['measured']=dict(dict(components=len(doc.values.get('occurrences',[])),relationships=len(doc.values.get('relations',[])),joints=[]),**doc.values.get('readbacks',{}))
                    for suffix in (d.get('suffix','.par'), '.step'):
                        trace[:] = ['privacy/'+suffix, 3]
                        blank_properties(doc)
                        trace[:] = ['SaveAs/'+suffix, 4]
                        doc.call('SaveAs', str(folder/(d['id']+suffix)))
                    if d.get('suffix','.par')!='.asm':
                        trace[:]=['STEP/each body',5]
                        complete_step_bodies(app,d,row,folder,doc)
                    row.update(status='ok', error='', files=[d['id']+d.get('suffix','.par'), d['id']+'.step'])
                    if 'measured' in row:accepted[d['id']]=row['measured']
            except Exception as ex:
                interrupted=getattr(ex,'hresult',0) in (-2147023174,-2147023170,-2147417848,-2147418105,-2147418094)
                error = d['id']+': '+trace[0]+': line '+str(trace[1])+': '+re.sub(r'[A-Z]:\\[^\r\n]+', '<path>', str(ex))
                if len(trace)>2:error += ' [emitter step '+trace[0]+'; recipe '+trace[2]+']'
                if getattr(ex,'hresult',0) in (-2147352573,-2147352570):
                    error=d['id']+': Solid Edge '+version+' does not provide member '+trace[0]+'. This recipe was not built; the builder is measured only on Solid Edge 2026.'
                with (folder/'FixtureBuilder.log').open('a') as log:
                    if app.flange_diagnostic:log.write(d['id']+': '+app.flange_diagnostic+'\n')
                    log.write(error+'\n')
                app.record('log', d['id'])
                row.update(status='fail' if row['status']=='fail' or getattr(ex,'expectation_mismatch',False) else 'not_scripted' if getattr(ex,'not_scripted',False) else 'failed', error=error)
            finally:
                if restore_hidden:
                    app.visible = False
                if doc is not None:
                    try:
                        doc.call('Close', False, None, False)
                    except Exception as ex:
                        error = d['id']+': Close: line 5: '+str(ex)
                        with (folder/'FixtureBuilder.log').open('a') as log:
                            log.write(error+'\n')
                        app.record('log', d['id'])
                        row.update(status='failed', error=error)
                if row['status']=='ok' and 'draft' not in d:
                    try:
                        trace[:]=['readback',6]
                        readback(app,d,row,folder,doc)
                    except Exception as ex:
                        error=d['id']+': readback: line 6: '+re.sub(r'[A-Z]:\\[^\r\n]+','<path>',str(ex))
                        with (folder/'FixtureBuilder.log').open('a') as log:log.write(error+'\n')
                        app.record('log',d['id'])
                        row.update(status='failed',error=error)
                if row['status']=='ok':
                    written=[folder/f for f in row['files']]
                    written+=[f for f in folder.rglob('*') if f.is_file() and f not in written and f.suffix not in ('.log','.json','.txt') and f.stat().st_mtime>=row_start]
                    leaks=[f for f in written if user_path_in(f,app.user_profile,app.user_name)]
                    if leaks:
                        error=d['id']+': privacy: '+', '.join(str(f.relative_to(folder)).replace('/','\\') for f in leaks)+' held the path of your Windows user folder and were removed; run with an -OutputFolder outside it, such as the default C:\\Users\\Public\\FixtureOut'
                        with (folder/'FixtureBuilder.log').open('a') as log:log.write(error+'\n')
                        row.update(status='failed',error=error)
                        for f in leaks+[folder/g for g in row['files']]:f.unlink(missing_ok=True)
                if row['status'] in ('failed','fail'):
                    row['files'] = []
                    for suffix in (d.get('suffix','.par'), '.step', '.pdf', '.dxf', '.zip'):
                        (folder/(d['id']+suffix)).unlink(missing_ok=True)
                row['seconds'] = time.monotonic()-start
                row['started_utc']=time.strftime('%Y-%m-%dT%H:%M:%S',time.gmtime(row_start+2))+'Z'   # as the VB host: when the recipe began
                rows.append(row)
                (folder/'results.json').write_text(json.dumps(rows))
                app.snapshots.append(json.loads((folder/'results.json').read_text()))
                app.record('results', d['id'])
    finally:
        app.set('DisplayAlerts', old)
    with zipfile.ZipFile(str(folder)+'.zip', 'w') as archive:
        for file in sorted(folder.iterdir()):
            if file.suffix == '.log':
                archive.writestr(folder.name+'/'+file.name, checked_run_log(file, app))
            else:
                archive.write(file, folder.name+'/'+file.name)
    return rows

SIGNATURES['helpers']['ReadAngular']=(2,None,())
