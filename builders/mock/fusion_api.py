"""Recording, deliberately limited Fusion API double; no CAD geometry solver.

Models the verified block's B-rep for coordinate selectors. It writes placeholder
archives and STEP headers so batch packaging and privacy cleanup run unchanged.
"""
import math
from pathlib import Path
from types import SimpleNamespace as NS


# Independent documented numeric API values, NOT values copied from the emitter.
# https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/fusion_<enum>.htm
# DocumentTypes, SurfaceTypes and Curve3DTypes use core_<enum>.htm.
ENUMS = {'FeatureOperations': {'CutFeatureOperation': 1,
                       'IntersectFeatureOperation': 2,
                       'JoinFeatureOperation': 0,
                       'NewBodyFeatureOperation': 3,
                       'NewComponentFeatureOperation': 4},
 'ExtentDirections': {'NegativeExtentDirection': 1,
                      'PositiveExtentDirection': 0,
                      'SymmetricExtentDirection': 2},
 'DimensionOrientations': {'AlignedDimensionOrientation': 0,
                           'HorizontalDimensionOrientation': 1,
                           'VerticalDimensionOrientation': 2},
 'DocumentTypes': {'FusionDesignDocumentType': 0},
 'DesignTypes': {'DirectDesignType': 0, 'ParametricDesignType': 1},
 'DistanceUnits': {'CentimeterDistanceUnits': 1,
                   'FootDistanceUnits': 4,
                   'HectometerDistanceUnits': 7,
                   'InchDistanceUnits': 3,
                   'MeterDistanceUnits': 2,
                   'MicronDistanceUnits': 6,
                   'MilDistanceUnits': 9,
                   'MileDistanceUnits': 8,
                   'MillimeterDistanceUnits': 0,
                   'NauticalMileDistanceUnits': 10,
                   'YardDistanceUnits': 5},
 'JointDirections': {'CustomJointDirection': 3,
                     'XAxisJointDirection': 0,
                     'YAxisJointDirection': 1,
                     'ZAxisJointDirection': 2},
 'SurfaceContinuityTypes': {'ConnectedSurfaceContinuityType': 0,
                            'CurvatureSurfaceContinuityType': 2,
                            'TangentSurfaceContinuityType': 1},
 'PatternDistanceType': {'ExtentPatternDistanceType': 0, 'SpacingPatternDistanceType': 1},
 'FeatureHealthStates': {'ErrorFeatureHealthState': 2,
                         'HealthyFeatureHealthState': 0,
                         'RolledBackFeatureHealthState': 4,
                         'SuppressedFeatureHealthState': 3,
                         'UnknownFeatureHealthState': 5,
                         'WarningFeatureHealthState': 1},
 'CalculationAccuracy': {'HighCalculationAccuracy': 2,
                         'LowCalculationAccuracy': 0,
                         'MediumCalculationAccuracy': 1,
                         'VeryHighCalculationAccuracy': 3},
 'SurfaceTypes': {'ConeSurfaceType': 2,
                  'CylinderSurfaceType': 1,
                  'EllipticalConeSurfaceType': 6,
                  'EllipticalCylinderSurfaceType': 5,
                  'NurbsSurfaceType': 7,
                  'PlaneSurfaceType': 0,
                  'SphereSurfaceType': 3,
                  'TorusSurfaceType': 4},
 'Curve3DTypes': {'Arc3DCurveType': 1,
                  'Circle3DCurveType': 2,
                  'Ellipse3DCurveType': 3,
                  'EllipticalArc3DCurveType': 4,
                  'InfiniteLine3DCurveType': 5,
                  'Line3DCurveType': 0,
                  'NurbsCurve3DCurveType': 6,
                  'Polyline3DCurveType': 7}}


def validate_enum(group, value):
    if type(value) is not int or value not in ENUMS[group].values():
        raise ValueError('unknown %s value: %r' % (group, value))


def enum_namespace(group):
    return NS(**ENUMS[group])


class EnumProperties(NS):
    def __setattr__(self, name, value):
        group = {'designType': 'DesignTypes', 'distanceDisplayUnits': 'DistanceUnits',
                 'continuity': 'SurfaceContinuityTypes'}.get(name)
        if group:
            validate_enum(group, value)
        super().__setattr__(name, value)


class Items(list):
    @property
    def count(self):
        return len(self)

    def item(self, index):
        return self[index]

    def add(self, item):
        self.append(item)
        return True


class Point:
    def __init__(self, x, y, z):
        self.x, self.y, self.z = x, y, z

    def distanceTo(self, other):
        return math.dist((self.x, self.y, self.z), (other.x, other.y, other.z))


class Parameter:
    def __init__(self, log):
        self.log = log

    @property
    def expression(self):
        return self._expression

    @expression.setter
    def expression(self, value):
        self._expression = value
        self.log.append(('dimension', value))


class Sketch:
    def __init__(self, log, plane):
        self.log, self.plane = log, plane
        self.name = 'Sketch'
        self.isFullyConstrained = True
        self.originPoint = NS(geometry=Point(0, 0, 0))
        self.profiles = Items([NS(name='profile', sketch=self)])
        self.entities = []
        self.sketchPoints = Items()
        def point_add(p):
            log.append(('point', p.x, p.y, p.z))
            point = NS(geometry=p, sketch=self)
            point.createForAssemblyContext = lambda occurrence: point
            self.sketchPoints.append(point)
            return point
        self.sketchPoints.add = point_add
        if not isinstance(plane, str):
            # Like Fusion, a sketch on a model face starts with the face's projected edges,
            # so its sketch points include the face corners, not only the points added.
            for corner in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
                self.sketchPoints.append(NS(geometry=Point(corner[0], corner[1], 0), sketch=self, projected=True))
        lines = Items()
        lines.addTwoPointRectangle = self.rectangle
        lines.addByTwoPoints = self.line
        self.sketchCurves = NS(sketchLines=lines, sketchCircles=NS(addByCenterRadius=self.circle),
                               sketchArcs=NS(addByThreePoints=self.arc))
        self.geometricConstraints = NS(**{name: self.constraint(name) for name in
            ('addHorizontal', 'addVertical', 'addVerticalPoints', 'addHorizontalPoints', 'addCoincident', 'addFixed')})
        self.sketchDimensions = NS(addDistanceDimension=self.dimension, addDiameterDimension=self.dimension)

    def modelToSketchSpace(self, p):
        if self.plane == 'XZ':
            return Point(p.x, p.z, -p.y)
        if self.plane == 'YZ':
            return Point(p.y, p.z, p.x)
        return Point(p.x, p.y, p.z-getattr(self.plane,'z',0))

    def sketchToModelSpace(self, p):
        if self.plane == 'XZ':
            return Point(p.x, -p.z, p.y)
        if self.plane == 'YZ':
            return Point(p.z, p.x, p.y)
        z = getattr(self.plane, 'z', 0)
        return Point(p.x, p.y, z)

    def line(self, a, b):
        self.log.append(('line', (a.x,a.y,a.z), (b.x,b.y,b.z)))
        line = NS(startSketchPoint=NS(geometry=a), endSketchPoint=NS(geometry=b))
        self.sketchCurves.sketchLines.append(line)
        return line

    def circle(self, center, radius):
        self.log.append(('circle', center.x,center.y, radius))
        self.entities.append(('circle',center,radius))
        return NS(centerSketchPoint=NS(geometry=center))

    def arc(self, a, through, b):
        self.log.append(('arc', a,through,b))
        return NS()

    def rectangle(self, a, b):
        self.log.append(('rectangle', (a.x, a.y, a.z), (b.x, b.y, b.z)))
        self.entities.append(('rectangle',a,b))
        points = [a, Point(b.x, a.y, 0), b, Point(a.x, b.y, 0)]
        return Items([NS(startSketchPoint=NS(geometry=points[i]),
                         endSketchPoint=NS(geometry=points[(i+1) % 4])) for i in range(4)])

    def constraint(self, name):
        def call(*args):
            self.log.append((name,))
            return True
        return call

    def dimension(self, *args):
        if len(args) == 4:  # addDistanceDimension; diameter dimensions have no orientation
            validate_enum('DimensionOrientations', args[2])
        return NS(parameter=Parameter(self.log))


class Recorded(EnumProperties):
    def __init__(self, log, label, **values):
        object.__setattr__(self,'_log',log)
        object.__setattr__(self,'_label',label)
        super().__init__(**values)

    def __setattr__(self,name,value):
        if not name.startswith('_'):
            self._log.append((self._label,name,value))
        super().__setattr__(name,value)


class Input:
    def __setattr__(self, name, value):
        if name in {'tipAngle','directionTwoEntity','quantityTwo','distanceTwo','quantity','totalAngle',
                    'isSymmetric','insideThickness','isModeled','isFullLength','isRightHanded',
                    'threadLength','threadOffset','offset','angle','offsetZ'}:
            self.log.append(('input_property',name,value))
        object.__setattr__(self,name,value)

    def __init__(self, log):
        self.log = log
        self.edgeSetInputs = self
        self.chamferEdgeSets = self

    def setAsRigidJointMotion(self):
        self.log.append(('joint_rigid',))
        return True

    def setAsRevoluteJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_revolute',direction))
        return True

    def setAsSliderJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_slider',direction))
        return True

    def setAsCylindricalJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_cylindrical',direction))
        return True

    def setAsPinSlotJointMotion(self, rotation, slide):
        validate_enum('JointDirections', rotation)
        validate_enum('JointDirections', slide)
        self.log.append(('joint_pin_slot',rotation,slide))
        return True

    def setAsPlanarJointMotion(self, normal):
        validate_enum('JointDirections', normal)
        self.log.append(('joint_planar',normal))
        return True

    def setAsBallJointMotion(self, pitch, yaw):
        validate_enum('JointDirections', pitch)
        validate_enum('JointDirections', yaw)
        self.log.append(('joint_ball',pitch,yaw))
        return True

    def setOneSideExtent(self, extent, direction, taper='0 deg'):
        validate_enum('ExtentDirections', direction)
        self.extent, self.direction = extent, direction
        self.log.append(('extent', extent, direction))
        self.log.append(('taper', taper))
        return True

    def setTwoSidesExtent(self, first, second, taper1, taper2):
        self.extent, self.direction = first, 'two_sides'
        self.log.append(('two_extents', first,second,taper1,taper2))
        return True

    def setSymmetricExtent(self, distance, whole, taper):
        self.extent, self.direction = distance, 'sym'
        self.log.append(('symmetric_extent',distance,whole,taper))
        return True

    def setTwoSideAngleExtent(self, first, second):
        self.log.append(('two_angles',first,second))
        return True

    def setAngleExtent(self, symmetric, angle):
        self.log.append(('angle', symmetric, angle))
        return True

    def setPositionBySketchPoints(self, points):
        self.points = points
        self.log.append(('hole_points', len(points)))
        return True

    def setAllExtent(self, direction):
        validate_enum('ExtentDirections', direction)
        self.log.append(('through_all', direction))
        return True

    def setDistanceExtent(self, depth):
        self.log.append(('hole_depth', depth, self.tipAngle))
        return True

    def setOneSideToExtent(self, face, match=None):
        self.log.append(('hole_to_face', getattr(getattr(face,'centroid',None),'z',face), match))
        return True

    def addConstantRadiusEdgeSet(self, edges, radius, tangent):
        self.log.append(('constant_fillet', len(edges), radius, tangent))
        return Recorded(self.log,'edge_property',continuity=0,tangencyWeight=NS(realValue=1))

    def addVariableRadiusEdgeSet(self, edges, start, end, tangent):
        self.log.append(('variable_fillet', len(edges), start, end, tangent))
        return Recorded(self.log,'edge_property',continuity=0,tangencyWeight=NS(realValue=1))

    def addEqualDistanceChamferEdgeSet(self, edges, distance, tangent):
        self.log.append(('equal_chamfer', len(edges), distance, tangent))
        return True

    def addTwoDistancesChamferEdgeSet(self, edges, d1, d2, flip, tangent):
        self.log.append(('two_chamfer', len(edges), d1, d2, flip, tangent))
        return True

    def addDistanceAndAngleChamferEdgeSet(self, edges, d1, angle, flip, tangent):
        self.log.append(('angle_chamfer', len(edges), d1, angle, flip, tangent))
        return True


class FeatureCollection:
    def __init__(self, log, kind):
        self.log, self.kind = log, kind
        self.root = None

    def createInput(self, *args):
        if self.kind in ('extrude', 'revolve'):
            validate_enum('FeatureOperations', args[-1])
        elif self.kind == 'rectangularPattern':
            validate_enum('PatternDistanceType', args[-1])
        self.log.append(('input', self.kind, *args[1:]))
        inp = Input(self.log)
        inp.args = args
        return inp

    createInput2 = createInput

    def createCountersinkInput(self, diameter, cs_diameter, angle):
        self.log.append(('countersink',diameter,cs_diameter,angle))
        return self.hole_input(diameter)

    def hole_input(self, diameter):
        inp = Input(self.log)
        inp.diameter = diameter
        return inp

    def createThreadInfo(self, internal, profile, designation, thread_class):
        self.log.append(('thread_info',internal,profile,designation,thread_class))
        return NS()

    def createSimpleInput(self, diameter):
        self.log.append(('simple_hole', diameter))
        return self.hole_input(diameter)

    def createCounterboreInput(self, diameter, cb_diameter, cb_depth):
        self.log.append(('counterbore', diameter, cb_diameter, cb_depth))
        return self.hole_input(diameter)

    def add(self, inp):
        self.log.append(('feature', self.kind))
        if self.kind == 'extrude':
            profile = inp.args[0]
            sketch = profile.sketch
            if sketch.entities and sketch.plane != 'XZ':
                entity = sketch.entities[0]
                if entity[0] == 'rectangle':
                    a,b = [sketch.sketchToModelSpace(p) for p in entity[1:]]
                    height = number(inp.extent) if isinstance(inp.extent, str) and inp.extent[0].isdigit() else 1
                    height *= -1 if inp.direction == ENUMS['ExtentDirections']['NegativeExtentDirection'] else 1
                    body = Body((min(a.x,b.x),min(a.y,b.y),a.z),
                                (max(a.x,b.x),max(a.y,b.y),a.z+height))
                else:
                    _, c, r = entity
                    c = sketch.sketchToModelSpace(c)
                    height = number(inp.extent) if isinstance(inp.extent,str) and inp.extent != 'all' else 1
                    body = Body((c.x-r,c.y-r,c.z),(c.x+r,c.y+r,c.z+height))
                    body.faces = Items([f for f in body.faces if f.axis == 2])
                    body.faces.append(CylinderFace(c,r,c.z,c.z+height))
                if inp.args[1] == ENUMS['FeatureOperations']['NewBodyFeatureOperation']:
                    self.root.bRepBodies.append(body)
                elif inp.args[1] == ENUMS['FeatureOperations']['CutFeatureOperation'] and entity[0] == 'circle':
                    self.root.bRepBodies[0].faces.append(CylinderFace(c,r,0,c.z,internal=True))
        if self.kind == 'revolve':
            self.root.bRepBodies.append(Body())
        if self.kind == 'hole' and self.root.bRepBodies:
            for point in inp.points:
                c = point.sketch.sketchToModelSpace(point.geometry)
                self.root.bRepBodies[0].faces.append(CylinderFace(c,number(inp.diameter)/2,0,c.z,internal=True))
        if self.kind == 'thread':
            self.log.append(('thread_options', inp.isModeled, inp.isFullLength,
                             getattr(inp,'isRightHanded',True),getattr(inp,'threadLength',None),getattr(inp,'threadOffset',None)))
        if self.kind in ('rectangularPattern','circularPattern','shell'):
            fields = ('directionTwoEntity','quantityTwo','distanceTwo','quantity','totalAngle','isSymmetric','insideThickness')
            self.log.append((self.kind+'_options',)+tuple((f,getattr(inp,f)) for f in fields if hasattr(inp,f)))
        return NS(name=self.kind, healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'],jointMotion=Recorded(self.log,'motion',
                  rotationLimits=Recorded(self.log,'rotation_limit'),slideLimits=Recorded(self.log,'slide_limit')))


def number(value):
    return float(str(value).split()[0])/10


class PlanarFace:
    def __init__(self, low, high, axis, sign):
        self.low, self.high, self.axis, self.sign = low, high, axis, sign
        normal = [0,0,0]; normal[axis] = sign
        self.geometry = NS(surfaceType=ENUMS['SurfaceTypes']['PlaneSurfaceType'],normal=Point(*normal))
        center = [(a+b)/2 for a,b in zip(low,high)]
        center[axis] = high[axis] if sign == 1 else low[axis]
        self.centroid = Point(*center)
        self.z = self.centroid.z
        self.evaluator = self

    def getParameterAtPoint(self, point):
        return True, point

    def isParameterOnFace(self, p):
        return all(self.low[i]-1e-6 <= getattr(p,'xyz'[i]) <= self.high[i]+1e-6 for i in range(3))

    def getPointAtParameter(self, p):
        xyz = [p.x,p.y,p.z]
        xyz[self.axis] = getattr(self.centroid,'xyz'[self.axis])
        return True,Point(*xyz)

    def getNormalAtPoint(self, point):
        return True,self.geometry.normal


class CylinderFace:
    def __init__(self, center, radius, low, high, internal=False):
        self.center, self.radius, self.low, self.high, self.internal = center,radius,low,high,internal
        self.evaluator = self
        self.geometry = NS(surfaceType=ENUMS['SurfaceTypes']['CylinderSurfaceType'],origin=center,axis=Point(0,0,1))

    def getParameterAtPoint(self,p):
        return True,p

    def isParameterOnFace(self,p):
        return self.low-1e-6 <= p.z <= self.high+1e-6

    def getPointAtParameter(self,p):
        dx,dy = p.x-self.center.x,p.y-self.center.y
        length = math.hypot(dx,dy)
        if length == 0:
            return False,p
        return True,Point(self.center.x+dx/length*self.radius,self.center.y+dy/length*self.radius,p.z)

    def getNormalAtPoint(self,p):
        dx,dy = p.x-self.center.x,p.y-self.center.y
        length = math.hypot(dx,dy)
        sign = -1 if self.internal else 1
        return bool(length),Point(sign*dx/(length or 1),sign*dy/(length or 1),0)


class Body:
    def __init__(self, low=(-1,-1.5,0), high=(1,1.5,1)):
        self.edges = Items()
        for axis in range(3):
            other = [i for i in range(3) if i != axis]
            for first in (low[other[0]],high[other[0]]):
                for second in (low[other[1]],high[other[1]]):
                    a,b = list(low),list(low)
                    a[other[0]]=b[other[0]]=first
                    a[other[1]]=b[other[1]]=second
                    b[axis] = high[axis]
                    self.edge(a,b)
        self.faces = Items([PlanarFace(low,high,axis,sign) for axis in range(3) for sign in (-1,1)])
        self.vertices = Items()
        self.preciseBoundingBox = NS(minPoint=Point(*low),maxPoint=Point(*high))

    def edge(self,a,b):
        self.edges.append(NS(startVertex=NS(geometry=Point(*a)),endVertex=NS(geometry=Point(*b)),
                             geometry=NS(curveType=ENUMS['Curve3DTypes']['Line3DCurveType'])))

    def getPhysicalProperties(self,accuracy):
        validate_enum('CalculationAccuracy', accuracy)
        return NS(volume=6)


class PlaneInput:
    def __init__(self, log):
        self.log = log

    def setByOffset(self, base, offset):
        self.z = number(offset) + getattr(base,'z',0)
        self.log.append(('plane_offset',base if isinstance(base,str) else 'face',offset))
        return True

    def setByAngle(self, edge, angle, plane):
        self.log.append(('plane_angle',angle,plane))
        return True

    def setByTwoPlanes(self,a,b):
        self.log.append(('plane_midplane',))
        return True

    def setByTangent(self, face,angle,plane):
        self.log.append(('plane_tangent',angle,plane))
        return True

    def setByDistanceOnPath(self,path,distance):
        self.log.append(('plane_path',distance))
        return True


def make_root(log):
    root = NS(name='Root',bRepBodies=Items(),xYConstructionPlane='XY',xZConstructionPlane='XZ',
              yZConstructionPlane='YZ',xConstructionAxis='X',yConstructionAxis='Y',zConstructionAxis='Z')
    def sketch_add(plane):
        log.append(('sketch',plane if isinstance(plane,str) else 'face'))
        return Sketch(log,plane)
    root.sketches = NS(add=sketch_add)
    root.features = NS(**{k+'Features':FeatureCollection(log,k) for k in
        ('extrude','revolve','hole','fillet','chamfer','rectangularPattern','circularPattern','shell','thread')})
    for feature in vars(root.features).values():
        feature.root = root
    root.features.createPath = lambda edge: edge
    def plane_add(inp):
        return NS(name='Plane',healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'],z=getattr(inp,'z',0))
    root.constructionPlanes = NS(createInput=lambda:PlaneInput(log),add=plane_add)
    root.joints = FeatureCollection(log,'joint')
    root.jointOrigins = FeatureCollection(log,'jointOrigin')
    root.occurrences = Items()
    def occurrence_add(matrix):
        log.append(('component',))
        occurrence = Recorded(log,'occurrence_property',name='Occurrence',component=make_root(log))
        root.occurrences.append(occurrence)
        return occurrence
    root.occurrences.addNewComponent = occurrence_add
    return root


class Exports:
    def __init__(self, log):
        self.log = log
        self.fail = None

    def createFusionArchiveExportOptions(self, path):
        return ('f3d', path)

    def createSTEPExportOptions(self, path):
        return ('step', path)

    def execute(self, options):
        kind, path = options
        self.log.append(('export', kind, Path(path).name))
        if self.fail == kind:
            return False
        Path(path).write_text("ISO-10303-21;\nHEADER;\nFILE_NAME('file','date',('PRIVATE'),('PRIVATE'),'','','');\nENDSEC;\n" if kind == 'step' else 'mock archive')
        return True


def make_api():
    log = []
    root = make_root(log)
    def parameter_add(name,value,units,comment):
        log.append(('parameter',name,value,units,comment))
        return NS(name=name)
    design = EnumProperties(rootComponent=root, unitsManager=EnumProperties(), exportManager=Exports(log),
                userParameters=NS(add=parameter_add),activateRootComponent=lambda:log.append(('activate_root',)))
    def close(save):
        log.append(('close', save))
        return True
    doc = NS(products=NS(itemByProductType=lambda _: design), close=close)
    def add_doc(kind):
        validate_enum('DocumentTypes', kind)
        design.rootComponent = make_root(log)
        log.append(('document', kind))
        return doc
    app = NS(version='2.0.12345', documents=NS(add=add_doc))
    core = NS(Point3D=NS(create=Point), ValueInput=NS(createByString=lambda s: s, createByReal=lambda n:n),
              Matrix3D=NS(create=lambda:NS()), Vector3D=NS(create=Point),
              ObjectCollection=NS(create=Items), Application=NS(get=lambda: app))
    fusion = NS(Design=NS(cast=lambda d: d),
                JointGeometry=NS(createByPoint=lambda p:p),
                DistanceExtentDefinition=NS(create=lambda v: v),
                ThroughAllExtentDefinition=NS(create=lambda:'all'),
                ToEntityExtentDefinition=NS(create=lambda plane,match:('to',plane,match)))
    for group in ENUMS:
        setattr(core if group in ('DocumentTypes', 'SurfaceTypes', 'Curve3DTypes') else fusion,
                group, enum_namespace(group))
    return NS(core=core, fusion=fusion), app, design, log
