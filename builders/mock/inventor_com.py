"""Recording, deliberately non-geometric Inventor COM fake.

Only documented members used by the generated front end are exposed. Features
record calls; they do not pretend to validate a CAD kernel. Seeded B-rep entities
let tests exercise actual selector searches, including missing/ambiguous matches.
"""
from pathlib import Path
from types import SimpleNamespace as NS
import math
import tempfile
import os
import weakref
import sys
import types
import shutil

UP_TO_DATE_HEALTH = 51969   # the mock's stand-in for HealthStatusEnum.kUpToDateHealth; the builder reads the real one from the type library

# Independent public Inventor API values; see
# https://help.autodesk.com/cloudhelp/2026/ENU/Inventor-API/files/<enum>.htm
ENUMS = {
    'SystemOfMeasureEnum': {'kDefaultSystemOfMeasure': 8961, 'kEnglishSystemOfMeasure': 8963, 'kMetricSystemOfMeasure': 8962},
    'DocumentTypeEnum': {'kPartDocumentObject': 12290, 'kAssemblyDocumentObject': 12291, 'kDrawingDocumentObject': 12292},
    'PartFeatureOperationEnum': {'kJoinOperation': 20481, 'kCutOperation': 20482,
        'kIntersectOperation': 20483, 'kSurfaceOperation': 20484, 'kNewBodyOperation': 20485},
    'PartFeatureExtentDirectionEnum': {'kPositiveExtentDirection': 20993,
        'kNegativeExtentDirection': 20994, 'kSymmetricExtentDirection': 20995},
    'DimensionOrientationEnum': {'kHorizontalDim': 19201, 'kVerticalDim': 19202, 'kAlignedDim': 19203},
    'ShellDirectionEnum': {'kInsideShellDirection': 41217, 'kOutsideShellDirection': 41218, 'kBothSidesShellDirection': 41219},
    'SweepTypeEnum': {'kPathSweepType': 104449},
    'HeightDatumTypeEnum': {'kHeightDatumOuter': 75521, 'kHeightDatumInner': 75522, 'kHeightDatumTangent': 75523,
        'kHeightDatumOuterOrtho': 75524, 'kHeightDatumInnerOrtho': 75525},
    'BendReliefShapeEnum': {'kStraightBendReliefShape': 27905, 'kRoundBendReliefShape': 27906, 'kDefaultBendReliefShape': 27907, 'kTearBendReliefShape': 27908},
    'BendTransitionEnum': {'kNoBendTransition': 28161, 'kIntersectionBendTransition': 28162, 'kStraightLineBendTransition': 28163,
        'kArcBendTransition': 28164, 'kDefaultBendTransition': 28165, 'kTrimToBendBendTransition': 28166},
    'CornerReliefShapeEnum': {'kRoundCornerReliefShape': 28417, 'kSquareCornerReliefShape': 28418, 'kTearCornerReliefShape': 28419},
    # Read-only ProfileEntity.CurveType values compared by the VBA front end.
    'Curve2dTypeEnum': {'kLineSegmentCurve2d': 5251, 'kCircleCurve2d': 5252, 'kCircularArcCurve2d': 5253},
    'IOMechanismEnum': {'kFileBrowseIOMechanism': 13059},
    # STEP translator option values, not a COM enum (SaveCopyAs sample).
    'ApplicationProtocolType': {'AP203': 2, 'AP214': 3},
}


def validate_enum(group, value):
    if type(value) is not int or value not in ENUMS[group].values():
        # the real API answers E_INVALIDARG; ValueError is what the builder's error handling already sees
        raise ValueError('unknown %s value: %r' % (group, value))


ENUM_ARGUMENTS = {
    'ExtrudeFeatures.CreateExtrudeDefinition': {1: 'PartFeatureOperationEnum'},
    'RevolveFeatures.AddByAngle': {3: 'PartFeatureExtentDirectionEnum', 4: 'PartFeatureOperationEnum'},
    'ShellFeatures.CreateShellDefinition': {2: 'ShellDirectionEnum'},
    'LoftFeatures.CreateLoftDefinition': {1: 'PartFeatureOperationEnum'},
    'SweepFeatures.CreateSweepDefinition': {0: 'SweepTypeEnum', 3: 'PartFeatureOperationEnum'},
    'DimensionConstraints.AddTwoPointDistance': {2: 'DimensionOrientationEnum'},
}
for _method in ('AddByPitchAndRevolution', 'AddByRevolutionAndHeight', 'AddByPitchAndHeight', 'AddSpiral'):
    ENUM_ARGUMENTS['CoilFeatures.' + _method] = {4: 'PartFeatureOperationEnum'}
for _subtype in ('Drilled', 'CBore', 'CSink'):
    ENUM_ARGUMENTS['HoleFeatures.Add' + _subtype + 'ByDistanceExtent'] = {3: 'PartFeatureExtentDirectionEnum'}
    ENUM_ARGUMENTS['HoleFeatures.Add' + _subtype + 'ByThroughAllExtent'] = {2: 'PartFeatureExtentDirectionEnum'}


class TranslationContext:
    @property
    def Type(self):
        return self._type

    @Type.setter
    def Type(self, value):
        validate_enum('IOMechanismEnum', value)
        self._type = value


PRIVACY = ("Author", "Company", "Manager", "Last Saved By", "Designer", "Engineer", "Checked By", "Creator")

class Collection:
    def __init__(self, values=()):
        self.values = list(values)
    @property
    def Count(self):
        return len(self.values)
    def Item(self, index):
        return self.values[index-1]
    def Add(self, value):
        self.values.append(value)
    def __iter__(self):   # a COM collection is iterable
        return iter(self.values)

class FreshCollection(Collection):
    """Entities handed out stamped with the document's edit count: a hole deleted since makes them stale, as on Inventor 2016."""
    def __init__(self, app, values):
        Collection.__init__(self, values)
        self.app = app
    @property
    def Count(self):
        # P04 is the block/vertical-fillet topology oracle; other recipes retain their selector fixtures.
        extra = sum(feature.args[0].Count for feature in self.app.fillet_features if not feature.Suppressed) if self.app.design.get("id", "") in {"P04" + v for v in "abcfgh"} else 0
        return len(self.values) + extra
    def Item(self, index):
        entity = self.values[index-1]
        entity.fetched_epoch = self.app.edit_epoch
        return entity


class Point:
    def __init__(self, x=0, y=0, z=0):
        self.X, self.Y, self.Z = x, y, z
    def DistanceTo(self, other):
        return math.sqrt(sum((a-b)**2 for a, b in zip((self.X,self.Y,self.Z), (other.X,other.Y,other.Z))))

ASM2_KEYS = {'place', 'subassembly', 'motion', 'mirror', 'suppress_constraint', 'flexible', 'move_child', 'edit_source', 'ipart'}


class Mat:
    """Inventor Matrix: Cell(row, column) is 1-based, column 4 holds the translation (cm)."""
    def __init__(self, rows=None):
        self.m = [list(map(float, r)) for r in rows] if rows else [[1.0, 0, 0, 0], [0, 1.0, 0, 0], [0, 0, 1.0, 0], [0, 0, 0, 1.0]]
    def Cell(self, row, column):
        return self.m[row-1][column-1]
    def Copy(self):
        return Mat(self.m)
    def SetTranslation(self, vector, apply_to_existing=False):
        if apply_to_existing:
            for i, v in enumerate((vector.X, vector.Y, vector.Z)):
                self.m[i][3] += v
        else:
            for i, v in enumerate((vector.X, vector.Y, vector.Z)):
                self.m[i][3] = float(v)
    def SetToRotation(self, angle, axis, center):
        c, s = math.cos(angle), math.sin(angle)
        x, y, z = (axis.X, axis.Y, axis.Z)
        n = math.sqrt(x*x+y*y+z*z)
        x, y, z = x/n, y/n, z/n
        R = [[c+x*x*(1-c), x*y*(1-c)-z*s, x*z*(1-c)+y*s], [y*x*(1-c)+z*s, c+y*y*(1-c), y*z*(1-c)-x*s], [z*x*(1-c)-y*s, z*y*(1-c)+x*s, c+z*z*(1-c)]]
        centre = (center.X, center.Y, center.Z)
        for i in range(3):
            self.m[i][:3] = R[i]
            self.m[i][3] = centre[i] - sum(R[i][k]*centre[k] for k in range(3))
    def SetCoordinateSystem(self, origin, x_axis, y_axis, z_axis):
        for j, axis in enumerate((x_axis, y_axis, z_axis)):
            for i, v in enumerate((axis.X, axis.Y, axis.Z)):
                self.m[i][j] = float(v)
        for i, v in enumerate((origin.X, origin.Y, origin.Z)):
            self.m[i][3] = float(v)
    def pose(self):
        """(R rows, t in mm)"""
        return [row[:3] for row in self.m[:3]], [self.m[i][3]*10 for i in range(3)]


class Geometry:
    def CreatePoint(self, x, y, z):
        return Point(x,y,z)
    def CreatePoint2d(self, x, y):
        return Point(x,y)
    def CreateVector(self, x, y, z):
        return Point(x,y,z)
    def CreateMatrix(self):
        return Mat()

class Property:
    def __init__(self, app, name):
        self.app, self.Name = app, name
        self._value = "fixture-placeholder"
    @property
    def Value(self):
        return self._value
    @Value.setter
    def Value(self, value):
        self.app.calls.append(("Property.Value", self.Name, value))
        self._value = value

class NameValueMap:
    def __init__(self, app):
        self.app = app
        self.values = {"ApplicationProtocolType": 2}
    @property
    def Count(self):
        return len(self.values)
    def Name(self, index):
        return list(self.values)[index-1]
    def Remove(self, name):
        del self.values[name]
    def Add(self, name, value):
        self.app.calls.append(("NameValueMap.Add", name, value))
        if name == "ApplicationProtocolType":
            validate_enum("ApplicationProtocolType", value)
        self.values[name] = value

class TransientObjects:
    def __init__(self, app):
        self.app = app
    def CreateObjectCollection(self):
        return Collection()
    CreateEdgeCollection = CreateObjectCollection
    CreateFaceCollection = CreateObjectCollection
    def CreateTranslationContext(self):
        return TranslationContext()
    def CreateNameValueMap(self):
        return NameValueMap(self.app)
    def CreateColor(self, red, green, blue, opacity=1):
        return NS(Red=red, Green=green, Blue=blue)
    def CreateDataMedium(self):
        return NS(FileName="")

class Entity:
    def __init__(self, kind, query):
        self.kind = kind
        self.location = query if kind == "vertex" else query.get("through", query.get("contains"))
        self.point = Point(*(v/10 for v in self.location))
        self.Point = self.point
        self.query = query
        self.Geometry = NS(Direction=Point(1,0,0))
        self.Evaluator = self
        if kind == "edge":
            axis = "XYZ".index(query.get("dir", "X"))
            direction = [0,0,0]
            direction[axis] = 1
            self.Geometry.Direction = Point(*direction)
            if "tangent" in query:
                self.Geometry.Direction = Point(*query["tangent"])
            end = [v/10 for v in self.location]
            end[axis] += 1
            self.StartVertex = NS(Point=self.point)
            self.StopVertex = NS(Point=Point(*end))
            if "ends" in query:  # test fixture: the real end points of a long edge, in mm
                self.StartVertex = NS(Point=Point(*(v/10 for v in query["ends"][0])))
                self.StopVertex = NS(Point=Point(*(v/10 for v in query["ends"][1])))
        self.Faces = Collection()
    def GetNormalAtPoint(self, coordinates):
        desired = self.query.get("normal", "+Z")
        normal = [0,0,0]
        normal["XYZ".index(desired[-1])] = -1 if desired.startswith("-") else 1
        return tuple(normal)

class Measure:
    def __init__(self, app):
        self.app = app
    def GetMinimumDistance(self, entity, point):
        self.app.calls.append(("Measure.GetMinimumDistance", entity.kind))
        if self.app.inventor_2016 and self.app.geometry_dirty:
            raise RuntimeError("E_INVALIDARG: deferred topology needs Document.Update2")
        return (entity.point.DistanceTo(point), None, None)   # pywin32 returns the optional [out] points with the Double

class Definition:
    def __init__(self, app, name, args):
        self.app, self.name, self.args = app, name, args
        object.__setattr__(self, "Suppressed", False)
        if "DimensionConstraints" in name:
            self.Parameter = Settings(app,"Parameter")
        if "Flange" in name:
            self.CornerOptions = Settings(app,"CornerOptions")
            self.BendOptions = Settings(app,"BendOptions")
            self.edge_sets = []
        if "Hem" in name:
            self.BendOptions = Settings(app,"BendOptions")
        if "Extrude" in name:
            object.__setattr__(self, "TaperAngle", 0.0)
    def __setattr__(self,name,value):
        if name == "Suppressed" and hasattr(self, "app"):
            self.app.calls.append(("PartFeature.Suppressed", bool(value)))
            self.app.geometry_dirty = True
        if name in ("Direction", "ExtentDirection"):
            validate_enum("PartFeatureExtentDirectionEnum", value)
        if name == "Operation":
            validate_enum("PartFeatureOperationEnum", value)
        if name == "AffectedBodies" and hasattr(self,"app"):
            self.app.calls.append(("ExtrudeDefinition.AffectedBodies", value.Count))
        if name in ("Direction","ExtentDirection","BendRadius","MiterGap","NaturalYDirection","YCount","YSpacing","TaperAngle") and hasattr(self,"app"):
            self.app.calls.append(("Definition."+name,value))
        object.__setattr__(self,name,value)
    def SetDistanceExtent(self, distance, direction):
        validate_enum("PartFeatureExtentDirectionEnum", direction)
        self.app.calls.append((("ContourFlangeDefinition" if "ContourFlange" in self.name else "ExtrudeDefinition")+".SetDistanceExtent", distance, direction))
    @property
    def SetAffectedBodies(self):
        # Inventor 2016 has no SetAffectedBodies (DISP_E_UNKNOWNNAME, measured on P20a/b); it takes the AffectedBodies
        # property instead, which later versions also keep.
        if getattr(self.app, "inventor_2016", False):
            raise AttributeError("SetAffectedBodies")
        return lambda bodies: self.app.calls.append(("ExtrudeDefinition.SetAffectedBodies", bodies.Count))
    def SetDistanceExtentTwo(self, distance):
        self.app.calls.append(("ExtrudeDefinition.SetDistanceExtentTwo", distance))
    def SetToExtent(self, target, extend):
        self.app.calls.append(("ExtrudeDefinition.SetToExtent", target, extend))
    def SetFromToExtent(self, start, extend_start, end, extend_end):
        self.app.calls.append(("ExtrudeDefinition.SetFromToExtent", start, extend_start, end, extend_end))
    def SetDistanceHeightExtent(self, distance, direction, datum):
        validate_enum("PartFeatureExtentDirectionEnum", direction)
        validate_enum("HeightDatumTypeEnum", datum)
        self.app.calls.append(("FlangeDefinition.SetDistanceHeightExtent", distance, direction, datum))
    def AddFlangeEdgeSet(self, edges):
        if self.app.SoftwareVersion.Major < 29:
            raise RuntimeError("DISP_E_UNKNOWNNAME: FlangeDefinition.AddFlangeEdgeSet needs Inventor 2025+")
        self.app.calls.append(("FlangeDefinition.AddFlangeEdgeSet", edges))
        app = self.app
        def record(name):
            return lambda *args: app.calls.append(("FlangeEdgeSet."+name,)+args)
        result = NS(SetWidthOffsetWidthExtent=record("SetWidthOffsetWidthExtent"), SetOffsetdWidthExtent=record("SetOffsetdWidthExtent"),
                    SetCenteredWidthExtent=record("SetCenteredWidthExtent"), SetEdgeWidthExtent=record("SetEdgeWidthExtent"))
        self.edge_sets.append(result)
        return result
    def SetSingleHemType(self, gap, length):
        self.app.calls.append(("HemDefinition.SetSingleHemType", gap, length))
    def SetDoubleHemType(self, gap, length):
        self.app.calls.append(("HemDefinition.SetDoubleHemType", gap, length))
    def SetTeardropHemType(self, radius, angle):
        self.app.calls.append(("HemDefinition.SetTeardropHemType", radius, angle))
    def SetRolledHemType(self, radius, angle):
        self.app.calls.append(("HemDefinition.SetRolledHemType", radius, angle))
    def Delete(self):
        self.app.calls.append((self.name.replace("Features.Add", "Feature")+".Delete",))
        if "Hem" in self.name:
            self.app.hem_sides.pop()
        if "HoleFeatures" in self.name:
            self.app.edit_epoch += 1   # the faces and sketches handed out before are stale now
            if getattr(self, "cuts", False):
                self.app.holes_cut -= 1
    def SetThroughAllExtent(self, direction):
        validate_enum("PartFeatureExtentDirectionEnum", direction)
        self.app.calls.append((("CutDefinition" if "CutFeatures" in self.name else "ExtrudeDefinition")+".SetThroughAllExtent", direction))
    def AddVariableRadiusEdgeSet(self, edges, start, end):
        self.app.calls.append(("FilletDefinition.AddVariableRadiusEdgeSet", edges, start, end))

# Required arities exclude optional trailing parameters that this front end omits.
METHODS = {
    "ExtrudeFeatures": {"CreateExtrudeDefinition": 2, "Add": 1},
    "RevolveFeatures": {"AddByAngle": 5},
    "HoleFeatures": {"CreateSketchPlacementDefinition": 1,
        "AddDrilledByDistanceExtent": 6, "AddDrilledByThroughAllExtent": 3,
        "AddCBoreByDistanceExtent": 8, "AddCBoreByThroughAllExtent": 5,
        "AddCSinkByDistanceExtent": 8, "AddCSinkByThroughAllExtent": 5},
    "FilletFeatures": {"AddSimple": 2, "CreateFilletDefinition": 0, "Add": 1},
    "ChamferFeatures": {"AddUsingDistance": 2, "AddUsingTwoDistances": 4, "AddUsingDistanceAndAngle": 4},
    "RectangularPatternFeatures": {"Add": 5, "CreateDefinition": 5, "AddByDefinition": 1},
    "CircularPatternFeatures": {"Add": 6, "CreateDefinition": 6, "AddByDefinition": 1},
    "ShellFeatures": {"CreateShellDefinition": 3, "Add": 1},
    "LoftFeatures": {"CreateLoftDefinition": 2, "Add": 1},
    "SweepFeatures": {"CreatePath": 1, "CreateSweepDefinition": 4, "Add": 1},
    "ThreadFeatures": {"CreateStandardThreadInfo": 5, "Add": 7},
    "MirrorFeatures": {"Add": 4},
    "UserParameters": {"AddByExpression": 3},
    "FaceFeatures": {"CreateFaceFeatureDefinition": 1, "Add": 1},
    "FlangeFeatures": {"CreateFlangeDefinition": 3, "Add": 1},
    "HemFeatures": {"CreateHemDefinition": 1, "Add": 1},
    "ContourFlangeFeatures": {"CreateContourFlangeDefinition": 1, "Add": 1},
    "CornerRoundFeatures": {"CreateCornerRoundDefinition": 2, "Add": 1},
    "BendFeatures": {"CreateBendDefinition": 1, "Add": 1},
    "UnfoldFeatures": {"Add": 2},
    "RefoldFeatures": {"Add": 2},
    "CutFeatures": {"CreateCutDefinition": 1, "Add": 1},
    "SplitFeatures": {"SplitBody": 2, "TrimSolid": 3, "SplitFaces": 3},
    "CoilFeatures": {"AddByPitchAndRevolution": 7, "AddByRevolutionAndHeight": 7, "AddByPitchAndHeight": 7, "AddSpiral": 7},
    "AssemblyConstraints": {"AddMateConstraint": 3, "AddFlushConstraint": 3, "AddInsertConstraint": 4, "AddAngleConstraint": 3, "AddTangentConstraint": 4},
    "DimensionConstraints": {"AddTwoPointDistance": 4, "AddDiameter": 2, "AddRadius": 2},
    "GeometricConstraints": {"AddGround": 1},
    "GeometricConstraints3D": {"AddGround": 1},
}

class Methods:
    def __init__(self, app, name):
        self.app, self.name = app, name
    def __getattr__(self, name):
        if name not in METHODS[self.name]:
            raise AttributeError(self.name + "." + name)
        def call(*args, **kwargs):
            member = self.name + "." + name
            if self.app.reject_vb_late_binding and member in (
                    "DimensionConstraints.AddTwoPointDistance", "GeometricConstraints.AddGround"):
                raise RuntimeError("DISP_E_MEMBERNOTFOUND: " + member)
            if self.app.inventor_2016 and member in (
                    "RectangularPatternFeatures.CreateDefinition", "CircularPatternFeatures.CreateDefinition"):
                raise RuntimeError("DISP_E_UNKNOWNNAME: " + member + " needs Inventor 2017+")
            if self.name == "AssemblyConstraints" and self.app.inventor_2016:
                if any(not getattr(entity, "is_geometry_proxy", False) for entity in args[:2]):
                    raise RuntimeError("DISP_E_TYPEMISMATCH: constraint needs occurrence geometry proxies")
                if not isinstance(args[-1], (float, str)):
                    raise RuntimeError("DISP_E_TYPEMISMATCH: constraint offset/angle needs Double or expression")
            if self.app.inventor_2016 and member == "GeometricConstraints.AddGround" and getattr(args[0], "periodic_fit_point", False):
                raise RuntimeError("E_FAIL: grounding periodic spline fit points independently")
            if kwargs and member != "RectangularPatternFeatures.Add":
                raise TypeError("Unexpected named arguments: " + member)
            expected = METHODS[self.name][name]
            valid_counts = (5, 11) if member == "RectangularPatternFeatures.Add" else (expected,)
            if len(args) not in valid_counts:
                raise TypeError("%s.%s expects %d arguments, got %d" % (self.name, name, expected, len(args)))
            for position, group in ENUM_ARGUMENTS.get(self.name + "." + name, {}).items():
                validate_enum(group, args[position])
            self.app.calls.append((self.name + "." + name, *args))
            if member == "ExtrudeFeatures.Add" and self.app.inventor_2016 and self.app.refuse_dimensioned_outline:
                outline = args[0].args[0].sketch
                if outline.DimensionConstraints.Count > 0:
                    raise RuntimeError("E_FAIL 0x80004005: extrude of an outline with a dimension on every line")
            if self.app.inventor_2016 and member == "MirrorFeatures.Add" and args[3] != 47361:
                raise RuntimeError("E_FAIL: legacy optimized mirror; use identical compute")
            if self.app.inventor_2016 and member == "GeometricConstraints.AddGround" and getattr(args[0], "projected_anchor", False):
                raise RuntimeError("E_INVALIDARG: projected endpoint is already fixed")
            if member == "UnfoldFeatures.Add" and self.app.inventor_2016:
                self.app.stationary_face = args[0]
                faces = self.app.current_document.ComponentDefinition.SurfaceBodies.Item(1).Faces
                faces.Add(args[0])
                faces.Add(args[0])
            if member == "RefoldFeatures.Add" and self.app.inventor_2016 and args[0] is not self.app.stationary_face:
                raise RuntimeError("E_INVALIDARG: refold must retain the unfold stationary face")
            if member == "HemFeatures.Add":
                self.app.hem_attempts += 1
                if self.app.hem_attempts <= self.app.hem_failures:
                    raise RuntimeError("E_FAIL: hem on the wrong material side")
                self.app.hem_sides.append(bool(args[0].IsOnEdgeSide) != self.app.hem_reversed)
            if member == "ContourFlangeFeatures.Add":
                self.app.contour_attempts += 1
                if self.app.contour_attempts <= self.app.contour_failures:
                    raise RuntimeError("E_FAIL: contour flange on the wrong material side")
            if self.app.fail_method == self.name + "." + name:
                raise RuntimeError("fixture application error")
            if name.startswith("Add") and self.name.endswith("Features"):
                self.app.geometry_dirty = True
            result = Definition(self.app, self.name + "." + name, args)
            if self.name == "RectangularPatternFeatures" and name.startswith("Add"):
                result.PatternElements = Collection([Definition(self.app, "PatternElement", ()) for _ in range(3)])
            if member == "MirrorFeatures.Add":
                result.MirrorOfBody = all(hasattr(body, "Faces") for body in args[0])
            if member == "LoftFeatures.CreateLoftDefinition":
                result.LoftRails = Collection([])
            if self.name == "HoleFeatures" and name.startswith("Add"):
                # Inventor 2016 on some faces: a hole taken in the blocked direction is made but removes no material.
                result.cuts = args[2 if "ThroughAll" in name else 3] != self.app.hole_blocked_direction
                self.app.holes_cut += 1 if result.cuts else 0
            for key, value in kwargs.items():
                setattr(result, key, value)
            if member == "FilletFeatures.AddSimple":
                self.app.fillet_features.append(result)
            return result
        return call

class SketchLines:
    def __init__(self, sketch):
        self.sketch = sketch
    def AddByTwoPoints(self, a, b):
        self.sketch.app.calls.append(("SketchLines.AddByTwoPoints", a, b))
        # Like Inventor, an existing SketchPoint passed as an end point is shared; a Point2d makes a new point.
        start = a if hasattr(a, "Geometry") else NS(Geometry=a)
        end = b if hasattr(b, "Geometry") else NS(Geometry=b)
        line = NS(Type=83896064, StartSketchPoint=start, EndSketchPoint=end, Construction=False)
        self.sketch.SketchEntities.Add(line)
        line.StartSketchPoint.projected_anchor = self.sketch.projected
        line.Geometry = NS(StartPoint=start.Geometry, EndPoint=end.Geometry)
        return line
    def AddAsTwoPointRectangle(self, a, b):
        self.sketch.app.calls.append(("SketchLines.AddAsTwoPointRectangle", a, b))
        corners = [a, Point(b.X,a.Y), b, Point(a.X,b.Y)]
        lines = [NS(Type=83896064, Construction=False, StartSketchPoint=NS(Geometry=corners[i]), EndSketchPoint=NS(Geometry=corners[(i+1)%4])) for i in range(4)]
        for line in lines:
            line.Geometry = NS(StartPoint=line.StartSketchPoint.Geometry, EndPoint=line.EndSketchPoint.Geometry)
            self.sketch.SketchEntities.Add(line)
        self.sketch.loops.append([line.Geometry for line in lines])
        return EntityEnumerator(lines)

class DimensionList(Methods):
    """DimensionConstraints: the Add members record; Count and Item(i).Delete() make a dimension on every line removable."""
    def __init__(self, app):
        Methods.__init__(self, app, "DimensionConstraints")
        object.__setattr__(self, "made", 0)
    def __getattr__(self, name):
        if name == "Count":
            return self.made
        if name == "Item":
            return lambda index: NS(Delete=self.delete_one)
        inner = Methods.__getattr__(self, name)
        if not name.startswith("Add"):
            return inner
        def add(*args):
            result = inner(*args)
            object.__setattr__(self, "made", self.made + 1)
            return result
        return add
    def delete_one(self):
        object.__setattr__(self, "made", self.made - 1)
        self.app.calls.append(("DimensionConstraint.Delete",))


class Sketch:
    def __init__(self, app, plane):
        self.app, self.plane = app, plane
        self.epoch = app.edit_epoch
        self.Type = 83924736
        normals = {"XY":Point(0,0,1),"XZ":Point(0,-1,0),"YZ":Point(1,0,0)}
        self.PlanarEntityGeometry = NS(Normal=normals.get(plane,Point(0,0,1)) if isinstance(plane,str) else Point(0,0,1), RootPoint=Point(0,0,0))
        self.SketchEntities = Collection()
        self.loops = []
        self.profile_epoch = 0
        self.projected = False
        self.SketchLines = SketchLines(self)
        self.SketchArcs = NS(AddByThreePoints=self.arc_three, AddByCenterStartEndPoint=self.arc_center, AddByFillet=self.fillet)
        self.SketchCircles = NS(AddByCenterRadius=self.circle)
        self.SketchSplines = NS(Add=self.spline)
        self.SketchPoints = NS(Add=self.point)
        self.DimensionConstraints = DimensionList(app)
        self.GeometricConstraints = Methods(app, "GeometricConstraints")
        self.Profiles = NS(AddForSolid=self.profile, AddForSurface=self.surface_profile)
    def ModelToSketchSpace(self, point):
        self.app.calls.append(("Sketch.ModelToSketchSpace", point))
        if self.plane == "YZ":
            return Point(point.Y, point.Z)
        if self.plane == "XZ":
            return Point(point.X, point.Z)
        return Point(point.X, point.Y)
    def AddByProjectingEntity(self, entity):
        # Real Inventor returns the projected sketch curve through the generic SketchEntity interface.
        self.app.calls.append(("Sketch.AddByProjectingEntity", entity))
        self.projected = True
        a, b = Point(0, 0), Point(1, 0)
        return GenericEntity(NS(app=self.app, Type=83896064, StartSketchPoint=NS(Geometry=a), EndSketchPoint=NS(Geometry=b), Construction=False))
    def arc_three(self, a, through, b):
        self.app.calls.append(("SketchArcs.AddByThreePoints", a, through, b))
        arc = NS(Type=83898880, Construction=False, CenterSketchPoint=NS(Geometry=through),
                 StartSketchPoint=a if hasattr(a, "Geometry") else NS(Geometry=a), EndSketchPoint=b if hasattr(b, "Geometry") else NS(Geometry=b))
        self.SketchEntities.Add(arc)
        return arc
    def arc_center(self, center, a, b, ccw):
        self.app.calls.append(("SketchArcs.AddByCenterStartEndPoint", center, a, b, ccw))
        arc = NS(Type=83898880, Construction=False, CenterSketchPoint=NS(Geometry=center),
                 StartSketchPoint=a if hasattr(a, "Geometry") else NS(Geometry=a), EndSketchPoint=b if hasattr(b, "Geometry") else NS(Geometry=b))
        self.SketchEntities.Add(arc)
        return arc
    def circle(self, center, radius):
        self.app.calls.append(("SketchCircles.AddByCenterRadius", center, radius))
        circle = NS(Type=83899648, Construction=False, CenterSketchPoint=NS(Geometry=center))
        self.SketchEntities.Add(circle)
        circle.Geometry = NS(Center=center, Radius=radius)
        self.loops.append([circle.Geometry])
        return circle
    def fillet(self, a, b, radius, pa, pb):
        self.app.calls.append(("SketchArcs.AddByFillet", a, b, radius, pa, pb))
        return NS()
    def point(self, point, hole):
        if self.epoch != self.app.edit_epoch:
            raise RuntimeError("E_FAIL 0x80004005: the sketch was consumed by a feature that was deleted")
        self.app.calls.append(("SketchPoints.Add", point, hole))
        result = NS(Type=83896576, Geometry=point)
        self.SketchEntities.Add(result)
        return result
    def spline(self, points):
        self.app.calls.append(("SketchSplines.Add", points))
        spline = Settings(self.app, "SketchSpline")
        object.__setattr__(spline, "Type", 83899136)
        object.__setattr__(spline, "Construction", False)
        object.__setattr__(spline, "FitPointCount", points.Count)
        object.__setattr__(spline, "FitPoint", lambda i: NS(Geometry=points.Item(i), periodic_fit_point=True))
        return spline
    def surface_profile(self, *path):
        # an open path is a valid surface profile (it is not for a solid)
        self.app.calls.append(("Profiles.AddForSurface",))
        profile = self.profile()
        self.app.calls.pop()  # the inner solid-profile call is not what was asked for
        return profile
    def profile(self, combine=True):
        self.app.calls.append(("Profiles.AddForSolid", combine))
        loops = self.loops
        if getattr(self.app, "region_loops", None) is not None:
            loops = [[NS(StartPoint=Point(a[0]/10,a[1]/10), EndPoint=Point(b[0]/10,b[1]/10)) for a,b in zip(loop,loop[1:]+loop[:1])] for loop in self.app.region_loops]
        self.profile_epoch += 1
        profile = Profile(self)
        for loop in loops:
            path = ProfilePath(self.app, profile, [NS(Curve=curve) for curve in loop])
            profile.Add(path)
        return profile

class Profile(Collection):
    def __init__(self, sketch):
        super().__init__()
        self.sketch, self.epoch = sketch, sketch.profile_epoch
    def validate(self):
        if self.sketch.app.inventor_2016 and self.epoch != self.sketch.profile_epoch:
            raise RuntimeError("RPC_E_DISCONNECTED: profile replaced by AddForSolid")
    @property
    def Count(self):
        self.validate()
        return super().Count
    def Item(self, index):
        self.validate()
        return super().Item(index)


class ProfilePath(Collection):
    def __init__(self, app, profile, curves):
        super().__init__(curves)
        self.app, self.profile = app, profile
        self.AddsMaterial = True
    def __setattr__(self, name, value):
        if name == "AddsMaterial" and hasattr(self, "app"):
            self.app.calls.append(("ProfilePath.AddsMaterial", self, value))
        object.__setattr__(self, name, value)
    @property
    def Count(self):
        self.profile.validate()
        return super().Count
    def Item(self, index):
        self.profile.validate()
        return super().Item(index)
    def Delete(self):
        self.profile.validate()
        self.app.calls.append(("ProfilePath.Delete", self))
        self.profile.values.remove(self)

class Sketches3D:
    def __init__(self, app):
        self.app = app
    def Add(self):
        self.app.calls.append(("Sketches3D.Add",))
        entities = Collection()
        def line(a,b):
            self.app.calls.append(("SketchLines3D.AddByTwoPoints", a, b))
            result = NS(Type=83937280, Construction=False, StartPoint=a, EndPoint=b)
            entities.Add(result)
            return result
        return NS(Type=83936256, SketchEntities3D=entities, SketchLines3D=NS(AddByTwoPoints=line), GeometricConstraints3D=Methods(self.app, "GeometricConstraints3D"))

class Sketches:
    def __init__(self, app):
        self.app = app
    def Add(self, plane):
        self.app.calls.append(("Sketches.Add", plane))
        if getattr(plane, "fetched_epoch", self.app.edit_epoch) != self.app.edit_epoch:
            raise RuntimeError("E_FAIL 0x80004005: the face was invalidated when a feature was deleted")
        return Sketch(self.app, plane)

class Settings:
    def __init__(self,app,name):
        object.__setattr__(self,"app",app)
        object.__setattr__(self,"name",name)
    def __setattr__(self,name,value):
        if name == "CornerReliefShape":
            validate_enum("CornerReliefShapeEnum", value)
        if name == "BendReliefShape":
            validate_enum("BendReliefShapeEnum", value)
        if name == "BendReliefWidth" and getattr(self.app, "narrow_relief", False) and getattr(self, "BendReliefDepth", 0.1) < 0.2:
            self.app.calls.append((self.name+"."+name,value))
            raise RuntimeError("E_INVALIDARG: a relief this wide needs a deeper one")  # Inventor 2016, round relief
        if name == "BendTransition":
            validate_enum("BendTransitionEnum", value)
            if value == 28164 and getattr(self.app, "reject_arc_transition", False):
                self.app.calls.append((self.name+"."+name,value))
                raise RuntimeError("E_INVALIDARG: arc transition not allowed here")
        self.app.calls.append((self.name+"."+name,value))
        object.__setattr__(self,name,value)
    def Copy(self,name):
        self.app.calls.append((self.name+".Copy",name))
        return GenericStyle(Settings(self.app,self.name)) if self.name == "SheetMetalStyle" else Settings(self.app,self.name)
    def Activate(self):
        self.app.calls.append((self.name+".Activate",))

class Occurrence:
    def __init__(self, app, component):
        self.app = app
        self.component = component
        body = NS(**{kind:Collection(e for e in values if e.component in (None, component)) for kind, values in (("Edges",app.edges),("Faces",app.faces),("Vertices",app.vertices))})
        self.Definition = NS(SurfaceBodies=Collection([body]))
        # The occurrence's own bodies are proxies in assembly space; these recipes give points in the part's frame, so none match there.
        self.SurfaceBodies = Collection([NS(Edges=Collection(), Faces=Collection(), Vertices=Collection())])
    def Suppress(self):
        self.app.calls.append(("Occurrence.Suppress", self.component))
    def __setattr__(self, name, value):
        if name in ("Grounded","Visible","Appearance"):
            self.app.calls.append(("Occurrence."+name, self.component, value))
        object.__setattr__(self,name,value)
    def CreateGeometryProxy(self, entity):
        self.app.calls.append(("Occurrence.CreateGeometryProxy",self.component,entity.kind))
        proxy = NS(**entity.__dict__)
        proxy.is_geometry_proxy = True
        proxy.native_entity = entity
        return proxy
    def Suppress(self):
        self.app.calls.append(("Occurrence.Suppress",self.component))
    def Unsuppress(self):
        self.app.calls.append(("Occurrence.Unsuppress",self.component))

class Occurrences:
    def __init__(self, app):
        self.app = app
        self.index = 0
    def Add(self, path, matrix):
        inserts = [o["insert"] for o in self.app.design.get("ops",[]) if o["type"] == "assembly" and "insert" in o]
        insert = inserts[self.index]
        self.index += 1
        self.app.calls.append(("Occurrences.Add",Path(path).name,matrix))
        return Occurrence(self.app,insert.get("name",insert["recipe"]))

class OccurrencePatterns:
    def __init__(self, app):
        self.app = app
    def AddRectangularPattern(self,*args):
        if len(args) not in (5,9):
            raise TypeError("AddRectangularPattern expects 5 or 9 arguments")
        self.app.calls.append(("OccurrencePatterns.AddRectangularPattern",*args))
        return Definition(self.app,"OccurrencePattern",args)

class PlaneName(str):
    """A work plane that compares as its basis name ("XZ") and also answers Plane.RootPoint and Delete."""

class WorkPlanes(Collection):
    def __init__(self, app):
        super().__init__(["YZ", "XZ", "XY"])
        self.app = app
    def AddByPlaneAndOffset(self, basis, offset):
        self.app.calls.append(("WorkPlanes.AddByPlaneAndOffset", basis, offset))
        # Newer Inventor: the XZ origin plane's normal points -Y, so a positive offset lands at negative Y.
        axis = {"YZ": 0, "XZ": 1, "XY": 2}.get(basis, 2)
        point = [0.0, 0.0, 0.0]
        point[axis] = -offset if basis == "XZ" else offset
        result = PlaneName(basis)
        result.Plane = NS(RootPoint=NS(X=point[0], Y=point[1], Z=point[2]))
        result.Delete = lambda: None
        return result

class Asset:
    """Appearance asset: Item('generic_diffuse') exists unless no_color; DisplayName and the colour value are recorded."""
    def __init__(self, app, name, no_color=False):
        object.__setattr__(self, "app", app)
        object.__setattr__(self, "DisplayName", name)
        object.__setattr__(self, "no_color", no_color)
        object.__setattr__(self, "diffuse", NS(Value=None))
    def Item(self, name):
        if self.no_color or name != "generic_diffuse":
            raise RuntimeError("E_INVALIDARG: no such asset value " + name)
        return self.diffuse

class GenericObject:
    """A COM object as Inventor hands it back through a base interface: only the base members until win32com.client.CastTo
    to the subtype whose members are used next. Subclasses name the hidden members and the subtype they cast to."""
    BASE = "Object"
    SUBTYPE_ONLY = ()
    CASTS = ()
    def __init__(self, inner):
        object.__setattr__(self, "_inner", inner)
    def __getattr__(self, name):
        if name in self.SUBTYPE_ONLY:
            raise AttributeError("'<win32com.gen_py.Autodesk Inventor Object Library.%s instance>' object has no attribute '%s'" % (self.BASE, name))
        return getattr(self._inner, name)
    def __setattr__(self, name, value):
        setattr(self._inner, name, value)
    def _accepts(self, name):
        return name in self.CASTS
    def _cast_to(self, name):
        if not self._accepts(name):
            raise TypeError("cannot cast a %s to %s" % (self.BASE, name))
        calls = getattr(getattr(self._inner, "app", None), "calls", None)
        if calls is not None:
            calls.append(("CastTo", name))
        return self._inner


class GenericStyle(GenericObject):
    BASE = "Style"
    SUBTYPE_ONLY = ("Thickness", "BendRadius", "CornerReliefShape", "CornerReliefSize", "GapSize", "UnfoldMethod")
    CASTS = ("SheetMetalStyle",)
    def __setattr__(self, name, value):
        if name in self.SUBTYPE_ONLY:
            raise AttributeError("Style has no attribute " + name)
        super().__setattr__(name, value)
    def Copy(self, name):
        return GenericStyle(self._inner.Copy(name))


class GenericDocument(GenericObject):
    """What Documents.Add and ComponentOccurrence.Definition.Document return: the Document interface only."""
    BASE = "Document"
    SUBTYPE_ONLY = ("ComponentDefinition",)
    CASTS = ("PartDocument", "AssemblyDocument")
    def __init__(self, inner, assembly):
        super().__init__(inner)
        object.__setattr__(self, "_assembly", assembly)
    def _accepts(self, name):
        return name in self.CASTS and (name == "AssemblyDocument") == self._assembly


class GenericEntity(GenericObject):
    """A SketchEntity as an enumerator's Item returns it: Type only, no SketchLine members."""
    BASE = "SketchEntity"
    SUBTYPE_ONLY = ("StartSketchPoint", "EndSketchPoint", "CenterSketchPoint", "Geometry")
    CASTS = ("SketchLine",)
    def _accepts(self, name):
        return name in self.CASTS and self._inner.Type == 83896064


class GenericExtent(GenericObject):
    """Definition.Extent is a PartFeatureExtent: Distance needs the DistanceExtent cast."""
    BASE = "PartFeatureExtent"
    SUBTYPE_ONLY = ("Distance",)
    CASTS = ("DistanceExtent",)
    def _cast_to(self, name):
        if not self._accepts(name):
            raise TypeError("cannot cast a PartFeatureExtent to " + name)
        return self._inner


class GenericAddIn(GenericObject):
    """ApplicationAddIns.ItemById: an ApplicationAddIn; the STEP members need the TranslatorAddIn cast."""
    BASE = "ApplicationAddIn"
    SUBTYPE_ONLY = ("HasSaveCopyAsOptions", "SaveCopyAs")
    CASTS = ("TranslatorAddIn",)


class EntityEnumerator(Collection):
    """SketchEntitiesEnumerator: Item hands back generic entities."""
    def Item(self, index):
        return GenericEntity(self.values[index-1])


def _cast_to(obj, name):
    """Stand-in for win32com.client.CastTo."""
    return obj._cast_to(name) if hasattr(type(obj), "_cast_to") else obj


if "win32com.client" not in sys.modules:   # the builder imports win32com.client for CastTo; Linux has no pywin32
    _client = types.ModuleType("win32com.client")
    _client.CastTo = _cast_to
    _client.constants = types.SimpleNamespace(kSketchLineObject=83896064, kSketchArcObject=83896320)
    _package = types.ModuleType("win32com")
    _package.client = _client
    sys.modules["win32com"], sys.modules["win32com.client"] = _package, _client


class Document:
    def __init__(self, app):
        self.app = app
        app.current_document = self
        features = NS(**{name: Methods(app,name) for name in METHODS if name.endswith("Features")})
        def create_path(entity):
            app.calls.append(("Features.CreatePath", entity))
            return Definition(app,"Path",(entity,))
        features.CreatePath = create_path
        def specified_path(curves):
            app.calls.append(("Features.CreateSpecifiedPath", curves))
            if not curves.Count:
                raise RuntimeError("E_INVALIDARG: empty path")
            if any(e.Type in (83896576, 83937792) for e in curves.values):
                raise RuntimeError("E_INVALIDARG: path contains a sketch point")
            return Definition(app, "Path", (curves,))
        features.CreateSpecifiedPath = specified_path
        self.ComponentDefinition = NS(Features=features, Sketches=Sketches(app), Sketches3D=Sketches3D(app),
            WorkPlanes=WorkPlanes(app), WorkAxes=Collection(["X","Y","Z"]), WorkSurfaces=Collection([NS(Name="Surface1")]),
            SurfaceBodies=Collection([NS(IsSolid=True, Edges=Collection(app.edges), Faces=FreshCollection(app, app.faces), Vertices=Collection(app.vertices), RangeBox=app.range_box, Volume=lambda tolerance: app.solid_volume())]))
        if app.design.get('id', '').startswith('P20'):
            prototype = self.ComponentDefinition.SurfaceBodies.Item(1)
            bodies = []
            for x in (-2, 1):
                body = NS(**vars(prototype))
                body.RangeBox = NS(MinPoint=NS(X=x, Y=0, Z=0))
                bodies.append(body)
            self.ComponentDefinition.SurfaceBodies = Collection(bodies)
        self.ComponentDefinition.Bends = Collection([NS(IsFlat=False)])
        self.AppearanceAssets = Collection()
        def add_state(name):
            app.calls.append(("ModelStates.Add", name))
            state = NS(Name=name, Activate=lambda: app.calls.append(("ModelState.Activate", name)))
            states.Add(state)
            return state
        states = Collection([NS(Name="[Primary]", Activate=lambda: app.calls.append(("ModelState.Activate", "[Primary]")))])
        if app.SoftwareVersion.Major >= 26:
            self.ComponentDefinition.ModelStates = NS(Item=states.Item, Add=add_state, Count=0)
        def copy_to(target, replace):
            asset = Asset(app, "copy")
            target.AppearanceAssets.Add(asset)
            app.calls.append(("Asset.CopyTo", replace))
            return asset
        library_asset = Asset(app, "Generic")
        library_asset.CopyTo = copy_to
        app.AssetLibraries = Collection([NS(AppearanceAssets=Collection([Asset(app, "Wood", no_color=True), library_asset]))])
        def representation(name):
            return NS(Activate=lambda: app.calls.append(("DesignViewRepresentation.Activate", name)))
        def add_view(name):
            app.calls.append(("DesignViewRepresentations.Add", name))
            return representation(name)
        def lod(index):
            return NS(Activate=lambda: app.calls.append(("LevelOfDetailRepresentation.Activate", index)))
        self.ComponentDefinition.RepresentationsManager = NS(ActiveDesignViewRepresentation=representation("Default"), DesignViewRepresentations=NS(Add=add_view),
            LevelOfDetailRepresentations=NS(Count=1, Item=lod))
        self.ComponentDefinition.Parameters = NS(UserParameters=Methods(app,"UserParameters"))
        self.ComponentDefinition.ActiveSheetMetalStyle = GenericStyle(Settings(app,"SheetMetalStyle"))
        self.ComponentDefinition.Thickness = Settings(app,"Thickness")
        def unfold_method(name,value):
            app.calls.append(("UnfoldMethods.AddLinearUnfoldMethod",name,value))
            return NS(Name=name)
        self.ComponentDefinition.UnfoldMethods = NS(AddLinearUnfoldMethod=unfold_method)
        self.ComponentDefinition.Unfold = lambda: app.calls.append(("SheetMetal.Unfold",))
        self.ComponentDefinition.FlatPattern = NS(ExitEdit=lambda: app.calls.append(("FlatPattern.ExitEdit",)))
        self.ComponentDefinition.Occurrences = Occurrences(app)
        self.ComponentDefinition.Constraints = Methods(app,"AssemblyConstraints")
        self.ComponentDefinition.OccurrencePatterns = OccurrencePatterns(app)
        self.PropertySets = Collection([Collection(Property(app,name) for name in PRIVACY)])
    def Update2(self, accept_errors):
        self.app.calls.append(("Document.Update2", accept_errors))
        self.app.geometry_dirty = False
        left = getattr(self.app, "update2_false", 0)  # Inventor 2016 answers False while a profile sketch waits: that many answers
        self.app.update2_false = max(0, left - 1)
        return left <= 0
    def Update(self):
        self.app.calls.append(("Document.Update",))
    def SaveAs(self, path, copy):
        for ps in self.PropertySets.values:
            for p in ps.values:   # Author and Last Saved By carry the neutral name, every other privacy property is blank
                assert p.Value == ("Fixture Builder" if p.Name in ("Author", "Last Saved By") else ""), "privacy property " + p.Name
        self.app.calls.append(("Document.SaveAs", Path(path).name, copy))
        Path(path).write_bytes(b"recording fake native file" + getattr(self.app, "save_payload", b""))
        for name, data in getattr(self.app, "extra_files", {}).items():   # files a run leaves beside the saved one that no row lists
            (Path(path).parent / name).write_bytes(data)
    def Close(self, skip_save):
        self.app.calls.append(("Document.Close", skip_save))


# ---------------------------------------------------------------------------------------------------------------------
# Assembly recipes A11 and up. Deliberately small kinematics: the joints apply their position to the moving occurrence
# so that read-backs mean something; everything else records. Rules are the ones INVENTOR-PROBES.md measured on 2016.
# ---------------------------------------------------------------------------------------------------------------------
class ComError(Exception):
    """pywintypes.com_error: args[0] is the HRESULT."""


def e_fail(text):
    return RuntimeError("E_FAIL 0x80004005: " + text)


def mm3(a, b):
    return [[sum(a[i][k]*b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def mv3(a, v):
    return [sum(a[i][k]*v[k] for k in range(3)) for i in range(3)]


def rotation(axis, radians):
    c, s = math.cos(radians), math.sin(radians)
    return {0: [[1, 0, 0], [0, c, -s], [0, s, c]], 1: [[c, 0, s], [0, 1, 0], [-s, 0, c]], 2: [[c, -s, 0], [s, c, 0], [0, 0, 1]]}[axis]


class Param:
    """A joint / feature parameter: Value in cm or rad, the text it was given in Expression."""
    def __init__(self, value, expression="", on_set=None):
        object.__setattr__(self, "Value", value)
        object.__setattr__(self, "Name", "")
        object.__setattr__(self, "Expression", expression)
        object.__setattr__(self, "on_set", on_set)
    def __setattr__(self, name, value):
        object.__setattr__(self, name, value)
        if name == "Expression" and self.on_set:
            self.on_set(value)


def parse_unit(value, kind):
    """'30 deg' -> radians, '40 mm' -> cm; a bare number is already cm / rad."""
    if isinstance(value, str):
        number, unit = value.split()
        number = float(number)
        if kind == "angle":
            if unit != "deg":
                raise e_fail("angle unit " + unit)
            return math.radians(number)
        if unit != "mm":
            raise e_fail("length unit " + unit)
        return number/10
    return float(value)


# Local planar faces (normal, root point in mm) of the recipe parts the A11 and up designs place.
def part_shape(app, stem):
    base = stem
    if stem in app.heights:
        height = app.heights[stem]
    else:
        height = 12.0 if stem.endswith("P01b") else 10.0
    if stem.startswith("P02a"):
        return dict(faces=[((0, 0, -1), (25, 0, 0)), ((0, 0, 1), (25, 0, 40))], box=((-30, -30, 0), (30, 30, 40)))
    if stem == "A27b":
        return dict(faces=[((0, 0, -1), (0, 0, 0)), ((0, 0, 1), (0, 0, 20))], box=((-3, -3, 0), (3, 3, 20)))
    if stem.startswith("P16a"):
        return dict(faces=[((0, 0, -1), (0, 0, 0)), ((0, 0, 1), (0, 0, 20))], box=((-2.5, -2.5, 0), (2.5, 2.5, 20)))
    return dict(faces=[((1, 0, 0), (10, 0, height/2)), ((-1, 0, 0), (-10, 0, height/2)), ((0, 1, 0), (0, 15, height/2)),
                       ((0, -1, 0), (0, -15, height/2)), ((0, 0, -1), (0, 0, 0)), ((0, 0, 1), (0, 0, height))],
                box=((-10, -15, 0), (10, 15, height)))


def _plane_normal(outward):
    """What Plane.Normal and Face.IsParamReversed report (probe 2026-11-24): the plane's own normal, positive on a bottom face
    (so reversed there), the outward normal elsewhere."""
    if outward[2] < -0.5:
        return [-v for v in outward], True
    return list(outward), False


class FaceProxy:
    """A face in ASSEMBLY space (ComponentOccurrence.SurfaceBodies). `centre` is the face's centroid in mm: a joint origin."""
    def __init__(self, occurrence, normal, root, centre=None, index=0, local=None):
        self.occurrence, self.is_geometry_proxy, self.index = occurrence, True, index
        plane, reversed_ = _plane_normal(normal)
        self.Geometry = NS(Normal=Point(*plane), RootPoint=Point(*(v/10 for v in root)))
        self.IsParamReversed = reversed_
        self.outward, self.centre = list(normal), list(centre if centre is not None else root)
        self.local = local
        self.kind = "face"
        def evaluator_fails(point):
            raise e_type_mismatch()
        self.Evaluator = NS(GetNormalAtPoint=evaluator_fails)
        self.Point = self.Geometry.RootPoint
        self.point = self.Point


def e_type_mismatch():
    return RuntimeError("(-2147352571, 'Type mismatch.', None, 2)")


class NativeFace(FaceProxy):
    """A face in the PART's own frame (ComponentOccurrence.Definition.SurfaceBodies); CreateGeometryProxy gives the assembly face."""
    def __init__(self, occurrence, normal, root, index):
        super().__init__(occurrence, normal, root, index=index)
        self.is_geometry_proxy = False


class AsmOccurrence:
    """A placed part or subassembly with a real transformation."""
    def __init__(self, app, doc, stem, matrix, suffix):
        object.__setattr__(self, "app", app)
        object.__setattr__(self, "doc", doc)
        object.__setattr__(self, "stem", stem)
        object.__setattr__(self, "suffix", suffix)
        object.__setattr__(self, "_pose", matrix.pose())
        object.__setattr__(self, "Name", stem + ":1")
        object.__setattr__(self, "Grounded", not doc.occurrences)
        object.__setattr__(self, "Flexible", False)
        object.__setattr__(self, "overrides", {})
        object.__setattr__(self, "suppressed", False)
        object.__setattr__(self, "children", [])
        if suffix == ".iam":
            for child in app.asm_files.get(stem, []):
                self.children.append(child)
    def __setattr__(self, name, value):
        if name in ("Grounded", "Visible", "Name", "Flexible"):
            self.app.calls.append(("Occurrence." + name, self.Name if name != "Name" else self.Name, value))
        if name == "Flexible" and self.suffix != ".iam":
            raise e_fail("only a subassembly can be flexible")
        object.__setattr__(self, name, value)
    @property
    def component(self):
        return str(self.Name).split(":")[0]
    @property
    def Transformation(self):
        R, t = self._pose
        return Mat([R[0] + [t[0]/10], R[1] + [t[1]/10], R[2] + [t[2]/10], [0, 0, 0, 1]])
    @Transformation.setter
    def Transformation(self, matrix):
        object.__setattr__(self, "_pose", matrix.pose())
    def SetTransformWithoutConstraints(self, matrix):
        self.app.calls.append(("Occurrence.SetTransformWithoutConstraints", self.Name))
        object.__setattr__(self, "_pose", matrix.pose())
    def shape(self):
        return part_shape(self.app, self.stem)
    @property
    def SurfaceBodies(self):
        R, t = self._pose
        shape = self.shape()
        lo, hi = shape["box"]
        faces = []
        for index, (n, r) in enumerate(shape["faces"]):
            axis = max(range(3), key=lambda i: abs(n[i]))
            centre_local = [(lo[i] + hi[i])/2 for i in range(3)]
            centre_local[axis] = r[axis]    # the face's centroid: the box centre with the plane's own coordinate
            faces.append(FaceProxy(self, mv3(R, n), [a+b for a, b in zip(mv3(R, r), t)], [a+b for a, b in zip(mv3(R, centre_local), t)], index, (n, centre_local)))
        return Collection([NS(Faces=Collection(faces), Edges=Collection(), Vertices=Collection())])
    @property
    def NativeSurfaceBodies(self):
        faces = [NativeFace(self, n, r, index) for index, (n, r) in enumerate(self.shape()["faces"])]
        return Collection([NS(Faces=Collection(faces), Edges=Collection(), Vertices=Collection())])
    @property
    def RangeBox(self):
        R, t = self._pose
        lo, hi = self.shape()["box"]
        corners = [mv3(R, [x, y, z]) for x in (lo[0], hi[0]) for y in (lo[1], hi[1]) for z in (lo[2], hi[2])]
        corners = [[a+b for a, b in zip(c, t)] for c in corners]
        return NS(MinPoint=Point(*(min(c[i] for c in corners)/10 for i in range(3))), MaxPoint=Point(*(max(c[i] for c in corners)/10 for i in range(3))))
    @property
    def Definition(self):
        app, stem = self.app, self.stem
        def set_expression(text):
            app.heights[stem] = float(text.split()[0])
        extrude = NS(Definition=NS(Extent=GenericExtent(NS(Distance=Param(1.0, "10 mm", set_expression)))))
        def save():
            app.calls.append(("Document.Save", stem))
        part_document = GenericDocument(NS(app=app, ComponentDefinition=NS(Features=NS(ExtrudeFeatures=NS(Item=lambda i: extrude))), Update=lambda: None, Save=save,
                           PropertySets=Collection([Collection(Property(app, name) for name in PRIVACY)])), False)
        return NS(SurfaceBodies=self.NativeSurfaceBodies, Document=part_document)
    @property
    def SubOccurrences(self):
        proxies = []
        Rs, ts = self._pose
        for child in self.children:
            proxies.append(SubProxy(self, child))
        return Collection(proxies)
    def CreateGeometryProxy(self, entity):
        if isinstance(entity, NativeFace):
            return self.SurfaceBodies.Item(1).Faces.Item(entity.index + 1)
        proxy = NS(**entity.__dict__)
        proxy.is_geometry_proxy = True
        proxy.native_entity = entity
        return proxy
    def Suppress(self):
        self.app.calls.append(("Occurrence.Suppress", self.component))
    def Unsuppress(self):
        self.app.calls.append(("Occurrence.Unsuppress", self.component))


class SubProxy:
    """A part inside a subassembly occurrence: reads the top frame until it is moved, then the sub's own frame (probe P3)."""
    def __init__(self, owner, child):
        self.owner, self.child = owner, child
        self.Name = child["name"] + ":1"
    @property
    def Transformation(self):
        local = self.owner.overrides.get(self.child["name"])
        if local is not None:
            R, t = local
        else:
            Rs, ts = self.owner._pose
            R, t = mm3(Rs, self.child["R"]), [a+b for a, b in zip(mv3(Rs, self.child["t"]), ts)]
        return Mat([R[0] + [t[0]/10], R[1] + [t[1]/10], R[2] + [t[2]/10], [0, 0, 0, 1]])
    def SetTransformWithoutConstraints(self, matrix):
        if not self.owner.Flexible:
            raise e_fail("the subassembly is not flexible")
        self.owner.app.calls.append(("Occurrence.SetTransformWithoutConstraints", self.owner.Name + "/" + self.Name))
        self.owner.overrides[self.child["name"]] = matrix.pose()


class AsmOccurrences:
    def __init__(self, app, doc):
        self.app, self.doc = app, doc
    def _add(self, stem, matrix, suffix, call):
        occurrence = AsmOccurrence(self.app, self.doc, stem, matrix, suffix)
        self.app.calls.append((call, Path(stem).name if call == "Occurrences.Add" else stem, matrix))
        self.doc.occurrences.append(occurrence)
        return occurrence
    @property
    def Count(self):
        return len(self.doc.occurrences)
    def Item(self, index):
        return self.doc.occurrences[index-1]
    def Add(self, path, matrix):
        path = Path(path)
        return self._add(path.stem, matrix, path.suffix, "Occurrences.Add")
    def AddiPartMember(self, factory_path, matrix, row):
        factory = Path(factory_path)
        members = self.app.factories.get(factory.stem)
        if not members or not 1 <= row <= len(members):
            raise e_fail("no row %s in the iPart table" % row)
        stem = "%s-%02d" % (factory.stem, row)
        self.app.heights[stem] = members[row-1]
        folder = factory.parent / factory.stem
        folder.mkdir(exist_ok=True)
        (folder / (stem + ".ipt")).write_text("recording fake iPart member", encoding="utf-8")
        return self._add(stem, matrix, ".ipt", "Occurrences.AddiPartMember")


class JointDefinition:
    LINEAR = ("HasLinearPositionStartLimit", "HasLinearPositionEndLimit", "LinearPositionStartLimit", "LinearPositionEndLimit", "LinearPosition")
    ANGULAR = ("HasAngularPositionLimits", "AngularPositionStartLimit", "AngularPositionEndLimit", "AngularPosition")
    def __init__(self, app, kind, first, second):
        object.__setattr__(self, "app", app)
        object.__setattr__(self, "kind", kind)
        object.__setattr__(self, "first", first)
        object.__setattr__(self, "second", second)
        object.__setattr__(self, "values", {})
        object.__setattr__(self, "flip_origin", False)
        object.__setattr__(self, "flip_align", False)
        object.__setattr__(self, "offset_two", (0.0, 0.0))
    def SetOriginTwoAsOffset(self, x, y):
        self.app.calls.append(("AssemblyJointDefinition.SetOriginTwoAsOffset", x, y))
        object.__setattr__(self, "offset_two", (float(x), float(y)))   # cm, in the fixed origin's own x and y
    def __setattr__(self, name, value):
        if name in ("FlipOriginDirection", "FlipAlignmentDirection"):
            self.app.calls.append(("AssemblyJointDefinition." + name, value))
            object.__setattr__(self, "flip_origin" if name == "FlipOriginDirection" else "flip_align", bool(value))
            return
        allowed = {102402: self.ANGULAR, 102403: self.LINEAR, 102404: self.LINEAR + self.ANGULAR}.get(self.kind, ())
        if name not in self.LINEAR + self.ANGULAR:
            object.__setattr__(self, name, value)
            return
        if name not in allowed:
            raise e_fail("%s is not available on joint type %s" % (name, self.kind))
        values = self.values
        if name.startswith("Has"):
            values[name] = bool(value)
        else:
            angular = name.startswith("Angular")
            has = (values.get("HasAngularPositionLimits") if angular else values.get("HasLinearPositionStartLimit") and values.get("HasLinearPositionEndLimit"))
            if name.endswith("Limit") and not has:
                raise e_fail("%s set before its Has... flag" % name)
            number = parse_unit(value, "angle" if angular else "length")
            if name.endswith("Position") and has:
                prefix = "AngularPosition" if angular else "LinearPosition"
                if prefix + "StartLimit" not in values or prefix + "EndLimit" not in values:
                    raise e_fail("position set before the limits")
                if not values[prefix + "StartLimit"].Value - 1e-9 <= number <= values[prefix + "EndLimit"].Value + 1e-9:
                    raise e_fail("position outside its limits")
            values[name] = Param(number, str(value))
        self.app.calls.append(("AssemblyJointDefinition." + name, value))
    def __getattr__(self, name):
        if name in ("kind", "values", "app", "first", "second", "flip_origin", "flip_align", "offset_two"):
            raise AttributeError(name)
        if name in self.values:
            return self.values[name]
        if name in self.LINEAR + self.ANGULAR:
            return Param(0.0)
        raise AttributeError(name)


def _cross(a, b):
    return [a[1]*b[2]-a[2]*b[1], a[2]*b[0]-a[0]*b[2], a[0]*b[1]-a[1]*b[0]]


def _origin_frame(face, flip_origin=False, flip_align=False):
    """(x, y, z, centre mm) of a joint origin in assembly space, as measured on Inventor 2016: z is the face's outward normal, the
    centre is the face's centroid (the intent's point is ignored), x comes from the face's own parametrisation: +X on a Z face,
    +Z on an X face (so y is -Y there). A flipped origin turns z over keeping x; a flipped alignment turns x and y over."""
    occurrence = face.occurrence
    current = occurrence.SurfaceBodies.Item(1).Faces.Item(face.index + 1)
    n_local = face.local[0]
    axis = max(range(3), key=lambda i: abs(n_local[i]))
    x_local = [0, 0, 1] if axis == 0 else [1, 0, 0]
    R, _ = occurrence._pose
    z, x = list(current.outward), mv3(R, x_local)
    if flip_origin:
        z = [-v for v in z]
    y = _cross(z, x)
    if flip_align:
        x, y = [-v for v in x], [-v for v in y]
    return x, y, z, list(current.centre)


class AsmJoint:
    def __init__(self, app, definition):
        self.app, self.Definition, self.deleted = app, definition, False
        self.Suppressed = bool(getattr(app, "joint_suppressed", False))
        self.HealthStatus = int(getattr(app, "joint_health", UP_TO_DATE_HEALTH))   # the property is HealthStatus on 2016; there is no Health
        self.occurrence = definition.first.face.occurrence
        self.home = self.occurrence._pose
    def Delete(self):
        self.app.calls.append(("AssemblyJoint.Delete",))
        self.deleted = True
    def solve(self):
        """Move the first origin's occurrence so its origin frame lands on the second's (turned by the angle about the second's z,
        moved by the linear position along it, shifted by the second origin's offset)."""
        if self.deleted:
            return
        d, o = self.Definition, self.occurrence
        if d.kind not in (102401, 102402, 102403, 102404):
            return
        R, t = o._pose
        x1, y1, z1, c1 = _origin_frame(d.first.face, d.flip_origin, d.flip_align)
        x2, y2, z2, c2 = _origin_frame(d.second.face)
        angle = d.AngularPosition.Value if d.kind in (102402, 102404) else 0.0
        travel = d.LinearPosition.Value*10 if d.kind in (102403, 102404) else 0.0
        turn = _axis_angle(z2, angle)
        F1 = [[x1[i], y1[i], z1[i]] for i in range(3)]
        F2 = [[x2[i], y2[i], z2[i]] for i in range(3)]
        target = mm3(turn, F2)
        Rn = mm3(mm3(target, [[F1[j][i] for j in range(3)] for i in range(3)]), R)
        local = mv3([[R[j][i] for j in range(3)] for i in range(3)], [a - b for a, b in zip(c1, t)])
        dx, dy = d.offset_two
        along = x2 if d.kind == 102403 else z2   # a slider travels along its origin's x axis (measured on 2016), a cylindrical joint along z
        point = [c2[i] + 10*(dx*x2[i] + dy*y2[i]) + travel*along[i] for i in range(3)]
        tn = [point[i] - v for i, v in enumerate(mv3(Rn, local))]
        if d.kind == 102401 and self.app.rigid_unturns:
            Rn, tn = [[1.0, 0, 0], [0, 1.0, 0], [0, 0, 1.0]], t
        object.__setattr__(o, "_pose", (Rn, tn))


def _axis_angle(axis, radians):
    """Rotation about the unit vector `axis` (Rodrigues)."""
    x, y, z = axis
    c, s = math.cos(radians), math.sin(radians)
    C = 1 - c
    return [[c + x*x*C, x*y*C - z*s, x*z*C + y*s], [y*x*C + z*s, c + y*y*C, y*z*C - x*s], [z*x*C - y*s, z*y*C + x*s, c + z*z*C]]


class AsmJoints:
    def __init__(self, app, doc):
        self.app, self.doc, self.items = app, doc, []
    def CreateAssemblyJointDefinition(self, kind, first, second):
        if first.point is None or second.point is None:
            raise e_fail("a geometry intent needs an explicit point")
        self.app.calls.append(("Joints.CreateAssemblyJointDefinition", kind))
        return JointDefinition(self.app, kind, first, second)
    def Add(self, definition):
        self.app.calls.append(("Joints.Add", definition.kind, definition.first.face.occurrence.Name, definition.second.face.occurrence.Name))
        joint = AsmJoint(self.app, definition)
        joint.Name = "Joint%d" % (len(self.items) + 1)
        if not getattr(self.app, "joint_missing", False):       # a test can make Inventor lose the joint
            self.items.append(joint)
        return joint
    @property
    def Count(self):
        return len(self.items)
    def Item(self, index):
        return self.items[index - 1]


class AsmPatterns:
    def __init__(self, app, doc):
        self.app, self.doc = app, doc
    def _result(self, parent, poses, call, extra):
        elements = []
        for k, (R, t) in enumerate(poses, 2):
            occurrence = AsmOccurrence(self.app, self.doc, parent.stem, Mat([R[0] + [t[0]/10], R[1] + [t[1]/10], R[2] + [t[2]/10], [0, 0, 0, 1]]), parent.suffix)
            object.__setattr__(occurrence, "Name", "%s:%d" % (parent.stem, k))
            object.__setattr__(occurrence, "Grounded", False)
            elements.append(NS(Occurrences=Collection([occurrence])))
            self.doc.patterned.append(occurrence)
        self.app.calls.append((call,) + extra)
        return NS(OccurrencePatternElements=Collection(elements), ElementCount=Param(len(poses)+1), AngleOffset=Param(0.0))
    def AddCircularPattern(self, parents, axis, natural, angle, count):
        parent = parents.Item(1)
        step, count = parse_unit(angle, "angle"), int(count)
        index = "XYZ".index(axis) if isinstance(axis, str) else 2
        R0, t0 = parent._pose
        poses = [(mm3(rotation(index, step*k*(1 if natural else -1)), R0), mv3(rotation(index, step*k*(1 if natural else -1)), t0)) for k in range(1, count)]
        result = self._result(parent, poses, "OccurrencePatterns.AddCircularPattern", (angle, count))
        result.AngleOffset = Param(step, str(angle))
        return result
    def AddRectangularPattern(self, parents, x_axis, natural, spacing, count, *second):
        parent = parents.Item(1)
        R0, t0 = parent._pose
        steps = [("XYZ".index(x_axis), natural, spacing, int(count))]
        if second:
            steps.append(("XYZ".index(second[0]), second[1], second[2], int(second[3])))
        poses = []
        for i in range(steps[0][3]):
            for j in range(steps[1][3] if len(steps) > 1 else 1):
                if i == 0 and j == 0:
                    continue
                t = list(t0)
                t[steps[0][0]] += i*steps[0][2]*10*(1 if steps[0][1] else -1)
                if len(steps) > 1:
                    t[steps[1][0]] += j*steps[1][2]*10*(1 if steps[1][1] else -1)
                poses.append((R0, t))
        return self._result(parent, poses, "OccurrencePatterns.AddRectangularPattern", (spacing, count))


class Cell:
    def __init__(self):
        self.Value = None


class WorkSheet:
    def __init__(self, app, name, on_close=None):
        self.app, self.name, self.cells, self.committed, self.on_close = app, name, {}, None, on_close
        self.Parent = NS(Save=lambda: None, Close=self.close)
    def Cells(self, row, column):
        return self.cells.setdefault((row, column), Cell())
    def close(self, save):
        self.app.calls.append(("Workbook.Close", save))
        if save:
            self.committed = {k: c.Value for k, c in self.cells.items()}
            if self.on_close:
                self.on_close()


class Factory:
    def __init__(self, app, name):
        self.app, self.name = app, name
        self.ExcelWorkSheet = WorkSheet(app, name, self.commit)
        self.TableRows = NS(Count=1)
        self.TableColumns = NS(Count=2)
        self.members = []
    def commit(self):
        data = self.ExcelWorkSheet.committed  # cell writes alone are lost (probe P4): only a closed workbook counts
        self.TableColumns.Count = len([k for k in data if k[0] == 1])
        rows = sorted({k[0] for k in data if k[0] >= 2})
        self.TableRows.Count = len(rows)
        self.members = [float(data[(r, 3)].split()[0]) for r in rows]


class AsmPartDocument(Document):
    """A part document of an asm run: the extrusion's parameter can be renamed, a factory can be made."""
    def __init__(self, app):
        super().__init__(app)
        app.current_document = self
        cd = self.ComponentDefinition
        parameter = Param(1.0, "10 mm")
        self.parameter = parameter
        feature = NS(Definition=NS(Extent=GenericExtent(NS(Distance=parameter))))
        extrudes = ExtrudeFeaturesAsm(app, "ExtrudeFeatures", feature)
        cd.Features.ExtrudeFeatures = extrudes
        self.factory = None
        def create_factory():
            app.calls.append(("CreateFactory",))
            self.factory = Factory(app, "pending")
            return self.factory
        cd.CreateFactory = create_factory
    def Save(self):
        self.app.calls.append(("Document.Save",))
    def SaveAs(self, path, copy):
        super().SaveAs(path, copy)
        if self.factory is not None:
            self.factory.name = Path(path).stem
            if self.factory.ExcelWorkSheet.committed is None:
                raise e_fail("the table was never committed")
            self.app.factories[self.factory.name] = self.factory.members
    def Close(self, skip_save):
        super().Close(skip_save)


class ExtrudeFeaturesAsm(Methods):
    def __init__(self, app, name, feature):
        super().__init__(app, name)
        object.__setattr__(self, "feature", feature)
    def Item(self, index):
        return self.feature


class AsmDocument(Document):
    def __init__(self, app):
        super().__init__(app)
        self.occurrences, self.patterned = [], []
        cd = self.ComponentDefinition
        cd.Occurrences = AsmOccurrences(app, self)
        cd.Joints = AsmJoints(app, self)
        cd.OccurrencePatterns = AsmPatterns(app, self)
        def intent(face, point=None):
            return NS(face=face, point=point)
        cd.CreateGeometryIntent = intent
    def _solve(self):
        for joint in self.ComponentDefinition.Joints.items:
            joint.solve()
    def Update(self):
        super().Update()
        self._solve()
    def Update2(self, accept_errors):
        result = super().Update2(accept_errors)
        self._solve()
        return result
    def SaveAs(self, path, copy):
        super().SaveAs(path, copy)
        self.app.asm_files[Path(path).stem] = [dict(name=o.component, stem=o.stem, R=o._pose[0], t=o._pose[1], grounded=o.Grounded) for o in self.occurrences]
        self.saved_as = Path(path).stem

class Translator:
    def __init__(self, app):
        self.app = app
    def HasSaveCopyAsOptions(self, doc, context, options):
        self.app.calls.append(("STEP.HasSaveCopyAsOptions", context.Type))
        return True
    def SaveCopyAs(self, doc, context, options, medium):
        assert options.values["ApplicationProtocolType"] == 3
        self.app.calls.append(("STEP.SaveCopyAs", Path(medium.FileName).name, options.values.copy()))
        # what Inventor's STEP translator writes: the full output path, the Windows user as author and organisation (measured on 2016)
        user = self.app.GeneralOptions.UserName
        Path(medium.FileName).write_text(
            "ISO-10303-21;\nHEADER;\nFILE_DESCRIPTION(('recording fake STEP file'),'2;1');\n"
            "FILE_NAME('" + str(medium.FileName).replace("\\", "\\\\") + "','2026-11-25T12:00:00',('" + user + "'),('" + user + " Org'),'Inventor','Autodesk Inventor','" + user + "');\n"
            "FILE_SCHEMA(('AUTOMOTIVE_DESIGN'));\nENDSEC;\nDATA;\nENDSEC;\nEND-ISO-10303-21;\n", encoding="utf-8")

class Application:
    @property
    def SilentOperation(self):
        return self._silent
    @SilentOperation.setter
    def SilentOperation(self, value):
        self.calls.append(("Application.SilentOperation", value))
        self._silent = value
    def __init__(self, design=None, major=22, reject_vb_late_binding=False, metric_templates=True, inventor_2016=None, asm=False):
        self.calls = []
        self.fillet_features = []
        # Assembly recipes A11 and up (real matrices, joints, sub files, iParts): on by itself for a design that uses their ops.
        self.asm = asm or any(op.get('type') == 'assembly' and (set(op) & ASM2_KEYS or 'circular' in op.get('pattern', {})) for op in (design or {}).get('ops', []))
        self.documents = []
        self.heights, self.factories, self.asm_files = {}, {}, {}
        self.rigid_unturns = False   # the rigid joint 'solves' a turned part back to no turn
        self._silent = False
        self.geometry_dirty = False
        self.inventor_2016 = major == 20 if inventor_2016 is None else inventor_2016
        # Opt-in VB binder simulation; pywin32 uses its own dispatch and needs no proxy.
        self.reject_vb_late_binding = reject_vb_late_binding
        self.metric_templates = metric_templates
        self.fail_default_template_documents = False
        self.default_drawing_is_dwg = False   # Inventor 2016: GetTemplateFile(kDrawingDocumentObject) answers a .dwg
        self._templates = tempfile.mkdtemp(dir=os.environ['TMPDIR'])
        weakref.finalize(self, shutil.rmtree, self._templates)
        self.default_system = 8963  # Exercise an inch-default installation.
        self.design = design or {}
        self.fail_method = None
        # Hem model: IsOnEdgeSide True folds to +axis unless hem_reversed; failures simulate a rejected material side.
        self.hem_sides, self.hem_attempts, self.hem_failures, self.hem_reversed = [], 0, 0, False
        self.contour_attempts, self.contour_failures = 0, 0
        app_ref = self
        class Box:
            @property
            def MaxPoint(self):
                return Point(10, 6.05 if any(app_ref.hem_sides) else 6, 2.2)
            MinPoint = Point(0, 0, 0)
        self.range_box = Box()
        self.SoftwareVersion = NS(DisplayVersion=str(major + 1996), BuildIdentifier="Build-171", Major=major)
        app_ref = self
        class GeneralOptions:   # Inventor's own user name: written into every saved file as Last Saved By
            _name = "Windows User"
            @property
            def UserName(self):
                return self._name
            @UserName.setter
            def UserName(self, value):
                app_ref.calls.append(("GeneralOptions.UserName", value))
                self._name = value
        self.GeneralOptions = GeneralOptions()
        self.TransientGeometry = Geometry()
        self.TransientObjects = TransientObjects(self)
        self.MeasureTools = Measure(self)
        self.edges, self.faces, self.vertices = [], [], []
        seen = set()
        def seed(value):
            if isinstance(value, dict):
                for kind in ("edge", "face", "vertex"):
                    if kind in value and ((kind == "vertex" and isinstance(value[kind], list)) or (isinstance(value[kind], dict) and ("through" in value[kind] or "contains" in value[kind]))):
                        import json
                        key = json.dumps({kind:value[kind], "component":value.get("component")}, sort_keys=True)
                        if key not in seen:
                            seen.add(key)
                            entity = Entity(kind, value[kind])
                            entity.component = value.get("component")
                            getattr(self, {"edge":"edges", "face":"faces", "vertex":"vertices"}[kind]).append(entity)
                for child in value.values():
                    seed(child)
            elif isinstance(value, list):
                for child in value:
                    seed(child)
        seed(design or {})
        # A mirror op replays P04a's ops with one coordinate negated: its fillet edge is the one the mock must know.
        for op in (design or {}).get('ops', []):
            if op.get('type') == 'assembly' and 'mirror' in op:
                index = {'YZ': 0, 'XZ': 1, 'XY': 2}[op['mirror']['plane']['base']]
                for sign in (1, -1):
                    point = [10, 15, 5]
                    point[index] *= sign
                    seed({'edge': {'through': point, 'dir': 'Z'}})
        # Corner points describe the top endpoint of a thickness edge.
        for op in (design or {}).get("ops", []):
            if op["type"] == "sheetmetal" and op.get("action") == "corner_round":
                for corner in op["app"]["corners"]:
                    seed({"edge":{"through":corner,"dir":"Z"}})
        for op in (design or {}).get("ops", []):
            if op["type"] == "sheetmetal" and "from_corner" in op.get("app", {}):
                seed({"vertex":op["app"]["from_corner"]})
        for op in (design or {}).get("ops", []):
            if op["type"] == "fillet_variable":
                for edge in self.edges:
                    if edge.query == op["edge"]["edge"]:
                        edge.StartVertex = NS(Point=Point(*(v/10 for v in op["r_start"]["at"])))
                        edge.StopVertex = NS(Point=Point(*(v/10 for v in op["r_end"]["at"])))
        for edge in self.edges:
            face = self.faces[0] if self.faces else Entity("face", {"contains":edge.location,"normal":"+Z"})
            edge.Faces = Collection([face, Entity("face", {"contains":edge.location,"normal":"+Y"})])
        self.edit_epoch, self.hole_blocked_direction, self.holes_cut, self.refuse_dimensioned_outline = 0, None, 0, False
        self.deleted_dimensions, self.opened_model, self.drawing_shape, self.drawing_prompted = [], None, None, True
        # Inventor's templates folder: drawings come from Metric/ISO.idw (GetTemplateFile cannot name a metric drawing template on 2016)
        self.templates_path = Path(self._templates) / "Templates"
        (self.templates_path / "Metric").mkdir(parents=True)
        for name in ("Metric/ISO.idw", "Metric/DIN.idw", "Standard.idw", "English/ANSI (in).idw"):
            (self.templates_path / name).parent.mkdir(exist_ok=True)
            (self.templates_path / name).write_text("recording template")
        self.DesignProjectManager = NS(ActiveDesignProject=NS(TemplatesPath=str(self.templates_path) + os.sep))
        self.Documents = NS(Add=self.add_document, Open=self.open_document)
        self.FileManager = NS(GetTemplateFile=self.get_template_file)
        self.ApplicationAddIns = NS(ItemById=self.translator)
    def solid_volume(self):
        """cm3 of the one body: a 20 x 30 x 10 mm block less 0.2 cm3 for each hole that cuts (only meaningful with hole_blocked_direction)."""
        return 6.0 - 0.2 * self.holes_cut - sum((1-math.pi/4)*feature.args[1]**2 * feature.args[0].Count for feature in self.fillet_features if not feature.Suppressed)

    def get_template_file(self, kind, system=8961):
        validate_enum("DocumentTypeEnum", kind)
        validate_enum("SystemOfMeasureEnum", system)
        self.calls.append(("FileManager.GetTemplateFile", kind, system))
        if system == 8962 and not self.metric_templates:
            return ""
        units = system if system != 8961 else self.default_system
        template = Path(self._templates) / (str(kind) + ("-metric" if units == 8962 else "-inch") + (".dwg" if kind == 12292 and self.default_drawing_is_dwg else ""))
        template.write_text("recording template")
        return str(template)

    def open_document(self, path, visible=True):
        self.calls.append(("Documents.Open", Path(path).name, visible))
        assert Path(path).is_file(), "the model file is in the folder"
        assert self.drawing_shape is not None, "the test names the shape the model file holds"
        self.opened_model = MockModelDocument(self, path, self.drawing_shape() if callable(self.drawing_shape) else self.drawing_shape)
        return self.opened_model

    def add_document(self, kind, template, visible):
        validate_enum("DocumentTypeEnum", kind)
        self.calls.append(("Documents.Add", kind, template, visible))
        if self.fail_default_template_documents and not template.endswith("-metric") and "ISO.idw" not in template:
            raise RuntimeError("Documents.Add refused the default template")
        if kind == 12292:
            doc = MockDrawingDocument(self, self.drawing_prompted)
            if "ISO.idw" in template:
                doc.UnitsOfMeasure = NS(LengthUnits="mm")
            doc.made_from_dwg = template.lower().endswith(".dwg")
            self.documents.append(doc)
            self.last_document = doc
            return DrawingGenericDocument(doc)
        if self.asm:
            doc = (AsmDocument if kind == 12291 else AsmPartDocument)(self)
            doc.DocumentType = kind
        else:
            doc = Document(self)
        self.documents.append(doc)
        doc.UnitsOfMeasure = NS(LengthUnits="mm" if template.endswith("-metric") else "in")
        if template.endswith("-metric"):
            doc.UnitsOfMeasure.AngleUnits, doc.UnitsOfMeasure.MassUnits = DRAWING_CONSTANTS["kDegreeAngleUnits"], DRAWING_CONSTANTS["kKilogramMassUnits"]
        self.last_document = doc
        return GenericDocument(doc, kind == 12291)
    def invoke_member(self, target, name, *args):
        """Simulate Type.InvokeMember's route, independently of the VB late binder.

        This is a dispatch contract fake, not execution of the emitted VB proxy.
        """
        reject = self.reject_vb_late_binding
        self.reject_vb_late_binding = False
        try:
            self.calls.append(("Type.InvokeMember", name))
            return getattr(target, name)(*args)
        finally:
            self.reject_vb_late_binding = reject

    def translator(self, guid):
        if guid == PDF_ADDIN:
            self.calls.append(("ApplicationAddIns.ItemById", guid))
            if getattr(self, "pdf_translator_missing", False):
                raise RuntimeError("DISP_E_MEMBERNOTFOUND: no add-in with that class id")
            return GenericAddIn(MockPdfTranslator(self))
        assert guid == "{90AF7F40-0C01-11D5-8E83-0010B541CD80}"
        self.calls.append(("ApplicationAddIns.ItemById", guid))
        return GenericAddIn(Translator(self))


def prepare_design(app, design, directory, module=None):
    """Seed the profile topology and assembly files used by contract runs."""
    # Native profile topology fixtures: intersecting rectangles become three
    # clipped paths, and a diagonal partitions a rectangle into two paths.
    if design['id'].startswith('X03'):
        app.region_loops = [
            [[20,10],[30,10],[30,20],[20,20]],
            [[0,0],[30,0],[30,10],[20,10],[20,20],[0,20]],
            [[30,10],[50,10],[50,30],[20,30],[20,20],[30,20]],
        ]
    if design['id'] == 'X07b':
        app.region_loops = [[[-10,-15],[10,15],[-10,15]], [[-10,-15],[10,-15],[10,15]]]
    recipes = [op['insert']['recipe'] for op in design['ops']
               if op['type'] == 'assembly' and 'insert' in op and 'recipe' in op['insert']]

    def parts_of(ops):
        for op in ops:
            if op['type'] != 'assembly':
                continue
            if 'place' in op and 'part' in op['place']:
                yield op['place']['part']
            if 'subassembly' in op:
                yield from parts_of(op['subassembly']['ops'])
            if 'ipart' in op:
                yield op['ipart']['from']
            if 'mirror' in op:
                pass
    recipes += [part for part in parts_of(design['ops']) if part not in recipes]
    for op in design['ops']:
        if op['type'] == 'drawing' and 'model' in op:
            recipes.append(op['model'])
            app.drawing_shape = lambda op=op: drawing_shape(op)
    if module is None or not recipes:
        return
    # The builder always writes to a fresh folder, so seed the assembly dependencies into
    # whichever folder it creates for this run.
    original = getattr(module, '_original_new_output_folder', module.new_output_folder)
    module._original_new_output_folder = original

    def seeding(parent, base):
        folder = Path(original(parent, base))
        for recipe in recipes:
            (folder/(recipe+'.ipt')).write_text('fixture dependency', encoding='utf-8')
        return folder
    module.new_output_folder = seeding


# ---------------------------------------------------------------------------------------------------------------------
# Drawing recipes (D05 and up): a DrawingDocument that projects a model made of a box, with an optional round hole, onto its
# sheets. The sheet geometry is real (views carry real edges at real scale), so a dimension is read back from the sheet and a
# wrong intent, view or scale gives a wrong value. Enum values are the mock's own stand-ins: the builder reads the real ones
# from Inventor's type library, so a hard-coded number would make these tests fail.
# ---------------------------------------------------------------------------------------------------------------------
DRAWING_CONSTANTS = {
    "kDrawingDocumentObject": 12292,
    "kMillimeterLengthUnits": 90701, "kDegreeAngleUnits": 90702, "kKilogramMassUnits": 90703,
    "kFrontViewOrientation": 90001, "kBackViewOrientation": 90002, "kTopViewOrientation": 90003, "kBottomViewOrientation": 90004,
    "kLeftViewOrientation": 90005, "kRightViewOrientation": 90006, "kIsoTopRightViewOrientation": 90007,
    "kHiddenLineRemovedDrawingViewStyle": 90101,
    "kA4DrawingSheetSize": 90201, "kA3DrawingSheetSize": 90202, "kADrawingSheetSize": 90203,
    "kLandscapePageOrientation": 90301, "kPortraitPageOrientation": 90302,
    "kCenterPointIntent": 90401, "kStartPointIntent": 90402, "kEndPointIntent": 90403,
    "kAlignedDimensionType": 90501, "kHorizontalDimensionType": 90502, "kVerticalDimensionType": 90503,
    "kFileBrowseIOMechanism": 13059, "kPrintAllSheets": 90601,
    "kLineSegmentCurve": 5123, "kCircleCurve": 5124, "kCircularArcCurve": 5125,   # CurveTypeEnum: what DrawingCurve.CurveType returns (measured on 2016)
}
SHEET_CM = {90201: (29.7, 21.0), 90202: (42.0, 29.7), 90203: (27.94, 21.59)}   # landscape width, height
PDF_ADDIN = "{0AC6FD96-2F4D-42CE-8BE0-8AEA580399E4}"
# (sheet x axis, sign, sheet y axis, sign): model axes 0=x 1=y 2=z (Y up, Front looks at the XY plane)
VIEW_AXES = {90001: (0, 1, 1, 1), 90002: (0, -1, 1, 1), 90003: (0, 1, 2, -1), 90004: (0, 1, 2, 1), 90005: (2, 1, 1, 1), 90006: (2, -1, 1, 1)}
if hasattr(sys.modules.get("win32com.client"), "constants"):
    for _name, _value in DRAWING_CONSTANTS.items():
        setattr(sys.modules["win32com.client"].constants, _name, _value)


class DrawingModel:
    """The model a drawing shows: straight edges (mm) and round holes (centre, radius, axis the hole runs along)."""
    def __init__(self, edges, circles=(), bounds=None):
        self.edge_list, self.circles = [(list(a), list(b)) for a, b in edges], list(circles)
        points = [p for e in self.edge_list for p in e] if bounds is None else list(bounds)
        self.low = [min(p[i] for p in points) for i in range(3)]
        self.high = [max(p[i] for p in points) for i in range(3)]

    def edges(self):
        return iter(self.edge_list)

    @classmethod
    def prism(cls, outline, axes, low, high, circles=()):
        """A polygon `outline` (mm) drawn on the model axes `axes` (a, b), extruded along the third axis from `low` to `high`."""
        third = ({0, 1, 2} - set(axes)).pop()
        def at(point, depth):
            full = [0, 0, 0]
            full[axes[0]], full[axes[1]], full[third] = point[0], point[1], depth
            return full
        edges = []
        for index, point in enumerate(outline):
            after = outline[(index + 1) % len(outline)]
            edges += [(at(point, low), at(after, low)), (at(point, high), at(after, high)), (at(point, low), at(point, high))]
        return cls(edges, circles)

    @classmethod
    def disc(cls, radius, thickness, holes):
        """A round plate on XY (z 0 to thickness) with round holes: seen along Z it has circles only, no straight edge."""
        top, bottom = [0, 0, thickness], [0, 0, 0]
        circles = [(top, radius, 2), (bottom, radius, 2)] + [([x, y, thickness], r, 2) for x, y, r in holes]
        return cls([], circles, bounds=[[-radius, -radius, 0], [radius, radius, thickness]])   # its side lines are silhouettes: no model edge

    @classmethod
    def box(cls, low, high, hole=None):
        outline = [(low[0], low[1]), (high[0], low[1]), (high[0], high[1]), (low[0], high[1])]
        circles = [([hole[0], hole[1], high[2]], hole[2], 2)] if hole else []
        return cls.prism(outline, (0, 1), low[2], high[2], circles)


L_OUTLINE = [(0, 0), (40, 0), (40, 5), (5, 5), (5, 30), (0, 30)]
SLOPED_OUTLINE = [(0, 0), (60, 0), (60, 20), (40, 40), (0, 40)]
DRAWING_SHAPES = {   # the models whose real shape the mock knows (from their recipes); any other is synthesized from its dimensions
    'P03a': lambda: DrawingModel.box((-10, -15, 0), (10, 15, 10), hole=(0, 0, 2.5)),
    'P03b': lambda: DrawingModel.box((-10, -15, 0), (10, 15, 10), hole=(0, 0, 2.5)),
    'D04a': lambda: DrawingModel.prism(L_OUTLINE, (0, 2), 0, 30, [([25, 15, 5], 3, 2)]),
    'D06a': lambda: DrawingModel.prism(SLOPED_OUTLINE, (0, 1), 0, 10, [([20, 20, 10], 5, 2)]),
    'P08a': lambda: DrawingModel.disc(30, 5, [(20 * math.cos(math.radians(a)), 20 * math.sin(math.radians(a)), 3) for a in range(0, 360, 60)]),
}


def drawing_shape(op):
    """The shape a drawing op's model has: the known one, else a box round the dimensions' points with an edge for each dimension."""
    if op['model'] in DRAWING_SHAPES:
        return DRAWING_SHAPES[op['model']]()
    sheets = op.get('sheets') or [op]
    points = [p for sheet in sheets for d in sheet.get('dimensions', []) for p in d.get('between', [])]
    points += [[0, 0, 0], [1, 1, 1]]
    low = [min(p[i] for p in points) for i in range(3)]
    high = [max(p[i] for p in points) + 1 for i in range(3)]
    shape = DrawingModel.box(low, high)
    shape.edge_list += [(list(d['between'][0]), list(d['between'][1])) for sheet in sheets for d in sheet.get('dimensions', []) if 'between' in d and d['between'][0] != d['between'][1]]
    return shape


class MockDrawingCurve:
    def reproject(self):
        project = self.view.project
        if self.circle is None:
            first, second = project(self.model_start), project(self.model_end)
            self.StartPoint, self.EndPoint = (second, first) if self.flipped else (first, second)
        else:
            self.CenterPoint = project(self.circle[0])

    flips = 0   # every third straight curve runs the other way round on the sheet than in the model, as on Inventor 2016

    def __init__(self, view, start, end, circle=None):
        self.view = view
        self.model_start, self.model_end, self.circle = start, end, circle
        project = view.project
        if circle is None:
            self.CurveType = DRAWING_CONSTANTS["kLineSegmentCurve"]
            MockDrawingCurve.flips += 1
            self.flipped = MockDrawingCurve.flips % 3 == 0
            first, second = (project(end), project(start)) if self.flipped else (project(start), project(end))
            self.StartPoint, self.EndPoint = first, second
            self.ModelGeometry = NS(StartVertex=NS(Point=Point(*(v / 10 for v in start))), StopVertex=NS(Point=Point(*(v / 10 for v in end))))
        else:
            centre, radius = circle
            self.CurveType = DRAWING_CONSTANTS["kCircleCurve"]
            self.StartPoint = self.EndPoint = None   # a whole circle has no end points on the sheet
            self.CenterPoint = project(centre)
            seam = NS(Point=Point(*((centre[0] + radius) / 10, centre[1] / 10, centre[2] / 10)))   # but its model edge has a seam vertex on the circle, as on Inventor 2016
            self.ModelGeometry = NS(StartVertex=seam, StopVertex=seam, Geometry=NS(Center=Point(*(v / 10 for v in centre)), Radius=radius / 10))


class MockDrawingView:
    def __init__(self, sheet, model, position, scale, orientation):
        self.sheet, self.model, self.Scale, self.orientation = sheet, model, scale, orientation
        self.Center = Point(position.X, position.Y)
        self.axes = VIEW_AXES.get(orientation)
        self.ShowLabel = False
        self.kind = "base"
        self.sketches = []
        self.Sketches = NS(Add=self.add_sketch)
        mid = [(a + b) / 2 for a, b in zip(model.low, model.high)]
        self.mid = mid
        if self.axes is None:   # isometric: no dimensionable projection
            self.Width = self.Height = max(h - l for l, h in zip(model.low, model.high)) / 10 * scale * 1.4
            self.DrawingCurves = Collection()
            return
        ux, ox, vx, oy = self.axes
        self.Width = (model.high[ux] - model.low[ux]) / 10 * scale
        self.Height = (model.high[vx] - model.low[vx]) / 10 * scale
        curves = []
        for a, b in model.edges():
            pa, pb = self.project(a), self.project(b)
            if abs(pa.X - pb.X) < 1e-9 and abs(pa.Y - pb.Y) < 1e-9:
                continue   # an edge seen end on
            curves.append(MockDrawingCurve(self, a, b))
        for centre, radius, axis in model.circles:
            curves.append(MockDrawingCurve(self, centre, centre, (centre, radius)))   # round when looked at along its axis, a line when edge-on
        self.DrawingCurves = Collection(curves)

    def __setattr__(self, name, value):
        object.__setattr__(self, name, value)
        if name == "Center" and hasattr(self, "DrawingCurves") and self.axes is not None:
            # a moved view carries its curves along: project them again from the new centre
            for curve in self.DrawingCurves.values:
                curve.reproject()

    @property
    def Top(self):
        return self.Center.Y + self.Height / 2

    def project(self, model_point):
        ux, ox, vx, oy = self.axes
        return Point(self.Center.X + ox * (model_point[ux] - self.mid[ux]) / 10 * self.Scale, self.Center.Y + oy * (model_point[vx] - self.mid[vx]) / 10 * self.Scale)

    def add_sketch(self):
        sketch = NS(lines=[], editing=False)
        centre = self.Center
        # a sketch on a view has its own space, origin at the view's centre (measured on Inventor 2016): the builder must convert
        sketch.SheetToSketchSpace = lambda point: Point(point.X - centre.X, point.Y - centre.Y)
        sketch.SketchToSheetSpace = lambda point: Point(point.X + centre.X, point.Y + centre.Y)
        def edit():
            sketch.editing = True
        def exit_edit():
            sketch.editing = False
        def add_line(a, b):
            assert sketch.editing, "section line drawn outside Edit"
            sketch.lines.append((a, b))
        sketch.Edit, sketch.ExitEdit = edit, exit_edit
        sketch.SketchLines = NS(AddByTwoPoints=add_line)
        self.sketches.append(sketch)
        return sketch


class MockDrawingViews:
    def __init__(self, sheet):
        self.sheet = sheet
        self.views = []
        self.Count = 0
    def _record(self, view):
        self.views.append(view)
        self.Count = len(self.views)
        self.sheet.doc.app.calls.append(("DrawingViews." + view.kind, view.orientation))
        return view
    def AddBaseView(self, model, position, scale, orientation, style, *optional):
        assert isinstance(position, Point) and scale > 0 and style == DRAWING_CONSTANTS["kHiddenLineRemovedDrawingViewStyle"]
        assert orientation in DRAWING_CONSTANTS.values()
        assert model is self.sheet.doc.app.opened_model, "AddBaseView takes the opened model document"
        view = MockDrawingView(self.sheet, model.shape, position, scale, orientation)
        return self._record(view)
    def AddProjectedView(self, parent, position, style, *scale):
        assert parent in self.views and style == DRAWING_CONSTANTS["kHiddenLineRemovedDrawingViewStyle"]
        dx, dy = position.X - parent.Center.X, position.Y - parent.Center.Y
        if abs(dx) > abs(dy):
            orientation = DRAWING_CONSTANTS["kRightViewOrientation"]
            assert abs(dy) < 1e-6, "a view beside its parent shares the parent's height"
        else:
            orientation = DRAWING_CONSTANTS["kTopViewOrientation"] if dy > 0 else DRAWING_CONSTANTS["kBottomViewOrientation"]
            assert abs(dx) < 1e-6, "a view above or below its parent shares the parent's centre"
        view = MockDrawingView(self.sheet, parent.model, position, scale[0] if scale else parent.Scale, orientation)
        view.kind = "projected"
        return self._record(view)
    def AddSectionView(self, parent, sketch, position, style, *optional):
        assert parent in self.views and sketch in parent.sketches and sketch.lines and not sketch.editing
        a, b = (sketch.SketchToSheetSpace(point) for point in sketch.lines[0])
        assert abs(a.X - b.X) < 1e-9, "the section line is vertical"
        half = parent.Width / 2
        assert parent.Center.X - half <= a.X <= parent.Center.X + half, "the section line crosses the parent view"
        assert abs(position.Y - parent.Center.Y) < 1e-6
        # A vertical cut on a view that shows x across looks along x: the section view shows the model's y and z.
        section_model = parent.model
        view = MockDrawingView(self.sheet, section_model, position, parent.Scale, DRAWING_CONSTANTS["kRightViewOrientation"])
        view.kind = "section"
        view.cut_x = (a.X - parent.Center.X) / parent.Scale * 10 + parent.mid[0]
        crosses = parent.Center.X - parent.Width / 2 <= a.X <= parent.Center.X + parent.Width / 2 and \
            min(a.Y, b.Y) <= parent.Center.Y - parent.Height / 2 and max(a.Y, b.Y) >= parent.Center.Y + parent.Height / 2
        if not crosses:   # a cut line beside the part cuts nothing: the section view holds no geometry, only its label
            view.DrawingCurves = Collection()
        return self._record(view)


class MockIntent:
    def __init__(self, curve, point_kind=None):
        self.curve, self.point_kind = curve, point_kind

    def sheet_point(self):
        if isinstance(self.point_kind, Point):   # a sheet point on the curve
            return self.point_kind
        if self.point_kind == DRAWING_CONSTANTS["kCenterPointIntent"]:
            return self.curve.CenterPoint
        if self.point_kind == DRAWING_CONSTANTS["kStartPointIntent"]:
            return self.curve.StartPoint
        if self.point_kind == DRAWING_CONSTANTS["kEndPointIntent"]:
            return self.curve.EndPoint
        return None


class MockDimension:
    def __init__(self, value_cm, deleted_log, text=None, sheet=None):
        self.ModelValue = value_cm
        self.text = text
        self._log, self._sheet = deleted_log, sheet
        if sheet is not None:
            sheet.live_dimensions.append(self)
    def Delete(self):
        self._log.append(self.ModelValue)
        if self._sheet is not None and self in self._sheet.live_dimensions:
            self._sheet.live_dimensions.remove(self)


class MockGeneralDimensions:
    def __init__(self, sheet):
        self.sheet = sheet
    def AddLinear(self, text, one, two=None, kind=None, *rest):
        app = self.sheet.doc.app
        valid = {DRAWING_CONSTANTS[k] for k in ("kAlignedDimensionType", "kHorizontalDimensionType", "kVerticalDimensionType")}
        assert kind is None or kind in valid
        scale = one.curve.view.Scale
        if two is None:
            assert one.point_kind is None, "one point intent alone is not a dimension"
            a, b = one.curve.StartPoint, one.curve.EndPoint
            dx, dy = b.X - a.X, b.Y - a.Y
            if kind == DRAWING_CONSTANTS["kHorizontalDimensionType"]:
                length = abs(dx)
            elif kind == DRAWING_CONSTANTS["kVerticalDimensionType"]:
                length = abs(dy)
            else:
                length = math.hypot(dx, dy)
        else:
            p, q = one.sheet_point(), two.sheet_point()
            if p is not None and q is not None:
                length = math.hypot(p.X - q.X, p.Y - q.Y)
            else:
                point, line = (p, two.curve) if p is not None else (q, one.curve)
                assert point is not None, "two edges need a point: this mock measures a point to an edge"
                a, b = line.StartPoint, line.EndPoint
                dx, dy = b.X - a.X, b.Y - a.Y
                length = abs((point.X - a.X) * dy - (point.Y - a.Y) * dx) / math.hypot(dx, dy)
        app.calls.append(("GeneralDimensions.AddLinear", length / scale))
        return MockDimension(length / scale, app.deleted_dimensions, text, self.sheet)
    def AddRadius(self, text, intent, *rest):
        app = self.sheet.doc.app
        app.calls.append(("GeneralDimensions.AddRadius",))
        return MockDimension(intent.curve.circle[1] / 10, app.deleted_dimensions, text, self.sheet)
    def AddDiameter(self, text, intent, *rest):
        app = self.sheet.doc.app
        assert intent.curve.circle is not None and intent.point_kind is None, "a diameter dimension takes a circle"
        app.calls.append(("GeneralDimensions.AddDiameter",))
        return MockDimension(2 * intent.curve.circle[1] / 10, app.deleted_dimensions, text, self.sheet)
    def AddAngular(self, text, one, two, *rest):
        app = self.sheet.doc.app
        a1, b1 = one.curve.StartPoint, one.curve.EndPoint
        a2, b2 = two.curve.StartPoint, two.curve.EndPoint
        t1, t2 = math.atan2(b1.Y - a1.Y, b1.X - a1.X), math.atan2(b2.Y - a2.Y, b2.X - a2.X)
        angle = abs(t1 - t2) % math.pi
        angle = min(angle, math.pi - angle)   # Inventor reads the acute angle of the quadrant the text sits in...
        if len(rest) >= 4 and rest[3]:
            angle = math.pi - angle           # ...and the other one when the opposite angle is asked for
        app.calls.append(("GeneralDimensions.AddAngular", angle))
        return MockDimension(angle, app.deleted_dimensions, text, self.sheet)


class MockTitleBlock:
    def __init__(self, definition, strings, sheet=None):
        self.sheet = sheet
        self.Definition = definition
        self.strings = list(strings)
    def GetResultText(self, box):
        text = box.FormattedText
        if text.startswith("PROP:"):
            return next(p.Value for g in self.sheet.doc.PropertySets.values[1:] for p in g.values if p.Name == text[5:])
        if "<Prompt>" in text:
            prompts = [b for b in self.Definition.Sketch.TextBoxes.values if "<Prompt>" in b.FormattedText]
            return self.strings[prompts.index(box)] if self.strings else ""
        return text


class MockSheet:
    def __init__(self, doc, size, orientation, first=False):
        self.doc, self.Size, self.Orientation = doc, size, orientation
        self.Name = "Sheet:%d" % (len(doc.Sheets.values) + 1 if hasattr(doc, "Sheets") else 1)
        self.live_dimensions = []
        self.DrawingViews = MockDrawingViews(self)
        self.DrawingDimensions = NS(GeneralDimensions=MockGeneralDimensions(self))
        # the template's first sheet carries the title block; a sheet added later has none until one is added
        self.TitleBlock = MockTitleBlock(doc.title_definition, [], self) if first else None
    @property
    def Width(self):
        w, h = SHEET_CM[self.Size]
        return w if self.Orientation == DRAWING_CONSTANTS["kLandscapePageOrientation"] else h
    @property
    def Height(self):
        w, h = SHEET_CM[self.Size]
        return h if self.Orientation == DRAWING_CONSTANTS["kLandscapePageOrientation"] else w
    def CreateGeometryIntent(self, curve, point_kind=None):
        assert isinstance(curve, MockDrawingCurve), "intents are made from drawing curves"
        return MockIntent(curve, point_kind)
    def AddTitleBlock(self, definition, location=None, strings=None):
        self.doc.app.calls.append(("Sheet.AddTitleBlock", list(strings or [])))
        if definition is self.doc.title_definition and self.doc.prompted:
            assert strings and len(strings) == len([b for b in definition.Sketch.TextBoxes.values if "<Prompt>" in b.FormattedText]), "a prompted block needs one string per prompt"
        self.TitleBlock = MockTitleBlock(definition, strings or [], self)
        return self.TitleBlock


class MockDrawingDocument(Document):
    """DrawingDocument: the generic Document members plus Sheets, TitleBlockDefinitions and the file exports."""
    def __init__(self, app, prompted=True):
        Document.__init__(self, app)
        self.prompted = prompted
        self.UnitsOfMeasure = NS(LengthUnits="in")
        boxes = [NS(FormattedText="<Prompt>TITLE</Prompt>"), NS(FormattedText="<Prompt>DESIGNED BY</Prompt>"), NS(FormattedText="<Prompt>SCALE</Prompt>")] if prompted else [NS(FormattedText="PROP:Title"), NS(FormattedText="PROP:Designer")]
        self.title_definition = NS(Sketch=NS(TextBoxes=Collection(boxes)))
        # PropertySets are looked up by name for the properties a title block shows, by index for the privacy blanking.
        class Named(Collection):
            def Item(self, key):
                if isinstance(key, str):
                    return next(v for v in self.values if v.Name == key)
                return Collection.Item(self, key)
        summary = Named([Property(app, "Title")]); summary.Name = "Inventor Summary Information"
        tracking = Named([Property(app, name) for name in ("Designer", "Engineer")]); tracking.Name = "Design Tracking Properties"
        for group in (summary, tracking):
            for prop in group.values:
                prop.Value = ""
        self.PropertySets = Named([Collection(Property(app, name) for name in PRIVACY if name != "Designer"), summary, tracking])
        self.PropertySets.values[0].Name = "Other"
        self.TitleBlockDefinitions = Collection([self.title_definition])
        first = MockSheet(self, DRAWING_CONSTANTS["kA3DrawingSheetSize"], DRAWING_CONSTANTS["kLandscapePageOrientation"], True)
        self.Sheets = Collection([first])
        def add_sheet(size, orientation, *rest):
            sheet = MockSheet(self, size, orientation)
            self.Sheets.values.append(sheet)
            return sheet
        self.Sheets.Add = add_sheet
        self.ActiveSheet = first
    def SaveAs(self, path, copy):
        if getattr(self, "made_from_dwg", False):   # Inventor 2016: a document made from the default .dwg drawing template cannot be saved as .idw
            raise ComError(-2147467259, "Unspecified error", None, None)
        for group in self.PropertySets.values:
            for prop in group.values:
                assert prop.Value in ("", "Fixture Builder") or prop.Name in ("Title", "Designer"), "privacy properties are neutral before the drawing is saved: " + prop.Name
                assert prop.Value == "" or prop.Name in ("Title", "Designer", "Author", "Last Saved By"), prop.Name
        assert self.PropertySets.values[2].Item("Designer").Value in ("", "Fixture Builder")
        self.app.calls.append(("Document.SaveAs", Path(path).name, copy))
        model = getattr(self.app.opened_model, "path", "")
        # a saved drawing carries its own absolute path and its model's, as UTF-16 text (measured on Inventor 2016's IDW)
        Path(path).write_bytes(b"recording fake drawing" + str(path).encode("utf-16-le") + b"\x00\x00" + str(model).encode("utf-16-le") + b"!")
    def SaveAsInventorDWG(self, path, copy):
        self.app.calls.append(("DrawingDocument.SaveAsInventorDWG", Path(path).name, copy))
        Path(path).write_bytes(b"recording fake DWG\x00" + b"c:\\program files\\autodesk\\inventor\\fonts\\\x00" + str(path).encode("ascii", "ignore"))


class MockPdfTranslator:
    def __init__(self, app):
        self.app = app
    def HasSaveCopyAsOptions(self, doc, context, options):
        return True
    def SaveCopyAs(self, doc, context, options, medium):
        self.app.calls.append(("PDF.SaveCopyAs", Path(medium.FileName).name, {options.Name(i): None for i in range(1, options.Count + 1)}))
        Path(medium.FileName).write_text("recording fake PDF", encoding="utf-8")


class MockModelDocument(Document):
    """A model opened from its file: only the document object AddBaseView takes."""
    def __init__(self, app, path, shape):
        Document.__init__(self, app)
        self.path, self.shape = path, shape


class DrawingGenericDocument(GenericObject):
    BASE = "Document"
    SUBTYPE_ONLY = ("Sheets", "ActiveSheet", "SaveAsInventorDWG", "TitleBlockDefinitions")
    CASTS = ("DrawingDocument",)
