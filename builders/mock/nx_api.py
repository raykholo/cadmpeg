"""Recording NX Open contract double, not evidence of a licensed NX run."""
import math
import types
from pathlib import Path
from unittest.mock import patch


def install():
    nx = types.ModuleType('NXOpen')
    uf = types.ModuleType('NXOpen.UF')
    nx.Point3d = nx.Vector3d = lambda *args: args
    nx.Part = types.SimpleNamespace(Units=types.SimpleNamespace(Millimeters='mm'))
    nx.SmartObject = types.SimpleNamespace(UpdateOption=types.SimpleNamespace(WithinModeling=0))
    nx.Update = types.SimpleNamespace(Option=types.SimpleNamespace(Now=0))
    nx.Sketch = types.SimpleNamespace(InferConstraintsOption=types.SimpleNamespace(InferNoConstraints=0))
    nx.Section = types.SimpleNamespace(Mode=types.SimpleNamespace(Create=0))
    nx.StepCreator = types.SimpleNamespace(ExportAsOption=types.SimpleNamespace(Ap214=214))
    nx.BasePart = types.SimpleNamespace(CloseWholeTree=types.SimpleNamespace(FalseValue=0), CloseModified=types.SimpleNamespace(CloseModified=0))
    session = Session()
    nx.Session = types.SimpleNamespace(GetSession=lambda: session)
    uf.UFSession = types.SimpleNamespace(GetUFSession=lambda: types.SimpleNamespace(Modl=types.SimpleNamespace(AskBoundingBox=lambda tag: tag)))
    nx.UF = uf
    return {'NXOpen': nx, 'NXOpen.UF': uf}, session


class Disposable:
    def Dispose(self): pass
    def Destroy(self): pass


class SketchBuilder(Disposable):
    def Commit(self): return self
    def AddGeometry(self, curve, inference): pass
    def CreateFixedConstraint(self, curve): pass
    def Update(self): pass


class Extrude(Disposable):
    def __init__(self, part):
        self.part = part
        self.Limits = types.SimpleNamespace(**{n: types.SimpleNamespace(Value=types.SimpleNamespace(RightHandSide='0')) for n in ('StartExtend', 'EndExtend')})
    def CommitFeature(self):
        c = self.part.curves
        height = float(self.Limits.EndExtend.Value.RightHandSide)
        if len(c) == 1:
            center, r = c[0]
            x,y,z = center
            box = [x-r,y-r,z,x+r,y+r,z+height]
            self.part.volume = math.pi*r*r*height
        else:
            points = [p for line in c for p in line]
            box = [min(p[i] for p in points) for i in range(3)] + [max(p[i] for p in points) for i in range(3)]
            box[5] += height
            self.part.volume = (box[3]-box[0])*(box[4]-box[1])*height
        self.part.Bodies = [types.SimpleNamespace(Tag=box)]


class Step(Disposable):
    def Commit(self):
        assert self.ExportAs == 214
        Path(self.OutputFile).write_text('ISO-10303-21;\nEND-ISO-10303-21;\n')


class Part:
    def __init__(self, session):
        self.session = session
        self.curves = []
        self.attributes = {}
        self.Planes = types.SimpleNamespace(CreatePlane=lambda *a: object())
        self.Sketches = types.SimpleNamespace(CreateSketchInPlaceBuilder2=lambda a: SketchBuilder())
        self.Curves = types.SimpleNamespace(CreateLine=self.line, CreateArc=self.arc)
        self.Features = types.SimpleNamespace(CreateExtrudeBuilder=lambda a: Extrude(self))
        self.Sections = types.SimpleNamespace(CreateSection=lambda *a: types.SimpleNamespace(AddToSection=lambda *a: None))
        self.ScRuleFactory = types.SimpleNamespace(CreateRuleCurveDumb=lambda c: c)
        self.Directions = types.SimpleNamespace(CreateDirection=lambda *a: object())
        self.UnitCollection = types.SimpleNamespace(FindObject=lambda n: n)
        self.MeasureManager = types.SimpleNamespace(NewMassProperties=self.measure)
    def line(self, a, b):
        c = (a,b); self.curves.append(c); return c
    def arc(self, c, x, y, r, start, end):
        assert end == 2*math.pi
        curve = (c,r); self.curves.append(curve); return curve
    def measure(self, units, accuracy, bodies):
        m = Disposable(); m.Volume = self.volume; return m
    def SetUserAttribute(self, key, index, value, option): self.attributes[key] = value
    def SaveAs(self, name):
        Path(name).write_bytes(b'NX mock part\n'+self.session.planted)
        return Disposable()
    def Close(self, *a): self.session.closed += 1


class Session:
    def __init__(self):
        self.planted = b''
        self.closed = 0
        self.Parts = types.SimpleNamespace(NewDisplay=lambda name, units: Part(self))
        self.DexManager = types.SimpleNamespace(CreateStepCreator=lambda: Step())
    def GetEnvironmentVariableValue(self, key): return '2412'


def run_source(source, folder):
    modules, session = install()
    scope = {'__name__': 'nx_mock', '__file__': 'FixtureBuilderNX.py'}
    with patch.dict('sys.modules', modules):
        exec(compile(source, scope['__file__'], 'exec'), scope)
        return scope['run'](session, folder)[1]
