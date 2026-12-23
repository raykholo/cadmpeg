# SPDX-License-Identifier: CC0-1.0
# Original blank-document fixture dedicated to CC0-1.0.
# Synthetic angle and arc dimensions, authored with FreeCAD's public scripting API.
# Run: flatpak run --command=FreeCADCmd org.freecad.FreeCAD author_techdraw_angle_fixture.py
# Output folder: CADMPEG_FCSTD_OUTPUT. No installed template is copied.
import math
import os
import shutil
import tempfile
import zipfile

import FreeCAD as App
import Part
import TechDraw

V = App.Vector
out = os.environ.get("CADMPEG_FCSTD_OUTPUT", os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures"))
work = tempfile.mkdtemp()
svg = os.path.join(work, "techdraw-template.svg")
with open(svg, "w") as f:
    f.write('<svg xmlns="http://www.w3.org/2000/svg" width="210mm" height="297mm" viewBox="0 0 210 297"/>')

doc = App.newDocument("TechDrawAngles")
page = doc.addObject("TechDraw::DrawPage", "Page")
template = doc.addObject("TechDraw::DrawSVGTemplate", "Template")
template.Template = svg
page.Template = template


def feature(name, shape):
    result = doc.addObject("Part::Feature", name)
    result.Shape = shape
    return result


def view(name, source, x, y, direction=V(0, 0, 1), scale=1, rotation=0):
    result = doc.addObject("TechDraw::DrawViewPart", name)
    result.Source = [source]
    result.Direction = direction
    result.XDirection = V(1, 0, 0)
    result.ScaleType = "Custom"
    result.Scale = scale
    result.Rotation = rotation
    page.addView(result)
    result.X, result.Y = x, y
    doc.recompute()
    return result


def dimension(name, kind, on, elements, expected, inverted=False):
    result = doc.addObject("TechDraw::DrawViewDimension", name)
    result.Type = kind
    result.References2D = [(on, elements)]
    page.addView(result)
    result.X, result.Y = 100, 150
    result.Inverted = inverted
    doc.recompute()
    if abs(result.getRawValue() - expected) > 1e-7:
        raise RuntimeError("%s: %r is not %r" % (name, result.getRawValue(), expected))


def arc_edge(on):
    index = 0
    while type(on.getEdgeByIndex(index).Curve).__name__ != "Circle":
        index += 1
    return "Edge%d" % index


# A scalene triangle: every corner states a different angle.
corners = [V(0, 0, 0), V(40, 0, 0), V(10, 20, 0)]
triangle = view("TriangleView", feature("Triangle", Part.makePolygon(corners + corners[:1])), 60, 230)
at_origin = math.degrees(math.atan2(20, 10))
at_right = math.degrees(math.atan2(20, 30))
dimension("TwoLines", "Angle", triangle, ("Edge0", "Edge1"), at_right)
dimension("ThreePoints", "Angle3Pt", triangle, ("Vertex1", "Vertex0", "Vertex2"), at_origin)
dimension("Rest", "Angle3Pt", triangle, ("Vertex1", "Vertex0", "Vertex2"), 360 - at_origin, True)

# Two segments that do not touch: their lines meet between them.
apart = view("ApartView", feature("Apart", Part.Compound([
    Part.makeLine(V(0, 0, 0), V(10, 0, 0)),
    Part.makeLine(V(20, 5, 0), V(30, 15, 0)),
])), 150, 230)
dimension("Apart135", "Angle", apart, ("Edge0", "Edge1"), 135)


# A segment that starts at the middle of another: either half of that one could
# be the arm. FreeCAD takes its second end.
tee = view("TeeView", feature("Tee", Part.Compound([
    Part.makeLine(V(-10, 0, 0), V(10, 0, 0)),
    Part.makeLine(V(0, 0, 0), V(8, 8, 0)),
])), 150, 270)
dimension("TeeAngle", "Angle", tee, ("Edge0", "Edge1"), 45)


def sector(name, axis, first, last, x):
    center = V(5, 7, 0)
    arc = Part.ArcOfCircle(
        Part.Circle(center, V(0, 0, axis), 10), math.radians(first), math.radians(last)
    ).toShape()
    ends = [vertex.Point for vertex in arc.Vertexes]
    wire = Part.Wire([arc, Part.makeLine(ends[-1], center), Part.makeLine(center, ends[0])])
    # A prism: its two arcs project onto one another.
    return view(name + "View", feature(name, Part.Face(wire).extrude(V(0, 0, 4))), x, 80)


under = sector("Sector", 1, 200, 330, 60)
dimension("ArcRadius", "Radius", under, (arc_edge(under),), 10)
dimension("ArcDiameter", "Diameter", under, (arc_edge(under),), 20)
# A circle that turns about -z.
turned = sector("Turned", -1, 10, 100, 150)
dimension("TurnedRadius", "Radius", turned, (arc_edge(turned),), 10)

# Turned views. A square seen from the front, scaled and turned a quarter: each
# of its sides lands where another was.
corners = [V(0, 0, 0), V(10, 0, 0), V(10, 0, 10), V(0, 0, 10)]
quarter = view(
    "QuarterView", feature("Square", Part.makePolygon(corners + corners[:1])),
    60, 150, direction=V(0, -1, 0), scale=2, rotation=90,
)
dimension("QuarterSides", "Angle", quarter, ("Edge0", "Edge1"), 90)
dimension("QuarterCorner", "Angle3Pt", quarter, ("Vertex1", "Vertex0", "Vertex2"), 45)
# FreeCAD measures an axis distance across the turned view: the bottom side stands upright.
dimension("QuarterWidth", "DistanceX", quarter, ("Edge0",), 0)
dimension("QuarterLength", "Distance", quarter, ("Edge1",), 10)
tilted = view("TiltedView", doc.getObject("Sector"), 150, 150, rotation=30)
dimension("TiltedRadius", "Radius", tilted, (arc_edge(tilted),), 10)
dimension("TiltedDiameter", "Diameter", tilted, (arc_edge(tilted),), 20)

saved = os.path.join(work, "techdraw-angles.FCStd")
doc.saveAs(saved)
App.closeDocument(doc.Name)
# The document stores the template's source path: replace the temporary folder.
os.makedirs(out, exist_ok=True)
with zipfile.ZipFile(saved) as source, zipfile.ZipFile(os.path.join(out, "techdraw-angles.FCStd"), "w") as target:
    for info in source.infolist():
        data = source.read(info.filename)
        if info.filename == "Document.xml":
            data = data.replace(work.encode(), b"/work")
        target.writestr(info, data)
shutil.rmtree(work)
