# Onshape Fixture Builder runtime. The generator prepends BUILDER_VERSION, SCRIPT_NAME and DESIGNS.
# It builds each design as native Onshape features (sketch, extrude, revolve, hole, fillet, chamfer) in ONE new
# private document, through the Onshape REST API with the user's own API keys. Selections are resolved
# by one FeatureScript evaluation before the feature that needs them and are posted as deterministic IDs,
# as the Onshape UI stores them. Every API call is counted; --max-calls stops the run before the budget.
import argparse
import base64
import hashlib
import hmac
import http.client
import json
import math
import os
import re
import secrets
import subprocess
import sys
import time
import urllib.parse
import zipfile
from email.utils import formatdate
from pathlib import Path

API = "/api/v10"
EPS_PARALLEL = 1e-6  # |dot| of unit directions that counts as parallel
TOL_MM = 1e-4  # selector point tolerance from the recipe schema
VOLUME_ABS = 0.05  # mm^3: answer keys round volumes to two decimals
VOLUME_REL = 1e-4
BBOX_ABS = 1e-3  # mm
EPS_ANGLE = 1e-9  # rad: an arc sweep below this is degenerate
EPS_COLLINEAR = 1e-6  # mm: distance of a construction line from the axis it stands for
PLANE_SIZE = "100 mm"  # edge of the square a construction plane is drawn with


class NotScripted(Exception):
    pass


class BudgetExceeded(Exception):
    pass


# ---------- transport ----------
class OnshapeClient:
    """HMAC-signed REST client. Keys are read once and never printed or written."""

    def __init__(self, access, secret, max_calls):
        self._access, self._secret = access, secret
        self.max_calls = max_calls
        self.calls = 0

    def call(self, method, path, query=None, body=None):
        if self.calls >= self.max_calls:
            raise BudgetExceeded("API call budget of %d reached" % self.max_calls)
        host, full = "cad.onshape.com", API + path
        q = urllib.parse.urlencode(query or {}, doseq=True)
        data = json.dumps(body).encode() if body is not None else None
        for _hop in range(3):
            nonce = secrets.token_hex(13)[:25]
            date = formatdate(usegmt=True)
            canonical = ("%s\n%s\n%s\napplication/json\n%s\n%s\n" % (method, nonce, date, full, q)).lower()
            sig = base64.b64encode(hmac.new(self._secret.encode(), canonical.encode(), hashlib.sha256).digest()).decode()
            headers = {"Authorization": "On %s:HmacSHA256:%s" % (self._access, sig), "Date": date, "On-Nonce": nonce,
                       "Content-Type": "application/json", "Accept": "application/json;charset=UTF-8; qs=0.09"}
            conn = http.client.HTTPSConnection(host, timeout=180)
            conn.request(method, full + ("?" + q if q else ""), body=data, headers=headers)
            resp = conn.getresponse()
            raw = resp.read()
            self.calls += 1
            if resp.status in (301, 302, 307, 308):
                loc = urllib.parse.urlparse(resp.getheader("Location"))
                host, full, q = loc.netloc, loc.path, loc.query
                continue
            text = raw.decode("utf-8", "replace")
            if self._access in text or self._secret in text:
                raise RuntimeError("response contained credential material")
            try:
                return resp.status, json.loads(text)
            except ValueError:
                return resp.status, text
        raise RuntimeError("too many redirects")


# ---------- parameters ----------
def enum(pid, name, value):
    return {"btType": "BTMParameterEnum-145", "parameterId": pid, "enumName": name, "value": value}


def qty(pid, expr):
    return {"btType": "BTMParameterQuantity-147", "parameterId": pid, "expression": expr}


def boolean(pid, value):
    return {"btType": "BTMParameterBoolean-144", "parameterId": pid, "value": value}


def string(pid, value):
    return {"btType": "BTMParameterString-149", "parameterId": pid, "value": value}


def qlist(pid, queries):
    return {"btType": "BTMParameterQueryList-148", "parameterId": pid, "queries": queries}


def ids_query(ids):
    return {"btType": "BTMIndividualQuery-138", "deterministicIds": list(ids)}


def region(fid):
    return {"btType": "BTMIndividualSketchRegionQuery-140", "featureId": fid}


def feature(ftype, name, params):
    return {"btType": "BTMFeature-134", "featureType": ftype, "name": name, "parameters": params}


def mm(v):
    return "%s mm" % repr(round(float(v), 9))


# ---------- sketch geometry (sketch coordinates in mm) ----------
def line(eid, a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    length = math.hypot(dx, dy)
    if length <= TOL_MM:
        raise ValueError("zero-length sketch line " + eid)
    return {"btType": "BTMSketchCurveSegment-155", "entityId": eid, "startPointId": eid + ".start",
            "endPointId": eid + ".end", "startParam": 0.0, "endParam": length / 1000.0,
            "geometry": {"btType": "BTCurveGeometryLine-117", "pntX": a[0] / 1000.0, "pntY": a[1] / 1000.0,
                         "dirX": dx / length, "dirY": dy / length}}


def circle(eid, c, r):
    return {"btType": "BTMSketchCurve-4", "entityId": eid, "centerId": eid + ".center",
            "geometry": {"btType": "BTCurveGeometryCircle-115", "radius": r / 1000.0, "xCenter": c[0] / 1000.0,
                         "yCenter": c[1] / 1000.0, "xDir": 1.0, "yDir": 0.0, "clockwise": False}}


def point(eid, p):
    return {"btType": "BTMSketchPoint-158", "entityId": eid, "x": p[0] / 1000.0, "y": p[1] / 1000.0}


def circumcenter(a, b, c):
    d = 2 * (a[0] * (b[1] - c[1]) + b[0] * (c[1] - a[1]) + c[0] * (a[1] - b[1]))
    if abs(d) <= 1e-12:
        raise ValueError("arc points are collinear")
    ux = ((a[0] ** 2 + a[1] ** 2) * (b[1] - c[1]) + (b[0] ** 2 + b[1] ** 2) * (c[1] - a[1]) + (c[0] ** 2 + c[1] ** 2) * (a[1] - b[1])) / d
    uy = ((a[0] ** 2 + a[1] ** 2) * (c[0] - b[0]) + (b[0] ** 2 + b[1] ** 2) * (a[0] - c[0]) + (c[0] ** 2 + c[1] ** 2) * (b[0] - a[0])) / d
    return (ux, uy)


def cross2(a, b):
    return a[0] * b[1] - a[1] * b[0]


def arc_ends(e, frame):
    """(start, end, centre) in sketch mm of the counter-clockwise arc a recipe arc entity states.

    A recipe arc is a, b and either a point it passes through or its centre c (the minor arc then). Onshape
    stores an arc counter-clockwise about its centre, so a clockwise recipe arc swaps its ends."""
    a, b = frame.local(e["a"]), frame.local(e["b"])
    if "through" in e:
        t = frame.local(e["through"])
        c = circumcenter(a, t, b)
        ccw = cross2((t[0] - a[0], t[1] - a[1]), (b[0] - t[0], b[1] - t[1])) > 0
    else:
        c = frame.local(e["c"])
        if "r" in e and abs(math.hypot(a[0] - c[0], a[1] - c[1]) - e["r"]) > TOL_MM:
            raise ValueError("arc radius %s does not reach its start point" % e["r"])
        ccw = cross2((a[0] - c[0], a[1] - c[1]), (b[0] - c[0], b[1] - c[1])) > 0
    if abs(math.hypot(b[0] - c[0], b[1] - c[1]) - math.hypot(a[0] - c[0], a[1] - c[1])) > TOL_MM:
        raise ValueError("arc ends are not on one circle about the centre")
    return (a, b, c) if ccw else (b, a, c)


def arc(eid, start, end, center):
    """A counter-clockwise arc segment; startParam and endParam are angles in radians from the +x direction."""
    r = math.hypot(start[0] - center[0], start[1] - center[1])
    a0 = math.atan2(start[1] - center[1], start[0] - center[0]) % (2 * math.pi)
    sweep = (math.atan2(end[1] - center[1], end[0] - center[0]) - a0) % (2 * math.pi)
    if r <= TOL_MM or sweep <= EPS_ANGLE:
        raise ValueError("degenerate sketch arc " + eid)
    return {"btType": "BTMSketchCurveSegment-155", "entityId": eid, "centerId": eid + ".center",
            "startPointId": eid + ".start", "endPointId": eid + ".end", "startParam": a0, "endParam": a0 + sweep,
            "geometry": {"btType": "BTCurveGeometryCircle-115", "radius": r / 1000.0, "xCenter": center[0] / 1000.0,
                         "yCenter": center[1] / 1000.0, "xDir": 1.0, "yDir": 0.0, "clockwise": False}}


def rounded_rectangle(prefix, corners, radii, cons):
    """A rectangle (corners counter-clockwise) with an arc of radius radii[i] at corner i where radii[i] > 0."""
    names = ["bottom", "right", "top", "left"]
    unit = []
    for i in range(4):
        a, b = corners[i], corners[(i + 1) % 4]
        length = math.hypot(b[0] - a[0], b[1] - a[1])
        unit.append(((b[0] - a[0]) / length, (b[1] - a[1]) / length))
    ents = []
    for i in range(4):
        a, b, j = corners[i], corners[(i + 1) % 4], (i + 1) % 4
        s = (a[0] + unit[i][0] * radii[i], a[1] + unit[i][1] * radii[i])
        t = (b[0] - unit[i][0] * radii[j], b[1] - unit[i][1] * radii[j])
        ents.append(line("%s.%s" % (prefix, names[i]), s, t))
    for i in range(4):
        if radii[i] > 0:
            c, d = corners[i], unit[i - 1]
            p = (c[0] - d[0] * radii[i], c[1] - d[1] * radii[i])
            q = (c[0] + unit[i][0] * radii[i], c[1] + unit[i][1] * radii[i])
            ents.append(arc("%s.corner%d" % (prefix, i), p, q, (p[0] + unit[i][0] * radii[i], p[1] + unit[i][1] * radii[i])))
            cons.coincident("%s.corner%d.end" % (prefix, i), "%s.%s.start" % (prefix, names[i]))
            cons.coincident("%s.%s.end" % (prefix, names[i - 1]), "%s.corner%d.start" % (prefix, i))
        else:
            cons.coincident("%s.%s.end" % (prefix, names[i - 1]), "%s.%s.start" % (prefix, names[i]))
    return ents


class Constraints:
    def __init__(self):
        self.rows = []

    def add(self, kind, params):
        self.rows.append({"btType": "BTMSketchConstraint-2", "constraintType": kind,
                          "entityId": "c%d" % (len(self.rows) + 1), "parameters": params})

    def coincident(self, a, b):
        self.add("COINCIDENT", [string("localFirst", a), string("localSecond", b)])

    def horizontal(self, a):
        self.add("HORIZONTAL", [string("localFirst", a)])

    def vertical(self, a):
        self.add("VERTICAL", [string("localFirst", a)])

    def length(self, a, value):
        self.add("LENGTH", [string("localFirst", a), enum("direction", "DimensionDirection", "MINIMUM"),
                            qty("length", mm(value)), enum("alignment", "DimensionAlignment", "ALIGNED")])

    def diameter(self, a, value):
        self.add("DIAMETER", [string("localFirst", a), qty("length", mm(value))])


def rectangle(prefix, x0, y0, x1, y1, cons, dims):
    corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    names = ["bottom", "right", "top", "left"]
    ents = [line("%s.%s" % (prefix, names[i]), corners[i], corners[(i + 1) % 4]) for i in range(4)]
    for i in range(4):
        cons.coincident("%s.%s.end" % (prefix, names[i]), "%s.%s.start" % (prefix, names[(i + 1) % 4]))
    for n in ("bottom", "top"):
        cons.horizontal(prefix + "." + n)
    for n in ("left", "right"):
        cons.vertical(prefix + "." + n)
    if dims:
        cons.length(prefix + ".bottom", abs(x1 - x0))
        cons.length(prefix + ".left", abs(y1 - y0))
    return ents


# ---------- frames ----------
DEFAULT_PLANES = {
    # name, Onshape default plane, origin, sketch x axis, sketch normal (world)
    "XY": ("Top", (0, 0, 0), (1, 0, 0), (0, 0, 1)),
    "XZ": ("Front", (0, 0, 0), (1, 0, 0), (0, -1, 0)),
    "YZ": ("Right", (0, 0, 0), (0, 1, 0), (1, 0, 0)),
}


def sub(a, b):
    return [a[i] - b[i] for i in range(3)]


def dot(a, b):
    return sum(a[i] * b[i] for i in range(3))


def cross(a, b):
    return [a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0]]


class Frame:
    def __init__(self, origin, x, normal):
        self.origin, self.x, self.normal = list(origin), list(x), list(normal)
        self.y = cross(self.normal, self.x)

    def local(self, p):
        d = sub(p, self.origin)
        if abs(dot(d, self.normal)) > TOL_MM:
            raise ValueError("sketch point %s is not on the sketch plane" % (p,))
        return (dot(d, self.x), dot(d, self.y))


AXES = {"X": (1, 0, 0), "Y": (0, 1, 0), "Z": (0, 0, 1)}


AXIS_LINE = "axis"  # entity id of the construction line a revolve turns about


def axis_line(frame, axis, entities):
    """The construction line on a world axis that a UI user draws in the profile sketch before a revolve."""
    if not isinstance(axis, str) or axis.lstrip("+-") not in AXES:
        raise NotScripted("revolve axis %s is not scripted yet" % json.dumps(axis))
    d = axis_vector(axis)
    if abs(dot(d, frame.normal)) > EPS_PARALLEL:
        raise NotScripted("revolve axis %s does not lie in the sketch plane" % axis)
    reach = [abs(dot(p, d)) for e in entities for k in ("c", "p1", "p2", "a", "b", "p") if k in e for p in [e[k]]]
    length = max(reach + [10.0])
    a = frame.local([0.0, 0.0, 0.0])
    b = frame.local([c * length for c in d])
    seg = line(AXIS_LINE, a, b)
    seg["isConstruction"] = True
    return seg


def axis_vector(text):
    sign = -1.0 if text.startswith("-") else 1.0
    v = AXES[text.lstrip("+-")]
    return [sign * c for c in v]


# ---------- selector resolution: one FeatureScript evaluation ----------
def fs_vec(p):
    return "vector(%r, %r, %r)" % tuple(float(c) for c in p)


def selector_script(selectors):
    """FeatureScript returning, per selector, the deterministic IDs of every match and a face's plane."""
    lines = ["function(context is Context, queries is map) {", "  var out = [];"]
    for kind, sel in selectors:
        if kind == "edge":
            through = sel["through"]
            d = sel.get("dir") or sel.get("tangent")
            dvec = axis_vector(d) if isinstance(d, str) else d
            lines.append("  { var ids = []; for (var e in evaluateQuery(context, qContainsPoint(qEverything(EntityType.EDGE), %s * millimeter))) {"
                         % fs_vec(through))
            lines.append("      const p = evDistance(context, {'side0': e, 'side1': %s * millimeter}).sides[0].parameter;" % fs_vec(through))
            lines.append("      const t = evEdgeTangentLine(context, {'edge': e, 'parameter': p}).direction;")
            lines.append("      if (abs(dot(t, %s)) > 1 - %r) ids = append(ids, transientQueriesToStrings(e)); }" % (fs_vec(dvec), EPS_PARALLEL))
            lines.append("    out = append(out, {'ids': ids}); }")
        elif kind == "face":
            contains = sel["contains"]
            nvec = axis_vector(sel["normal"]) if isinstance(sel["normal"], str) else sel["normal"]
            lines.append("  { var ids = []; var plane = undefined; for (var f in evaluateQuery(context, qContainsPoint(qEverything(EntityType.FACE), %s * millimeter))) {"
                         % fs_vec(contains))
            lines.append("      const uv = evDistance(context, {'side0': f, 'side1': %s * millimeter}).sides[0].parameter;" % fs_vec(contains))
            lines.append("      const n = evFaceTangentPlane(context, {'face': f, 'parameter': uv}).normal;")
            lines.append("      if (dot(n, %s) > 1 - %r) { ids = append(ids, transientQueriesToStrings(f));" % (fs_vec(nvec), EPS_PARALLEL))
            lines.append("        const pl = try silent(evPlane(context, {'face': f}));")
            lines.append("        if (pl != undefined) plane = {'origin': pl.origin / millimeter, 'x': pl.x, 'normal': pl.normal}; } }")
            lines.append("    out = append(out, {'ids': ids, 'plane': plane}); }")
        elif kind == "plane":
            lines.append("  out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, qCreatedBy(makeId(%s), EntityType.FACE)))});"
                         % json.dumps(sel))
        elif kind == "cplane":
            lines.append("  { const f = qCreatedBy(makeId(%s), EntityType.FACE); const pl = try silent(evPlane(context, {'face': f})); "
                         "out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, f)), "
                         "'plane': pl == undefined ? undefined : {'origin': pl.origin / millimeter, 'x': pl.x, 'normal': pl.normal}}); }"
                         % json.dumps(sel))
        elif kind == "region":
            fid, at = sel
            lines.append("  { var ids = []; for (var r in evaluateQuery(context, qContainsPoint(qSketchRegion(makeId(%s)), %s * millimeter))) "
                         "ids = append(ids, transientQueriesToStrings(r)); out = append(out, {'ids': ids}); }" % (json.dumps(fid), fs_vec(at)))
        elif kind == "bodies":
            lines.append("  out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, qAllModifiableSolidBodies()))});")
        elif kind == "sketch_edge":
            fid, name = sel
            lines.append("  out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, sketchEntityQuery(makeId(%s), EntityType.EDGE, %s)))});"
                         % (json.dumps(fid), json.dumps(name)))
        elif kind == "sketch_points":
            fid, names = sel
            for n in names:
                lines.append("  { const v = sketchEntityQuery(makeId(%s), EntityType.VERTEX, %s);" % (json.dumps(fid), json.dumps(n)))
                lines.append("    const at = try silent(evVertexPoint(context, {'vertex': v}));")
                lines.append("    out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, v)), 'at': at == undefined ? undefined : at / millimeter}); }")
        else:
            raise ValueError("unknown selector kind " + kind)
    lines += ["  return out;", "}"]
    return "\n".join(lines)


def plain(value):
    """BTFSValue JSON to plain Python."""
    if not isinstance(value, dict):
        return value
    t = value.get("btType", "")
    if t.endswith("BTFSValueMap"):
        return {plain(e["key"]): plain(e["value"]) for e in value["value"]}
    if t.endswith("BTFSValueArray"):
        return [plain(v) for v in value["value"]]
    if t.endswith("BTFSValueWithUnits"):
        return value.get("value")
    return value.get("value")


# ---------- recipe analysis: what the builder scripts, shared by the generator and the run ----------
SKETCH_ENTITIES = frozenset(("rect_center", "rect_2pt", "circle", "line", "point", "arc"))
BASE_AXIS = {"XY": "Z", "XZ": "Y", "YZ": "X"}  # the world axis a recipe measures a plane offset along
AXIS_BASE = {"X": "YZ", "Y": "XZ", "Z": "XY"}
PLANE_AXIS = BASE_AXIS  # the normal axis of a default plane
NO_APP_OP = {
    "parameter": "Onshape Variable features (assignVariable) and the #name expressions that reference them in sketch "
                 "dimensions and extrude depths: their parameter ids and expression wire form are not grounded",
    "sketch3d": "Onshape has no 3D sketch; a 3D path would need a composite-curve or 3D-spline feature whose parameters are not grounded",
    "appearance": "Onshape appearance assignment (colour on a part or face) has no feature whose parameters are grounded",
    "mirror": "mirror of features (mirrorType FEATURE) needs the seed-feature list parameter, whose wire form is not grounded",
    "coil": "Onshape has no coil feature; a Helix curve plus Sweep needs helix parameters that are not grounded",
    "interpolation_spline_sketch": "a spline sketch entity (interpolated-spline geometry with its through points) is not grounded",
    "split": "Split part (splitPart tool, keep-tool and trim options) has parameters that are not grounded",
}
NO_SHEET = {
    "base_flange": "sheet metal conversion of the rectangle (sheetMetalStart: thickness, K factor, bend radius, relief rule) has parameters that are not grounded",
    "flange": "sheet metal Flange (edge query of the sheet-metal body, height, angle, bend position) has parameters that are not grounded",
    "hem": "sheet metal Hem (free-edge query, hem type, gap and length) has parameters that are not grounded",
    "corner_round": "sheet metal corner rounding (corner break on the named corners) has parameters that are not grounded",
    "flat_pattern": "Flat pattern is a table action on the sheet-metal model, not a Part Studio feature with parameters",
}


def parse_plane(plane):
    """(base plane, signed offset along the world axis the recipe measures it) of a recipe sketch plane."""
    if isinstance(plane, str) and plane in DEFAULT_PLANES:
        return plane, 0.0
    if isinstance(plane, dict) and plane.get("base") in DEFAULT_PLANES and isinstance(plane.get("offset"), (int, float)):
        return plane["base"], float(plane["offset"])
    if isinstance(plane, dict) and plane.get("normal") in AXIS_BASE and isinstance(plane.get("origin"), list):
        axis = plane["normal"]
        return AXIS_BASE[axis], float(plane["origin"]["XYZ".index(axis)])
    raise NotScripted("sketch plane %s is not scripted for Onshape yet" % json.dumps(plane))


def sketch_checks(op):
    if "project" in op:
        raise NotScripted("sketch projection of an existing edge (the Use entity) has a wire form that is not grounded")
    entities = op["entities"]
    if op.get("fillets") and any(e["type"] not in ("rect_center", "rect_2pt") for e in entities):
        raise NotScripted("sketch fillets are scripted for rectangle corners only")
    for e in entities:
        if e["type"] not in SKETCH_ENTITIES:
            raise NotScripted("sketch entity %s is not scripted for Onshape yet" % e["type"])
        if e["type"] == "arc" and not ("through" in e or "c" in e):
            raise NotScripted("sketch arc states neither a through point nor a centre")
        if e.get("construction") and e["type"] in ("rect_center", "rect_2pt", "point"):
            raise NotScripted("construction %s is not scripted for Onshape yet" % e["type"])


def extrude_checks(op, base):
    """`base` is the base plane of the profile sketch: None for a sketch on a face."""
    if op.get("surface"):
        raise NotScripted("surface extrude exists only as the split tool of E03e, and Split part has parameters that are not grounded")
    if op.get("taper"):
        raise NotScripted("extrude taper: the sign of Onshape's draftAngle against the pull direction is not grounded")
    extent, direction = op["extent"], op["direction"]
    if extent == "between":
        raise NotScripted("extrude between two planes needs Onshape's start-bound parameters, which are not grounded")
    if extent not in ("distance", "through_all", "to_face") or direction not in ("+", "-", "sym", "two_sides") or (
            direction == "sym" and extent != "distance") or (direction == "two_sides" and (
                extent != "distance" or not isinstance(op.get("distance2"), (int, float)))) or (
            extent == "to_face" and direction not in ("+", "-")):
        raise NotScripted("extrude %s %s is not scripted for Onshape yet" % (extent, direction))
    if extent == "to_face" and not (isinstance(op.get("to_plane"), dict) or (op.get("to_face") or {}).get("face")):
        raise NotScripted("extrude to a face states neither a plane nor a face")
    if direction in ("+", "-") and "axis" not in op and base not in (None, "XY"):
        raise NotScripted("a one-sided extrude from the XZ or YZ plane needs its world direction stated")


def profile_list(op):
    """The profile references of an extrude: [(sketch name or None, pick or None)]."""
    p = op.get("profile")
    items = p if isinstance(p, list) else [p]
    out = []
    for item in items:
        if item == "last":
            out.append((None, None))
        elif isinstance(item, dict) and "pick" in item and set(item) <= {"pick", "sketch"}:
            out.append((item.get("sketch"), item["pick"]))
        else:
            raise NotScripted("extrude profile %s is not scripted for Onshape yet" % json.dumps(p))
    return out


def analyse(ops):
    """Raise NotScripted for the first operation the builder does not script. Mirrors Builder."""
    sketches, named = [], {}
    for op in ops:
        t = op["type"]
        if t == "sketch":
            sketch_checks(op)
            if "on_face" in op:
                sk = {"base": None, "plane": None}
            else:
                sk = {"base": parse_plane(op.get("plane"))[0], "plane": op["plane"] if isinstance(op["plane"], str) else None}
            sk["edges"] = [e for e in op["entities"] if e["type"] in ("line", "arc")]
            sketches.append(sk)
            if op.get("name"):
                named[op["name"]] = sk
        elif t == "extrude":
            items = profile_list(op)
            for name, _pick in items:
                if (name is not None and name not in named) or (name is None and not sketches):
                    raise NotScripted("extrude profile %s is not scripted for Onshape yet" % json.dumps(op.get("profile")))
            sk = named[items[0][0]] if items[0][0] is not None else sketches[-1]
            extrude_checks(op, sk["base"])
        elif t == "revolve":
            axis = op.get("axis")
            if op.get("profile") != "last" or not sketches:
                raise NotScripted("revolve profile %s is not scripted for Onshape yet" % json.dumps(op.get("profile")))
            plane = sketches[-1]["plane"]
            if not isinstance(axis, str) or axis.lstrip("+-") not in ("X", "Y", "Z") or plane is None:
                raise NotScripted("revolve axis %s is not scripted for Onshape yet" % json.dumps(axis))
            if PLANE_AXIS[plane] == axis.lstrip("+-"):
                raise NotScripted("revolve axis %s does not lie in the sketch plane" % axis)
            if not 0 < op["angle"] <= 360:
                raise NotScripted("revolve angle %s is not scripted for Onshape yet" % op["angle"])
            if op.get("direction") not in (None, "+", "-"):
                raise NotScripted("revolve direction %s is not scripted for Onshape yet" % op.get("direction"))
        elif t == "hole":
            if op.get("tip") not in (None, "default", "angle") or op.get("tip_angle") not in (None, "default"):
                raise NotScripted("hole tip options are not scripted for Onshape yet")
        elif t == "fillet":
            if op.get("groups") or not op.get("edges"):
                raise NotScripted("fillet groups are not scripted for Onshape yet")
        elif t == "fillet_variable":
            raise NotScripted("variable-radius fillet (isVariable with a per-vertex radius array) has a wire form that is not grounded")
        elif t == "chamfer":
            if op["mode"] == "distance_angle":
                raise NotScripted("distance-angle chamfer: Onshape's OFFSET_ANGLE chamfer takes no reference face, so the face "
                                  "that carries the distance cannot be fixed offline")
        elif t == "shell":
            if op.get("direction") not in ("inside", "outside") or not op.get("remove_faces"):
                raise NotScripted("shell without removed faces or a direction is not scripted for Onshape yet")
        elif t == "loft":
            names = op.get("profiles") or []
            if len(names) < 2 or any(n not in named for n in names):
                raise NotScripted("loft profiles %s are not scripted for Onshape yet" % json.dumps(names))
        elif t == "sweep":
            if op.get("profile") not in named or op.get("path") not in named or not named[op["path"]]["edges"]:
                raise NotScripted("sweep profile and path are not scripted for Onshape yet")
        elif t in ("pattern_rect", "pattern_circ"):
            raise NotScripted("%s: a feature pattern (patternType FEATURE) needs the seed-feature list parameter, whose wire "
                              "form is not grounded" % t)
        elif t == "app_specific":
            if op.get("op") == "work_plane":
                if parse_plane({"base": op["params"]["plane"], "offset": op["params"]["offset"]})[1] == 0:
                    raise NotScripted("a work plane at offset 0 is the default plane itself")
            else:
                raise NotScripted("%s: %s" % (op.get("op"), NO_APP_OP.get(op.get("op"), "not scripted for Onshape yet")))
        elif t == "sheetmetal":
            raise NotScripted("sheetmetal %s: %s" % (op.get("action"), NO_SHEET.get(op.get("action"), "not scripted for Onshape yet")))
        elif t == "assembly":
            kinds = "/".join(k for k in ("insert", "constraint", "pattern", "component") if k in op)
            raise NotScripted("assembly %s: an Onshape assembly is an Assembly element with its own instance and mate endpoints, "
                              "which this Part Studio builder does not drive and whose mate-connector queries are not grounded" % kinds)
        else:
            raise NotScripted("%s is not scripted for Onshape yet" % t)


def static_reason(ops):
    """Why a design's operations are outside what the runtime builds, or '' when they are inside."""
    try:
        analyse(ops)
    except NotScripted as exc:
        return str(exc)
    return ""


class Sketch:
    """A sketch the builder has added: its feature id, frame, base plane and the edges a sweep can follow."""

    def __init__(self, fid, frame, base, plane, points, axis, edges):
        self.fid, self.frame, self.base, self.plane = fid, frame, base, plane
        self.points, self.axis, self.edges = points, axis, edges


# ---------- the builder ----------
class Builder:
    def __init__(self, client, did, wid, eid, log):
        self.client, self.did, self.wid, self.eid, self.log = client, did, wid, eid, log
        self.sketches = []  # Sketch, in order
        self.named = {}  # recipe sketch name -> Sketch
        self.planes = {}  # (base, offset) -> (feature id, ids, plane) of a construction plane
        self.plane_ids = {}  # default plane base -> deterministic ids
        self.next_op = None  # the op after the one running; a sketch draws a revolve's axis line
        self.features = 0

    @property
    def base(self):
        return "/partstudios/d/%s/w/%s/e/%s" % (self.did, self.wid, self.eid)

    def evaluate(self, script):
        status, out = self.client.call("POST", self.base + "/featurescript", body={"script": script, "queries": {}})
        if status != 200 or not isinstance(out, dict):
            raise RuntimeError("FeatureScript evaluation failed (%s): %s" % (status, str(out)[:300]))
        if out.get("notices"):
            raise RuntimeError("FeatureScript evaluation notices: " + json.dumps(out["notices"])[:300])
        return plain(out.get("result")), out

    def resolve(self, selectors):
        rows, _ = self.evaluate(selector_script(selectors))
        if not isinstance(rows, list) or len(rows) != len(selectors):
            raise RuntimeError("selector evaluation returned %r" % (rows,))
        for (kind, sel), row in zip(selectors, rows):
            ids = row.get("ids") or []
            if kind in ("edge", "face", "plane", "cplane", "region", "sketch_points", "sketch_edge") and len(ids) != 1:
                raise RuntimeError("%s selector %s matched %d entities" % (kind, json.dumps(sel), len(ids)))
        return rows

    def add(self, feat):
        status, out = self.client.call("POST", self.base + "/features", body={"feature": feat})
        if status != 200 or not isinstance(out, dict):
            raise RuntimeError("adding %s failed (%s): %s" % (feat.get("name"), status, str(out)[:500]))
        state = (out.get("featureState") or {}).get("featureStatus")
        self.log.append({"element": self.eid, "feature": feat.get("name"), "status": state,
                         "state": out.get("featureState"), "response": out.get("feature")})
        if state not in ("OK", None):
            raise RuntimeError("%s regenerated with status %s" % (feat.get("name"), state))
        self.features += 1
        return out["feature"]["featureId"]

    def name(self, op, default):
        return op.get("name") or "%s %d" % (default, self.features + 1)

    # --- planes ---
    def default_plane_ids(self, base):
        if base not in self.plane_ids:
            self.plane_ids[base] = self.resolve([("plane", DEFAULT_PLANES[base][0])])[0]["ids"] if base == "YZ" else {
                "XY": ["JDC"], "XZ": ["JCC"]}[base]
        return self.plane_ids[base]

    def construction_plane(self, base, offset, name=None):
        """The plane `offset` mm from a default plane along the world axis the recipe measures it, as a cPlane feature."""
        key = (base, float(offset))
        if key not in self.planes:
            normal = DEFAULT_PLANES[base][3]
            signed = dot(normal, AXES[BASE_AXIS[base]]) * offset  # the offset along the plane's own normal
            params = [enum("cplaneType", "CPlaneType", "OFFSET"), qlist("entities", [ids_query(self.default_plane_ids(base))]),
                      qty("offset", mm(abs(signed))), boolean("oppositeDirection", signed < 0), qty("size", PLANE_SIZE)]
            fid = self.add(feature("cPlane", name or "Plane %d" % (self.features + 1), params))
            row = self.resolve([("cplane", fid)])[0]
            if not row.get("plane"):
                raise RuntimeError("construction plane %s is not planar" % fid)
            self.planes[key] = (fid, row["ids"], row["plane"])
        return self.planes[key]

    def app_specific(self, op):
        if op.get("op") != "work_plane":
            raise NotScripted("%s: %s" % (op.get("op"), NO_APP_OP.get(op.get("op"), "not scripted for Onshape yet")))
        base, offset = parse_plane({"base": op["params"]["plane"], "offset": op["params"]["offset"]})
        if offset == 0:
            raise NotScripted("a work plane at offset 0 is the default plane itself")
        return self.construction_plane(base, offset, op.get("name"))[0]

    # --- operations ---
    def sketch(self, op):
        sketch_checks(op)
        cons = Constraints()
        base = plane_key = None
        if "on_face" in op:
            row = self.resolve([("face", op["on_face"]["face"])])[0]
            plane = row.get("plane")
            if not plane:
                raise NotScripted("sketch face is not planar")
            frame = Frame(plane["origin"], plane["x"], plane["normal"])
            plane_query = ids_query(row["ids"])
        else:
            base, offset = parse_plane(op.get("plane"))
            plane_key = op["plane"] if isinstance(op["plane"], str) else None
            if offset == 0:
                _, origin, x, normal = DEFAULT_PLANES[base]
                frame = Frame(origin, x, normal)
                plane_query = ids_query(self.default_plane_ids(base))
            else:
                _, ids, plane = self.construction_plane(base, offset)
                frame = Frame(plane["origin"], plane["x"], plane["normal"])
                plane_query = ids_query(ids)
        ents, points, edges = [], [], []
        for i, e in enumerate(op["entities"]):
            t, pre = e["type"], "e%d" % (i + 1)
            first = len(ents)
            if t in ("rect_center", "rect_2pt"):
                if t == "rect_center":
                    cx, cy = frame.local(e["c"])
                    x0, y0, x1, y1 = cx - e["w"] / 2, cy - e["h"] / 2, cx + e["w"] / 2, cy + e["h"] / 2
                else:
                    (xa, ya), (xb, yb) = frame.local(e["p1"]), frame.local(e["p2"])
                    x0, y0, x1, y1 = min(xa, xb), min(ya, yb), max(xa, xb), max(ya, yb)
                corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
                radii = [0.0] * 4
                for f in op.get("fillets") or []:
                    at = frame.local(f["at"])
                    hit = [k for k, c in enumerate(corners) if math.hypot(c[0] - at[0], c[1] - at[1]) <= TOL_MM]
                    if len(hit) == 1:
                        radii[hit[0]] = float(f["r"])
                if any(radii):
                    ents += rounded_rectangle(pre, corners, radii, cons)
                else:
                    ents += rectangle(pre, x0, y0, x1, y1, cons, op.get("dims"))
            elif t == "circle":
                ents.append(circle(pre, frame.local(e["c"]), e["r"]))
                if op.get("dims"):
                    cons.diameter(pre, 2 * e["r"])
            elif t == "line":
                ents.append(line(pre, frame.local(e["a"]), frame.local(e["b"])))
                edges.append(pre)
            elif t == "arc":
                ents.append(arc(pre, *arc_ends(e, frame)))
                edges.append(pre)
            elif t == "point":
                ents.append(point(pre, frame.local(e["p"] if "p" in e else e["c"])))
                points.append(pre)
            if e.get("construction"):
                for made in ents[first:]:
                    made["isConstruction"] = True
        if any(e["type"] == "arc" for e in op["entities"]):
            self.join_ends(ents, cons)
        axis = None
        nxt = self.next_op or {}
        if nxt.get("type") == "revolve":
            axis = self.axis_for(frame, nxt.get("axis"), op["entities"], ents)
        feat = {"btType": "BTMSketch-151", "featureType": "newSketch", "name": self.name(op, "Sketch"),
                "parameters": [qlist("sketchPlane", [plane_query])], "entities": ents, "constraints": cons.rows}
        fid = self.add(feat)
        sk = Sketch(fid, frame, base, plane_key, points, axis, edges)
        self.sketches.append(sk)
        if op.get("name"):
            self.named[op["name"]] = sk
        return fid

    @staticmethod
    def join_ends(ents, cons):
        """Coincident constraints between the ends of lines and arcs that meet, so a chain is one connected wire."""
        ends = []
        for e in ents:
            g = e.get("geometry", {})
            if e["btType"] != "BTMSketchCurveSegment-155" or e.get("isConstruction"):
                continue
            if g["btType"] == "BTCurveGeometryLine-117":
                a = (g["pntX"] * 1000.0, g["pntY"] * 1000.0)
                b = (a[0] + g["dirX"] * e["endParam"] * 1000.0, a[1] + g["dirY"] * e["endParam"] * 1000.0)
            else:
                cx, cy, r = g["xCenter"] * 1000.0, g["yCenter"] * 1000.0, g["radius"] * 1000.0
                a = (cx + r * math.cos(e["startParam"]), cy + r * math.sin(e["startParam"]))
                b = (cx + r * math.cos(e["endParam"]), cy + r * math.sin(e["endParam"]))
            ends += [(e["entityId"], e["entityId"] + ".start", a), (e["entityId"], e["entityId"] + ".end", b)]
        have = {frozenset((c["parameters"][0]["value"], c["parameters"][1]["value"])) for c in cons.rows
                if c["constraintType"] == "COINCIDENT"}
        for i, (ei, ni, pi) in enumerate(ends):
            for ej, nj, pj in ends[i + 1:]:
                if ei != ej and math.hypot(pi[0] - pj[0], pi[1] - pj[1]) <= TOL_MM and frozenset((ni, nj)) not in have:
                    cons.coincident(ni, nj)
                    have.add(frozenset((ni, nj)))

    @staticmethod
    def axis_for(frame, axis, entities, ents):
        """The construction line the revolve turns about: the recipe's own construction line on the axis, else a new one."""
        if not isinstance(axis, str) or axis.lstrip("+-") not in AXES:
            raise NotScripted("revolve axis %s is not scripted yet" % json.dumps(axis))
        d = axis_vector(axis)
        if abs(dot(d, frame.normal)) > EPS_PARALLEL:
            raise NotScripted("revolve axis %s does not lie in the sketch plane" % axis)
        o = frame.local([0.0, 0.0, 0.0])
        tip = frame.local(d)
        u = (tip[0] - o[0], tip[1] - o[1])
        for i, e in enumerate(entities):
            if e["type"] == "line" and e.get("construction"):
                a, b = frame.local(e["a"]), frame.local(e["b"])
                if all(abs(cross2((p[0] - o[0], p[1] - o[1]), u)) <= EPS_COLLINEAR for p in (a, b)):
                    return "e%d" % (i + 1)
        ents.append(axis_line(frame, axis, entities))
        return AXIS_LINE

    def region_queries(self, items):
        """The profile query of an extrude: every region of the last sketch, or the regions at the picked points."""
        first = self.named[items[0][0]] if items[0][0] is not None else self.sketches[-1]
        picks = []
        for name, pick in items:
            sk = self.named[name] if name is not None else self.sketches[-1]
            if sk is not first:
                raise NotScripted("one extrude profile takes regions of one sketch only")
            if pick is None:
                return first, [region(first.fid)]
            picks.append(("region", (sk.fid, pick)))
        ids = [i for r in self.resolve(picks) for i in r["ids"]]
        return first, [{"btType": "BTMIndividualSketchRegionQuery-140", "featureId": first.fid, "filterInnerLoops": True,
                        "deterministicIds": ids}]

    def extrude(self, op):
        items = profile_list(op)
        for name, _pick in items:
            if (name is not None and name not in self.named) or (name is None and not self.sketches):
                raise NotScripted("extrude profile %s is not scripted yet" % json.dumps(op.get("profile")))
        sk, regions = self.region_queries(items)
        extrude_checks(op, sk.base)
        extent, direction = op["extent"], op["direction"]
        kind = {"new": "NEW", "join": "ADD", "cut": "REMOVE", "intersect": "INTERSECT"}[op["op"]]
        opposite = False
        if direction in ("+", "-", "two_sides"):
            # '+' runs along the world direction the recipe states: its axis, +Z from an XY-based plane, else the face normal.
            world = axis_vector(op["axis"]) if "axis" in op else [0.0, 0.0, 1.0] if sk.base == "XY" else sk.frame.normal
            opposite = dot([(-1.0 if direction == "-" else 1.0) * c for c in world], sk.frame.normal) < 0
        bound = {"distance": "BLIND", "through_all": "THROUGH_ALL", "to_face": "UP_TO_SURFACE"}[extent]
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind),
                  qlist("entities", regions), enum("endBound", "BoundingType", bound), boolean("oppositeDirection", opposite)]
        if extent == "distance":
            params.append(qty("depth", mm(op["distance"])))
        if extent == "to_face":
            if isinstance(op.get("to_plane"), dict):
                tb, to = parse_plane(op["to_plane"])
                ids = self.default_plane_ids(tb) if to == 0 else self.construction_plane(tb, to)[1]
            else:
                ids = self.resolve([("face", op["to_face"]["face"])])[0]["ids"]
            params.append(qlist("endBoundEntityFace", [ids_query(ids)]))
        if direction == "sym":
            params.append(boolean("symmetric", True))
        if direction == "two_sides":
            params += [boolean("hasSecondDirection", True), enum("secondDirectionBound", "SecondDirectionBoundingType", "BLIND"),
                       qty("secondDirectionDepth", mm(op["distance2"]))]
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("extrude", self.name(op, "Extrude"), params))

    def revolve(self, op):
        if op.get("profile") != "last" or not self.sketches:
            raise NotScripted("revolve profile %s is not scripted yet" % json.dumps(op.get("profile")))
        angle = float(op["angle"])
        if not 0 < angle <= 360:
            raise NotScripted("revolve angle %r is not scripted yet" % angle)
        sk = self.sketches[-1]
        axis = self.resolve([("sketch_edge", (sk.fid, sk.axis or AXIS_LINE))])[0]
        kind = {"new": "NEW", "join": "ADD", "cut": "REMOVE", "intersect": "INTERSECT"}[op["op"]]
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind),
                  qlist("entities", [region(sk.fid)]), qlist("axis", [ids_query(axis["ids"])])]
        if angle == 360:
            params.append(enum("revolveType", "RevolveType", "FULL"))
        else:
            params += [enum("revolveType", "RevolveType", "ONE_DIRECTION"), qty("revolveAngle", "%r deg" % angle)]
        if op.get("direction") == "-":
            params.append(boolean("oppositeDirection", True))
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("revolve", self.name(op, "Revolve"), params))

    def hole(self, op):
        at = op["at"] if isinstance(op["at"][0], list) else [op["at"]]
        sk = self.sketch({"type": "sketch", "on_face": op["on_face"], "dims": True,
                          "entities": [{"type": "point", "p": p} for p in at]})
        names = self.sketches[-1].points
        rows = self.resolve([("sketch_points", (sk, names)), ("bodies", None)])
        for want, row in zip(at, rows[:-1]):
            got = row.get("at")
            if not got or max(abs(a - b) for a, b in zip(got, want)) > TOL_MM:
                raise RuntimeError("hole sketch point landed at %s, not %s" % (got, want))
        locations = [ids_query(r["ids"]) for r in rows[:-1]]
        style = {"simple": "SIMPLE", "counterbore": "C_BORE", "countersink": "C_SINK"}[op["hole_type"]]
        end = "THROUGH" if op.get("through_all") else "BLIND"
        # The stored form of a UI-made hole: legacy parameter names only (as Onshape stores them).
        p = [enum("style", "HoleStyle", style), enum("endStyle", "HoleEndStyle", end),
             qty("holeDiameter", mm(op["dia"]))]
        if end == "BLIND":
            p.append(qty("holeDepth", mm(op["depth"])))
        if style == "C_BORE":
            p += [qty("cBoreDiameter", mm(op["cb_dia"])), qty("cBoreDepth", mm(op["cb_depth"]))]
        if style == "C_SINK":
            p += [qty("cSinkDiameter", mm(op["cs_dia"])), qty("cSinkAngle", "%r deg" % float(op["cs_angle"]))]
        if op.get("tip") not in (None, "default", "angle") or op.get("tip_angle") not in (None, "default"):
            raise NotScripted("hole tip options are not scripted yet")
        return self.add(feature("hole", self.name(op, "Hole"), [qlist("locations", locations),
                                                                 qlist("scope", [ids_query(rows[-1]["ids"])])] + p))

    def fillet(self, op):
        if op.get("groups"):
            raise NotScripted("fillet groups are not scripted yet")
        rows = self.resolve([("edge", s["edge"]) for s in op["edges"]])
        return self.add(feature("fillet", self.name(op, "Fillet"), [
            qlist("entities", [ids_query(r["ids"]) for r in rows]), enum("filletType", "FilletType", "EDGE"),
            enum("crossSection", "FilletCrossSection", "CIRCULAR"), qty("radius", mm(op["r"])),
            boolean("tangentPropagation", False)]))

    def chamfer(self, op):
        sels = op.get("edges") or [op["edge"]]
        mode = op["mode"]
        if mode == "distance_angle":
            raise NotScripted("distance-angle chamfer reference face is not scripted yet")
        rows = self.resolve([("edge", s["edge"]) for s in sels])
        params = [qlist("entities", [ids_query(r["ids"]) for r in rows]), boolean("tangentPropagation", False)]
        if mode == "distance":
            params += [enum("chamferType", "ChamferType", "EQUAL_OFFSETS"), qty("width", mm(op["d1"]))]
        else:
            params += [enum("chamferType", "ChamferType", "TWO_OFFSETS"), qty("width1", mm(op["d1"])),
                       qty("width2", mm(op["d2"])), boolean("oppositeDirection", bool(op.get("flip")))]
        return self.add(feature("chamfer", self.name(op, "Chamfer"), params))

    def shell(self, op):
        rows = self.resolve([("face", s["face"]) for s in op["remove_faces"]])
        return self.add(feature("shell", self.name(op, "Shell"), [
            qlist("entities", [ids_query(r["ids"]) for r in rows]), qty("thickness", mm(op["thickness"])),
            boolean("oppositeDirection", op["direction"] == "outside")]))

    @staticmethod
    def body_params(op):
        kind = {"new": "NEW", "join": "ADD", "cut": "REMOVE", "intersect": "INTERSECT"}[op.get("op", "new")]
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind)]
        return params, kind

    def loft(self, op):
        sketches = [self.named[n] for n in op["profiles"]]
        params, kind = self.body_params(op)
        items = [{"btType": "BTMArrayParameterItem-1843", "parameters": [qlist("profileSubquery", [region(s.fid)])]} for s in sketches]
        params.append({"btType": "BTMParameterArray-2025", "parameterId": "profileSubqueries", "items": items})
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("loft", self.name(op, "Loft"), params))

    def sweep(self, op):
        profile, path = self.named[op["profile"]], self.named[op["path"]]
        rows = self.resolve([("sketch_edge", (path.fid, n)) for n in path.edges])
        params, kind = self.body_params(op)
        params += [qlist("profiles", [region(profile.fid)]), qlist("path", [ids_query([i for r in rows for i in r["ids"]])])]
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("sweep", self.name(op, "Sweep"), params))

    def run(self, op):
        handler = getattr(self, op["type"], None)
        if handler is None or op["type"] in ("run", "add", "name", "measure", "evaluate", "resolve"):
            raise NotScripted("%s is not scripted for Onshape yet" % op["type"])
        return handler(op)

    def measure(self):
        script = ("function(context is Context, queries is map) {\n"
                  "  const bodies = qAllModifiableSolidBodies();\n"
                  "  if (size(evaluateQuery(context, bodies)) == 0) return {'volume': 0};\n"
                  "  const bounds = evBox3d(context, {'topology': bodies, 'tight': true});\n"
                  "  return {'volume': evVolume(context, {'entities': bodies}) / (millimeter ^ 3),\n"
                  "          'min': [bounds.minCorner[0] / millimeter, bounds.minCorner[1] / millimeter, bounds.minCorner[2] / millimeter],\n"
                  "          'max': [bounds.maxCorner[0] / millimeter, bounds.maxCorner[1] / millimeter, bounds.maxCorner[2] / millimeter]};\n"
                  "}")
        result, raw = self.evaluate(script)
        return result, str(raw.get("libraryVersion", ""))


def check_expect(expect, measured):
    if not expect:
        return
    if "volume" in expect:
        v, want = measured.get("volume") or 0.0, float(expect["volume"])
        if abs(v - want) > max(VOLUME_ABS, VOLUME_REL * abs(want)):
            raise RuntimeError("volume %.4f differs from the answer key %.4f" % (v, want))
    if "bbox" in expect:
        lo, hi = expect["bbox"]
        got = list(measured.get("min") or []) + list(measured.get("max") or [])
        # A null bound in the answer key leaves that side free (P02b: a partial revolve).
        if len(got) != 6 or any(b is not None and abs(a - b) > BBOX_ABS for a, b in zip(got, list(lo) + list(hi))):
            raise RuntimeError("bounding box %s differs from the answer key %s" % (got, expect["bbox"]))


def new_output_folder(parent, base):
    parent = Path(parent)
    parent.mkdir(parents=True, exist_ok=True)
    for number in range(1, 100000):
        folder = parent / (base if number == 1 else base + "-" + str(number))
        try:
            folder.mkdir()
        except FileExistsError:
            continue
        return folder
    raise RuntimeError("No free output folder name under the output folder")


def check(design):
    if not re.fullmatch(r"[A-Za-z0-9_-]+", design["id"]):
        raise ValueError("Invalid recipe identifier")
    if design.get("not_scripted"):
        raise NotScripted(design["not_scripted"])


def fetch_bundle(dutchman, url, root, design_id):
    """Write <id>.onshape-bundle with `dutchman onshape fetch`, and <id>.step from its STEP member."""
    bundle = root / (design_id + ".onshape-bundle")
    proc = subprocess.run([dutchman, "onshape", "fetch", url, "--out", str(bundle)], capture_output=True, text=True, timeout=900)
    calls = None
    for line in proc.stdout.splitlines()[::-1]:
        try:
            calls = json.loads(line).get("calls")
            break
        except ValueError:
            continue
    if proc.returncode != 0 or not bundle.is_file():
        raise RuntimeError("dutchman onshape fetch failed: " + (proc.stderr or proc.stdout)[-300:])
    with zipfile.ZipFile(bundle) as z:
        steps = [n for n in z.namelist() if n.endswith("/export.step")]
        if len(steps) != 1:
            raise RuntimeError("bundle holds %d STEP members" % len(steps))
        (root / (design_id + ".step")).write_bytes(z.read(steps[0]))
    return [bundle.name, design_id + ".step"], calls


def run(client, output, designs=None, dutchman=None, document_name=None, document=None):
    root = new_output_folder(output, SCRIPT_NAME + "-Onshape-" + BUILDER_VERSION)
    log_path = root / "run.log"
    log_path.write_text(str(root) + "\n", encoding="utf-8")
    designs = DESIGNS if designs is None else designs
    if document:
        status, doc = client.call("GET", "/documents/" + document)
        if status != 200 or not isinstance(doc, dict):
            raise RuntimeError("reading the document failed (%s): %s" % (status, str(doc)[:300]))
        if doc.get("public") is not False:
            raise RuntimeError("document %s is public (public=%r); not adding to it" % (document, doc.get("public")))
        first = None
    else:
        status, doc = client.call("POST", "/documents", body={
            "name": document_name or ("Fixture Builder " + BUILDER_VERSION), "isPublic": False})
        if status != 200 or not isinstance(doc, dict):
            raise RuntimeError("creating the document failed (%s): %s" % (status, str(doc)[:300]))
        if doc.get("public") is not False:
            raise RuntimeError("Onshape made the new document public (public=%r); stopping before any feature is added"
                               % doc.get("public"))
        first = doc.get("defaultElementId")
    did, wid = doc["id"], doc["defaultWorkspace"]["id"]
    with log_path.open("a", encoding="utf-8") as log:
        log.write("document %s workspace %s\n" % (did, wid))
    results, trace = [], []
    for index, design in enumerate(designs):
        started, calls_before = time.monotonic(), client.calls
        row = dict(id=design["id"], app="Onshape", version="", build="", status="failed", error="", files=[],
                   output=root.name)
        try:
            check(design)
            if index == 0 and first:
                eid = first
            else:
                st, ps = client.call("POST", "/partstudios/d/%s/w/%s" % (did, wid), body={"name": design["id"]})
                if st != 200:
                    raise RuntimeError("creating the Part Studio failed (%s): %s" % (st, str(ps)[:300]))
                eid = ps["id"]
            builder = Builder(client, did, wid, eid, trace)
            ops = design["ops"]
            for i, op in enumerate(ops):
                builder.next_op = ops[i + 1] if i + 1 < len(ops) else None
                builder.run(op)
            measured, library = builder.measure()
            row.update(version="FeatureScript " + library, build=library, measured=measured, element=eid)
            check_expect(design.get("expect"), measured)
            url = "https://cad.onshape.com/documents/%s/w/%s/e/%s" % (did, wid, eid)
            if dutchman:
                files, fetch_calls = fetch_bundle(dutchman, url, root, design["id"])
                row.update(files=files, fetch_calls=fetch_calls)
            row["status"] = "ok"
        except NotScripted as exc:
            row.update(status="not_scripted", error=str(exc))
        except BudgetExceeded as exc:
            row.update(status="failed", error=str(exc))
            results.append(row)
            break
        except Exception as exc:
            row.update(status="failed", error="%s: %s" % (type(exc).__name__, exc))
        row["build_calls"] = client.calls - calls_before
        row["seconds"] = round(time.monotonic() - started, 4)
        results.append(row)
        with log_path.open("a", encoding="utf-8") as log:
            log.write("%s %s calls=%d%s\n" % (row["id"], row["status"], row["build_calls"],
                                              ": " + row["error"] if row["error"] else ""))
    (root / "results.json").write_text(json.dumps(results, indent=2), encoding="utf-8")
    (root / "trace.json").write_text(json.dumps(trace, indent=1), encoding="utf-8")
    with log_path.open("a", encoding="utf-8") as log:
        log.write("API calls: %d\nFixture Builder output folder: %s\n" % (client.calls, root))
    print("API calls: %d" % client.calls)
    print("Fixture Builder output folder: " + str(root))
    message = finish_message(results, root / "results.json")
    with log_path.open("a", encoding="utf-8") as log:
        log.write(message + "\n")
    print(message)  # a console script: no dialog and no Explorer/Finder window
    return results


def finish_message(rows, results_path):
    """The outcome and the next step, in plain words. Onshape builds in the cloud, so there is no zip: send results.json."""
    def count(status):
        return sum(1 for row in rows if row["status"] == status)
    return ("%d recipe%s: %d built, %d failed, %d not scripted (details in run.log).\n"
            "Next: send this file to Dutchy in a Discord direct message:\n%s"
            % (len(rows), "" if len(rows) == 1 else "s", count("ok"), count("failed"), count("not_scripted"), results_path))


def read_key(path):
    with open(os.path.expanduser(path)) as f:
        return f.read().strip().strip('"').strip("'")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build the fixture recipes in one new private Onshape document.")
    parser.add_argument("output", nargs="?", default=str(Path.cwd() / "onshape-fixtures"))
    parser.add_argument("--only", nargs="*", help="recipe design ids to build, e.g. P01a P04a")
    parser.add_argument("--max-calls", type=int, default=60, help="stop before spending more API calls (default 60)")
    parser.add_argument("--access-key-file", help="file holding the API access key (default: ONSHAPE_ACCESS_KEY)")
    parser.add_argument("--secret-key-file", help="file holding the API secret key (default: ONSHAPE_SECRET_KEY)")
    parser.add_argument("--dutchman", help="dutchman executable: also fetch <id>.onshape-bundle and <id>.step")
    parser.add_argument("--document", help="add the Part Studios to this existing private document id instead of a new one")
    args = parser.parse_args(argv)
    access = read_key(args.access_key_file) if args.access_key_file else os.environ.get("ONSHAPE_ACCESS_KEY")
    secret = read_key(args.secret_key_file) if args.secret_key_file else os.environ.get("ONSHAPE_SECRET_KEY")
    if not access or not secret:
        parser.error("set ONSHAPE_ACCESS_KEY and ONSHAPE_SECRET_KEY, or pass the key files")
    designs = DESIGNS if not args.only else [d for d in DESIGNS if d["id"] in set(args.only)]
    if args.only and len(designs) != len(set(args.only)):
        parser.error("unknown design id in --only")
    run(OnshapeClient(access, secret, args.max_calls), args.output, designs, args.dutchman, document=args.document)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
