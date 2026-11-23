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


# ---------- the builder ----------
class Builder:
    def __init__(self, client, did, wid, eid, log):
        self.client, self.did, self.wid, self.eid, self.log = client, did, wid, eid, log
        self.sketches = []  # feature ids of sketches, in order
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
            if kind in ("edge", "face", "plane", "sketch_points", "sketch_edge") and len(ids) != 1:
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

    # --- operations ---
    def sketch(self, op):
        cons = Constraints()
        if "on_face" in op:
            row = self.resolve([("face", op["on_face"]["face"])])[0]
            plane = row.get("plane")
            if not plane:
                raise NotScripted("sketch face is not planar")
            frame = Frame(plane["origin"], plane["x"], plane["normal"])
            plane_query = ids_query(row["ids"])
        else:
            key = op.get("plane")
            if not isinstance(key, str) or key not in DEFAULT_PLANES:
                raise NotScripted("sketch plane %s needs a construction plane feature" % json.dumps(key))
            name, origin, x, normal = DEFAULT_PLANES[key]
            frame = Frame(origin, x, normal)
            plane_query = ids_query(self.resolve([("plane", name)])[0]["ids"]) if key == "YZ" else ids_query(
                {"XY": ["JDC"], "XZ": ["JCC"]}[key])
        ents, points = [], []
        for i, e in enumerate(op["entities"]):
            t, pre = e["type"], "e%d" % (i + 1)
            if e.get("construction"):
                raise NotScripted("construction sketch entities are not scripted yet")
            if t == "rect_center":
                cx, cy = frame.local(e["c"])
                w, h = e["w"], e["h"]
                ents += rectangle(pre, cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2, cons, op.get("dims"))
            elif t == "rect_2pt":
                (x0, y0), (x1, y1) = frame.local(e["p1"]), frame.local(e["p2"])
                ents += rectangle(pre, min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1), cons, op.get("dims"))
            elif t == "circle":
                ents.append(circle(pre, frame.local(e["c"]), e["r"]))
                if op.get("dims"):
                    cons.diameter(pre, 2 * e["r"])
            elif t == "line":
                ents.append(line(pre, frame.local(e["a"]), frame.local(e["b"])))
            elif t == "point":
                ents.append(point(pre, frame.local(e["p"] if "p" in e else e["c"])))
                points.append(pre)
            else:
                raise NotScripted("sketch entity %s is not scripted yet" % t)
        nxt = self.next_op or {}
        if nxt.get("type") == "revolve":
            ents.append(axis_line(frame, nxt.get("axis"), op["entities"]))
        feat = {"btType": "BTMSketch-151", "featureType": "newSketch", "name": self.name(op, "Sketch"),
                "parameters": [qlist("sketchPlane", [plane_query])], "entities": ents, "constraints": cons.rows}
        fid = self.add(feat)
        self.sketches.append((fid, frame, points))
        return fid

    def extrude(self, op):
        if op.get("profile") != "last" or not self.sketches:
            raise NotScripted("extrude profile %s is not scripted yet" % json.dumps(op.get("profile")))
        extent, direction = op["extent"], op["direction"]
        if extent not in ("distance", "through_all") or direction not in ("+", "-", "sym") or (
                direction == "sym" and extent != "distance"):
            raise NotScripted("extrude %s %s is not scripted yet" % (extent, direction))
        kind = {"new": "NEW", "join": "ADD", "cut": "REMOVE", "intersect": "INTERSECT"}[op["op"]]
        bound = "THROUGH_ALL" if extent == "through_all" else "BLIND"
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind),
                  qlist("entities", [region(self.sketches[-1][0])]), enum("endBound", "BoundingType", bound),
                  boolean("oppositeDirection", direction == "-")]
        if extent == "distance":
            params.append(qty("depth", mm(op["distance"])))
        if direction == "sym":
            params.append(boolean("symmetric", True))
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("extrude", self.name(op, "Extrude"), params))

    def revolve(self, op):
        if op.get("profile") != "last" or not self.sketches:
            raise NotScripted("revolve profile %s is not scripted yet" % json.dumps(op.get("profile")))
        angle = float(op["angle"])
        if not 0 < angle <= 360:
            raise NotScripted("revolve angle %r is not scripted yet" % angle)
        fid = self.sketches[-1][0]
        axis = self.resolve([("sketch_edge", (fid, AXIS_LINE))])[0]
        kind = {"new": "NEW", "join": "ADD", "cut": "REMOVE", "intersect": "INTERSECT"}[op["op"]]
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind),
                  qlist("entities", [region(fid)]), qlist("axis", [ids_query(axis["ids"])])]
        if angle == 360:
            params.append(enum("revolveType", "RevolveType", "FULL"))
        else:
            params += [enum("revolveType", "RevolveType", "ONE_DIRECTION"), qty("revolveAngle", "%r deg" % angle)]
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("revolve", self.name(op, "Revolve"), params))

    def hole(self, op):
        at = op["at"] if isinstance(op["at"][0], list) else [op["at"]]
        sk = self.sketch({"type": "sketch", "on_face": op["on_face"], "dims": True,
                          "entities": [{"type": "point", "p": p} for p in at]})
        _, _, names = self.sketches[-1]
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

    def run(self, op):
        handler = getattr(self, op["type"], None)
        if handler is None or op["type"] == "run":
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
