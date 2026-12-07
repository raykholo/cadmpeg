# Onshape Fixture Builder runtime. The generator prepends BUILDER_VERSION, SCRIPT_NAME and DESIGNS.
# It builds each design as native Onshape features (sketch, extrude, revolve, hole, fillet, chamfer) in ONE new
# private document, through the Onshape REST API with the user's own API keys. Selections are resolved
# by one FeatureScript evaluation before the feature that needs them and are posted as deterministic IDs,
# as the Onshape UI stores them. Every API call is counted; --max-calls stops the run before the budget.
import argparse
import base64
import getpass
import hashlib
import hmac
import http.client
import json
import math
import ntpath
import os
import re
import secrets
import socket
import subprocess
import sys
import time
import traceback
import urllib.parse
import zipfile
import zlib
from email.utils import formatdate
from io import BytesIO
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

# ---------- drawings ----------
# Every value below is a field of the Onshape drawing API as read from Onshape's public sample code; the first live
# sitting confirms each one (builders/docs/onshape.md lists what to look at).
DRAWING_CREATE = {"views": "zero", "standard": "ISO", "units": "MILLIMETER", "size": "A4", "projection": "FIRST_ANGLE",
                  "titleblock": True, "border": True}
MODIFY_FORMAT = "2021-01-01"
# A modify or a translation is polled at once, then after 1 s, 2 s, 4 s, ... at most 15 s apart, for at most POLL_WAIT_SECONDS.
POLL_FIRST_SECONDS = 1.0
POLL_MAX_SECONDS = 15.0
POLL_WAIT_SECONDS = 180.0


def poll_delays():
    """The sleeps between two polls: 1, 2, 4, 8, 15, 15, ... until their sum reaches POLL_WAIT_SECONDS."""
    delays, waited, delay = [], 0.0, POLL_FIRST_SECONDS
    while waited < POLL_WAIT_SECONDS:
        step = min(delay, POLL_MAX_SECONDS, POLL_WAIT_SECONDS - waited)
        delays.append(step)
        waited += step
        delay *= 2
    return tuple(delays)


POLL_DELAYS = poll_delays()
MAX_POLLS = len(POLL_DELAYS) + 1  # the poll at once and one after each sleep
# The most API calls one drawing design can spend, the budget it needs before it starts: the largest fixed call count of
# D13a to D18a in the mock when the views list does not name the views (D16a: 41 calls, with the extra DRAWING_JSON
# export that reads them; 38 without the export), each of its 8 polled
# requests (4 modifies, 4 exports) polled MAX_POLLS - 1 = 15 more times, plus the 2 calls that delete the drawing and its
# Part Studio when it fails at the last step: 41 + 8 * 15 + 2 = 163. A test recomputes this from the mock.
DRAWING_CALL_RESERVE = 167
LEFTOVERS_NAME = "leftovers.json"  # beside the run folders: elements a stopped run could not delete
SLEEP = time.sleep  # replaced by a test
# Positions are in sheet inches on A4 landscape (11.69 x 8.27). First angle: the Right view stands left of the Front view and
# the Top view below it. They hold a part up to 60 mm at 1:1 without touching: the title block sits below y = 1.6 on the right.
SHEET_INCHES = (11.69, 8.27)
VIEW_POSITION = {"base": (4.2, 5.4), "right": (1.5, 5.4), "top": (4.2, 2.9), "iso": (8.4, 2.9), "section": (8.4, 5.9)}
INCH_M = 0.0254
# A model point (x, y, z) in mm is seen in each orthographic view at (u, v) meters: front (x, z), top (x, y), right (y, z).
# The sign of each axis is a convention the sitting confirms (Top: back up; Right: seen from +x, so +y runs right).
VIEW_AXES = {"front": ((0, 1), (2, 1)), "top": ((0, 1), (1, 1)), "right": ((1, 1), (2, 1))}  # view -> ((axis, sign) of u, of v)
SNAP_TOL_M = 1e-6  # a model point and the edge point it lands on agree to this (meters)
DIM_TOL_MM = 1e-6  # a dimension's two points are the recipe's distance apart (mm)
MEASURE_TOL_MM = 1e-3  # the measured value Onshape reports for a dimension
DIM_TEXT_OFFSET_M = 0.012  # the dimension text stands this far (view meters) from the part, outside it
ERROR_STATE_FAIL = 3  # errorState value of a view or an annotation that is in error


CREATE_CONFIRM = ("views", "standard", "units", "size", "projection")  # create fields the first sitting confirms
MODIFY_CONFIRM = {  # modify fields the first sitting confirms, named in a refusal
    "Add views": "views viewType orientation scale reference parentView position logicalId",
    "Add section": "sectionType attachmentPoints parentViewId position",
    "Label section": "labelDefinition",
    "Add dimensions": "pointToPointDimension point1 point2 formatting textPosition"}


def poll_until_done(fetch, what):
    """Call fetch (a status dict) at once, then after each of POLL_DELAYS, until requestState is not ACTIVE."""
    for index in range(MAX_POLLS):
        status = fetch()
        if status.get("requestState") != "ACTIVE":
            return status
        if index < len(POLL_DELAYS):
            SLEEP(POLL_DELAYS[index])
    raise RuntimeError("timed out waiting for %s: still active after %d polls over %d s" % (what, MAX_POLLS, POLL_WAIT_SECONDS))


class NotScripted(Exception):
    pass


class BudgetExceeded(Exception):
    pass


class Throttled(Exception):
    """Onshape answered 429 (or sent Retry-After): the whole run stops; it is never slept through or retried."""


class Skipped(Exception):
    pass


def scrub_ids(text):
    """results.json leaves the machine: a document, element or request id (a run of 20 or more letters and digits) is written as <id>."""
    return re.sub(r"[0-9A-Za-z]{20,}", "<id>", text)


def throttle_error(method, path, status, retry_after):
    path = scrub_ids(path.split("?", 1)[0])
    return Throttled("Onshape throttled %s %s (status %s, Retry-After %s); stopping this run" % (method, path, status, retry_after))


# ---------- transport ----------
class OnshapeClient:
    """HMAC-signed REST client. Keys are read once and never printed or written."""

    def __init__(self, access, secret, max_calls):
        self._access, self._secret = access, secret
        self.max_calls = max_calls
        self.calls = 0

    def call(self, method, path, query=None, body=None, raw=False):
        """One signed request. Returns (status, parsed JSON or text); raw=True returns (status, bytes) of a file download."""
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
                       "Content-Type": "application/json",
                       "Accept": "application/octet-stream" if raw else "application/json;charset=UTF-8; qs=0.09"}
            conn = http.client.HTTPSConnection(host, timeout=180)
            conn.request(method, full + ("?" + q if q else ""), body=data, headers=headers)
            resp = conn.getresponse()
            payload = resp.read()
            self.calls += 1
            retry_after = resp.getheader("Retry-After")
            if resp.status == 429 or retry_after:
                raise throttle_error(method, path, resp.status, retry_after)
            if resp.status in (301, 302, 307, 308):
                loc = urllib.parse.urlparse(resp.getheader("Location"))
                host, full, q = loc.netloc, loc.path, loc.query
                continue
            if raw:
                if self._access.encode() in payload or self._secret.encode() in payload:
                    raise RuntimeError("response contained credential material")
                return resp.status, payload
            text = payload.decode("utf-8", "replace")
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


def query_string(expression):
    # Onshape stores a feature's query as the statement "query=<expression>;".
    return {"btType": "BTMIndividualQuery-138", "queryString": "query=%s;" % expression}


def query_expression(query):
    """The expression of a query_string() query."""
    text = query["queryString"]
    return text[len("query="):-1] if text.startswith("query=") and text.endswith(";") else text


def ids_query(ids):
    if ids and all(isinstance(i, dict) and "queryString" in i for i in ids):
        if len(ids) == 1:
            return dict(ids[0])
        return query_string("qUnion([" + ", ".join(query_expression(i) for i in ids) + "])")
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


def fit_spline(eid, pts, closed):
    """A fit-point (interpolated) spline through sketch points in mm. A closed one is periodic AND ends on its first
    point: posted periodic with the points left open, Onshape regenerates the sketch with no region and the extrude
    of it fails. An open one goes through the points as given."""
    pts = [tuple(p[:2]) for p in pts]
    if closed and math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1]) > TOL_MM:
        pts.append(pts[0])
    return {"btType": "BTMSketchCurve-4", "entityId": eid,
            "geometry": {"btType": "BTCurveGeometryInterpolatedSpline-116",
                         "interpolationPoints": [c / 1000.0 for p in pts for c in p], "isPeriodic": closed}}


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
    """(start, end, center) in sketch mm of the counter-clockwise arc a recipe arc entity states.

    A recipe arc is a, b and either a point it passes through or its center c (the minor arc then). Onshape
    stores an arc counter-clockwise about its center, so a clockwise recipe arc swaps its ends."""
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
        raise ValueError("arc ends are not on one circle about the center")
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
        """A LENGTH dimension: a number in mm, or an expression string such as "#plate_w"."""
        self.add("LENGTH", [string("localFirst", a), enum("direction", "DimensionDirection", "MINIMUM"),
                            qty("length", value if isinstance(value, str) else mm(value)),
                            enum("alignment", "DimensionAlignment", "ALIGNED")])

    def diameter(self, a, value):
        self.add("DIAMETER", [string("localFirst", a), qty("length", mm(value))])


def rectangle(prefix, x0, y0, x1, y1, cons, dims, width=None, height=None):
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
        cons.length(prefix + ".bottom", width if width else abs(x1 - x0))
        cons.length(prefix + ".left", height if height else abs(y1 - y0))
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


def sketch_origin(plane):
    """Where a sketch on a face puts its origin: the world origin projected onto the face plane, not the point evPlane
    reports (a planar face's evPlane origin is a point on the face, near its center)."""
    n = plane["normal"]
    length = math.sqrt(dot(n, n))
    n = [c / length for c in n]
    d = dot(plane["origin"], n)
    return [c * d for c in n]


AXES = {"X": (1, 0, 0), "Y": (0, 1, 0), "Z": (0, 0, 1)}


PLANE_IDS = {"XY": ["JDC"], "XZ": ["JCC"]}  # deterministic ids of the default planes; Right is read once per run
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


SPIRAL_CHORD_MM = 0.01  # mm: the largest distance a flat-spiral fit point segment may leave the true spiral
SPIRAL_PER_TURN = 128  # fit points per turn to start from; doubled until the chord bound holds


def spiral_point(origin, u, v, r0, pitch, t):
    """The point of an Archimedean spiral at angle t (rad): radius r0 + pitch * t / 2pi, from u toward v."""
    r = r0 + pitch * t / (2.0 * math.pi)
    return [origin[i] + r * (math.cos(t) * u[i] + math.sin(t) * v[i]) for i in range(3)]


def chord_deviation(f, t0, t1, pts, samples=8):
    """The largest distance from the curve f between consecutive fit points to the chord joining them (a sampled sagitta)."""
    worst, n = 0.0, len(pts) - 1
    for i in range(n):
        a, b = pts[i], pts[i + 1]
        ab = sub(b, a)
        length = math.sqrt(dot(ab, ab))
        for k in range(1, samples):
            q = sub(f(t0 + (t1 - t0) * (i + k / float(samples)) / n), a)
            c = cross(q, ab)
            worst = max(worst, math.sqrt(dot(c, c)) / length)
    return worst


def flat_spiral(center, params):
    """The fit points of the flat spiral an Inventor Coil of size type Spiral sweeps the profile along.

    The spiral lies in the plane through the profile center square to the axis. It starts at the profile center, at the
    center's distance r0 from the axis, and grows by the pitch each revolution (Archimedean, r = r0 + pitch * t / 2pi),
    winding right-handed about the axis ("default" rotation; "opposite_default" winds the other way). The fit points sample
    it evenly in angle, SPIRAL_PER_TURN a turn, doubled until every chord stays within SPIRAL_CHORD_MM of the spiral.
    Returns (points in world mm, the recipe plane spec, the chord bound)."""
    name = params["axis"].lstrip("+-")
    w = list(AXES[name])
    rel = dot(center, w)
    origin = [c * rel for c in w]
    u = sub(center, origin)
    r0 = math.sqrt(dot(u, u))
    if r0 <= TOL_MM:
        raise NotScripted("the coil profile center lies on the coil axis, so a flat spiral has no start radius")
    u = [c / r0 for c in u]
    hand = -1.0 if params.get("rotation") == "opposite_default" else 1.0
    v = [hand * c for c in cross(w, u)]
    turns, pitch = float(params["revolutions"]), float(params["pitch"])
    t1 = 2.0 * math.pi * turns
    f = lambda t: spiral_point(origin, u, v, r0, pitch, t)
    n = max(4, int(math.ceil(SPIRAL_PER_TURN * turns)))
    while True:
        pts = [f(t1 * i / n) for i in range(n + 1)]
        pts[0] = list(center)
        bound = chord_deviation(f, 0.0, t1, pts)
        if bound < SPIRAL_CHORD_MM:
            break
        n *= 2
    base = AXIS_BASE[name]
    return pts, (base if abs(rel) <= TOL_MM else {"base": base, "offset": rel}), bound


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
            lines.append("  { var ids = []; for (var e in evaluateQuery(context, qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.EDGE), %s * millimeter))) {"
                         % fs_vec(through))
            lines.append("      const p = evDistance(context, {'side0': e, 'side1': %s * millimeter}).sides[0].parameter;" % fs_vec(through))
            lines.append("      const t = evEdgeTangentLine(context, {'edge': e, 'parameter': p}).direction;")
            lines.append("      if (abs(dot(t, %s)) > 1 - %r) ids = append(ids, transientQueriesToStrings(e)); }" % (fs_vec(dvec), EPS_PARALLEL))
            lines.append("    out = append(out, {'ids': ids}); }")
        elif kind == "face":
            contains = sel["contains"]
            nvec = axis_vector(sel["normal"]) if isinstance(sel["normal"], str) else sel["normal"]
            lines.append("  { var ids = []; var plane = undefined; for (var f in evaluateQuery(context, qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.FACE), %s * millimeter))) {"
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
        elif kind == "vertex":
            lines.append("  { var ids = []; for (var v in evaluateQuery(context, qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.VERTEX), %s * millimeter))) "
                         "ids = append(ids, transientQueriesToStrings(v)); out = append(out, {'ids': ids}); }" % fs_vec(sel))
        elif kind == "created":
            fid, entity = sel
            lines.append("  out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, qCreatedBy(makeId(%s), EntityType.%s)))});"
                         % (json.dumps(fid), entity))
        elif kind == "circle_axis":
            origin, direction = sel
            lines.append("  { var ids = []; for (var e in evaluateQuery(context, qGeometry(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.EDGE), GeometryType.CIRCLE))) {")
            lines.append("      const c = evCurveDefinition(context, {'edge': e});")
            lines.append("      if (norm(cross(c.coordSystem.zAxis, %s)) < %r && norm(cross(c.coordSystem.origin - %s * millimeter, %s)) < %r * meter) ids = append(ids, transientQueriesToStrings(e)); }"
                         % (fs_vec(direction), EPS_PARALLEL, fs_vec(origin), fs_vec(direction), EPS_COLLINEAR / 1000.0))
            lines.append("    out = append(out, {'ids': ids}); }")
        elif kind == "probe":
            # The area of a face and the length of an edge, before and after a feature that trims them.
            face, edge = sel
            lines.append("  { var ids = []; var area = 0 * meter ^ 2; var length = 0 * meter; for (var f in evaluateQuery(context, qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.FACE), %s * millimeter))) {"
                         % fs_vec(face))
            lines.append("      ids = append(ids, transientQueriesToStrings(f)); area = evArea(context, {'entities': f}); }")
            lines.append("    var edges = []; for (var e in evaluateQuery(context, qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.EDGE), %s * millimeter))) { length = evLength(context, {'entities': e}); edges = append(edges, transientQueriesToStrings(e)); }"
                         % fs_vec(edge))
            lines.append("    out = append(out, {'ids': ids, 'edges': edges, 'area': area / (millimeter ^ 2), 'length': length / millimeter}); }")
        elif kind == "origin":
            lines.append("  out = append(out, {'ids': transientQueriesToStrings(evaluateQuery(context, qOrigin(EntityType.VERTEX)))});")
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
def has_fit_spline(feat):
    """Whether a posted sketch feature holds an interpolated (fit-point) spline."""
    return feat.get("featureType") == "newSketch" and any(
        str((e.get("geometry") or {}).get("btType", "")).startswith("BTCurveGeometryInterpolatedSpline")
        for e in feat.get("entities") or [])


SKETCH_ENTITIES = frozenset(("rect_center", "rect_2pt", "circle", "line", "point", "arc", "interpolated_spline"))
BASE_AXIS = {"XY": "Z", "XZ": "Y", "YZ": "X"}  # the world axis a recipe measures a plane offset along
AXIS_BASE = {"X": "YZ", "Y": "XZ", "Z": "XY"}
PLANE_AXIS = BASE_AXIS  # the normal axis of a default plane
NO_APP_OP = {
    "appearance": "an appearance is object metadata set through the part metadata endpoint, not a Part Studio feature (the "
                  "feature specs list none)",
}
SHEET_ACTIONS = ("base_flange", "flange", "hem", "corner_round", "flat_pattern")
NO_SHEET = {}


# Appearance is metadata, not a feature. The property id is Onshape's built-in Appearance property.
APPEARANCE_PROPERTY = "57f3fb8efa3416c06701d60c"
APPEARANCE_COLORS = {"red": {"red": 255, "green": 0, "blue": 0},
                     "blue": {"red": 0, "green": 0, "blue": 255},
                     "green": {"red": 0, "green": 255, "blue": 0}}


FACE_APPEARANCE_LIMIT = ("this builder sets appearance through the part metadata endpoint, which addresses parts only "
                         "(iden p/pi); it writes no face appearance")


def appearance_checks(params):
    target = params.get("target")
    if params.get("color") not in APPEARANCE_COLORS:
        raise NotScripted("appearance color is not scripted")
    if isinstance(target, dict) and "face" in target:
        raise NotScripted("face appearance: " + FACE_APPEARANCE_LIMIT)
    if target != "part":
        raise NotScripted("appearance target must be a part")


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
    entities = op["entities"]
    if "project" in op and (not entities or any(e["type"] != "line" for e in entities)):
        raise NotScripted("a projected edge is scripted only as the closing line of an open chain of lines")
    if op.get("fillets") and any(e["type"] not in ("rect_center", "rect_2pt") for e in entities):
        raise NotScripted("sketch fillets are scripted for rectangle corners only")
    for e in entities:
        if e["type"] not in SKETCH_ENTITIES:
            raise NotScripted("sketch entity %s is not scripted for Onshape yet" % e["type"])
        if e["type"] == "arc" and not ("through" in e or "c" in e):
            raise NotScripted("sketch arc states neither a through point nor a center")
        if e.get("construction") and e["type"] in ("rect_center", "rect_2pt", "point"):
            raise NotScripted("construction %s is not scripted for Onshape yet" % e["type"])


def extrude_checks(op, base):
    """`base` is the base plane of the profile sketch: None for a sketch on a face."""
    extent, direction = op["extent"], op["direction"]
    if extent not in ("distance", "through_all", "to_face", "between", "up_to_next") or direction not in ("+", "-", "sym", "two_sides") or (
            direction == "sym" and extent != "distance") or (direction == "two_sides" and (
                extent != "distance" or not isinstance(op.get("distance2"), (int, float)))) or (
            extent in ("to_face", "between") and direction not in ("+", "-")):
        raise NotScripted("extrude %s %s is not scripted for Onshape yet" % (extent, direction))
    if extent == "to_face" and not (isinstance(op.get("to_plane"), dict) or (op.get("to_face") or {}).get("face")):
        raise NotScripted("extrude to a face states neither a plane nor a face")
    if extent == "between" and not (isinstance(op.get("from_plane"), dict) and isinstance(op.get("to_plane"), dict)):
        raise NotScripted("extrude between planes states no two planes")
    if op.get("surface") and (op["op"] != "new" or direction != "sym"):
        raise NotScripted("a surface extrude is scripted as a new symmetric surface only")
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


def sketch3d_planes(entities):
    """The sketch plane (a plane spec) that holds each line of a 3D path, found among the planes at constant z, y or x."""
    out = []
    for e in entities:
        if e["type"] != "line":
            raise NotScripted("a 3D sketch is scripted as lines only")
        for i, axis in ((2, "Z"), (1, "Y"), (0, "X")):
            if abs(e["a"][i] - e["b"][i]) <= TOL_MM:
                value = float(e["a"][i])
                out.append(AXIS_BASE[axis] if abs(value) <= TOL_MM else {"base": AXIS_BASE[axis], "offset": value})
                break
        else:
            raise NotScripted("a 3D path line lies in no plane of constant x, y or z")
    return out


def expression(text, variables):
    """A recipe expression with each named variable written as Onshape's #name."""
    return re.sub(r"[A-Za-z_]\w*", lambda m: "#" + m.group(0) if m.group(0) in variables else m.group(0), text)


def parse_scale(text):
    """'1:2' -> (1, 2): the scale's numerator and denominator."""
    match = re.fullmatch(r"(\d+):(\d+)", str(text))
    if not match or int(match[1]) == 0 or int(match[2]) == 0:
        raise NotScripted("drawing scale %s is not scripted" % json.dumps(text))
    return int(match[1]), int(match[2])


def drawing_checks(op):
    """Raise NotScripted for a drawing the runtime does not make. The model's own operations are analyzed with the model."""
    if not isinstance(op.get("model"), str):
        raise NotScripted("a drawing needs the model recipe it shows")
    if (op.get("standard"), op.get("units"), op.get("sheet"), op.get("orientation")) != ("ISO", "mm", "A4", "landscape"):
        raise NotScripted("only an ISO, mm, A4 landscape drawing is scripted for Onshape")
    for key in ("sheets", "parts_list", "balloons", "centerlines"):
        if op.get(key):
            raise NotScripted("drawing %s is not scripted for Onshape yet" % key)
    title = op.get("title_block")
    if not isinstance(title, dict) or not title.get("title") or not title.get("designer"):
        raise NotScripted("a drawing title block needs a title and a designer")
    views = op.get("views") or []
    shape = [(v.get("type"), v.get("orientation")) for v in views[:3]]
    if shape != [("base", "Front"), ("projected", "Right"), ("projected", "Top")]:
        raise NotScripted("drawing views other than Front, Right and Top (and an iso and a section) are not scripted")
    for view in views[3:]:
        if view.get("type") not in ("iso", "section"):
            raise NotScripted("drawing view type %s is not scripted for Onshape yet" % view.get("type"))
        if view["type"] == "iso":
            parse_scale(view.get("scale"))
        elif (view.get("line") or {}).get("direction") != "vertical" or not isinstance((view.get("line") or {}).get("x"), (int, float)):
            raise NotScripted("only a vertical section line at a model x is scripted")
    parse_scale(views[0].get("scale"))
    if len([v for v in views if v["type"] == "section"]) > 1 or len([v for v in views if v["type"] == "iso"]) > 1:
        raise NotScripted("one iso view and one section view at most are scripted")
    for dim in op.get("dimensions") or []:
        points = dim.get("between")
        if dim.get("type") != "linear" or not isinstance(dim.get("value"), (int, float)) or not points or len(points) != 2:
            raise NotScripted("only linear dimensions between two model points are scripted")
    if not (op.get("export") or {}).get("pdf") or (op.get("export") or {}).get("format") != "DXF":
        raise NotScripted("a drawing is exported as a PDF and a DXF")


# Bend relief sizes are posted as ratios to the sheet thickness. Ranges: onshape/std/sheetMetalStart.fs, library 3132
# (min and max in builders/tests/onshape_featurespecs.json). The runtime does not read that cache.
BEND_RELIEF_SCALE_RANGES = {"defaultBendReliefDepthScale": (1.0, 5.0), "defaultBendReliefScale": (0.0625, 2.0)}


def base_flange_rule(app, following):
    """The relief rule of a base flange: its own, with the keys the next flange states (its first bends use them)."""
    rule = dict(app)
    if following.get("type") == "sheetmetal" and following.get("action") == "flange":
        for key in ("corner_relief", "corner_relief_size", "corner_gap", "bend_relief", "bend_relief_width", "bend_relief_depth"):
            if key in following["app"]:
                rule[key] = following["app"][key]
    return rule


def bend_relief_scales(rule, thickness):
    """The defaultBendReliefDepthScale and defaultBendReliefScale expressions: each stated relief size over the thickness,
    or Onshape's default when the recipe states no size. Raises NotScripted when a ratio is outside Onshape's range."""
    out = []
    for pid, size, default in (("defaultBendReliefDepthScale", rule.get("bend_relief_depth"), "2.0"),
                               ("defaultBendReliefScale", rule.get("bend_relief_width"), "1.0625")):
        if not isinstance(size, (int, float)):
            out.append(default)
            continue
        ratio = float(size) / thickness
        low, high = BEND_RELIEF_SCALE_RANGES[pid]
        if not low <= ratio <= high:
            raise NotScripted("Onshape sheetMetalStart %s accepts %r to %r times the sheet thickness (library 3132); the recipe needs %r"
                              % (pid, low, high, ratio))
        out.append(repr(ratio))
    return out


def analyse(ops, components=None):
    """Raise NotScripted for the first operation the builder does not script. Mirrors Builder.
    `components` maps a recipe id to its part design (ops, expect); an assembly design is analyzed with them."""
    if any(op.get("type") == "assembly" for op in ops):
        return analyse_assembly(ops, components or {})
    sketches, named, features, variables = [], {}, set(), set()
    sheet = False
    for index, op in enumerate(ops):
        t = op["type"]
        if op.get("name"):
            features.add(op["name"])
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
            if op.get("surface") and not sk["edges"]:
                raise NotScripted("a surface extrude needs sketch lines to extrude")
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
            if op.get("intermediate_points"):
                raise NotScripted("a variable fillet with radius points between its ends (pointOnEdgeSettings) is not scripted")
        elif t == "chamfer":
            if op["mode"] == "distance_angle" and not (op.get("ref_face") or {}).get("face"):
                raise NotScripted("distance-angle chamfer states no reference face")
        elif t == "shell":
            if op.get("direction") not in ("inside", "outside") or not op.get("remove_faces"):
                raise NotScripted("shell without removed faces or a direction is not scripted for Onshape yet")
        elif t == "loft":
            names = op.get("profiles") or []
            if len(names) < 2 or any(n not in named for n in names):
                raise NotScripted("loft profiles %s are not scripted for Onshape yet" % json.dumps(names))
        elif t == "sweep":
            path = named.get(op.get("path"))
            if op.get("profile") not in named or path is None or not path["edges"]:
                raise NotScripted("sweep profile and path are not scripted for Onshape yet")
        elif t == "pattern_rect":
            if op.get("feature") not in features or any(op.get(k) and op[k].get("axis") not in AXIS_BASE for k in ("dir1", "dir2")):
                raise NotScripted("pattern_rect: the patterned feature or its direction axis is not scripted for Onshape yet")
        elif t == "pattern_circ":
            if op.get("feature") not in features or op.get("axis") not in AXIS_BASE:
                raise NotScripted("pattern_circ: the patterned feature or its axis is not scripted for Onshape yet")
        elif t == "app_specific":
            kind, params = op.get("op"), op.get("params") or {}
            if kind == "work_plane":
                if parse_plane({"base": params["plane"], "offset": params["offset"]})[1] == 0:
                    raise NotScripted("a work plane at offset 0 is the default plane itself")
            elif kind == "parameter":
                if params.get("units") != "mm":
                    raise NotScripted("a variable in units other than mm is not scripted for Onshape yet")
                variables.add(params["name"])
            elif kind == "mirror":
                if any(n not in features for n in params["features"]):
                    raise NotScripted("mirror: the mirrored features are not scripted for Onshape yet")
                parse_plane(params["plane"])
            elif kind == "split":
                if params.get("method") not in ("solid", "trim", "face"):
                    raise NotScripted("split method %s is not scripted for Onshape yet" % params.get("method"))
                if params.get("method") == "trim" and params.get("remove") not in ("+X", "-X", "+Y", "-Y", "+Z", "-Z"):
                    raise NotScripted("split trim states no side to remove")
            elif kind == "sketch3d":
                for i, plane in enumerate(sketch3d_planes(params["entities"])):
                    parse_plane(plane)
                sk = {"base": None, "plane": None, "edges": list(params["entities"])}
                named[params["name"]] = sk
            elif kind == "interpolation_spline_sketch":
                base, offset = parse_plane(params["plane"])
                sketches.append({"base": base, "plane": params["plane"], "edges": []})
            elif kind == "appearance":
                appearance_checks(params)
            elif kind == "coil":
                if params.get("size_type") not in ("pitch_revolution", "revolution_height", "pitch_height", "spiral"):
                    raise NotScripted("coil size type %s is not scripted for Onshape yet" % params.get("size_type"))
                if params.get("size_type") == "spiral" and (not isinstance(params.get("axis"), str) or params.get("direction") != "+"):
                    # The cached helix feature spec has no flat mode (PathType TURNS/PITCH/TURNS_PITCH, EndType
                    # HEIGHT/END_POINT), so the builder draws the spiral as a fit-point spline about a world axis.
                    raise NotScripted("the builder draws a flat spiral coil only about a world axis in its default direction")
                if params.get("taper") or params.get("ends") != "default" or not sketches:
                    raise NotScripted("a tapered coil or coil ends are not scripted for Onshape yet")
                axis = params.get("axis")
                if not (isinstance(axis, str) and axis.lstrip("+-") in AXIS_BASE) and not isinstance(axis, dict):
                    raise NotScripted("coil axis %s is not scripted" % json.dumps(axis))
            else:
                raise NotScripted("%s: %s" % (kind, NO_APP_OP.get(kind, "not scripted for Onshape yet")))
        elif t == "sheetmetal":
            action = op.get("action")
            if action not in SHEET_ACTIONS:
                raise NotScripted("sheetmetal %s: %s" % (action, NO_SHEET.get(action, "not scripted for Onshape yet")))
            app = op["app"]
            if action == "base_flange":
                if not sketches or app.get("direction") not in ("+Z", "-Z") or app.get("bend_relief") != "default":
                    raise NotScripted("sheet metal base flange states a direction or bend relief that is not scripted")
                if app.get("corner_relief") not in ("round", "square", "none", None):
                    raise NotScripted("sheet metal corner relief %s is not scripted" % app.get("corner_relief"))
                bend_relief_scales(base_flange_rule(app, ops[index + 1] if index + 1 < len(ops) else {}), app["thickness"])
                sheet = app
            elif not sheet:
                raise NotScripted("sheet metal %s without a sheet metal model is not scripted" % action)
            elif action == "flange":
                if any(key in app and app[key] != sheet.get(key) for key in
                       ("corner_relief", "corner_relief_size", "corner_gap", "bend_relief", "bend_relief_width", "bend_relief_depth")) and any(
                        prior.get("action") == "flange" for prior in ops[:ops.index(op)]):
                    raise NotScripted("a later flange needs a local relief override")
                if app.get("bend_transition"):
                    raise NotScripted("Onshape cached sheetMetalFlange and sheetMetalStart specs expose no bend-transition parameter; flangeAlignment (INNER, OUTER, MIDDLE, BEND) controls alignment, not Arc/Straight Line transition")
                if app.get("width_type") and (app["width_type"] not in ("width", "offset") or
                        len(app["edges"]) != 1 or app["edges"][0]["edge"].get("dir") != "X"):
                    raise NotScripted("Onshape partial flange currently requires one X-directed edge; sheetMetalFlange firstBoundingEntity/secondBoundingEntity use explicit YZ planes")
                extra = sorted(set(app) - {"edges", "height", "angle", "direction", "height_datum", "bend_position", "bend_radius",
                                           "bend_relief", "bend_relief_width", "bend_relief_depth", "corner_relief", "corner_relief_size", "corner_gap", "width_type", "width", "offset", "offset1", "offset2", "from_corner"})
                if extra:
                    raise NotScripted("sheet metal flange option %s (a part-width flange or a bend relief size) is not scripted: "
                                      "its partial-flange bound and relief parameters are not fixed by the recipe" % extra[0])
                flange_distance(app, sheet["thickness"])  # refuses a height datum the builder does not convert
                if app.get("bend_position") not in ("default", "alternative_default_record_option"):
                    raise NotScripted("sheetMetalFlange flangeAlignment requires INNER, OUTER, MIDDLE or BEND; "
                                      "this recipe bend position has no exact mapping")
                if app.get("direction") not in ("+Z", "-Z"):
                    raise NotScripted("sheetMetalFlange oppositeDirection reverses the bend; only +/-Z recipe directions are mapped")
                if app.get("bend_relief") not in (None, "default", "round", "straight") or app.get("corner_relief") not in (None, "round", "square", "tear"):
                    raise NotScripted("a flange corner or bend relief that differs from the model's rule needs a Corner or Bend relief "
                                      "feature whose query cannot be fixed offline")
                if app.get("bend_radius") not in (None, sheet.get("bend_radius")):
                    raise NotScripted("a flange bend radius that differs from the model's is not scripted")
            elif action == "flat_pattern":
                if app.get("save_state") != "folded":
                    raise NotScripted("flat pattern must be saved folded")
            elif action == "hem":
                if app.get("hem_type") == "double":
                    raise NotScripted("Onshape sheetMetalHem SMHemType has only STRAIGHT, ROLLED and TEAR_DROP; no double hem; recipe leaves both lengths and gaps default and supplies no geometric answer key establishing equivalence of two consecutive hems")
                if app.get("hem_type") not in ("single", "teardrop", "rolled") or app.get("direction") not in ("-Y", "+Y", "-X", "+X"):
                    raise NotScripted("sheet metal hem type or direction is not scripted")
        elif t == "drawing":
            if len(ops) != 1:
                raise NotScripted("a drawing is the only operation of its design")
            drawing_checks(op)
        else:
            raise NotScripted("%s is not scripted for Onshape yet" % t)


def static_reason(ops, components=None):
    """Why a design's operations are outside what the runtime builds, or '' when they are inside."""
    try:
        analyse(ops, components)
    except NotScripted as exc:
        return str(exc)
    return ""


class Sketch:
    """A sketch the builder has added: its feature id, frame, base plane and the edges a sweep can follow."""

    def __init__(self, fid, frame, base, plane, points, axis, edges):
        self.fid, self.frame, self.base, self.plane = fid, frame, base, plane
        self.points, self.axis, self.edges = points, axis, edges


def count(pid, n):
    return {"btType": "BTMParameterQuantity-147", "parameterId": pid, "isInteger": True, "value": float(n), "expression": str(int(n))}


def feature_list(pid, ids):
    return {"btType": "BTMParameterFeatureList-1749", "parameterId": pid, "featureIds": list(ids)}


def array(pid, rows):
    """An array parameter: each row is the list of parameters of one item."""
    return {"btType": "BTMParameterArray-2025", "parameterId": pid,
            "items": [{"btType": "BTMArrayParameterItem-1843", "parameters": r} for r in rows]}


# ---------- the builder ----------
def flange_distance(app, thickness):
    """The BLIND distance sheetMetalFlange is posted with for a recipe flange height.

    The builder's BLIND distance is measured along the flange from the outer
    virtual sharp: the corner where the base's outer face (z 0 for a sheet
    thickened up) meets the flange's outer face (S02a: 20 gives a top at z 20).
    The recipes' alternative height datum (S02d) measures the same height from
    the inner virtual sharp instead, the corner of the two inner faces. With
    the base's inner face at the thickness t and the flange turned by the bend
    angle a, the inner sharp lies t along the flange's inward normal plus
    t*tan(a/2) along the flange from the outer one, so the outer-sharp distance
    is height + t*tan(a/2) (90 degrees: height + t). Virtual sharps do not
    depend on the bend radius. The conversion assumes material inside, which
    the builder posts as flangeAlignment OUTER, so a moved bend position is
    refused with it."""
    height = float(app["height"])
    datum = app.get("height_datum", "default")
    if datum == "default":
        return height
    if datum != "alternative_default_record_option":
        raise NotScripted("sheetMetalFlange spec (library 3132) has no height measurement datum and the builder "
                          "converts only the inner-face datum into its BLIND distance; height datum %s is not mapped"
                          % json.dumps(datum))
    if app.get("bend_position", "default") != "default":
        raise NotScripted("the builder converts the inner-face height datum into a BLIND distance for material inside "
                          "(flangeAlignment OUTER) only; the sheetMetalFlange spec (library 3132) has no height "
                          "measurement datum to combine it with a moved bend position")
    angle = float(app.get("angle", 90))
    if not 0 < angle < 180:
        raise NotScripted("the inner-face height datum conversion needs a bend angle between 0 and 180 degrees, not %g" % angle)
    return round(height + float(thickness) * math.tan(math.radians(angle) / 2.0), 6)


class Builder:
    def __init__(self, client, did, wid, eid, log):
        self.client, self.did, self.wid, self.eid, self.log = client, did, wid, eid, log
        self.sketches = []  # Sketch, in order
        self.named = {}  # recipe sketch name -> Sketch (a 3D path: a list of Sketch)
        self.feature_ids = {}  # recipe op name -> feature id
        self.op_types = {}  # recipe op name -> its op type
        self.variables = set()  # names of Variable features
        self.planes = {}  # (base, offset) -> (feature id, ids, plane) of a construction plane
        self.next_op = None  # the op after the one running; a sketch draws a revolve's axis line
        self.sheet = None  # the sheet metal base flange, once made
        self.measured = None  # the last measurement, valid until a feature is added or removed
        self.features = 0
        self.evaluations = {}  # valid only until the next Part Studio mutation

    @property
    def base(self):
        if getattr(self, "version_id", None):
            return "/partstudios/d/%s/v/%s/e/%s" % (self.did, self.version_id, self.eid)
        return "/partstudios/d/%s/w/%s/e/%s" % (self.did, self.wid, self.eid)

    def evaluate(self, script):
        if script in self.evaluations:
            # Callers may annotate selector rows; never expose the cached object.
            return json.loads(json.dumps(self.evaluations[script]))
        status, out = self.client.call("POST", self.base + "/featurescript", body={"script": script, "queries": {}})
        if status != 200 or not isinstance(out, dict):
            raise RuntimeError("FeatureScript evaluation failed (%s): %s" % (status, str(out)[:300]))
        if out.get("notices"):
            raise RuntimeError("FeatureScript evaluation notices: " + json.dumps(out["notices"])[:300])
        result = (plain(out.get("result")), out)
        self.evaluations[script] = json.loads(json.dumps(result))
        return result

    def rest(self, endpoint, query=None):
        key = (endpoint, json.dumps(query, sort_keys=True))
        if key not in self.evaluations:
            status, out = self.client.call("GET", self.base + "/" + endpoint, query=query)
            if status != 200 or not isinstance(out, dict):
                raise RuntimeError("%s failed (%s): %s" % (endpoint, status, str(out)[:300]))
            self.evaluations[key] = out
        return json.loads(json.dumps(self.evaluations[key]))

    def geometry_selector(self, kind, sel):
        # These queries are evaluated by the consuming feature in its own context.
        # Keep sketch entity names and picked-region predicates intact.
        if kind == "sketch_edge":
            fid, name = sel
            return {"ids": [query_string("sketchEntityQuery(makeId(%s), EntityType.EDGE, %s)" %
                                        (json.dumps(fid), json.dumps(name)))]}
        if kind == "region":
            fid, at = sel
            return {"ids": [query_string("qContainsPoint(qSketchRegion(makeId(%s)), %s * millimeter)" %
                                        (json.dumps(fid), fs_vec(at)))]}
        if kind == "created":
            fid, entity = sel
            return {"ids": [query_string("qCreatedBy(makeId(%s), EntityType.%s)" %
                                        (json.dumps(fid), entity))]}
        if kind == "bodies":
            return {"ids": [b["id"] for b in self.rest("bodydetails", {"includeGeometricData": True})["bodies"]
                            if b.get("type") == "SOLID"]}
        if kind == "face":
            bodies = self.rest("bodydetails", {"includeGeometricData": True})["bodies"]
            faces = [(f, b) for b in bodies if b.get("type") == "SOLID" for f in b.get("faces", [])]
            def vec(v):
                return [v[c] for c in "xyz"] if isinstance(v, dict) else v
            ids, plane = [], None
            for face, body in faces:
                surface = face.get("surface", {})
                # A nonplanar surface may also contain the requested point.
                if surface.get("type") != "PLANE":
                    return None
                normal = surface.get("directionOrientedWithFace")
                origin = surface.get("origin")
                if normal is None or origin is None or not face.get("loops"):
                    return None
                normal, origin = vec(normal), [v * 1000 for v in vec(origin)]
                want = axis_vector(sel["normal"]) if isinstance(sel["normal"], str) else sel["normal"]
                point = sel["contains"]
                if dot(normal, want) <= 1 - EPS_PARALLEL or abs(dot(normal, [a-b for a,b in zip(point, origin)])) > TOL_MM:
                    continue
                axes = sorted(range(3), key=lambda i: abs(normal[i]))[:2]
                x, y = [point[i] for i in axes]
                inside, boundary = False, False
                edges = {e["id"]: e for e in body.get("edges", [])}
                for loop in face["loops"]:
                    for coedge in loop.get("coedges", []):
                        edge = edges.get(coedge["edgeId"], {})
                        if edge.get("curve", {}).get("type") != "LINE":
                            return None
                        g = edge.get("geometry", {})
                        if not all(k in g for k in ("startPoint", "endPoint")):
                            return None
                        a, b = [[v * 1000 for v in vec(g[k])] for k in ("startPoint", "endPoint")]
                        ax, ay = [a[i] for i in axes]
                        bx, by = [b[i] for i in axes]
                        dx, dy = bx-ax, by-ay
                        length2 = dx*dx + dy*dy
                        t = max(0, min(1, ((x-ax)*dx+(y-ay)*dy)/length2)) if length2 else 0
                        boundary |= math.hypot(x-ax-t*dx, y-ay-t*dy) <= TOL_MM
                        if (ay > y) != (by > y) and x < ax + (y-ay)*dx/dy:
                            inside = not inside
                if inside or boundary:
                    ids.append(face["id"])
                    xaxis = cross(normal, [1, 0, 0] if abs(normal[0]) < .9 else [0, 1, 0])
                    length = math.sqrt(dot(xaxis, xaxis))
                    plane = {"origin": origin, "normal": normal, "x": [v / length for v in xaxis]}
            return {"ids": ids, "plane": plane} if faces else None
        if kind not in ("edge", "vertex", "circle_axis"):
            return None
        bodies = self.rest("bodydetails", {"includeGeometricData": True})["bodies"]
        entities = [e for b in bodies if b.get("type") == "SOLID"
                    for e in b.get("vertices" if kind == "vertex" else "edges", [])]
        # Unknown curves require the kernel's exact point/tangent test.
        if kind == "edge" and any(e.get("curve", {}).get("type") != "LINE" for e in entities):
            return None
        if not entities:
            return None
        def vec(v):
            return [v[c] for c in "xyz"] if isinstance(v, dict) else v
        ids = []
        for e in entities:
            if kind == "vertex":
                hit = math.dist([v * 1000 for v in vec(e["point"])], sel) <= TOL_MM
            elif kind == "edge":
                g = e["geometry"]
                a, b = ([v * 1000 for v in vec(g[k])] for k in ("startPoint", "endPoint"))
                delta = [y - x for x, y in zip(a, b)]
                length = math.sqrt(dot(delta, delta))
                if length <= TOL_MM:
                    continue
                unit = [v / length for v in delta]
                offset = [p - x for p, x in zip(sel["through"], a)]
                t = dot(offset, unit)
                d = sel.get("dir") or sel.get("tangent")
                d = axis_vector(d) if isinstance(d, str) else d
                hit = (-TOL_MM <= t <= length + TOL_MM and
                       math.dist(offset, [t * v for v in unit]) <= TOL_MM and
                       abs(dot(unit, d)) > 1 - EPS_PARALLEL)
            else:
                c = e.get("curve", {})
                if c.get("type") != "CIRCLE":
                    continue
                origin, direction = sel
                if not (c.get("normal") or c.get("zAxis") or c.get("direction")) or not c.get("origin"):
                    return None
                normal = vec(c.get("normal") or c.get("zAxis") or c.get("direction"))
                offset = [v * 1000 - p for v, p in zip(vec(c["origin"]), origin)]
                hit = (math.sqrt(dot(cross(normal, direction), cross(normal, direction))) < EPS_PARALLEL and
                       math.sqrt(dot(cross(offset, direction), cross(offset, direction))) < EPS_COLLINEAR)
            if hit:
                ids.append(e["id"])
        return {"ids": ids}

    def resolve(self, selectors):
        rows = [self.geometry_selector(kind, sel) for kind, sel in selectors]
        pending = [s for s, row in zip(selectors, rows) if row is None]
        if pending:
            fallback, _ = self.evaluate(selector_script(pending))
            it = iter(fallback)
            rows = [next(it) if row is None else row for row in rows]
        if not isinstance(rows, list) or len(rows) != len(selectors):
            raise RuntimeError("selector evaluation returned %r" % (rows,))
        for (kind, sel), row in zip(selectors, rows):
            ids = row.get("ids") or []
            if kind in ("edge", "face", "plane", "cplane", "region", "vertex", "sketch_points", "sketch_edge", "origin") and len(ids) != 1:
                raise RuntimeError("%s selector %s matched %d entities" % (kind, json.dumps(sel), len(ids)))
        return rows

    @staticmethod
    def regeneration_detail(out):
        # Public OpenAPI: POST featureState and GET featureStates both use
        # BTFeatureState-1688 (only featureStatus and inactive). Neither that
        # schema nor BTMSketch-151/entities/constraints declares notices or
        # solve status. Preserve extra state fields returned by the server,
        # including messages not described by that schema.
        detail = {k: v for k, v in (out.get("featureState") or {}).items()
                  if k not in ("btType", "featureStatus")}

        def diagnostics(value):
            if isinstance(value, dict):
                result = {}
                for key, item in value.items():
                    if any(word in key.lower() for word in ("message", "notice", "status", "error", "warning")):
                        result[key] = item
                    else:
                        nested = diagnostics(item)
                        if nested:
                            result[key] = nested
                if result and "entityId" in value:
                    result["entityId"] = value["entityId"]
                return result
            if isinstance(value, list):
                return [part for item in value if (part := diagnostics(item))]
            return None

        extra = diagnostics({k: v for k, v in out.items() if k != "featureState"})
        if extra:
            detail["response"] = extra
        return json.dumps(detail, ensure_ascii=False)[:400] if detail else ""

    def add(self, feat):
        self.evaluations.clear()
        self.measured = None
        status, out = self.client.call("POST", self.base + "/features", body={"feature": feat})
        if isinstance(status, int) and status >= 500:
            # an internal error of Onshape: keep what was posted for the trace, then try once more
            self.log.append({"element": self.eid, "feature": feat.get("name"), "status": "HTTP %s" % status, "posted": feat,
                             "response": out if isinstance(out, (dict, str)) else None})
            status, out = self.client.call("POST", self.base + "/features", body={"feature": feat})
        if status != 200 or not isinstance(out, dict):
            raise RuntimeError("adding %s failed (%s): %s" % (feat.get("name"), status, str(out)[:500]))
        state = (out.get("featureState") or {}).get("featureStatus")
        detail = self.regeneration_detail(out)
        self.log.append({"element": self.eid, "feature": feat.get("name"), "status": state,
                         "detail": detail, "state": out.get("featureState"), "response": out.get("feature")})
        # INFO is a notice, not a failure; WARNING and ERROR are failures. A feature that must change the model checks its result.
        # A sketch that holds a fit-point spline can regenerate with WARNING over REST; the
        # following features and the answer-key check judge its geometry.
        if state == "WARNING" and has_fit_spline(feat):
            self.log[-1]["accepted"] = "fit-point spline sketch WARNING"
        elif state not in ("OK", "INFO", None):
            raise RuntimeError("%s regenerated with status %s%s" % (feat.get("name"), state, " " + detail if detail else ""))
        self.features += 1
        self.measured = None
        return out["feature"]["featureId"]

    def remove(self, fid):
        self.evaluations.clear()
        self.measured = None
        status, out = self.client.call("DELETE", self.base + "/features/featureid/" + fid)
        if status != 200:
            raise RuntimeError("deleting feature %s failed (%s): %s" % (fid, status, str(out)[:300]))
        self.features -= 1
        self.measured = None

    def name(self, op, default):
        return op.get("name") or "%s %d" % (default, self.features + 1)

    def expr(self, text):
        return expression(text, self.variables)

    # --- planes ---
    def default_plane_ids(self, base):
        known = self.client.__dict__.setdefault("plane_ids", dict(PLANE_IDS))  # shared by every Part Studio of the run
        if base not in known:
            known[base] = self.resolve([("plane", DEFAULT_PLANES[base][0])])[0]["ids"]
        return known[base]

    def plane_spec(self, spec):
        """(feature id or None, ids, plane dict or None) of a recipe plane: a default plane or an offset construction plane."""
        base, offset = parse_plane(spec)
        if offset == 0:
            return None, self.default_plane_ids(base), None
        return self.construction_plane(base, offset)

    def construction_plane(self, base, offset, name=None):
        """The plane `offset` mm from a default plane along the world axis the recipe measures it, as a cPlane feature."""
        key = (base, float(offset))
        if key not in self.planes:
            normal = DEFAULT_PLANES[base][3]
            signed = dot(normal, AXES[BASE_AXIS[base]]) * offset  # the offset along the plane's own normal
            params = [enum("cplaneType", "CPlaneType", "OFFSET"), qlist("entities", [ids_query(self.default_plane_ids(base))]),
                      qty("offset", mm(abs(signed))), boolean("oppositeDirection", signed < 0)]
            fid = self.add(feature("cPlane", name or "Plane %d" % (self.features + 1), params))
            row = self.resolve([("cplane", fid)])[0]
            if not row.get("plane"):
                raise RuntimeError("construction plane %s is not planar" % fid)
            self.planes[key] = (fid, row["ids"], row["plane"])
        return self.planes[key]

    # --- app-specific operations ---
    def app_specific(self, op):
        kind, params = op.get("op"), op.get("params") or {}
        handler = getattr(self, "app_" + str(kind), None)
        if handler is None:
            raise NotScripted("%s: %s" % (kind, NO_APP_OP.get(kind, "not scripted for Onshape yet")))
        return handler(op, params)

    def app_interpolation_spline_sketch(self, op, params):
        return self.sketch({"type": "sketch", "plane": params["plane"],
                            "entities": [{"type": "interpolated_spline",
                                          "points": params["points"], "closed": params.get("closed", False)}],
                            "name": self.name(op, "Spline sketch"), "dims": False})

    def app_appearance(self, op, params):
        appearance_checks(params)
        appearance = {"color": dict(APPEARANCE_COLORS[params["color"]]), "opacity": 255}
        target = params["target"]
        ids = self.resolve([("bodies", None)])[0]["ids"]
        if len(ids) != 1:
            raise RuntimeError("part appearance requires exactly one body, found %d" % len(ids))
        path = "/metadata/d/%s/w/%s/e/%s/p/%s" % (self.did, self.wid, self.eid, ids[0])
        body = {"properties": [{"propertyId": APPEARANCE_PROPERTY, "value": appearance}]}
        status, out = self.client.call("POST", path, body=body)
        if status != 200:
            raise RuntimeError("setting appearance failed (%s): %s" % (status, str(out)[:300]))
        self.log.append({"element": self.eid, "appearance": params["color"], "target": target,
                         "status": "OK"})
        return None

    def app_work_plane(self, op, params):
        base, offset = parse_plane({"base": params["plane"], "offset": params["offset"]})
        if offset == 0:
            raise NotScripted("a work plane at offset 0 is the default plane itself")
        return self.construction_plane(base, offset, op.get("name"))[0]

    def app_parameter(self, op, params):
        self.variables.add(params["name"])
        return self.add(feature("assignVariable", self.name(op, "Variable"), [
            enum("variableType", "VariableType", "LENGTH"), string("name", params["name"]),
            qty("lengthValue", self.expr(params["value_expression"]) if params.get("value_expression") else mm(params["value"]))]))

    def app_mirror(self, op, params):
        ids = [self.feature_ids[n] for n in params["features"]]
        return self.add(feature("mirror", self.name(op, "Mirror"), [
            enum("patternType", "MirrorType", "FEATURE"), feature_list("instanceFunction", ids),
            qlist("mirrorPlane", [ids_query(self.plane_spec(params["plane"])[1])])]))

    def app_sketch3d(self, op, params):
        planes = sketch3d_planes(params["entities"])
        made = []
        for i, (e, plane) in enumerate(zip(params["entities"], planes)):
            self.sketch({"type": "sketch", "plane": plane, "entities": [e], "dims": False,
                         "name": "%s %d" % (params["name"], i + 1)})
            made.append(self.sketches[-1])
        self.named[params["name"]] = made
        return made[-1].fid

    def app_split(self, op, params):
        method = params["method"]
        bodies = self.resolve([("bodies", None)])[0]["ids"]
        normal = None
        tool = params.get("tool")
        if tool == "surface":
            tool_ids = self.resolve([("created", (self.feature_ids["surface"], "BODY"))])[0]["ids"]
        else:
            _, tool_ids, plane = self.plane_spec(tool)
            normal = plane["normal"] if plane else DEFAULT_PLANES[parse_plane(tool)[0]][3]
        if method == "face":
            faces = self.resolve([("face", f["face"]) for f in params["faces"]])
            p = [enum("splitType", "SplitType", "FACE"), qlist("faceTargets", [ids_query(r["ids"]) for r in faces]),
                 qlist("faceTools", [ids_query(tool_ids)])]
        else:
            p = [enum("splitType", "SplitType", "PART"), qlist("targets", [ids_query(bodies)]), qlist("tool", [ids_query(tool_ids)])]
            if method == "trim":
                if normal is None:
                    raise NotScripted("a trim by a surface has no plane normal to keep a side by")
                removed = axis_vector(params["remove"])
                p += [boolean("keepBothSides", False), boolean("keepFront", dot([-c for c in removed], normal) > 0)]
        before = len(bodies)
        fid = self.add(feature("splitPart", self.name(op, "Split"), p))
        if method == "solid" and len(self.resolve([("bodies", None)])[0]["ids"]) <= before:
            raise RuntimeError("Split regenerated but left %d bodies; the recipe splits a body in two" % before)
        return fid

    def app_coil(self, op, params):
        sk = self.sketches[-1]
        kind = params["size_type"]
        if kind == "spiral":
            return self.coil_spiral(op, params, sk)
        rows = self.resolve([("sketch_edge", (sk.fid, sk.axis)), ("sketch_points", (sk.fid, ["coil_start"]))])
        helix = [enum("axisType", "AxisType", "AXIS"), qlist("axis", [ids_query(rows[0]["ids"])]),
                 enum("startType", "StartType", "START_POINT"), qlist("startPoint", [ids_query(rows[1]["ids"])]),
                 enum("pathType", "PathType", {"pitch_revolution": "TURNS_PITCH", "revolution_height": "TURNS", "pitch_height": "PITCH"}[kind]),
                 boolean("oppositeDirection", params.get("direction") == "-"),
                 enum("handedness", "Direction", "CCW" if params.get("rotation") == "opposite_default" else "CW")]
        if kind != "pitch_height":
            helix.append(qty("revolutions", str(params["revolutions"])))
        if kind != "revolution_height":
            helix.append(qty("helicalPitch", mm(params["pitch"])))
        if kind != "pitch_revolution":
            helix += [enum("endType", "EndType", "HEIGHT"), qty("height", mm(params["height"]))]
        hid = self.add(feature("helix", self.name(op, "Helix"), helix))
        path = self.resolve([("created", (hid, "EDGE"))])[0]["ids"]
        return self.add(feature("sweep", "Coil sweep %d" % (self.features + 1), [
            enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", "NEW"),
            qlist("profiles", [region(sk.fid)]), qlist("path", [ids_query(path)])]))

    def coil_spiral(self, op, params, sk):
        """A flat spiral coil: the cached helix spec has no flat path mode, so the spiral is a fit-point spline sketched on
        the plane through the profile center square to the axis (flat_spiral), and the profile is swept along it."""
        if len(sk.circles) != 1:
            raise NotScripted("a flat spiral coil profile is scripted as one circle")
        pts, plane, bound = flat_spiral(sk.circles[0], params)
        nxt, self.next_op = self.next_op, None  # the spiral sketch draws no revolve or coil axis of its own
        try:
            path_sk = self.sketch({"type": "sketch", "plane": plane, "dims": False,
                                   "name": "Spiral sketch %d" % (self.features + 1),
                                   "entities": [{"type": "interpolated_spline", "points": pts}]})
        finally:
            self.next_op = nxt
        self.sketches.pop()  # a later feature's "last sketch" is still the profile's
        self.log[-1].update({"spiral_fit_points": len(pts), "chord_deviation_mm": round(bound, 6)})
        path = self.resolve([("sketch_edge", (path_sk, "e1"))])[0]["ids"]
        return self.add(feature("sweep", "Coil sweep %d" % (self.features + 1), [
            enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", "NEW"),
            qlist("profiles", [region(sk.fid)]), qlist("path", [ids_query(path)])]))

    # --- sketches ---
    def sketch(self, op):
        sketch_checks(op)
        cons = Constraints()
        base = plane_key = None
        if "on_face" in op:
            row = self.resolve([("face", op["on_face"]["face"])])[0]
            plane = row.get("plane")
            if not plane:
                raise NotScripted("sketch face is not planar")
            frame = Frame(sketch_origin(plane), plane["x"], plane["normal"])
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
                width = self.expr(op["width_expression"]) if op.get("width_expression") else None
                if any(radii):
                    ents += rounded_rectangle(pre, corners, radii, cons)
                else:
                    ents += rectangle(pre, x0, y0, x1, y1, cons, op.get("dims"), width, self.expr(op["height_expression"]) if op.get("height_expression") else None)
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
            elif t == "interpolated_spline":
                ents.append(fit_spline(pre, [frame.local(p) for p in e["points"]], bool(e.get("closed"))))
                edges.append(pre)
            elif t == "point":
                ents.append(point(pre, frame.local(e["p"] if "p" in e else e["c"])))
                points.append(pre)
            if e.get("construction"):
                for made in ents[first:]:
                    made["isConstruction"] = True
        if "project" in op:
            # The chain is closed by the face edge it was projected from: draw that closing line.
            ents.append(line("closing", frame.local(op["entities"][-1]["b"]), frame.local(op["entities"][0]["a"])))
            edges.append("closing")
        if any(e["type"] == "arc" for e in op["entities"]) or "project" in op:
            self.join_ends(ents, cons)
        axis = None
        nxt = self.next_op or {}
        if nxt.get("type") == "revolve":
            axis = self.axis_for(frame, nxt.get("axis"), op["entities"], ents)
        elif nxt.get("type") == "app_specific" and nxt.get("op") == "coil" and nxt["params"].get("size_type") != "spiral":
            # A flat spiral needs neither: its path is a spline sketch of its own (app_coil).
            axis = self.coil_axis(frame, nxt["params"], op["entities"], ents)
            circles = [e for e in op["entities"] if e["type"] == "circle"]
            ents.append(point("coil_start", frame.local(circles[0]["c"])))
            points.append("coil_start")
        feat = {"btType": "BTMSketch-151", "featureType": "newSketch", "name": self.name(op, "Sketch"),
                "parameters": [qlist("sketchPlane", [plane_query])], "entities": ents, "constraints": cons.rows}
        fid = self.add(feat)
        sk = Sketch(fid, frame, base, plane_key, points, axis, edges)
        sk.circles = [list(e["c"]) for e in op["entities"] if e["type"] == "circle"]  # world centers, for a flat spiral coil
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

    @staticmethod
    def coil_axis(frame, params, entities, ents):
        """The line a coil winds about: the recipe's construction line, or a new construction line on a world axis."""
        axis = params["axis"]
        if isinstance(axis, str):
            return Builder.axis_for(frame, axis, entities, ents)
        a, b = axis["line"]
        for i, e in enumerate(entities):
            if e["type"] == "line" and e.get("construction") and max(abs(x - y) for x, y in zip(e["a"] + e["b"], list(a) + list(b))) <= TOL_MM:
                return "e%d" % (i + 1)
        raise NotScripted("the coil axis line is not a construction line of the sketch")

    # --- features ---
    def region_queries(self, items):
        """The profile query of an extrude: every region of the last sketch, or the faces of the regions at the picked points."""
        first = self.named[items[0][0]] if items[0][0] is not None else self.sketches[-1]
        picks = []
        for name, pick in items:
            sk = self.named[name] if name is not None else self.sketches[-1]
            if sk is not first:
                raise NotScripted("one extrude profile takes regions of one sketch only")
            if pick is None:
                return first, [region(first.fid)]
            picks.append(("region", (sk.fid, pick)))
        # Preserve each picked-point predicate in the consuming feature. A plain
        # sketch-region query would select every region and lose the pick.
        ids = [i for r in self.resolve(picks) for i in r["ids"]]
        return first, [ids_query(ids)]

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
        depth = None
        if extent == "distance":
            depth = qty("depth", self.expr(op["distance_expression"]) if op.get("distance_expression") else mm(op["distance"]))
        if op.get("surface"):
            edges = self.resolve([("sketch_edge", (sk.fid, n)) for n in sk.edges])
            params = [enum("bodyType", "ExtendedToolBodyType", "SURFACE"), enum("surfaceOperationType", "NewSurfaceOperationType", "NEW"),
                      qlist("surfaceEntities", [ids_query([i for r in edges for i in r["ids"]])]),
                      enum("endBound", "BoundingType", "BLIND"), boolean("oppositeDirection", opposite), depth,
                      boolean("symmetric", True)]
            return self.add(feature("extrude", self.name(op, "Extrude"), params))
        bound = {"distance": "BLIND", "through_all": "THROUGH_ALL", "to_face": "UP_TO_SURFACE", "between": "UP_TO_SURFACE", "up_to_next": "UP_TO_NEXT"}[extent]
        params = [enum("bodyType", "ExtendedToolBodyType", "SOLID"), enum("operationType", "NewBodyOperationType", kind),
                  qlist("entities", regions), enum("endBound", "BoundingType", bound), boolean("oppositeDirection", opposite)]
        if depth:
            params.append(depth)
        if extent in ("to_face", "between"):
            if isinstance(op.get("to_plane"), dict):
                ids = self.plane_spec(op["to_plane"])[1]
            else:
                ids = self.resolve([("face", op["to_face"]["face"])])[0]["ids"]
            params.append(qlist("endBoundEntityFace", [ids_query(ids)]))
        if extent == "between":
            params += [boolean("startOffset", True), enum("startOffsetBound", "StartOffsetType", "ENTITY"),
                       qlist("startOffsetEntity", [ids_query(self.plane_spec(op["from_plane"])[1])])]
        if direction == "sym":
            params.append(boolean("symmetric", True))
        if direction == "two_sides":
            params += [boolean("hasSecondDirection", True), enum("secondDirectionBound", "BoundingType", "BLIND"),
                       qty("secondDirectionDepth", mm(op["distance2"]))]
        if op.get("taper"):
            # Onshape uses a positive draft magnitude; pull=true narrows away from the sketch.
            # Recipe taper is negative for inward draft, positive for outward draft.
            params += [boolean("hasDraft", True), qty("draftAngle", "%r deg" % abs(float(op["taper"]))),
                       boolean("draftPullDirection", float(op["taper"]) < 0)]
        if kind != "NEW":
            scope = op.get("body_scope")
            params.append(boolean("defaultScope", scope != "second"))
            if scope == "second":
                ids = self.resolve([("created", (self.feature_ids["second"], "BODY"))])[0]["ids"]
                if len(ids) != 1:
                    raise RuntimeError("Cut scope must identify exactly one body")
                params.append(qlist("booleanScope", [ids_query(ids)]))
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
        # std revolve.fs: fullRevolve (default true); a partial turn is endBound BLIND with an angle.
        if angle == 360:
            params.append(boolean("fullRevolve", True))
        else:
            params += [boolean("fullRevolve", False), enum("endBound", "RevolveBoundingType", "BLIND"),
                       qty("angle", "%r deg" % angle)]
        if op.get("direction") == "-":
            params.append(boolean("oppositeDirection", True))
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("revolve", self.name(op, "Revolve"), params))

    def hole(self, op):
        tapped = any(k in op for k in ("thread_standard", "thread_size", "tapped_depth"))
        if tapped and (op.get("thread_standard") != "ISO" or op.get("thread_size") != "M6x1"
                       or op.get("hole_type") != "simple" or op.get("through_all")
                       or not 0 < op.get("tapped_depth", 0) <= op.get("depth", 0)
                       or op.get("dia") != 6):
            raise NotScripted("tapped holes require ISO M6x1, simple blind diameter 6, and 0 < tapped_depth <= depth")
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
        if tapped:
            # hole.fs V2 simple ISO table: exact labels, including pitch and fit.
            p = [boolean("isV2", True), enum("holeVersion", "HoleVersion", "LEGACY"),
                 enum("unitsSystem", "UnitsSystem", "METRIC"),
                 enum("styleV2", "HoleStyle", "SIMPLE"), enum("endStyleV2", "HoleEndStyleV2", "BLIND"),
                 enum("threadStandard", "ThreadStandard", "ISO"),
                 {"btType": "BTMParameterLookupTablePath-1419", "parameterId": "isoHoleTableEx",
                  "value": {"holeType": "Tapped", "type": "Straight tap", "size": "M6",
                            "pitch": "1.00 mm (Coarse)", "fit": "None"}},
                 qty("holeDiameterV2", mm(op["dia"])), qty("tapDrillDiameterV2", "5.0 mm"),
                 qty("holeDepth", mm(op["depth"])), boolean("showTappedDepth", True),
                 qty("tappedDepth", mm(op["tapped_depth"]))]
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
            boolean("tangentPropagation", op.get("tangent_propagation", False))]))

    def fillet_variable(self, op):
        if op.get("intermediate_points"):
            raise NotScripted("a variable fillet with radius points between its ends is not scripted yet")
        edge, start, end = self.resolve([("edge", op["edge"]["edge"]), ("vertex", op["r_start"]["at"]), ("vertex", op["r_end"]["at"])])
        # fillet.fs declares variableMagnitude with isReal(FILLET_RHO_BOUNDS), even though
        # it is hidden for CIRCULAR. Never send a length in this dimensionless field.
        items = [[qlist("vertex", [ids_query(v["ids"])]), qty("vertexRadius", mm(r["r"])), boolean("vertexFlipAsymmetric", False),
                  qty("vertexOtherRadius", mm(r["r"])), qty("variableMagnitude", "0.5"), qty("variableRho", "0.5")]
                 for v, r in ((start, op["r_start"]), (end, op["r_end"]))]
        # fillet.fs shows isVariable, vertexSettings and smoothTransition only when blendControlType is RADIUS, and opFillet
        # requires smoothTransition once isVariable is set: all three are posted, with the UI's empty pointOnEdgeSettings.
        # The edge radius is checked for every RADIUS fillet, variable or not (without it the feature regenerates with
        # an error); the vertex radii set the fillet, and the start radius stands in for the UI's default.
        return self.add(feature("fillet", self.name(op, "Fillet"), [
            qlist("entities", [ids_query(edge["ids"])]), enum("filletType", "FilletType", "EDGE"),
            enum("blendControlType", "BlendControlType", "RADIUS"), enum("crossSection", "FilletCrossSection", "CIRCULAR"),
            qty("radius", mm(op["r_start"]["r"])), boolean("isVariable", True), array("vertexSettings", items), array("pointOnEdgeSettings", []),
            boolean("smoothTransition", False), boolean("tangentPropagation", False)]))

    def chamfer(self, op):
        sels = op.get("edges") or [op["edge"]]
        mode = op["mode"]
        if mode == "distance_angle":
            return self.chamfer_distance_angle(op)
        rows = self.resolve([("edge", s["edge"]) for s in sels])
        params = [qlist("entities", [ids_query(r["ids"]) for r in rows]), boolean("tangentPropagation", False)]
        if mode == "distance":
            params += [enum("chamferType", "ChamferType", "EQUAL_OFFSETS"), qty("width", mm(op["d1"]))]
        else:
            params += [enum("chamferType", "ChamferType", "TWO_OFFSETS"), qty("width1", mm(op["d1"])),
                       qty("width2", mm(op["d2"])), boolean("oppositeDirection", bool(op.get("flip")))]
        return self.add(feature("chamfer", self.name(op, "Chamfer"), params))

    def chamfer_distance_angle(self, op):
        """Offset-and-angle chamfer. Onshape names no reference face, so the face that carries the distance is found by
        measuring the reference face before and after, and the chamfer is rebuilt flipped when it ran along the other face."""
        sel = op["edge"]["edge"]
        face = op["ref_face"]["face"]
        before = self.resolve([("probe", (face["contains"], sel["through"]))])[0]
        if len(before.get("edges") or []) != 1:
            raise RuntimeError("chamfer edge %s matched %d entities" % (json.dumps(sel), len(before.get("edges") or [])))
        edge = {"ids": before["edges"]}
        along_ref = op["d1"] if not op.get("flip") else op["d1"] * math.tan(math.radians(float(op["angle"])))
        for flipped in (bool(op.get("flip")), not op.get("flip")):
            fid = self.add(feature("chamfer", self.name(op, "Chamfer"), [
                qlist("entities", [ids_query(edge["ids"])]), boolean("tangentPropagation", False),
                enum("chamferType", "ChamferType", "OFFSET_ANGLE"), qty("width", mm(op["d1"])),
                qty("angle", "%r deg" % float(op["angle"])), boolean("oppositeDirection", flipped)]))
            after = self.resolve([("probe", (face["contains"], sel["through"]))])[0]
            if abs((before["area"] - after["area"]) - before["length"] * along_ref) <= max(1e-3, 1e-4 * before["area"]):
                return fid
            self.remove(fid)
        raise RuntimeError("neither direction of the offset-and-angle chamfer trims the reference face by %.4f mm" % along_ref)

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
        params.append(array("sheetProfilesArray", [[qlist("sheetProfileEntities", [region(s.fid)])] for s in sketches]))
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("loft", self.name(op, "Loft"), params))

    def sweep(self, op):
        profile, path = self.named[op["profile"]], self.named[op["path"]]
        rows = self.resolve([("sketch_edge", (p.fid, n)) for p in (path if isinstance(path, list) else [path]) for n in p.edges])
        params, kind = self.body_params(op)
        params += [qlist("profiles", [region(profile.fid)]), qlist("path", [ids_query([i for r in rows for i in r["ids"]])])]
        if kind != "NEW":
            params.append(boolean("defaultScope", True))
        return self.add(feature("sweep", self.name(op, "Sweep"), params))

    def pattern_rect(self, op):
        params = [enum("patternType", "PatternType", "FEATURE"), feature_list("instanceFunction", [self.feature_ids[op["feature"]]])]
        for suffix, key in (("", "dir1"), ("Two", "dir2")):
            d = op.get(key)
            if not d or (key == "dir2" and d["count"] <= 1):
                continue
            base = AXIS_BASE[d["axis"]]
            world = axis_vector(d["axis"])
            opposite = dot([(-1.0 if d.get("flip") else 1.0) * c for c in world], DEFAULT_PLANES[base][3]) < 0
            if key == "dir2":
                params.append(boolean("hasSecondDir", True))
            params += [qlist("directionOne" if not suffix else "directionTwo", [ids_query(self.default_plane_ids(base))]),
                       qty("distance" + suffix, mm(d["spacing"])), count("instanceCount" + suffix, d["count"]),
                       boolean("oppositeDirection" + suffix, opposite)]
        return self.add(feature("linearPattern", self.name(op, "Linear pattern"), params))

    def pattern_circ(self, op):
        rows = self.resolve([("circle_axis", ([0.0, 0.0, 0.0], axis_vector(op["axis"])))])
        if not rows[0]["ids"]:
            raise NotScripted("no circular edge lies on the %s axis to serve as the circular pattern axis" % op["axis"])
        params = [enum("patternType", "PatternType", "FEATURE"), feature_list("instanceFunction", [self.feature_ids[op["feature"]]]),
                  qlist("axis", [ids_query(rows[0]["ids"][:1])]), qty("angle", "%r deg" % float(op["angle"])),
                  count("instanceCount", op["count"]),
                  # Without equalSpace the angle is the step between instances: 360 deg puts every instance on the seed.
                  boolean("equalSpace", True), boolean("oppositeDirection", False), boolean("isCentered", False),
                  boolean("skipInstances", False)]
        if self.op_types.get(op["feature"]) == "hole":
            # "Reapply features": a hole is made again at each instance; copying its geometry fails ("Could not create all instances").
            params.append(boolean("fullFeaturePattern", True))
        return self.add(feature("circularPattern", self.name(op, "Circular pattern"), params))

    # --- sheet metal: a part converted to sheet metal, then flanges, hems and corner breaks ---
    def sheetmetal(self, op):
        handler = getattr(self, "sheet_" + str(op.get("action")), None)
        if handler is None:
            raise NotScripted("sheetmetal %s: %s" % (op.get("action"), NO_SHEET.get(op.get("action"), "not scripted for Onshape yet")))
        return handler(op, op["app"])

    def sheet_base_flange(self, op, app):
        """A flat sheet from the last sketch's regions: Sheet metal model, Thicken. (CONVERT of a solid blank makes every
        face of the slab a wall, and the walls collide.)"""
        if not self.sketches:
            raise NotScripted("sheet metal base flange has no sketch to thicken")
        sk = self.sketches[-1]
        # The initial blank has no bends or corners. Set the rule for its first
        # flange before creating any bends, rather than silently ignoring that
        # flange's corner size and gap. Later flanges need a local override.
        rule = base_flange_rule(app, self.next_op or {})
        style = {"round": ("SIZED_ROUND", "defaultRoundReliefDiameter"), "square": ("SIZED_RECTANGLE", "defaultSquareReliefWidth")}
        corner = style.get(rule.get("corner_relief"))
        up = app["direction"] == "+Z"
        thickness = app["thickness"]
        depth_scale, width_scale = bend_relief_scales(rule, thickness)
        z0 = dot(sk.frame.origin, [0.0, 0.0, 1.0])
        for opposite in (False, True):
            params = [enum("process", "SMProcessType", "THICKEN"), qlist("regions", [region(sk.fid)]),
                      qty("thickness", mm(thickness)), boolean("oppositeDirection", opposite),
                      qty("radius", mm(app["bend_radius"])),
                      enum("bendCalculationType", "SMBendCalculationType", "K_FACTOR"), qty("kFactor", repr(float(app["k_factor"]))),
                      qty("minimalClearance", mm(rule.get("corner_gap", 0.0)))]
            if corner:
                params += [enum("defaultCornerStyle", "SMCornerStrategyType", corner[0]), qty(corner[1], mm(rule["corner_relief_size"]))]
            elif rule.get("corner_relief") == "tear":
                params += [enum("defaultCornerStyle", "SMCornerStrategyType", "SIMPLE")]
            # The parameters the UI always posts (sheetMetalStart.fs shows them unconditionally or for Thicken), at its defaults.
            # "Edges or cylinders to bend" (bends) is an empty selection the UI always posts for Thicken; without it the
            # feature regenerates with an error.
            params += [qlist("bends", []), boolean("flipDirectionUp", False), qty("kFactorRolled", "0.5"),
                       qty("clearance", mm(0.0)), boolean("bendsIncluded", False), boolean("tangentPropagation", False),
                       enum("defaultBendReliefStyle", "SMBendStrategyType",
                            "RECTANGLE" if rule.get("bend_relief") == "straight" else "OBROUND"),
                       qty("defaultBendReliefDepthScale", depth_scale), qty("defaultBendReliefScale", width_scale)]
            fid = self.add(feature("sheetMetalStart", self.name(op, "Sheet metal model"), params))
            box = self.measure()[0]
            mid = middle_z(box)
            above = mid > z0 + TOL_MM
            below = mid < z0 - TOL_MM
            if (up and above) or (not up and below):
                self.sheet = app
                return fid
            self.remove(fid)
        raise RuntimeError("the sheet went neither up nor down as the recipe states (%s); base z %.4f, box z %.4f..%.4f" % (
            app["direction"], z0, box["min"][2], box["max"][2]))

    def sheet_flange(self, op, app):
        if app.get("height_datum", "default") != "default":
            # The converted distance is derived for material inside (OUTER): send it explicitly.
            alignment = "OUTER"
        else:
            alignment = "INNER" if app.get("bend_position") == "alternative_default_record_option" else "OUTER"
        rows = self.resolve([("edge", s["edge"]) for s in app["edges"]])
        up = app["direction"] == "+Z"
        thickness = self.sheet["thickness"]
        bounds = []
        if app.get("width_type"):
            # Explicit world-coordinate planes avoid BLIND offsets whose origin
            # depends on the selected edge's topological orientation.
            box = self.measure()[0]
            if app["width_type"] == "width":
                first = app["from_corner"][0] + app["offset"]
                second = first + app["width"]
            else:
                first = box["min"][0] + app["offset1"]
                second = box["max"][0] - app["offset2"]
            if not box["min"][0] <= first < second <= box["max"][0]:
                raise NotScripted("partial flange bounds must lie within the base sheet")
            bounds = [enum("chainType", "SMPartialFlangeChainType", "PER_EDGE"),
                      boolean("hasSecondBound", True), boolean("flipFlangeBounds", False)]
            for prefix, x in (("first", first), ("second", second)):
                _, ids, _ = self.construction_plane("YZ", x)
                bounds += [enum(prefix + "BoundType", "SMFlangeBoundingType", "UP_TO_ENTITY"),
                           qlist(prefix + "BoundingEntity", [ids_query(ids)])]
        # Bend position: default = SolidWorks material inside = Onshape OUTER;
        # alternative (S02e) = SolidWorks material outside = Onshape INNER.
        # This is a bend position, never the height measurement datum requested by S02d.
        # oppositeDirection is relative to the selected edge, so measure and
        # retry it to satisfy the recipe's world-space direction.
        for opposite in (False, True):
            fid = self.add(feature("sheetMetalFlange", self.name(op, "Flange"), [
                qlist("edges", [ids_query([i for r in rows for i in r["ids"]])]),
                enum("flangeAlignment", "SMFlangeAlignment", alignment), enum("limitType", "SMFlangeBoundingType", "BLIND"),
                qty("distance", mm(flange_distance(app, thickness))), enum("angleControlType", "SMFlangeAngleControlType", "BEND_ANGLE"),
                qty("bendAngle", "%r deg" % float(app["angle"])), boolean("oppositeDirection", opposite),
                boolean("useDefaultRadius", True), boolean("autoMiter", True),
                boolean("holdAdjacentEdges", False), boolean("isPartialFlange", bool(bounds))] + bounds))
            box = self.measure()[0]
            mid = middle_z(box)
            went_up = mid > thickness + TOL_MM
            went_down = mid < -TOL_MM
            if (up and went_up) or (not up and went_down):
                return fid
            self.remove(fid)
        raise RuntimeError("the flange went neither up nor down as the recipe states (%s); box z %.4f..%.4f" % (
            app["direction"], box["min"][2], box["max"][2]))

    def sheet_hem(self, op, app):
        edge = self.resolve([("edge", app["edge"]["edge"])])[0]
        hem_type = {"single": "STRAIGHT", "teardrop": "TEAR_DROP", "rolled": "ROLLED"}[app["hem_type"]]
        parameters = [qlist("edges", [ids_query(edge["ids"])]), enum("hemType", "SMHemType", hem_type),
                      boolean("oppositeDirection", app["direction"].startswith("+")),
                      enum("hemAlignment", "SMHemAlignment", "OUTER"),
                      enum("hemCornerType", "SMHemCornerType", "SIMPLE")]
        # Straight hems use an inner radius, not the tear-drop-only tipGap. The clear gap is twice that radius.
        if hem_type == "STRAIGHT":
            parameters += [boolean("useMinimalGapForStraight", False), qty("innerRadius", mm(app["gap"] / 2.0)),
                           qty("length", mm(app["length"]))]
        else:
            # Library 3132 millimeter defaults, pinned from the featurespec response.
            parameters += [qty("innerRadius", "2.3 mm")]
            if hem_type == "TEAR_DROP":
                parameters += [boolean("useMinimalGapForTipGap", True), qty("length", "12.5 mm")]
            else:
                parameters += [qty("angle", "270.0 deg")]
        return self.add(feature("sheetMetalHem", self.name(op, "Hem"), parameters))

    def sheet_flat_pattern(self, op, app):
        body_row, hold_row = self.resolve([("bodies", {}), ("face", {"contains": [50, 30, 0], "normal": "-Z"})])
        bodies, hold = body_row["ids"], hold_row["ids"]
        self.add(feature("sheetMetalUnfold", self.name(op, "Unfold"), [
            boolean("unfoldAll", True), qlist("partToUnfold", [ids_query(bodies)]), qlist("holdEntity", [ids_query(hold)])]))
        # Refold accepts active sheet-metal bodies as well as bend definition edges. Resolve again after Unfold.
        bodies = self.resolve([("bodies", {})])[0]["ids"]
        return self.add(feature("sheetMetalRefold", self.name(op, "Refold"), [qlist("toRefold", [ids_query(bodies)])]))

    def sheet_corner_round(self, op, app):
        thickness = self.sheet["thickness"]
        rows = self.resolve([("edge", {"through": [c[0], c[1], c[2] - thickness / 2.0], "dir": "Z"}) for c in app["corners"]])
        return self.add(feature("sheetMetalCornerBreak", self.name(op, "Corner break"), [
            enum("blendType", "EdgeBlendType", "FILLET"), qlist("entities", [ids_query(r["ids"]) for r in rows]),
            qty("radius", mm(app["r"]))]))

    def run(self, op):
        handler = getattr(self, op["type"], None)
        if handler is None or op["type"] in ("run", "add", "name", "measure", "evaluate", "resolve", "remove", "expr", "body_params"):
            raise NotScripted("%s is not scripted for Onshape yet" % op["type"])
        fid = handler(op)
        if op.get("name") and isinstance(fid, str):
            self.feature_ids[op["name"]] = fid
            self.op_types[op["name"]] = op["type"]
        return fid

    def measure(self):
        if self.measured is None:
            mass = self.rest("massproperties", {"massAsGroup": True})["bodies"]
            self.mass_seen = {k: {"volume": v.get("volume"), "centroid": v.get("centroid")} for k, v in mass.items()}
            volume = sum(v["volume"][0] for v in mass.values())
            centroid = [sum(v["volume"][0] * v["centroid"][i] for v in mass.values()) / volume * 1000
                        if volume else 0.0 for i in range(3)]
            bodies = self.rest("bodydetails", {"includeGeometricData": True})["bodies"]
            boxes = []
            for body in bodies:
                if body.get("type") != "SOLID":
                    continue
                path = "/parts/d/%s/%s/%s/e/%s/partid/%s/boundingboxes" % (
                    self.did, "v" if getattr(self, "version_id", None) else "w",
                    getattr(self, "version_id", None) or self.wid, self.eid, body["id"])
                status, box = self.client.call("GET", path)
                if status != 200 or not isinstance(box, dict):
                    raise RuntimeError("solid boundingboxes failed (%s): %s" % (status, box))
                boxes.append(box)
            if not boxes:
                raise RuntimeError("no SOLID parts to measure")
            box = {prefix + c: fn(b[prefix + c] for b in boxes)
                   for prefix, fn in (("low", min), ("high", max)) for c in "XYZ"}
            result = {"solids": len(boxes),
                      "faces": sum(len(b.get("faces", [])) for b in bodies if b.get("type") == "SOLID"),
                      "volume": volume * 1e9, "centroid": centroid,
                      "min": [box["low" + c] * 1000 for c in "XYZ"],
                      "max": [box["high" + c] * 1000 for c in "XYZ"]}
            # Linear boundary edges give exact extrema for polyhedral solids.
            bodies = self.rest("bodydetails", {"includeGeometricData": True})["bodies"]
            edges = [e for body in bodies if body.get("type") == "SOLID" for e in body.get("edges", [])]
            if edges and all(f.get("surface", {}).get("type") == "PLANE" for b in bodies if b.get("type") == "SOLID" for f in b.get("faces", [])) and all(e.get("curve", {}).get("type") == "LINE" and
                             all(k in e.get("geometry", {}) for k in ("startPoint", "endPoint")) for e in edges):
                points = [e["geometry"][k] for e in edges for k in ("startPoint", "endPoint")]
                result["min"] = [min(p[c] if isinstance(p, dict) else p[i] for p in points) * 1000 for i, c in enumerate("xyz")]
                result["max"] = [max(p[c] if isinstance(p, dict) else p[i] for p in points) * 1000 for i, c in enumerate("xyz")]
                result["tight"] = True
            else:
                result["tight"] = False
            self.measured = (result, "REST")
        return self.measured


def check_expect(expect, measured):
    if not expect:
        return
    if expect.get("volume") is not None:  # a null volume means the answer key leaves the volume to a manual check
        v, want = measured.get("volume") or 0.0, float(expect["volume"])
        if abs(v - want) > max(VOLUME_ABS, VOLUME_REL * abs(want)):
            raise RuntimeError("volume %.4f differs from the answer key %.4f" % (v, want))
    for key in ("solids", "faces"):
        if key in expect and measured.get(key) != expect[key]:
            raise RuntimeError("%s count %s differs from the answer key %s" % (key, measured.get(key), expect[key]))
    if "size" in expect:
        lo, hi = measured.get("min") or [], measured.get("max") or []
        size = [b - a for a, b in zip(lo, hi)]
        if len(size) != 3 or any(abs(a - b) > BBOX_ABS for a, b in zip(size, expect["size"])):
            raise RuntimeError("size %s differs from the answer key %s" % (size, expect["size"]))
    if "bbox" in expect:
        lo, hi = expect["bbox"]
        got = list(measured.get("min") or []) + list(measured.get("max") or [])
        # A null bound in the answer key leaves that side free (P02b: a partial revolve).
        if len(got) != 6 or any(b is not None and abs(a - b) > BBOX_ABS for a, b in zip(got, list(lo) + list(hi))):
            raise RuntimeError("bounding box %s differs from the answer key %s" % (got, expect["bbox"]))


# ---------- drawings ----------
def project(view, point):
    """The (u, v) meters at which a model point (mm) is seen in an orthographic view."""
    (au, su), (av, sv) = VIEW_AXES[view]
    return su * point[au] / 1000.0, sv * point[av] / 1000.0


def matrix_items(value):
    """The 12 numbers of a view-to-paper matrix from a views response, or None."""
    items = value.get("items") if isinstance(value, dict) else value
    return list(items) if isinstance(items, list) and len(items) == 12 else None


def view_to_paper(point, matrix):
    return [sum(matrix[4 * row + col] * point[col] for col in range(3)) + matrix[4 * row + 3] for row in range(3)]


def edge_points(edge):
    data = edge.get("data") or {}
    return data.get("start"), data.get("end")


def snap_candidates(edges, uv, direction):
    """Where the view point uv sits on the view's geometry: (rank, edge, snapPointType) of the best landing, or None.
    Rank 0: an end of a line edge, a circle center or a circle quadrant. Rank 1: anywhere on a line edge that crosses the
    dimension's direction (a ModeNear snap on an edge parallel to it would measure along the edge, not across it)."""
    best = None
    for edge in edges:
        if edge.get("visible") is False:
            continue
        data = edge.get("data") or {}
        if edge.get("type") == "line":
            a, b = edge_points(edge)
            if not a or not b:
                continue
            for end, mode in ((a, "ModeStart"), (b, "ModeEnd")):
                if math.hypot(end[0] - uv[0], end[1] - uv[1]) <= SNAP_TOL_M:
                    return 0, edge, mode
            ex, ey = b[0] - a[0], b[1] - a[1]
            length = math.hypot(ex, ey)
            if length <= SNAP_TOL_M:
                continue
            offset = abs((uv[0] - a[0]) * ey - (uv[1] - a[1]) * ex) / length
            along = ((uv[0] - a[0]) * ex + (uv[1] - a[1]) * ey) / length
            crossing = abs(ex * direction[1] - ey * direction[0]) / length > EPS_PARALLEL
            if offset <= SNAP_TOL_M and -SNAP_TOL_M <= along <= length + SNAP_TOL_M and crossing and best is None:
                best = (1, edge, "ModeNear")
        elif edge.get("type") == "circle" and data.get("center") and data.get("radius") is not None:
            c, r = data["center"], data["radius"]
            if math.hypot(c[0] - uv[0], c[1] - uv[1]) <= SNAP_TOL_M:
                return 0, edge, "ModeCenter"
            for q in ((c[0] + r, c[1]), (c[0] - r, c[1]), (c[0], c[1] + r), (c[0], c[1] - r)):
                if math.hypot(q[0] - uv[0], q[1] - uv[1]) <= SNAP_TOL_M:
                    return 0, edge, "ModeQuad"
    return best


def edge_distance(edge, uv):
    """How far (meters) the view point uv is from an edge of a view's geometry, or None when its data has no shape read here."""
    data = edge.get("data") or {}
    a, b = edge_points(edge)
    if edge.get("type") == "line" and a and b:
        ex, ey = b[0] - a[0], b[1] - a[1]
        length2 = ex * ex + ey * ey
        t = 0.0 if length2 == 0 else max(0.0, min(1.0, ((uv[0] - a[0]) * ex + (uv[1] - a[1]) * ey) / length2))
        return math.hypot(a[0] + t * ex - uv[0], a[1] + t * ey - uv[1])
    if data.get("center") and data.get("radius") is not None:
        c = data["center"]
        return abs(math.hypot(c[0] - uv[0], c[1] - uv[1]) - data["radius"])
    ends = [p for p in (a, b) if p]
    return min(math.hypot(p[0] - uv[0], p[1] - uv[1]) for p in ends) if ends else None


def view_frame(info):
    """The frame a view's geometry is read in, and where it lands on the sheet, for an error message."""
    if info.get("matrix"):
        frame = "viewToPaperMatrix %s" % [round(v, 6) for v in info["matrix"]]
    else:
        frame = "sheet position %s in, scale %s" % (tuple(info.get("position") or ()), info.get("scale"))
    return "view %s %s, geometry read in view meters from the model origin (u = x, v = z), %s" % (
        info.get("name"), info.get("viewId"), frame)


def section_miss(edges, want, x, info):
    """The error for a section cut point no visible line edge of the Front view crosses: the frame used, the nearest edges."""
    def mm(p):
        return "(%.4f, %.4f)" % (p[0] * 1000.0, p[1] * 1000.0)

    if info.get("matrix"):
        paper = view_to_paper([want[0], want[1], 0.0], info["matrix"])
    elif info.get("position") and info.get("scale"):
        paper = [info["position"][0] * INCH_M + want[0] * info["scale"], info["position"][1] * INCH_M + want[1] * info["scale"]]
    else:
        paper = None
    kinds = {}
    for edge in edges:
        key = "%s%s" % (edge.get("type"), " hidden" if edge.get("visible") is False else "")
        kinds[key] = kinds.get(key, 0) + 1
    near = []
    for edge in edges:
        d = edge_distance(edge, want)
        if d is not None:
            near.append((d, edge))
    near.sort(key=lambda pair: pair[0])
    shown = []
    for d, edge in near[:2]:
        a, b = edge_points(edge)
        data = edge.get("data") or {}
        shape = ("from %s to %s" % (mm(a), mm(b)) if a and b else
                 "center %s radius %.4f" % (mm(data["center"]), data["radius"] * 1000.0) if data.get("center") else str(data)[:120])
        shown.append("%s %s%s %s, %.4f mm away" % (edge.get("type"), edge.get("uniqueId"),
                                                 " (hidden)" if edge.get("visible") is False else "", shape, d * 1000.0))
    return ("section A-A: no edge of the Front view crosses x = %s at z = %s mm; frame: %s; point %s mm in the view%s; "
            "nearest: %s; edges: %s" % (
                x, want[1] * 1000.0, view_frame(info), mm(want),
                ", %s mm on the sheet" % mm(paper) if paper else "",
                "; ".join(shown) or "none", ", ".join("%d %s" % (n, k) for k, n in sorted(kinds.items())) or "none"))


def reference_point(edge, uv, mode, view_id):
    return {"type": "Onshape::Reference::Point", "coordinate": [uv[0], uv[1], 0.0], "uniqueId": edge["uniqueId"],
            "viewId": view_id, "snapPointType": mode}


def plan_dimension(index, dim, geometry):
    """Choose the orthographic view that carries both points of a dimension and return its two reference points.
    The view is the one whose two points land best (end or center before a point on an edge); a tie goes to Front, Top, Right."""
    p, q = dim["between"]
    distance = math.dist(p, q)
    if abs(distance - dim["value"]) > DIM_TOL_MM:
        raise RuntimeError("dimension %d: the recipe's points are %.9f mm apart, not the value %s mm" % (index + 1, distance, dim["value"]))
    differs = [axis for axis in range(3) if abs(p[axis] - q[axis]) > DIM_TOL_MM]
    best = None
    for view in ("front", "top", "right"):
        axes = [a for a, _ in VIEW_AXES[view]]
        if view not in geometry or any(axis not in axes for axis in differs):
            continue
        a, b = project(view, p), project(view, q)
        direction = (b[0] - a[0], b[1] - a[1])
        first, second = (snap_candidates(geometry[view], uv, direction) for uv in (a, b))
        if first is None or second is None:
            continue
        rank = first[0] + second[0]
        if best is None or rank < best[0]:
            best = (rank, view, a, b, first, second)
    if best is None:
        raise RuntimeError("dimension %d (%s mm between %s and %s): no view shows both points on an edge end, a circle center or an edge"
                           % (index + 1, dim["value"], p, q))
    _, view, a, b, first, second = best
    got = math.dist(a, b) * 1000.0
    if abs(got - dim["value"]) > DIM_TOL_MM:
        raise RuntimeError("dimension %d: its points are %.9f mm apart in the %s view, not %s mm" % (index + 1, got, view, dim["value"]))
    return view, (a, first), (b, second)


def dimension_text(a, b, lo, hi, view_id, views):
    """The dimension text, in paper coordinates: beside the part, outside its extent, away from the part's center."""
    mid = ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0)
    d = (b[0] - a[0], b[1] - a[1])
    length = math.hypot(d[0], d[1]) or 1.0
    normal = (-d[1] / length, d[0] / length)
    centre = ((lo[0] + hi[0]) / 2.0, (lo[1] + hi[1]) / 2.0)
    side = 1.0 if (mid[0] - centre[0]) * normal[0] + (mid[1] - centre[1]) * normal[1] >= 0 else -1.0
    spot = [mid[0] + side * normal[0] * DIM_TEXT_OFFSET_M, mid[1] + side * normal[1] * DIM_TEXT_OFFSET_M, 0.0]
    info = views[view_id]
    if info.get("matrix"):
        return view_to_paper(spot, info["matrix"])
    # No matrix in the views response: the view's sheet position (inches to meters) plus the point at the view's scale.
    x, y = info["position"]
    return [x * INCH_M + spot[0] * info["scale"], y * INCH_M + spot[1] * info["scale"], 0.0]


class Drawing:
    """One drawing companion: the drawing element, its views, section, dimensions, title block and exports."""

    def __init__(self, client, did, wid, part_eid, design, op, root, log, elements=None):
        self.client, self.did, self.wid, self.part_eid = client, did, wid, part_eid
        self.design, self.op, self.root, self.log = design, op, root, log
        self.elements = elements  # the Elements of this design, told about the drawing element as soon as it exists
        self.deid = None
        self.json_raw = None  # the DRAWING_JSON export of the drawing as it is now; a modify clears it
        self.positions = {}  # logicalId -> (x, y) sheet inches, as posted
        self.scales = {}  # logicalId -> scale as a number
        self.section_id = None

    @property
    def base(self):
        return "/drawings/d/%s/w/%s/e/%s" % (self.did, self.wid, self.deid)

    def get(self, path, what, **kw):
        status, out = self.client.call("GET", path, **kw)
        if status != 200:
            raise RuntimeError("%s failed (%s): %s" % (what, status, str(out)[:300]))
        return out

    def post(self, path, body, what, sent=None):
        """A POST that must answer 200. `sent` names the fields to confirm on a live sitting; a refusal says them."""
        status, out = self.client.call("POST", path, body=body)
        if status != 200:
            raise RuntimeError("%s %s (%s): %s%s" % (what, "refused" if sent else "failed", status, str(out)[:300],
                                                       "; sent " + sent if sent else ""))
        return out

    def create(self):
        body = dict(DRAWING_CREATE, drawingName=self.design["id"], elementId=self.part_eid)
        sent = " ".join("%s=%s" % (key, DRAWING_CREATE[key]) for key in CREATE_CONFIRM)
        out = self.post("/drawings/d/%s/w/%s/create" % (self.did, self.wid), body, "create", sent)
        if not isinstance(out, dict) or not out.get("id"):
            raise RuntimeError("create returned no element id: %s; sent %s" % (str(out)[:300], sent))
        self.deid = out["id"]
        if self.elements is not None:
            self.elements.add(self.deid, "drawing")
        return self.deid

    def modify(self, requests, what, expected):
        """One modify request, polled to its end, with every item of its result checked. Returns the results."""
        body = {"description": what, "jsonRequests": requests}
        sent = "; sent " + MODIFY_CONFIRM[what]  # the fields of this request that a live sitting confirms
        self.json_raw = None
        out = self.post(self.base + "/modify", body, "modify (%s)" % what, MODIFY_CONFIRM[what])
        rid = out.get("id") if isinstance(out, dict) else None
        if not rid:
            raise RuntimeError("modify (%s) returned no request id: %s%s" % (what, str(out)[:300], sent))
        status = poll_until_done(lambda: self.get("/drawings/modify/status/" + rid, "modify status (%s)" % what), "modify (%s)" % what)
        state = status.get("requestState")
        if state != "DONE":
            raise RuntimeError("modify (%s) ended as %s: %s%s" % (what, state, str(status.get("output") or status)[:300], sent))
        output = status.get("output")
        if isinstance(output, str):
            try:
                output = json.loads(output)
            except ValueError:
                raise RuntimeError("modify (%s) output is not JSON: %s%s" % (what, output[:300], sent))
        if not isinstance(output, dict):
            raise RuntimeError("modify (%s) has no output%s" % (what, sent))
        results = output.get("results") or []
        if len(results) != expected:
            raise RuntimeError("modify (%s): %d results for %d items (%s)%s" % (what, len(results), expected,
                                                                                   output.get("errorDescription") or output.get("status"), sent))
        for index, item in enumerate(results):
            if item.get("status") != "OK":
                raise RuntimeError("modify (%s): item %d is %s: %s%s" % (what, index + 1, item.get("status"), item.get("errorDescription"), sent))
        return results

    def part_id(self):
        parts = self.get("/parts/d/%s/w/%s/e/%s" % (self.did, self.wid, self.part_eid), "reading the part",
                         query={"withThumbnails": "false", "includePropertyDefaults": "false"})
        if not isinstance(parts, list) or len(parts) != 1 or not parts[0].get("partId"):
            raise RuntimeError("the model's Part Studio holds %s parts, not one" % (len(parts) if isinstance(parts, list) else "no"))
        return parts[0]["partId"]

    @staticmethod
    def scale(pair):
        return {"scaleSource": "Custom", "numerator": pair[0], "denumerator": pair[1]}

    def create_views(self):
        views = self.op["views"]
        part = self.part_id()
        base_scale = parse_scale(views[0].get("scale"))
        iso = next((v for v in views if v["type"] == "iso"), None)

        def at(name):
            self.positions[name] = VIEW_POSITION[name]
            return {"x": VIEW_POSITION[name][0], "y": VIEW_POSITION[name][1]}

        items = [
            {"viewType": "TopLevel", "position": at("base"), "scale": self.scale(base_scale), "orientation": "front",
             "reference": {"elementId": self.part_eid, "idTag": part}, "logicalId": "base"},
            {"viewType": "Projected", "position": at("right"), "parentView": {"logicalId": "base"}, "logicalId": "right"},
            {"viewType": "Projected", "position": at("top"), "parentView": {"logicalId": "base"}, "logicalId": "top"}]
        if iso:
            items.append({"viewType": "Projected", "position": at("iso"), "parentView": {"logicalId": "base"},
                          "scale": self.scale(parse_scale(iso["scale"])), "logicalId": "iso"})
        self.scales = {"base": base_scale[0] / base_scale[1], "right": base_scale[0] / base_scale[1], "top": base_scale[0] / base_scale[1]}
        self.modify([{"messageName": "onshapeCreateViews", "formatVersion": MODIFY_FORMAT, "views": items}], "Add views", len(items))
        return len(items)

    def view_table(self):
        """{'base'|'top'|'right': {viewId, matrix, position, scale}} from the views of the drawing. When the views list does not
        name them, the DRAWING_JSON export does (its views carry an orientation)."""
        out = self.get(self.base + "/views", "reading the views")
        items = out.get("items") if isinstance(out, dict) else out
        if not isinstance(items, list):
            raise RuntimeError("the views response holds no list of views: %s" % str(out)[:300])
        table = {}
        for item in items:
            name = item.get("logicalId") if item.get("logicalId") in ("base", "top", "right") else None
            if name is None and isinstance(item.get("orientation"), str) and item["orientation"].lower() in ("front", "top", "right"):
                name = {"front": "base"}.get(item["orientation"].lower(), item["orientation"].lower())
            if name and name not in table:
                table[name] = {"viewId": item["viewId"], "matrix": matrix_items(item.get("viewToPaperMatrix"))}
        if len(table) < 3:
            table = {}
            data = self.export_json()
            for sheet in data.get("sheets") or []:
                for view in sheet.get("views") or []:
                    orientation = str(view.get("orientation") or "").lower()
                    name = {"front": "base", "top": "top", "right": "right"}.get(orientation)
                    if name and name not in table:
                        table[name] = {"viewId": view["viewId"], "matrix": matrix_items(view.get("viewToPaperMatrix"))}
        for name in ("base", "top", "right"):
            if name not in table:
                raise RuntimeError("the drawing's views do not show the %s view" % name)
            table[name]["position"] = self.positions[name]
            table[name]["scale"] = self.scales[name]
        return {info["viewId"]: dict(info, name=name) for name, info in table.items()}

    def geometry(self, view_id):
        out = self.get(self.base + "/views/%s/jsongeometry" % view_id, "reading the geometry of view " + view_id)
        edges = out.get("bodyData") if isinstance(out, dict) else None
        if not isinstance(edges, list):
            raise RuntimeError("view %s has no geometry: %s" % (view_id, str(out)[:300]))
        return edges

    def section(self, bbox, views):
        """Section A-A on the Front view: a vertical cut at the recipe's x, from the top edge to the bottom edge of the part."""
        spec = next((v for v in self.op["views"] if v["type"] == "section"), None)
        if spec is None:
            return 0
        base_id = next(i for i, info in views.items() if info["name"] == "base")
        edges = self.geometry(base_id)
        x = spec["line"]["x"]
        z_hi, z_lo = bbox[1][2], bbox[0][2]
        top, bottom = (x / 1000.0, z_hi / 1000.0), (x / 1000.0, z_lo / 1000.0)
        # one line edge with both cut points as its ends; else the top and the bottom edge, each crossed at x (ModeNear)
        whole = None
        for edge in edges:
            if edge.get("type") == "line" and edge.get("visible") is not False:
                a, b = edge_points(edge)
                if a and b and ((math.hypot(a[0] - top[0], a[1] - top[1]) <= SNAP_TOL_M and math.hypot(b[0] - bottom[0], b[1] - bottom[1]) <= SNAP_TOL_M)
                                or (math.hypot(b[0] - top[0], b[1] - top[1]) <= SNAP_TOL_M and math.hypot(a[0] - bottom[0], a[1] - bottom[1]) <= SNAP_TOL_M)):
                    whole = edge
                    break
        attachments = []
        for want in (top, bottom):
            if whole is not None:
                a, b = edge_points(whole)
                mode = "ModeStart" if math.hypot(a[0] - want[0], a[1] - want[1]) <= SNAP_TOL_M else "ModeEnd"
                attachments.append(reference_point(whole, want, mode, base_id))
                continue
            across = None
            for edge in edges:
                if edge.get("type") != "line" or edge.get("visible") is False:
                    continue
                a, b = edge_points(edge)
                if (a and b and abs(a[1] - want[1]) <= SNAP_TOL_M and abs(b[1] - want[1]) <= SNAP_TOL_M
                        and min(a[0], b[0]) - SNAP_TOL_M <= want[0] <= max(a[0], b[0]) + SNAP_TOL_M):
                    across = edge
                    break
            if across is None:
                raise RuntimeError(section_miss(edges, want, x, views[base_id]))
            attachments.append(reference_point(across, want, "ModeNear", base_id))
        pos = VIEW_POSITION["section"]
        self.positions["section"] = pos
        item = {"viewType": "Section", "sectionType": "Vertical", "parentViewId": base_id, "attachmentPoints": attachments,
                "position": {"x": pos[0], "y": pos[1]}, "logicalId": "section"}
        results = self.modify([{"messageName": "onshapeCreateViews", "formatVersion": MODIFY_FORMAT, "views": [item]}], "Add section", 1)
        self.section_id = results[0].get("logicalId") or "section"
        letter = spec["label"].split("-")[0]
        self.modify([{"messageName": "onshapeEditViews", "formatVersion": MODIFY_FORMAT,
                      "views": [{"logicalId": self.section_id, "labelDefinition": {"letter": letter}}]}], "Label section", 1)
        return 1

    def dimensions(self, bbox, views):
        dims = self.op.get("dimensions") or []
        geometry, by_name = {}, {}
        for view_id, info in views.items():
            by_name[{"base": "front"}.get(info["name"], info["name"])] = view_id
        for name, view_id in by_name.items():
            geometry[name] = self.geometry(view_id)
        items = []
        for index, dim in enumerate(dims):
            view, (a, first), (b, second) = plan_dimension(index, dim, geometry)
            view_id = by_name[view]
            lo, hi = project(view, bbox[0]), project(view, bbox[1])
            lo, hi = (min(lo[0], hi[0]), min(lo[1], hi[1])), (max(lo[0], hi[0]), max(lo[1], hi[1]))
            text = dimension_text(a, b, lo, hi, view_id, views)
            items.append({
                "type": "Onshape::Dimension::PointToPoint",
                "pointToPointDimension": {
                    "point1": reference_point(first[1], a, first[2], view_id),
                    "point2": reference_point(second[1], b, second[2], view_id),
                    "formatting": {"dimdec": 2, "dimlim": False, "dimpost": "", "dimtm": 0, "dimtol": False, "dimtp": 0,
                                   "type": "Onshape::Formatting::Dimension"},
                    "textOverride": "",
                    "textPosition": {"coordinate": text, "type": "Onshape::Reference::Point"}}})
        if items:
            self.modify([{"messageName": "onshapeCreateAnnotations", "formatVersion": MODIFY_FORMAT, "annotations": items}],
                        "Add dimensions", len(items))
        return len(items)

    def title_block(self):
        path = "/metadata/d/%s/w/%s/e/%s" % (self.did, self.wid, self.deid)
        out = self.get(path, "reading the drawing's properties")
        properties = []
        if isinstance(out, dict):
            properties = out.get("properties") or [p for item in out.get("items") or [] for p in item.get("properties") or []]
        by_name = {p.get("name"): p for p in properties if isinstance(p, dict)}
        title = self.op["title_block"]
        updates = []
        for wanted, fallback, value in (("Title", "Description", title["title"]), ("Drawn by", "Designer", title["designer"])):
            prop = by_name.get(wanted) or by_name.get(fallback)
            if prop is None or not prop.get("propertyId"):
                raise RuntimeError("the drawing has no property named %s or %s (it has %s)" % (wanted, fallback, sorted(map(str, by_name))))
            updates.append({"propertyId": prop["propertyId"], "value": value})
        self.post(path, {"properties": updates}, "setting the title block", "properties Title (or Description) and Drawn by (or Designer)")

    def translate(self, name, body_extra=None):
        """Export the drawing in one format to external data (never into the document): returns the file's bytes."""
        body = {"formatName": name, "storeInDocument": False}
        body.update(body_extra or {})
        out = self.post(self.base + "/translations", body, "exporting " + name)
        tid = out.get("id") if isinstance(out, dict) else None
        if not tid:
            raise RuntimeError("exporting %s returned no id: %s" % (name, str(out)[:300]))
        status = poll_until_done(lambda: self.get("/translations/" + tid, "export status (%s)" % name), "export " + name)
        state = status.get("requestState")
        if state != "DONE":
            raise RuntimeError("export %s ended as %s: %s" % (name, state, status.get("failureReason") or ""))
        ids = status.get("resultExternalDataIds") or []
        if not ids:
            raise RuntimeError("export %s produced no external data" % name)
        code, data = self.client.call("GET", "/documents/d/%s/externaldata/%s" % (self.did, ids[0]), raw=True)
        if code != 200 or not isinstance(data, (bytes, bytearray)) or not data:
            raise RuntimeError("downloading the %s export failed (%s)" % (name, code))
        return bytes(data)

    def json_export(self):
        """The DRAWING_JSON export as bytes, taken once per state of the drawing: the view table fallback and the check share
        it unless a modify came between them (the export would be stale)."""
        if self.json_raw is None:
            self.json_raw = self.translate("DRAWING_JSON")
        return self.json_raw

    def export_json(self):
        try:
            return json.loads(self.json_export().decode("utf-8"))
        except ValueError:
            raise RuntimeError("the DRAWING_JSON export is not JSON")

    def check_json(self, expect_views):
        raw = self.json_export()
        try:
            data = json.loads(raw.decode("utf-8"))
        except ValueError:
            raise RuntimeError("the DRAWING_JSON export is not JSON")
        sheets = data.get("sheets") or []
        shown = [v for s in sheets for v in s.get("views") or []]
        notes = [a for s in sheets for a in s.get("annotations") or []]
        if len(shown) != expect_views:
            raise RuntimeError("the drawing shows %d views, not %d" % (len(shown), expect_views))
        dims = [a for a in notes if "pointToPointDimension" in a or "Dimension" in str(a.get("type"))]
        want = [d["value"] for d in self.op.get("dimensions") or []]
        if len(dims) != len(want):
            raise RuntimeError("the drawing holds %d dimensions, not %d" % (len(dims), len(want)))
        for what, bad in (("view", bad_state(shown)), ("annotation", bad_state(notes))):
            if bad:
                raise RuntimeError("a %s is in error: %s" % (what, bad))
        left = list(want)
        for note in dims:
            m = (note.get("pointToPointDimension") or {}).get("measurement")
            if isinstance(m, (int, float)) and not isinstance(m, bool):
                match = next((v for v in left if abs(m - v) <= MEASURE_TOL_MM or abs(m * 1000.0 - v) <= MEASURE_TOL_MM), None)
                if match is None:
                    raise RuntimeError("a dimension measures %s, which is none of the recipe's %s" % (m, sorted(left)))
                left.remove(match)
        return raw

    def exports(self):
        out = self.get(self.base + "/translationformats", "listing the export formats")
        names = [f.get("name") if isinstance(f, dict) else f for f in (out if isinstance(out, list) else out.get("items") or [])]
        files = {}
        for ext in ("PDF", "DXF"):
            name = next((n for n in names if isinstance(n, str) and n.upper() == ext), None)
            if name is None:
                raise RuntimeError("the drawing cannot be exported as %s (it offers %s)" % (ext, ", ".join(map(str, names))))
            files[ext] = self.translate(name, {"destinationName": self.design["id"]})
        return files


def bad_state(value):
    """The first errorState of ERROR_STATE_FAIL or more, or dangling flag, found inside a view or annotation."""
    if isinstance(value, dict):
        state = value.get("errorState")
        level = state.get("value") if isinstance(state, dict) else state
        if isinstance(level, (int, float)) and not isinstance(level, bool) and level >= ERROR_STATE_FAIL:
            return "errorState %s%s" % (level, (": " + str(state.get("description"))) if isinstance(state, dict) else "")
        if value.get("isDangling") is True:
            return "isDangling"
        children = value.values()
    elif isinstance(value, list):
        children = value
    else:
        return ""
    for child in children:
        found = bad_state(child)
        if found:
            return found
    return ""


def build_drawing(client, did, wid, design, root, trace, elements=None):
    """A drawing companion: its model in a new Part Studio, then the drawing, its views, section, dimensions, title block and exports."""
    model = design["model"]
    op = design["ops"][0]
    st, ps = client.call("POST", "/partstudios/d/%s/w/%s" % (did, wid), body={"name": "%s for %s" % (model["id"], design["id"])})
    if st != 200:
        raise RuntimeError("creating the Part Studio failed (%s): %s" % (st, str(ps)[:300]))
    part_eid = ps["id"]
    if elements is not None:
        elements.add(part_eid, "Part Studio")
    builder = Builder(client, did, wid, part_eid, trace)
    ops = model["ops"]
    for i, step in enumerate(ops):
        builder.next_op = ops[i + 1] if i + 1 < len(ops) else None
        builder.run(step)
    measured, library = builder.measure()
    check_expect(model.get("expect"), measured)
    bbox = [list(measured["min"]), list(measured["max"])]
    drawing = Drawing(client, did, wid, part_eid, design, op, root, trace, elements)
    drawing.create()
    made = drawing.create_views()
    views = drawing.view_table()
    made += drawing.section(bbox, views)
    drawing.dimensions(bbox, views)
    drawing.title_block()
    raw_json = drawing.check_json(made)
    files = drawing.exports()
    names = [design["id"] + ".pdf", design["id"] + ".dxf", design["id"] + ".drawing.json"]
    (root / names[0]).write_bytes(files["PDF"])
    (root / names[1]).write_bytes(files["DXF"])
    (root / names[2]).write_bytes(raw_json)
    return dict(version=("REST" if library == "REST" else "FeatureScript " + library), build=library, measured=measured, element=drawing.deid, files=names)


ELEMENT_ID = re.compile(r"\w+")


def read_leftovers(path):
    try:
        rows = json.loads(Path(path).read_text(encoding="utf-8"))
    except FileNotFoundError:
        return []
    except ValueError:
        rows = None
    if not isinstance(rows, list):
        raise RuntimeError("%s is not a list of elements; fix or remove it before this run" % LEFTOVERS_NAME)
    return rows


def update_leftovers(path, change):
    """Read the file again, apply `change` to its rows and write it atomically (a copy, then a rename)."""
    path = Path(path)
    rows = change(read_leftovers(path))
    scratch = path.with_name(path.name + ".%d.tmp" % os.getpid())
    scratch.write_text(json.dumps(rows, indent=1), encoding="utf-8")
    os.replace(scratch, path)


def delete_element(client, did, wid, eid):
    status, out = client.call("DELETE", "/elements/d/%s/w/%s/e/%s" % (did, wid, eid))
    if status not in (200, 204, 404):  # 404: already gone
        raise RuntimeError("deleting the element failed (%s): %s" % (status, scrub_ids(str(out))[:100]))


class Elements:
    """The elements one drawing design made in the document, in the order made. Each is also recorded in leftovers.json, in the
    folder that holds the run folders, until the design succeeds or the element is deleted."""

    def __init__(self, path, did, wid, design_id):
        self.path, self.did, self.wid, self.design_id = path, did, wid, design_id
        self.made = []  # (element id, kind)

    def row(self, eid, kind):
        return {"document": self.did, "workspace": self.wid, "element": eid, "design": self.design_id, "kind": kind}

    def add(self, eid, kind):
        self.made.append((eid, kind))
        update_leftovers(self.path, lambda rows: rows + [self.row(eid, kind)])

    def done(self, eid):
        gone = [self.row(e, k) for e, k in self.made if e == eid]
        self.made = [m for m in self.made if m[0] != eid]
        update_leftovers(self.path, lambda rows: [r for r in rows if r not in gone])

    def release(self):
        for eid, _kind in list(self.made):
            self.done(eid)

    def ids(self):
        return [eid for eid, _kind in self.made]

    def cleanup(self, client):
        """Delete what this design made: its drawing and Assembly elements first, newest first, then its Part Studios (a
        subassembly goes after the assembly that inserts it). Returns (errors, stopped): a failed delete is an error and the next
        one is still tried; a throttle or the call budget stops it, and the rest stays in leftovers.json."""
        errors = []
        newest = list(reversed(self.made))
        for eid, kind in sorted(newest, key=lambda m: m[1] == "Part Studio"):  # a stable sort: newest first inside each group
            try:
                if kind == "Document":
                    status, _ = client.call("DELETE", "/documents/" + eid)
                    if status not in (200, 204, 404):
                        raise RuntimeError("deleting source document failed")
                else:
                    delete_element(client, self.did, self.wid, eid)
            except (Throttled, BudgetExceeded) as exc:
                return errors + [str(exc)], True
            except Exception as exc:
                errors.append("%s: %s" % (kind, exc))
            else:
                self.done(eid)
        return errors, False


def sweep_leftovers(client, path, document, log):
    """Delete the elements an earlier run left behind: those of `document`, or every one when this run makes a new document.
    The ids come from the file only. Assembly and drawing elements go first, newest first, then the Part Studios newest first, as
    Elements.cleanup does; a row written before the kind was recorded goes last, in file order. A throttle or the budget stops the
    run; the rest stays in the file."""
    rows = read_leftovers(path)
    kinded = sorted(reversed([r for r in rows if r.get("kind")]), key=lambda r: r["kind"] == "Part Studio")
    for row in kinded + [r for r in rows if not r.get("kind")]:
        if document is not None and row.get("document") != document:
            continue
        ids = [row.get(key) for key in ("document", "workspace", "element")]
        if not all(isinstance(i, str) and ELEMENT_ID.fullmatch(i) for i in ids):
            log("leftover entry skipped, not an element: %s" % json.dumps(row)[:200])
            continue
        try:
            if row.get("kind") == "Document":
                status, _ = client.call("DELETE", "/documents/" + ids[2])
                if status not in (200, 204, 404):
                    raise RuntimeError("deleting source document failed")
            else:
                delete_element(client, *ids)
        except (Throttled, BudgetExceeded):
            raise
        except Exception as exc:
            log("leftover element %s of %s not deleted: %s" % (ids[2], row.get("design"), exc))
        else:
            log("leftover element %s of %s deleted" % (ids[2], row.get("design")))
            update_leftovers(path, lambda rows, row=row: [r for r in rows if r != row])


# ---------- privacy ----------
# No user profile path reaches a file that leaves the machine (Ray, 2026-11-25). Rules: the default output folder lies
# outside every profile; an output folder inside a profile, or with the user name in a folder name, is refused before any
# API call; every file under the run folder is scanned for profile paths, the account's own name and e-mail (raw bytes,
# deflate streams, ZIP members; ASCII and UTF-16LE) and a file with a hit or an error is deleted; a STEP file whose header
# names an author or organization is deleted; the log, the results, the trace and the console text carry "~" or
# "%USERPROFILE%" instead of the home folder and are themselves scanned.
DEFAULT_OUTPUT = {"win32": "C:\\Users\\Public\\FixtureOut", "darwin": "/Users/Shared/FixtureOut"}
DEFAULT_OUTPUT_OTHER = "/var/tmp/FixtureOut"
SCAN_MAX_BYTES = 64 * 1024 * 1024  # one inflated stream or ZIP member
SCAN_MAX_TOTAL = 256 * 1024 * 1024  # all bytes looked at in one file
SCAN_MAX_DEPTH = 6
SCAN_MAX_SECONDS = 180.0
MIN_STREAM = 4  # an inflated stream shorter than the shortest pattern ("/abc") cannot hold one
MIN_NAME = 3  # characters of an ASCII name
MIN_NAME_WIDE = 2  # a name with a non-ASCII letter (Cyrillic, CJK) is distinctive from two characters
STEP_HEADER_MAX = 4 * 1024 * 1024  # the HEADER section of a STEP file must end inside this many bytes
GENERIC_NAMES = frozenset({"public", "shared", "user", "users", "admin", "administrator", "guest", "default", "root", "home"})
TEXT_OUTPUTS = ("run.log", "results.json", "trace.json")
NOTICE = "removed by the privacy scan\n"
USER_FOLDER = "<user folder>"
STEP_AUTHOR_OK = ("", "Fixture Builder")
ACCOUNT_STRINGS = ()  # this run's Onshape account name and e-mail, set by run(); never logged


def default_output():
    """The folder used when none is given: outside every user profile."""
    return DEFAULT_OUTPUT.get(sys.platform, DEFAULT_OUTPUT_OTHER)


def home_dir():
    return os.path.expanduser("~")


def user_names():
    """The user name, the last component of the home folder (a profile leaf such as jsmith.ACME can differ from the user
    name) and that leaf without its .DOMAIN suffix, never empty."""
    names = []
    try:
        names.append(getpass.getuser())
    except Exception:
        pass
    home = home_dir().replace("\\", "/").rstrip("/")
    leaf = home.rsplit("/", 1)[-1]
    names.append(leaf)
    if "." in leaf.strip("."):
        names.append(leaf.split(".", 1)[0])
    out = []
    for name in names:
        if name and name not in out and name.casefold() not in {n.casefold() for n in out}:
            out.append(name)
    return out


GENERIC_MACHINES = frozenset({"localhost", "localdomain", "workgroup", "local", "mshome", "lan", "internal", "domain", "none",
                              "unknown", "nt authority", "builtin", "windows", "linux", "macos", "darwin", "ubuntu", "debian",
                              "fedora", "localhost.localdomain"})


def machine_names():
    """The names of this computer and its domain: host name, COMPUTERNAME, USERDOMAIN and LOGONSERVER, each also as its
    first DNS label. 3 characters or more (2 for a non-ASCII name) and not a generic word such as localhost or WORKGROUP."""
    raw = []
    try:
        raw.append(socket.gethostname())
    except Exception:
        pass
    for key in ("COMPUTERNAME", "USERDOMAIN", "LOGONSERVER"):
        raw.append(os.environ.get(key, "").strip().lstrip("\\/"))
    out, seen = [], set()
    for value in raw:
        for needle in (value.strip(), value.split(".", 1)[0].strip()):
            key = needle.casefold()
            if needle and name_long_enough(needle) and key not in seen and key not in GENERIC_NAMES and key not in GENERIC_MACHINES:
                seen.add(key)
                out.append(needle)
    return out


def shell_documents():
    """The Documents folder when Windows redirects it (the Shell Folders registry key Personal); '' elsewhere."""
    if sys.platform != "win32":
        return ""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as key:
            value, _kind = winreg.QueryValueEx(key, "Personal")
        return ntpath.expandvars(str(value)).strip()
    except Exception:
        return ""


def account_folders():
    """(folder, leaf name or '') for every OneDrive* environment variable value and the redirected Documents folder: places
    in the account that name the person or the employer and lie outside the home folder."""
    found = []
    try:
        for key, value in sorted(os.environ.items()):
            if key.upper().startswith("ONEDRIVE") and isinstance(value, str) and value.strip():
                found.append(value.strip())
    except Exception:
        pass
    documents = shell_documents()
    if documents:
        found.append(documents)
    home_parts = [part.casefold() for part in _split(home_dir())]
    out, seen = [], set()
    for path in found:
        parts = _split(path)
        key = tuple(part.casefold() for part in parts)
        if not parts or key in seen or list(key) == home_parts:
            continue
        seen.add(key)
        leaf = parts[-1] if len(parts) > 1 else ""
        if leaf and (not name_long_enough(leaf) or leaf.casefold() in GENERIC_NAMES or leaf.casefold() == "onedrive"
                     or leaf.casefold() == "documents" or leaf.endswith(":")):
            leaf = ""
        out.append((path, leaf))
    return out


def pattern_names():
    """The user names safe to search for inside a longer text: 3 characters or more and not a generic word."""
    return [name for name in user_names() if name_long_enough(name) and name.casefold() not in GENERIC_NAMES]


def name_long_enough(name):
    return len(name) >= (MIN_NAME if name.isascii() else MIN_NAME_WIDE)


def _split(path):
    return [part for part in re.split(r"[\\/]+", str(path)) if part]


def output_refusal(output):
    """Why an output folder is refused, or '' when it is outside the user profile. Never names the user."""
    candidates = {str(output)}
    try:
        candidates.add(str(Path(output).expanduser().resolve()))
    except (OSError, RuntimeError, ValueError):
        pass
    homes = {home_dir()}
    try:
        homes.add(str(Path(home_dir()).resolve()))
    except (OSError, RuntimeError, ValueError):
        pass
    exact = {name.casefold() for name in user_names() if name.casefold() not in GENERIC_NAMES}
    inside = [name.casefold() for name in pattern_names()]
    folders = []
    for folder, leaf in account_folders():
        folders.append(([part.casefold() for part in _split(folder)], leaf.casefold()))
        try:
            folders.append(([part.casefold() for part in _split(Path(folder).resolve())], leaf.casefold()))
        except (OSError, RuntimeError, ValueError):
            pass
    for text in sorted(candidates):
        parts = [part.casefold() for part in _split(text)]
        for home in homes:
            home_parts = [part.casefold() for part in _split(home)]
            if home_parts and parts[:len(home_parts)] == home_parts:
                return "inside your home folder"
        for folder_parts, leaf in folders:
            if (folder_parts and parts[:len(folder_parts)] == folder_parts) or (leaf and leaf in parts):
                return "is inside a folder of your account (OneDrive or Documents)"
        if any(part in exact for part in parts) or any(name in part for part in parts for name in inside):
            return "has your user name in a folder name"
        if "onedrive" in text.casefold():
            return "is inside OneDrive"
    return ""


def require_output_outside_profile(output):
    why = output_refusal(output)
    if why:
        raise ValueError("The output folder %s. Fixture files must not be written where your user name is part of the "
                         "path (home folder, a folder named after you, OneDrive). Use the default folder %s or another "
                         "folder outside your profile." % (why, default_output()))


def _flexible(text):
    """A regex for a path that accepts either slash, runs of slashes (JSON-escaped backslashes) and any letter case."""
    return r"[\\/]+".join(re.escape(part) for part in _split(text))


_PART = r"[^\\/\s\"'<>|:;,!?()\[\]{}*]"  # one path component in running text
_TERM = "\"'<>|\r\n\0"  # a quote, a bracket of a path, a pipe or a line end ends a path
_REST = "[^" + _TERM + "]*"  # after the head of a user-folder path: to the end of the line or a quote, <, > or |
_NOT_A_PERSON = r"(?!(?:Public|Default|All Users|Shared)(?![A-Za-z0-9_~.\-]))"  # only these exact folder names are shared
_WIN_USERS = re.compile(r"[A-Za-z]:[\\/]+Users[\\/]+" + _NOT_A_PERSON + r"([^\\/" + _TERM + "]+)" + _REST, re.I)
_POSIX_USERS = re.compile(r"[\\/]+(?:Users|home)[\\/]+" + _NOT_A_PERSON + r"([^\\/" + _TERM + "]+)" + _REST, re.I)
_UNC = re.compile(r"(?<![:A-Za-z0-9._\\])\\{2,}[A-Za-z0-9._$~-]{2,}(?=[\\/])" + _REST)
MACHINE = "<machine>"
SHARE = "<share>"
USER = "<user>"
_NOT_ALNUM_BEFORE = r"(?<![^\W_])"  # not a letter or digit (of any script) before
_NOT_ALNUM_AFTER = r"(?![^\W_])"


def _words(names):
    """A word match: the names, not inside a longer run of letters and digits. A binary length byte, a tab, a quote, a
    line start or the start of the data before it all count as a border."""
    return _NOT_ALNUM_BEFORE + "(?:" + "|".join(re.escape(n) for n in sorted(names, key=len, reverse=True)) + ")" + _NOT_ALNUM_AFTER


def word_long_enough(name):
    """A name searched for as a word anywhere in a text: 4 characters or more (2 for a non-ASCII name)."""
    return len(name) >= (4 if name.isascii() else MIN_NAME_WIDE)


def word_names():
    return [name for name in pattern_names() if word_long_enough(name)]


def scrub(text):
    """Replace the home folder, any other C:\\Users\\<x>, /Users/<x> or /home/<x>, a \\\\server\\share path and the OneDrive
    and Documents folders of the account, each with everything after it, with a token (~ or %USERPROFILE% for the home
    folder, <user folder>, <share>); a path component that holds the user name, and the machine name. The rest of a path
    runs to the end of the line, a quote, <, > or |, spaces and dots included."""
    text = str(text)
    home = home_dir()
    windows = "\\" in home or bool(re.match(r"[A-Za-z]:", home)) or sys.platform == "win32"
    token = "%USERPROFILE%" if windows else "~"
    own = {name.casefold() for name in user_names()}
    if _split(home):
        text = re.sub(_flexible_home(home) + _REST, lambda m: token, text, flags=re.I)

    def is_own(first):
        first = first.casefold()
        return any(first.startswith(name) and not first[len(name):len(name) + 1].isalnum() for name in own)

    def users(match):
        return token if is_own(match.group(1)) else USER_FOLDER

    def folder(name):
        core = name.rstrip(". ")
        return (token if core.casefold() in own else USER_FOLDER) + name[len(core):]
    text = _WIN_USERS.sub(users, text)
    text = _POSIX_USERS.sub(users, text)
    text = _UNC.sub(SHARE, text)
    for path, leaf in account_folders():
        text = re.sub(_flexible_home(path) + _REST, USER_FOLDER, text, flags=re.I)
        if leaf:
            text = re.sub(r"(?<=[\\/])" + re.escape(leaf) + r"(?![A-Za-z0-9_\-])" + _REST, USER_FOLDER, text, flags=re.I)
    for name in pattern_names():
        text = re.sub(r"(?<=[\\/])" + _PART + "*" + re.escape(name) + _PART + "*", lambda m: folder(m.group(0)), text,
                      flags=re.I)
    names = word_names()
    if names:
        text = re.sub(_words(names), lambda m: token if m.group(0).casefold() in own else USER_FOLDER, text, flags=re.I)
    names = machine_names()
    if names:
        text = re.sub(_words(names), MACHINE, text, flags=re.I)
    return text


def _flexible_home(home):
    """The regex for the home folder: its own leading slash or drive is kept in the match."""
    drive = re.match(r"[A-Za-z]:", home)
    lead = "" if drive else r"[\\/]+"
    return lead + _flexible(home) + r"(?![A-Za-z0-9_.\-])"


def scrub_value(value):
    if isinstance(value, str):
        return scrub(value)
    if isinstance(value, list):
        return [scrub_value(item) for item in value]
    if isinstance(value, dict):
        return {key: scrub_value(item) for key, item in value.items()}
    return value


def identity_strings(info):
    """The strings of an Onshape account that must not reach a file: name, first and last name, e-mail and its local
    part. Three characters or more and not a generic word."""
    values = []
    if isinstance(info, dict):
        for key in ("name", "firstName", "lastName", "email"):
            if isinstance(info.get(key), str):
                values.append(info[key])
        if isinstance(info.get("email"), str) and "@" in info["email"]:
            values.append(info["email"].split("@", 1)[0])
    out, seen = [], set()
    for value in values:
        value = " ".join(value.split())[:200]
        if name_long_enough(value) and value.casefold() not in GENERIC_NAMES and value.casefold() not in seen:
            seen.add(value.casefold())
            out.append(value)
    return out


def set_account(strings):
    global ACCOUNT_STRINGS
    ACCOUNT_STRINGS = tuple(strings)


class PrivacyLimit(Exception):
    pass


_SHARED_PROFILE = r"(?:Shared|Public|Default|All Users)(?![A-Za-z0-9_~.\-])"  # profile folders that are not a person


def privacy_patterns():
    """Text patterns by kind, built for the current user from text (never from latin-1 bytes, so a Cyrillic or CJK name is
    a pattern like any other). They run on text views of the bytes: UTF-8, latin-1 and UTF-16LE at both alignments. Kinds
    are the only thing ever reported."""
    patterns = {
        # with or without a drive letter, either slash; Public, Default, All Users and Shared are not a person
        "windows-users-path": re.compile(r"(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!" + _SHARED_PROFILE + r")[^\\/\0\"<>|:*?\r\n]{1,64}", re.I),
        "posix-home-path": re.compile(r"/(?:home|Users)/(?!" + _SHARED_PROFILE + r")[^/\0\s]{1,64}", re.I),
        "onedrive": re.compile(r"OneDrive", re.I),
        "unc-path": re.compile(r"\\\\[A-Za-z0-9._-]{2,}\\"),
    }
    home = home_dir()
    if _split(home):
        lead = "" if re.match(r"[A-Za-z]:", home) else r"[\\/]+"
        patterns["home-path"] = re.compile(lead + _flexible(home), re.I)
    names = pattern_names()
    if names:
        slash = r"[\\/]+(?:" + "|".join(re.escape(n) for n in names) + r")(?![\w.\-])"
        words = word_names()
        patterns["user-name"] = re.compile(slash + ("|" + _words(words) if words else ""), re.I)
    machines = machine_names()
    if machines:  # not inside a longer word; the first DNS label counts too
        patterns["machine-name"] = re.compile(_words(machines), re.I)
    places = []
    for folder, leaf in account_folders():
        places.append(("" if re.match(r"[A-Za-z]:", folder) else r"[\\/]+") + _flexible(folder))
        if leaf:
            places.append(r"[\\/]+" + re.escape(leaf))
    if places:
        patterns["user-folder"] = re.compile("(?:" + "|".join(places) + r")(?![\w])", re.I)
    words = [r"\s+".join(re.escape(w) for w in value.split()) for value in ACCOUNT_STRINGS]
    if words:  # bounded by anything but a letter or digit, so "ari" does not match "variable"
        patterns["account-identity"] = re.compile(_NOT_ALNUM_BEFORE + "(?:" + "|".join(words) + ")" + _NOT_ALNUM_AFTER, re.I)
    return patterns


def _byte_class(values):
    return b"[" + b"".join(b"\\x%02x" % value for value in sorted(set(values))) + b"]"


_ZLIB_HEADERS = frozenset((cmf, flg) for cmf in range(0x08, 0x88, 0x10) for flg in range(256)
                          if (cmf * 256 + flg) % 31 == 0 and not flg & 0x20)
_ZLIB_RE = re.compile(b"(?=" + _byte_class(h[0] for h in _ZLIB_HEADERS) + _byte_class(h[1] for h in _ZLIB_HEADERS) + b")")
_GZIP_RE = re.compile(rb"(?=\x1f\x8b\x08)")
_ZIP_RE = re.compile(rb"(?=PK\x03\x04)")
# A raw-deflate stream at no known place: its first block is the last one and fixed (BFINAL=1, BTYPE=01), or dynamic
# (BFINAL=1, BTYPE=10) with HLIT and HDIST in range. Streams at offset 0, after a ZIP local header, after a zlib or gzip
# header are tried whatever their first block.
_RAW_RE = re.compile(_byte_class(b for b in range(256) if b & 7 == 3) + b"|" + _byte_class(
    b for b in range(256) if b & 7 == 5 and (b >> 3) <= 29) + b"(?=" + _byte_class(b for b in range(256) if b & 31 <= 29) + b")")
SKIP_COVERED_MIN_OUTPUT = 1024  # bytes a stream must inflate to before the scan skips the input it covers
_TEXT_RE = re.compile(rb"[\t\n\r\x20-\x7e]{24}")  # a deflate stream does not start with 24 printable bytes


class PrivacyScan:
    def __init__(self, patterns=None):
        self.patterns = patterns or privacy_patterns()
        self.wide = any(not pattern.pattern.isascii() for pattern in self.patterns.values())
        self.total = 0
        self.deadline = time.monotonic() + SCAN_MAX_SECONDS

    def tick(self, size):
        self.total += size
        if self.total > SCAN_MAX_TOTAL or time.monotonic() > self.deadline:
            raise PrivacyLimit("scan-limit")

    def views(self, data):
        """Text views of the bytes, one at a time: ASCII, else UTF-8 and latin-1; and UTF-16LE at both alignments when the
        data holds a zero byte or a pattern holds a non-ASCII letter (a CJK name in UTF-16 holds no zero byte)."""
        if data.isascii():
            yield data.decode("ascii")
        else:
            yield data.decode("utf-8", "replace")
            yield data.decode("latin-1")
        if self.wide or 0 in data:
            for start in (0, 1):
                yield data[start:].decode("utf-16-le", "replace")

    def kinds(self, data):
        found = set()
        for view in self.views(data):
            for kind, pattern in self.patterns.items():
                if kind not in found and pattern.search(view):
                    found.add(kind)
        return found

    def inflate(self, view, size, offset, mode):
        """(inflated bytes, offset where the stream ends, finished) of the stream that starts at offset, or None. A stream
        that runs to the end of the data without finishing (a cut-off file) gives what it inflated so far, finished False:
        its bytes are looked at but not counted and not scanned for streams of their own. Only a stream that decodes counts: a candidate header that ends in an error, or in fewer than MIN_STREAM bytes, gives None and its output is
        not counted. A stream that decodes past SCAN_MAX_BYTES is kept out of memory but still followed to its end: when
        it finishes or runs to the end of the data it is a scan-limit, when it ends in an error it was no stream."""
        decoder = zlib.decompressobj(mode)
        chunks, cursor, got, over, pending = [], offset, 0, False, b""
        try:
            while True:
                if not pending:
                    if decoder.eof or cursor >= size:
                        break
                    stop = min(cursor + (64 if cursor == offset else 65536), size)
                    pending = view[cursor:stop]
                    cursor = stop
                self.tick(0)
                part = decoder.decompress(pending, 1 << 20)
                pending = decoder.unconsumed_tail
                got += len(part)
                if got > SCAN_MAX_BYTES:
                    over, chunks = True, []
                elif not over:
                    chunks.append(part)
                if decoder.eof:
                    break
        except zlib.error:
            return None
        if over:
            raise PrivacyLimit("scan-limit")
        if got < MIN_STREAM:
            return None
        return b"".join(chunks), (cursor - len(decoder.unused_data) if decoder.eof else size), decoder.eof

    def streams(self, data):
        """Yield the inflated bytes of every zlib, gzip and raw-deflate stream, and each ZIP local-header name, bounded.
        Deflate is tried where a header says a stream starts, not at every byte."""
        size = len(data)
        if size < 2:
            return
        view = memoryview(data)
        heads = [(0, -15)]
        for match in _ZLIB_RE.finditer(data):
            offset = match.start()
            if (data[offset], data[offset + 1]) in _ZLIB_HEADERS:
                heads.append((offset, 15))
        for match in _GZIP_RE.finditer(data):
            heads.append((match.start(), 31))
        for match in _ZIP_RE.finditer(data):
            offset = match.start()
            if offset + 30 > size:
                continue
            method = data[offset + 8] | data[offset + 9] << 8
            name_len = data[offset + 26] | data[offset + 27] << 8
            extra_len = data[offset + 28] | data[offset + 29] << 8
            yield b"/" + bytes(data[offset + 30:offset + 30 + name_len]), False
            if method == 8:
                heads.append((offset + 30 + name_len + extra_len, -15))
        heads.sort()
        spans, consumed = [], 0
        for count, (offset, mode) in enumerate(heads):
            if count % 256 == 0:
                self.tick(0)
            if offset < consumed or offset >= size:
                continue
            found = self.inflate(view, size, offset, mode)
            if found is None:
                continue
            # A few random bytes can form a valid tiny deflate block (03 00): only a stream with real output covers its
            # bytes, so a short one never hides a stream that starts right behind it.
            if len(found[0]) >= SKIP_COVERED_MIN_OUTPUT:
                spans.append((offset, found[1]))
                consumed = max(found[1], offset + 1)
            yield found[0], found[2]
        pos, index, count = 0, 0, 0
        while True:
            match = _RAW_RE.search(data, pos)
            if match is None:
                break
            offset = match.start()
            while index < len(spans) and spans[index][1] <= offset:
                index += 1
            if index < len(spans) and spans[index][0] <= offset:
                pos = spans[index][1]
                continue
            pos = offset + 1
            count += 1
            if count % 1024 == 0:
                self.tick(0)
            if _TEXT_RE.match(data, offset):
                continue
            found = self.inflate(view, size, offset, -15)
            if found is None:
                continue
            if len(found[0]) >= SKIP_COVERED_MIN_OUTPUT:
                pos = max(found[1], offset + 1)
            yield found[0], found[2]

    def scan(self, data, depth=0):
        if depth > SCAN_MAX_DEPTH or len(data) > SCAN_MAX_BYTES:
            raise PrivacyLimit("scan-limit")
        self.tick(len(data))
        found = self.kinds(data)
        archive = None
        if data[:4] == b"PK\x03\x04" or data[:4] == b"PK\x05\x06":
            try:
                archive = zipfile.ZipFile(BytesIO(data))
            except (zipfile.BadZipFile, OSError):
                archive = None
        if archive is not None:
            with archive:
                found |= self.kinds(("\n/" + "\n/".join(archive.namelist())).encode("utf-8", "replace"))
                for info in archive.infolist():
                    if info.is_dir():
                        continue
                    if info.file_size > SCAN_MAX_BYTES:
                        raise PrivacyLimit("scan-limit")
                    try:
                        member = archive.read(info)
                    except (zipfile.BadZipFile, zlib.error, NotImplementedError, RuntimeError, OSError):
                        raise PrivacyLimit("scan-limit")
                    found |= self.scan(member, depth + 1)
            return found  # members are the inflated form of every deflate stream a ZIP holds
        for stream, finished in self.streams(data):
            if finished:
                found |= self.scan(stream, depth + 1)
            else:  # a cut-off stream, or a ZIP member name: looked at, not counted, no streams inside it
                found |= self.kinds(stream)
        return found


def privacy_kinds(data):
    """The pattern kinds a file's bytes hold; 'scan-limit' when the bounded scan could not finish, 'scan-error' when it
    failed for any other reason (a file is never taken as clean on an error)."""
    try:
        return PrivacyScan().scan(data)
    except PrivacyLimit as exc:
        return {str(exc)}
    except Exception:
        return {"scan-error"}


def _step_strings(text):
    """The string literals of one STEP parameter list, nested lists flattened; None when it does not parse."""
    out, i, n = [], 0, len(text)
    while i < n:
        char = text[i]
        if char == "'":
            j, value = i + 1, []
            while True:
                if j >= n:
                    return None
                if text[j] == "'":
                    if j + 1 < n and text[j + 1] == "'":
                        value.append("'")
                        j += 2
                        continue
                    break
                value.append(text[j])
                j += 1
            out.append("".join(value))
            i = j + 1
        else:
            i += 1
    return out


STEP_SUFFIXES = (".step", ".stp")
# a STEP string escape that holds a backslash but is not a path separator: \X2\...\X0\, \X4\...\X0\, \X\HH, \S\c, \P?\
_STEP_ESCAPE = re.compile(r"\\X2\\(?:[0-9A-Fa-f]{4})+\\X0\\|\\X4\\(?:[0-9A-Fa-f]{8})+\\X0\\|\\X\\[0-9A-Fa-f]{2}|\\S\\.|\\P[A-I]\\")


def is_step_name(name):
    return str(name).lower().endswith(STEP_SUFFIXES)


def _step_name_has_path(value):
    return bool(re.search(r"[\\/]", _STEP_ESCAPE.sub("", value)))


def _step_bare_name(value):
    """The file name of a STEP name field holding a path, or None when it cannot be told safely. STEP writes one backslash
    as two; runs of either slash are one separator."""
    out, pos = [], 0
    for match in _STEP_ESCAPE.finditer(value):
        out.append((value[pos:match.start()], False))
        out.append((match.group(0), True))
        pos = match.end()
    out.append((value[pos:], False))
    # split at separators outside the escapes
    parts, current = [], ""
    for text, escape in out:
        if escape:
            current += text
            continue
        pieces = re.split(r"[\\/]+", text)
        current += pieces[0]
        for piece in pieces[1:]:
            parts.append(current)
            current = piece
    name = re.sub(r"^[A-Za-z]:", "", current)
    if not name.strip() or name in (".", ".."):
        return None
    return name


def _step_matching(text, start):
    """The index of the ')' that closes the '(' at start, outside quotes; None when it does not close."""
    depth, quoted = 0, False
    for index in range(start, len(text)):
        char = text[index]
        if char == "'":
            quoted = not quoted
        elif not quoted and char == "(":
            depth += 1
        elif not quoted and char == ")":
            depth -= 1
            if depth == 0:
                return index
    return None


def _step_fields(body):
    """(start, end) spans of the top-level, comma-separated fields of a parameter list body."""
    spans, depth, quoted, cut = [], 0, False, 0
    for index, char in enumerate(body):
        if char == "'":
            quoted = not quoted
        elif not quoted and char == "(":
            depth += 1
        elif not quoted and char == ")":
            depth -= 1
        elif not quoted and depth == 0 and char == ",":
            spans.append((cut, index))
            cut = index + 1
    spans.append((cut, len(body)))
    return spans


def _step_header(data):
    """(text, header end, FILE_NAME entities as (open paren, close paren)) of a STEP file's HEADER section, or None when
    the file has no HEADER section, or 'open' when the section does not end inside STEP_HEADER_MAX bytes or an entity does
    not parse. The whole section is read, not a prefix."""
    text = bytes(data[:STEP_HEADER_MAX]).decode("latin-1")
    start = text.find("HEADER;")
    if start < 0:
        return None
    end = None
    for match in re.finditer(r"ENDSEC\s*;", text[start:]):
        if text.count("'", start, start + match.start()) % 2 == 0:
            end = start + match.start()
            break
    if end is None:
        return "open"
    entities = []
    for match in re.finditer(r"FILE_NAME\s*\(", text[start:end]):
        if text.count("'", start, start + match.start()) % 2:
            continue
        open_at = start + match.end() - 1
        close = _step_matching(text, open_at)
        if close is None or close >= end:
            return "open"
        entities.append((open_at, close))
    return text, end, entities


def step_author_problem(data):
    """True when a STEP file's FILE_NAME holds a path in its name field, or names an author or organization other than
    'Fixture Builder'. The whole HEADER section is read (up to STEP_HEADER_MAX bytes); a header that does not end there, or
    that cannot be read, counts as a problem."""
    header = _step_header(data)
    if header is None:
        return False
    if header == "open":
        return True
    text, _, entities = header
    for open_at, close in entities:
        body = text[open_at + 1:close]
        fields = [body[a:b] for a, b in _step_fields(body)]
        if len(fields) < 4:
            return True
        names = _step_strings(fields[0])
        if names is None or len(names) > 1 or any(_step_name_has_path(n) for n in names):
            return True
        for field in fields[2:4]:
            values = _step_strings(field)
            if values is None or any(value.strip() not in STEP_AUTHOR_OK for value in values):
                return True
    return False


def step_rewrite_header(data):
    """The STEP bytes with every FILE_NAME name field cut to a bare file name and every author and organization list set to
    ('') , the rest byte-identical; None when the header cannot be rewritten safely (it does not end, an entity does not
    parse, a name field is not one string, a path leaves no file name)."""
    header = _step_header(data)
    if header is None:
        return bytes(data)
    if header == "open":
        return None
    text, _, entities = header
    edits = []
    for open_at, close in entities:
        body = text[open_at + 1:close]
        spans = _step_fields(body)
        if len(spans) < 4:
            return None
        a, b = spans[0]
        names = _step_strings(body[a:b])
        if names is None or len(names) != 1 or body[a:b].strip().count("'") < 2:
            return None
        if _step_name_has_path(names[0]):
            bare = _step_bare_name(body[a:b].strip()[1:-1])
            if bare is None:
                return None
            lead = body[a:b][:len(body[a:b]) - len(body[a:b].lstrip())]
            edits.append((open_at + 1 + a, open_at + 1 + b, lead + "'" + bare + "'"))
        for index in (2, 3):
            a, b = spans[index]
            values = _step_strings(body[a:b])
            if values is None or any(value.strip() not in STEP_AUTHOR_OK for value in values):
                lead = body[a:b][:len(body[a:b]) - len(body[a:b].lstrip())]
                edits.append((open_at + 1 + a, open_at + 1 + b, lead + "('')"))
    out, pos = [], 0
    for a, b, new in sorted(edits):
        out.append(text[pos:a])
        out.append(new)
        pos = b
    out.append(text[pos:])
    head_len = len(text)
    result = ("".join(out)).encode("latin-1", "strict") + bytes(data[head_len:])
    return None if step_author_problem(result) else result


def clean_step_file(path):
    """Rewrite a loose STEP file's header in place when it needs it. Silent when it cannot: the scan then fails the file."""
    try:
        data = Path(path).read_bytes()
        if step_author_problem(data):
            new = step_rewrite_header(data)
            if new is not None:
                Path(path).write_bytes(new)
    except Exception:
        pass


def clean_step_members(path):
    """The same for each STEP member of a ZIP bundle: the bundle is written again with that member's header changed and
    every other member, name, date and compression kept."""
    tmp = None
    try:
        with zipfile.ZipFile(path) as archive:
            infos = archive.infolist()
            changed = {}
            for info in infos:
                if is_step_name(info.filename) and not info.is_dir() and info.file_size <= SCAN_MAX_BYTES:
                    data = archive.read(info)
                    if step_author_problem(data):
                        new = step_rewrite_header(data)
                        if new is not None:
                            changed[info.filename] = new
            if not changed:
                return
            tmp = str(path) + ".rewrite"
            with zipfile.ZipFile(tmp, "w") as out:
                out.comment = archive.comment
                for info in infos:
                    new = changed.get(info.filename)
                    out.writestr(info, new if new is not None else archive.read(info), compress_type=info.compress_type)
        os.replace(tmp, path)
        tmp = None
    except Exception:
        pass
    finally:
        if tmp:
            try:
                os.unlink(tmp)
            except OSError:
                pass


def step_kinds(name, data):
    """'step-author' for a kept STEP file, or a STEP member of a bundle, whose header names an author, holds a path in the
    name field or does not end in time; 'scan-limit' for a STEP member too large to read; 'scan-error' for a ZIP that
    cannot be read."""
    try:
        if is_step_name(name):
            return {"step-author"} if step_author_problem(data) else set()
        if data[:4] == b"PK\x03\x04":
            with zipfile.ZipFile(BytesIO(data)) as archive:
                for info in archive.infolist():
                    if is_step_name(info.filename):
                        if info.file_size > SCAN_MAX_BYTES:
                            return {"scan-limit"}
                        if step_author_problem(archive.read(info)):
                            return {"step-author"}
    except Exception:
        return {"scan-error"}
    return set()


def scan_file(path):
    """The pattern kinds a file holds; {'scan-error'} when it could not be read or scanned."""
    try:
        data = Path(path).read_bytes()
        return privacy_kinds(data) | step_kinds(Path(path).name, data)
    except Exception:
        return {"scan-error"}


def remove_file(path):
    """Leave no dirty bytes: delete the file, else empty it, else overwrite it in place. Returns what was done."""
    path = str(path)
    for _ in range(2):
        try:
            os.unlink(path)
            return "deleted"
        except FileNotFoundError:
            return "deleted"
        except Exception:
            continue
    try:
        with open(path, "wb"):
            pass
        if os.path.getsize(path) == 0:
            return "emptied"
    except Exception:
        pass
    try:
        size = os.path.getsize(path)
        with open(path, "r+b") as handle:
            left = size
            while left > 0:
                handle.write(b"\0" * min(left, 1 << 20))
                left -= 1 << 20
            handle.flush()
        return "overwritten"
    except Exception:
        return "not removed"


FILE_KINDS = (("onshape-bundle", "bundle"), (".step", "STEP"), (".pdf", "PDF"), (".dxf", "DXF"), (".drawing.json", "drawing JSON"))
SCAN_FAILED = {"scan-limit", "scan-error"}


def file_kind(name):
    return next((label for suffix, label in FILE_KINDS if str(name).endswith(suffix)), "file")


class PrivacyError(Exception):
    """A kept file held a user path and was deleted; `kept` names the files that were clean."""

    def __init__(self, message, kept):
        super().__init__(message)
        self.kept = kept


def refuse_file(path, name, kinds):
    """Remove a file that must not stay and say why, by file kind and pattern kinds only."""
    how = remove_file(path)
    kind = file_kind(name)
    if set(kinds) <= SCAN_FAILED:
        text = "%s could not be scanned clean (%s)" % (kind, ", ".join(sorted(kinds)))
    else:
        text = "%s holds a user path (%s)" % (kind, ", ".join(sorted(kinds)))
    if how != "deleted":
        text += "; it could not be deleted and was %s" % how if how != "not removed" else "; it could not be removed"
    return text


def fingerprint(path):
    try:
        info = os.stat(path)
        return (info.st_size, info.st_mtime_ns)
    except OSError:
        return None


def privacy_check_files(root, names, verified=None):
    """Scan each kept file; remove one that holds a user path or cannot be scanned. Every file is handled, whatever
    happens to another. The error names the file kind and pattern kinds only."""
    problems, kept = [], []
    for name in names:
        path = Path(root) / name
        if is_step_name(name):
            clean_step_file(path)
        elif name.endswith(".onshape-bundle"):
            clean_step_members(path)
        kinds = scan_file(path)
        if not kinds:
            if verified is not None:
                verified[str(path)] = fingerprint(path)
            kept.append(name)
            continue
        problems.append(refuse_file(path, name, kinds))
    if problems:
        raise PrivacyError("privacy: " + "; ".join(problems), kept)
    return kept


def sweep_folder(root, verified=None):
    """Scan every file under the run folder that was not checked as a kept file (a partial bundle, a file written before
    an exception), except the three text outputs. Returns (problems, removed names relative to the folder)."""
    problems, removed, paths = [], [], []
    root = Path(root)
    try:
        def unreadable(exc):
            raise exc  # a folder that cannot be listed is a failure, not an empty folder
        for base, dirs, files in os.walk(root, onerror=unreadable):
            paths.extend(Path(base) / name for name in files)
            paths.extend(Path(base) / name for name in dirs if os.path.islink(Path(base) / name))
    except Exception:
        problems.append("the run folder could not be listed")
    for path in sorted(paths):
        try:
            rel = path.relative_to(root)
        except ValueError:
            continue
        if len(rel.parts) == 1 and rel.name in TEXT_OUTPUTS:
            continue
        if os.path.islink(path):
            kinds = {"scan-error"}
        elif verified is not None and verified.get(str(path)) is not None and verified.get(str(path)) == fingerprint(path):
            continue
        else:
            kinds = scan_file(path)
            if not kinds and verified is not None:
                verified[str(path)] = fingerprint(path)  # a later sweep of the same folder does not scan it again
        if kinds:
            problems.append(refuse_file(path, path.name, kinds))
            removed.append(rel.as_posix())
    return problems, removed


def scan_text_output(path):
    """Byte-scan a log or results file. A hit or an error replaces its content with a short notice."""
    kinds = scan_file(path)
    if kinds:
        try:
            Path(path).write_text(NOTICE, encoding="utf-8")
        except Exception:
            remove_file(path)
    return kinds


def new_output_folder(parent, base):
    parent = Path(parent)
    try:
        parent.mkdir(parents=True, exist_ok=True)
        for number in range(1, 100000):
            folder = parent / (base if number == 1 else base + "-" + str(number))
            try:
                folder.mkdir()
            except FileExistsError:
                continue
            return folder
    except PermissionError:
        raise OutputFolderError("The output folder cannot be created: permission denied. Choose a folder you can write to.")
    except OSError as exc:
        raise OutputFolderError("The output folder cannot be created (%s). Choose a folder you can write to."
                                % (exc.strerror or type(exc).__name__))
    raise OutputFolderError("No free output folder name under the output folder")


class OutputFolderError(Exception):
    """The output folder cannot be made; the text names no path."""



# ---------- assemblies: one Part Studio per component part, one Assembly element per assembly ----------
# An assembly design is built the way Onshape's UI does it: each component part in its own Part Studio (the Builder path of a
# part design, answer key included), one Assembly element per assembly (a subassembly is an Assembly element of its own), one
# instance per placement, an absolute transform per instance, the fixed / hidden / suppressed state of the instances, then the
# mates (a BTMMateConnector-66 on each entity, a BTMMate-64 between two connectors). No assembly endpoint had been exercised
# when this block was written: each name marked "sitting" is what the first assembly sitting confirms. A refusal names the
# fields that were sent, so a wrong name shows up in the first run.
ASM_NEW = "/assemblies/d/%s/w/%s"  # POST {name} -> {id}
ASM_BASE = "/assemblies/d/%s/w/%s/e/%s"  # GET -> rootAssembly.instances and rootAssembly.occurrences (path, transform, fixed, hidden)
ASM_INSTANCES = "/instances"  # POST {documentId, elementId, isWholePartStudio | isAssembly}
ASM_TRANSFORMED = "/transformedinstances"  # POST {transformGroups: [{instances: [instance params], transform: 16 numbers}]}
ASM_INSTANCE_ID = ("instanceId", "id")  # sitting: the field of the insert response that holds the new instance id
ASM_TRANSFORMS = "/occurrencetransforms"  # POST {occurrences: [{path}], transform: 16 numbers row-major in meters, isRelative: false}
ASM_MODIFY = "/modify"  # BTAssemblyModificationParams
ASM_FEATURES = "/features"  # POST {feature}
OFF_TO_SIDE = (70.0, 0.0, 0.0)  # mm: where every program puts a part placed "off_to_side_default"
TOL_ROT = 1e-4  # entries of a rotation matrix: the answer key rounds them to six decimals
EPS_ENTRY = 1e-9  # a matrix entry that is zero
MATE_TYPES = {"rigid": "FASTENED", "revolute": "REVOLUTE", "slider": "SLIDER", "cylindrical": "CYLINDRICAL", "planar": "PLANAR",
              "ball": "BALL"}  # BTMMate-64 mateType (Onshape also has PARALLEL, PIN_SLOT and TANGENT mates; this builder posts none of them)
CONSTRAINT_MATES = {"mate": ("PLANAR", False), "flush": ("PLANAR", True), "insert": ("REVOLUTE", False), "tangent": ("TANGENT", False)}  # (mate type, flip one connector)
INFERENCE = {"face": "CENTROID", "edge": "CENTROID", "origin": "POINT"}  # sitting: BTMInferenceQueryWithOccurrence-1083 inferenceType
CONNECTOR_ORIGIN = "ON_ENTITY"  # sitting: the originType value of a connector put on an entity
# sitting: limit parameters of a mate, by joint kind and answer-key limit: (lowest value id, highest value id, unit)
LIMIT_PARAMS = {
    "revolute": {"rotation_deg": ("minimumRotation", "maximumRotation", "deg")},
    "slider": {"travel_mm": ("minimumOffset", "maximumOffset", "mm")},
    "cylindrical": {"travel_mm": ("minimumOffset", "maximumOffset", "mm"), "rotation_deg": ("minimumRotation", "maximumRotation", "deg")},
    "planar": {"u_mm": ("minimumOffsetX", "maximumOffsetX", "mm"), "v_mm": ("minimumOffsetY", "maximumOffsetY", "mm"),
               "rotation_deg": ("minimumRotation", "maximumRotation", "deg")},
    "ball": {"cone_half_angle_deg": (None, "maximumConeAngle", "deg")},
}
NO_ASM_OP = {
    "pattern": "an assembly Pattern feature (builders/tests/onshape_assembly_featurespecs.json: patternType, seeds, direction, "
               "distance, instanceCount) is scripted for a single linear X, Y or Z direction, including subassembly seeds",
    "mirror": "an assembly Mirror feature (the seed instances, a mirror plane query, and for a new part a mirrored Part Studio) is "
              "outside the instance, transform and mate vocabulary this builder drives",
    "move": "dragging a part of a flexible subassembly needs the flexible state of the subassembly instance and a mate inside it, "
            "neither of which is in the instance, transform and mate vocabulary this builder drives",
    "flexible": "the flexible state of a subassembly instance is a property whose endpoint and field name are not grounded",
    "make_virtual": "this builder scripts no virtual component: every instance it inserts refers to an element of a document, "
                    "and breaking that link is not a step it posts",
    "source_edit": "this builder inserts every instance from the current workspace of its Part Studio and never from a version, so it "
                   "scripts no step that updates references after the source is edited",
}
NO_ASM_APP = {
    "model_state": "model states need a configured suppression on an assembly instance (ring suppressed in second); this builder "
                   "posts the Model state list input as a BTMConfigurationParameterEnum-105 table on the assembly element, but "
                   "the only instance suppression it writes is POST /modify suppressionStates, which carries a plain true/false "
                   "value per instance id and no configured value. The public API schema gives BTMSuppressionStateConfigured-2598 "
                   "(configurationParameterId, values of BTMConfiguredValueByEnum-1923) as the suppressionState of an assembly "
                   "tree instance, but no endpoint this builder drives writes an instance's suppressionState, and no stored read "
                   "shows that field on a Model state assembly. Read an assembly whose instance suppression is configured "
                   "by Model state (GET /assemblies/d/{did}/w/{wid}/e/{eid} and its /features) to ground the field and its shape",
    "view_representation": "view representations require saved assembly display states, not transient occurrence hidden flags; "
                           "builders/tests/onshape_featurespecs.json contains no assembly display-state write schema. "
                           "REST write availability is unverified; this is not evidence that Onshape lacks it",
}
NO_ASM_INSERT = {
    "external": "the recipe places linked part files (external); this builder inserts only elements of the document it builds in, so "
                "it scripts no linked-file state",
}
NO_ASM_CONSTRAINT = {
    "angle": "Exact face angle alone leaves five degrees of freedom. builders/tests/onshape_assembly_featurespecs.json "
             "mate offers PLANAR (three freedoms) or FASTENED (zero) with rotationType ABOUT_X/Y/Z and rotation, "
             "but neither preserves the angle-only constraint freedoms; geometryMate only provides tangent contact",

}

NO_AXIS = ("the %s joint runs along the %s axis: this builder puts a connector on a part origin, whose frame has its Z along the "
           "part's Z. That is a limit of this builder, not of Onshape: a joint along another axis needs connectors with a re-oriented "
           "primary axis, and this builder does not choose that connector frame")
IDENTITY = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]


def mat_mul(a, b):
    return [[sum(a[i][k] * b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def mat_vec(a, v):
    return [sum(a[i][k] * v[k] for k in range(3)) for i in range(3)]


def mat_t(a):
    return [[a[j][i] for j in range(3)] for i in range(3)]


def axis_turn(axis, deg):
    """The rotation matrix of a counter-clockwise turn of `deg` degrees about a world axis."""
    c, s = math.cos(math.radians(deg)), math.sin(math.radians(deg))
    return {"X": [[1.0, 0.0, 0.0], [0.0, c, -s], [0.0, s, c]], "Y": [[c, 0.0, s], [0.0, 1.0, 0.0], [-s, 0.0, c]],
            "Z": [[c, -s, 0.0], [s, c, 0.0], [0.0, 0.0, 1.0]]}[axis]


def rotation_of(turns):
    """R = R(last) ... R(first) for turns about the WORLD axes, applied in order (the schema's `turn`)."""
    rot = IDENTITY
    for turn in turns or []:
        if not (isinstance(turn, dict) and turn.get("axis") in AXES and isinstance(turn.get("deg"), (int, float))):
            raise NotScripted("assembly turn %s is not scripted for Onshape yet" % json.dumps(turn))
        rot = mat_mul(axis_turn(turn["axis"], float(turn["deg"])), rot)
    return rot


def transform_16(rot, t):
    """Onshape's 16 numbers, row-major, translation in meters."""
    return [round(v, 12) + 0.0 for row, c in zip(rot, t) for v in list(row) + [c / 1000.0]] + [0.0, 0.0, 0.0, 1.0]


def transform_parts(flat):
    """(R, t in mm) of a row-major 16-number transform in meters."""
    return [[float(flat[4 * i + j]) for j in range(3)] for i in range(3)], [float(flat[4 * i + 3]) * 1000.0 for i in range(3)]


def is_identity(rot, t):
    return all(abs(rot[i][j] - IDENTITY[i][j]) <= EPS_ENTRY for i in range(3) for j in range(3)) and all(abs(c) <= EPS_ENTRY for c in t)


def asm_vec(at):
    if at in (None, "default"):
        return [0.0, 0.0, 0.0]
    if at == "off_to_side_default":
        return list(OFF_TO_SIDE)
    if isinstance(at, list) and len(at) == 3 and all(isinstance(c, (int, float)) for c in at):
        return [float(c) for c in at]
    raise NotScripted("assembly placement %s is not scripted for Onshape yet" % json.dumps(at))


def solve_joint(j, fixed, moving):
    """The mate a motion recipe asks for. `moving` sits at the pose, so its home pose (every degree of freedom at zero) is undone
    from it: the parts are inserted at home, mated with connectors that coincide there, and the moving part is then moved to the pose
    (a transform within the mate's freedom). A connector on a part origin has its frame on the part's axes, so the fixed part's
    connector is that origin moved by the home offset (translation in the part's axes, then a turn about Z), and the moving part's
    connector is its own origin."""
    kind = j.get("kind")
    if kind not in MATE_TYPES:
        raise NotScripted("joint kind %s is not scripted for Onshape yet" % kind)
    axis = j.get("normal" if kind == "planar" else "axis")
    if kind == "planar" and axis != "Z":
        raise NotScripted(NO_AXIS % (kind, axis))
    if kind in ("revolute", "slider", "cylindrical") and axis not in AXES:
        raise NotScripted("builder requires an X, Y or Z joint axis")
    if axis != "Z" and kind in ("revolute", "slider", "cylindrical") and fixed["R"] != IDENTITY:
        raise NotScripted("builder requires unturned parts for non-Z joint connectors")
    if fixed["kind"] != "part" or moving["kind"] != "part":
        raise NotScripted("a %s joint between subassemblies is not scripted (its connectors sit on a part origin)" % kind)
    if moving["grounded"]:
        raise NotScripted("a %s joint moves a grounded part" % kind)
    pose = j.get("pose") or {}
    angle, travel = float(pose.get("angle_deg") or 0.0), float(pose.get("travel_mm") or 0.0)
    rot, t = moving["R"], moving["t"]
    home_rot, home_t = rot, list(t)
    if kind == "revolute":
        home_rot = mat_mul(axis_turn(axis, -angle), rot)
        if j.get("point") is not None:
            p = asm_vec(j["point"])
            home_t = [a + b for a, b in zip(p, mat_vec(axis_turn(axis, -angle), [t[i] - p[i] for i in range(3)]))]
            if math.sqrt(sum((home_t[i] - p[i]) ** 2 for i in range(3) if "XYZ"[i] != axis)) > TOL_MM:
                raise NotScripted("the moving part's origin is off the joint axis, so a connector on its origin is not on the axis")
    elif kind == "slider":
        # the travel moves the part along the joint axis; the limits are measured from the home pose, where the travel is zero
        home_t = [t[i] - (travel if "XYZ"[i] == axis else 0.0) for i in range(3)]
    elif kind == "cylindrical":
        home_rot, home_t = mat_mul(axis_turn(axis, -angle), rot), [t[i] - (travel if "XYZ"[i] == axis else 0.0) for i in range(3)]
    elif kind == "planar":
        pu, pv = float(pose.get("u_mm") or 0.0), float(pose.get("v_mm") or 0.0)
        home_rot, home_t = mat_mul(axis_turn(axis, -angle), rot), [t[0] - pu, t[1] - pv, t[2]]
    elif kind == "ball":
        home_rot = IDENTITY
        if j.get("point") is not None and max(abs(a - b) for a, b in zip(asm_vec(j["point"]), t)) > TOL_MM:
            raise NotScripted("the ball joint point is not the moving part's origin")
    if axis != "Z" and kind in ("revolute", "slider", "cylindrical") and any(abs(home_rot[i][k] - IDENTITY[i][k]) > TOL_ROT for i in range(3) for k in range(3)):
        raise NotScripted("builder requires an unturned home frame for non-Z joint connectors")
    rel_rot = mat_mul(mat_t(fixed["R"]), home_rot)
    if max(abs(rel_rot[2][0]), abs(rel_rot[2][1]), abs(rel_rot[0][2]), abs(rel_rot[1][2]), abs(rel_rot[2][2] - 1.0)) > TOL_ROT:
        raise NotScripted("the moving part's home orientation is not a turn about the fixed part's Z")
    limits = {k: v for k, v in (j.get("limits") or {}).items() if v is not None}
    for key in limits:
        if key not in LIMIT_PARAMS.get(kind, {}):
            raise NotScripted("limit %s of a %s joint is not scripted for Onshape yet" % (key, kind))
    return {"name": "%s %s to %s" % (kind.title(), fixed["name"], moving["name"]), "kind": kind, "mate_type": MATE_TYPES[kind],
            "axis": axis if kind in ("slider", "revolute", "cylindrical") else "Z",
            "fixed": fixed["name"], "moving": moving["name"], "home": (home_rot, home_t), "posed": (rot, list(t)), "limits": limits,
            "offset": mat_vec(mat_t(fixed["R"]), [home_t[i] - fixed["t"][i] for i in range(3)]),
            "turn_deg": math.degrees(math.atan2(rel_rot[1][0], rel_rot[0][0]))}


def model_state_configuration(ops):
    """Configuration input plus suppression intent; intent is not an API suppression payload.

    Keep recipes refused until the assembly-instance field that holds a BTMSuppressionStateConfigured, and that
    type's fields, are grounded by a stored read.
    An enum table alone must never make a model-state recipe count as scripted.
    """
    states = {"master": []}
    active = "master"
    for op in ops:
        if op.get("op") != "model_state":
            continue
        params = op["params"]
        name = params["name"]
        if name in states:
            raise ValueError("duplicate model state %s" % name)
        states[name] = list(params.get("suppress") or [])
        active = params.get("active", "master")
    if active not in states:
        raise ValueError("unknown active model state %s" % active)
    return {"payload": {"configurationParameters": [{
        "btType": "BTMConfigurationParameterEnum-105", "parameterId": "model_state",
        "parameterName": "Model state", "options": [
            {"btType": "BTMEnumOption-592", "option": name, "optionName": name}
            for name in states], "defaultValue": active}]}, "suppressed_by_state": states}


def part_configuration(ops):
    """List input and configured extrude depth for the block Part Studio."""
    config, = [op["part_configuration"] for op in ops if "part_configuration" in op]
    if config["name"] != "Tall" or config["height"] != 12 or config["active"] not in ("Default", "Tall"):
        raise ValueError("unsupported part configuration")
    return {"recipe": config["recipe"], "values_mm": {"Default": 10, "Tall": 12},
            "payload": {"configurationParameters": [{
                "btType": "BTMConfigurationParameterEnum-105", "parameterId": "ConfigInput",
                "parameterName": "Block height", "options": [
                    {"btType": "BTMEnumOption-592", "option": name, "optionName": name}
                    for name in ("Default", "Tall")], "defaultValue": config["active"]}]},
            "depth_parameter": qty("depth", '#ConfigInput == "Tall" ? 12 mm : 10 mm')}


def post_configuration(client, did, wid, eid, payload):
    """Set a Part Studio or Assembly configuration table, without claiming suppression."""
    status, response = client.call("POST", "/elements/d/%s/w/%s/e/%s/configuration" % (did, wid, eid), body=payload)
    if status != 200:
        raise RuntimeError("setting configuration table failed (%s)" % status)
    return response


def parse_assembly(ops, built=()):
    """The normalized plan of one assembly's operations: {subs: [(file, plan)], inserts, mates, joints}. Raises NotScripted.
    `built` names the subassemblies already built when this one is (a subassembly may insert an earlier sibling)."""
    plan = {"subs": [], "inserts": [], "mates": [], "joints": [], "patterns": [], "mirrors": [], "appearances": [], "source_edits": []}
    names, files, mates = {}, set(built), {}

    def known(name):
        if name not in names:
            raise NotScripted("assembly component %s is used before it is inserted" % json.dumps(name))
        return names[name]

    for op in ops:
        kind = op.get("type")
        if kind == "app_specific" and op.get("op") == "appearance":
            params = op.get("params") or {}
            target = params.get("target") or {}
            comp = known(target.get("component") if isinstance(target, dict) else None)
            appearance_checks({"target": "part", "color": params.get("color")})
            if comp["kind"] != "part" or sum(i["ref"] == comp["ref"] for i in plan["inserts"]) != 1:
                raise NotScripted("assembly appearance needs a unique referenced part; shared-instance overrides are not scripted")
            plan["appearances"].append({"recipe": comp["ref"], "color": params["color"]})
            continue
        if kind == "app_specific":
            raise NotScripted("%s: %s" % (op.get("op"), NO_ASM_APP.get(op.get("op"), "not scripted for Onshape yet")))
        if kind != "assembly":
            raise NotScripted("%s inside an assembly is not scripted for Onshape yet" % kind)
        if "part_configuration" in op:
            plan["configuration"] = part_configuration(ops)
            continue
        if "insert" in op:
            ins = op["insert"]
            extra = sorted(set(ins) - {"recipe", "assembly", "name", "at", "turn", "grounded", "external", "config"})
            if extra:
                raise NotScripted("insert option %s: %s" % (extra[0], NO_ASM_INSERT.get(extra[0], "not scripted for Onshape yet")))
            if ("recipe" in ins) == ("assembly" in ins):
                raise NotScripted("an insert names a part recipe or a subassembly, not both or neither")
            sub, ref = "assembly" in ins, ins.get("assembly") or ins.get("recipe")
            if sub and ref not in files:
                raise NotScripted("subassembly %s is inserted before it is built" % ref)
            name = ins.get("name") or ref
            if name in names:
                raise NotScripted("two components are named %s" % name)
            names[name] = {"name": name, "kind": "sub" if sub else "part", "ref": ref, "t": asm_vec(ins.get("at")),
                           "R": rotation_of(ins.get("turn")), "grounded": bool(ins.get("grounded", False)),
                           "hidden": False, "suppressed": False, "external": ins.get("external", False), "configuration": ins.get("config")}
            plan["inserts"].append(names[name])
        elif "subassembly" in op:
            sa = op["subassembly"]
            plan["subs"].append((sa["file"], parse_assembly(sa["ops"], files)))
            files.add(sa["file"])
        elif "source_edit" in op and op.get("update_references"):
            plan["source_edits"].append(op["source_edit"])
        elif "constraint" in op:
            c = op["constraint"]
            if c.get("type") not in CONSTRAINT_MATES:
                raise NotScripted("constraint %s: %s" % (c.get("type"), NO_ASM_CONSTRAINT.get(c.get("type"), "not scripted for Onshape yet")))
            want = "edge" if c["type"] == "insert" else "face"
            for side in ("a", "b"):
                if known(c[side].get("component"))["kind"] != "part":
                    raise NotScripted("a %s constraint names a face or edge of a subassembly instance" % c["type"])
                if want not in c[side]:
                    raise NotScripted("a %s constraint names a %s on each part" % (c["type"], want))
            mate_type, flip = CONSTRAINT_MATES[c["type"]]
            name = c.get("name") or "%s %d" % (c["type"], len(plan["mates"]) + 1)
            mates[name] = {"name": name, "mate_type": mate_type, "flip": flip, "a": c["a"], "b": c["b"], "kind": want,
                           "offset": float(c.get("offset") or 0.0), "suppressed": False, "solution": c.get("solution")}
            plan["mates"].append(mates[name])
        elif "mirror" in op:
            mirror = op["mirror"]
            seed = known(mirror.get("component"))
            mode = mirror.get("mode")
            if mode not in ("instance", "new_part"):
                raise NotScripted("assembly Mirror: mode %s is not scripted for Onshape yet" % json.dumps(mode))
            if seed["kind"] != "part":
                raise NotScripted("assembly Mirror: this builder requires a part seed")
            if mode == "instance" and (seed["R"] != IDENTITY or any(seed["t"])):
                raise NotScripted("assembly Mirror: this builder requires a part seed at the assembly origin")
            if mirror.get("plane", {}).get("normal") not in ("X", "Y", "Z"):
                raise NotScripted("assembly Mirror: this builder requires an axis-normal plane")
            if mirror["name"] in names or any(m["name"] == mirror["name"] for m in plan["mirrors"]):
                raise NotScripted("assembly Mirror: duplicate component name")
            if mode == "new_part":
                part = mirror.get("part")
                if not isinstance(part, str) or not part or part == seed["ref"] or \
                        any(m.get("part") == part for m in plan["mirrors"]):
                    raise NotScripted("assembly Mirror: a new mirrored part needs its own part name")
            plan["mirrors"].append(dict(mirror, mode=mode))
        elif "pattern" in op:
            pattern = op["pattern"]
            if "circular" in pattern:
                c = pattern["circular"]
                seed = known(pattern.get("component"))
                if c.get("axis") != "Z" or not c.get("rotate") or c.get("angle") != 360 or not seed["grounded"] or seed["kind"] != "sub" or seed["R"] != IDENTITY:
                    raise NotScripted("circular assembly builder requires a grounded unturned subassembly and a full rotating world-Z pattern")
            elif not pattern.get("dir1") or pattern["dir1"].get("axis") not in ("X", "Y", "Z") or pattern.get("dir2", {}).get("count", 1) != 1:
                raise NotScripted("assembly Pattern feature: a single linear X, Y or Z direction is required")
            known(pattern.get("component"))
            plan["patterns"].append(pattern)
        elif "joint" in op:
            j = op["joint"]
            fixed, moving = known(j.get("fixed")), known(j.get("moving"))
            joint = solve_joint(j, fixed, moving)
            moving["posed"], moving["home"] = joint["posed"], joint["home"]
            plan["joints"].append(joint)
        elif "mate" in op:
            if op["mate"] not in mates:
                raise NotScripted("mate %s is suppressed before it is made" % op["mate"])
            mates[op["mate"]]["suppressed"] = bool(op.get("suppressed", True))
        elif "component" in op:
            comp = known(op["component"])
            for key in sorted(set(op) - {"type", "component"}):
                if key in NO_ASM_OP:
                    raise NotScripted("assembly %s: %s" % (key, NO_ASM_OP[key]))
                if key == "grounded":
                    comp["grounded"] = bool(op[key])
                elif key == "visible":
                    comp["hidden"] = not op[key]
                elif key == "suppressed":
                    comp["suppressed"] = bool(op[key])
                else:
                    raise NotScripted("assembly component state %s is not scripted for Onshape yet" % key)
        else:
            key = sorted(set(op) - {"type"})[0] if set(op) - {"type"} else "operation"
            raise NotScripted("assembly %s: %s" % (key, NO_ASM_OP.get(key, "not scripted for Onshape yet")))
    for app in plan["appearances"]:
        if sum(i["ref"] == app["recipe"] for i in plan["inserts"]) != 1:
            raise NotScripted("assembly appearance needs a unique referenced part; shared-instance overrides are not scripted")
    moved = {side["component"] for m in plan["mates"] for side in (m["a"], m["b"])} | {j["moving"] for j in plan["joints"]}
    if any(m["mode"] == "new_part" and m["component"] in moved for m in plan["mirrors"]):
        raise NotScripted("assembly Mirror: a new mirrored part is placed from its seed's stated pose, so the seed may not be mated")
    return plan


def mirror_matrix(axis):
    """The reflection that negates world axis `axis` (0, 1 or 2)."""
    return [[(-1.0 if i == axis else 1.0) if i == k else 0.0 for k in range(3)] for i in range(3)]


def mirrored_part_pose(mirror, rot, t):
    """(R, t) of a new mirrored part's instance, given its seed's pose. The part's geometry is the seed's reflected across the
    Part Studio plane through the origin normal to the mirror axis (M), so the instance is a proper rigid transform: the image
    M (R q + t) + 2 d n of a seed point R q + t equals (M R M)(M q) + M t + 2 d n."""
    axis = "XYZ".index(mirror["plane"]["normal"])
    flip = mirror_matrix(axis)
    at = list(t)
    at[axis] = 2 * float(mirror["plane"]["offset"]) - at[axis]
    return mat_mul(mat_mul(flip, rot), flip), at


def reflected_bbox(bbox, axis):
    """A bounding box (null bounds stay null) reflected across the plane through the origin normal to `axis`."""
    lo, hi = [list(b) for b in bbox]
    neg = lambda v: None if v is None else -v
    lo[axis], hi[axis] = neg(bbox[1][axis]), neg(bbox[0][axis])
    return [lo, hi]


def analyse_assembly(ops, components):
    """Raise NotScripted unless every operation, and every component part, is one the builder scripts. Returns the plan."""
    plan = parse_assembly(ops)

    def parts(p):
        for _file, sub_plan in p["subs"]:
            parts(sub_plan)
        for ins in p["inserts"]:
            if ins["kind"] != "part":
                continue
            comp = components.get(ins["ref"])
            if comp is None:
                raise NotScripted("component %s is not a part recipe of this spec" % ins["ref"])
            why = static_reason(comp["ops"])
            if why:
                raise NotScripted("component %s: %s" % (ins["ref"], why))

    parts(plan)
    return plan


def derive_key(plan):
    """The placements a design with no answer key in expect.json is held to: what the recipe states for every instance. A part
    that a mate or joint moves is not compared (a person checks A01 to A10; the solver puts it where it puts it)."""
    subs = dict(plan["subs"])
    moved = {side["component"] for m in plan["mates"] for side in (m["a"], m["b"])} | {j["moving"] for j in plan["joints"]}
    items = []

    def walk(p, prefix, rot, t):
        for ins in p["inserts"]:
            r = mat_mul(rot, ins["R"])
            at = [a + b for a, b in zip(mat_vec(rot, ins["t"]), t)]
            if ins["kind"] == "sub":
                pattern = next((v for v in p["patterns"] if v["component"] == ins["name"]), None)
                count = pattern.get("circular", pattern.get("dir1"))["count"] if pattern else 1
                for n in range(count):
                    offset = [0.0, 0.0, 0.0]
                    if pattern and "circular" not in pattern:
                        offset["XYZ".index(pattern["dir1"]["axis"])] = n * pattern["dir1"]["spacing"]
                    copy_at = [a + b for a, b in zip(at, mat_vec(rot, offset))]
                    name = ins["name"] + ("#%d" % (n + 1) if pattern else "")
                    copy_r = r
                    if pattern and "circular" in pattern:
                        turn = axis_turn("Z", n * pattern["circular"]["angle"] / count)
                        copy_at = mat_vec(turn, at)
                        copy_r = mat_mul(turn, r)
                    walk(subs[ins["ref"]], prefix + name + "/", copy_r, copy_at)
                continue
            free = not prefix and ins["name"] in moved and not ins["grounded"]
            item = {"path": prefix + ins["name"], "part": ins["ref"], "t": at, "R": r, "suppressed": ins["suppressed"],
                    "hidden": ins["hidden"], "t_scored": not free, "R_scored": not free}
            if not prefix:
                item["grounded"] = ins["grounded"]
            items.append(item)

    walk(plan, "", IDENTITY, [0.0, 0.0, 0.0])
    for mirror in plan.get("mirrors", []):
        # A mirrored instance is the seed reflected across the plane normal to the stated axis at the stated offset.
        seed = next(item for item in items if item["path"] == mirror["component"])
        if mirror.get("mode") == "new_part":
            # A new opposite-hand part carries the reflection in its geometry; its instance is a rigid transform.
            rot, at = mirrored_part_pose(mirror, seed["R"], seed["t"])
            items.append({"path": mirror["name"], "part": mirror["part"], "t": at, "R": rot, "suppressed": False,
                          "hidden": False, "t_scored": True, "R_scored": True, "grounded": False, "mirrored_part": True})
            continue
        axis = "XYZ".index(mirror["plane"]["normal"])
        at = list(seed["t"])
        at[axis] = 2 * float(mirror["plane"]["offset"]) - at[axis]
        items.append({"path": mirror["name"], "part": seed["part"], "t": at, "R": mat_mul(mirror_matrix(axis), seed["R"]), "suppressed": False,
                      "hidden": False, "t_scored": True, "R_scored": True, "grounded": False})
    return {"instances": items}


DEFAULT_OCCURRENCE = "default (no occurrence entry)"


def default_occurrence(ids, occurrences):
    """What an instance with no occurrences entry is at: its parent's pose (identity at the top), not fixed, not hidden."""
    parent = occurrences.get(tuple(ids[:-1])) if len(ids) > 1 else None
    transform = (parent or {}).get("transform") if len((parent or {}).get("transform") or []) == 16 else transform_16(IDENTITY, [0.0] * 3)
    return {"transform": transform, "fixed": False, "hidden": False}


def not_compared(key):
    """How many instances of an answer key the read-back holds to no pose: suppressed, or neither position nor rotation scored."""
    return sum(1 for item in key["instances"]
               if item.get("suppressed") or not ((item.get("t_scored", True) and key.get("score_t", True))
                                                 or (item.get("R_scored", True) and key.get("score_R", True))))


def placement_problems(key, paths, occurrences, instances):
    """Compare the occurrences read back with the answer key (mm, within BBOX_ABS; rotation entries within TOL_ROT). An instance with
    no occurrences entry is at its default (identity, not fixed, not hidden): that is compared with the key like any other pose."""
    problems = []
    for item in key["instances"]:
        ids = paths.get(item["path"])
        if ids is None:
            problems.append("%s: no such instance was built" % item["path"])
            continue
        if item.get("suppressed"):
            if len(ids) == 1 and not (instances.get(ids[0]) or {}).get("suppressed"):
                problems.append("%s: should be suppressed" % item["path"])
            continue
        occ, note = occurrences.get(tuple(ids)), ""
        if occ is None:
            occ, note = default_occurrence(ids, occurrences), " [%s]" % DEFAULT_OCCURRENCE
        if len(occ.get("transform") or []) != 16:
            problems.append("%s: no occurrence transform was read back" % item["path"])
            continue
        rot, t = transform_parts(occ["transform"])
        if item.get("t_scored", True) and key.get("score_t", True) and max(abs(a - b) for a, b in zip(t, item["t"])) > BBOX_ABS:
            problems.append("%s: t = %s mm, expected %s%s" % (item["path"], [round(c, 4) for c in t], [round(c, 4) for c in item["t"]], note))
        if item.get("R_scored", True) and key.get("score_R", True) and max(abs(rot[i][j] - item["R"][i][j]) for i in range(3) for j in range(3)) > TOL_ROT:
            problems.append("%s: R = %s, expected %s%s" % (item["path"], [round(c, 4) for row in rot for c in row],
                                                           [round(c, 4) for row in item["R"] for c in row], note))
        if len(ids) == 1 and "grounded" in item and bool(occ.get("fixed")) != bool(item["grounded"]):
            problems.append("%s: fixed is %s, expected %s%s" % (item["path"], bool(occ.get("fixed")), bool(item["grounded"]), note))
        if item.get("hidden") and not occ.get("hidden"):
            problems.append("%s: should be hidden%s" % (item["path"], note))
    return problems


def middle_z(box):
    """The z (mm) halfway between a measured solid's lowest and highest points. Sheet direction is judged from the bounding
    box: a live massproperties of a sheet metal Part Studio answered its centroid as (0, 0, 0) for a plate whose box is
    off the origin."""
    return (box["min"][2] + box["max"][2]) / 2


def occurrence_parameter(pid, path, ids):
    return {"btType": "BTMParameterQueryWithOccurrenceList-67", "parameterId": pid,
            "queries": [{"btType": "BTMIndividualQueryWithOccurrence-811", "path": list(path),
                         "deterministicIds": list(ids)}]}


def connector_feature(name, kind, path, ids, offset, turn_deg, flip, axis="Z"):
    """A mate connector on an entity of an instance (face or circular edge: its centroid; origin: the Part Studio origin), moved
    by `offset` (along the connector's axes; for an origin connector the part's) and turned about its Z. All names: sitting."""
    params = [enum("originType", "Origin type", CONNECTOR_ORIGIN),
              {"btType": "BTMParameterQueryList-148", "parameterId": "originQuery", "queries": [
                  {"btType": "BTMInferenceQueryWithOccurrence-1083", "inferenceType": INFERENCE[kind], "path": list(path),
                   "deterministicIds": list(ids)}]},
              boolean("flipPrimary", bool(flip))]
    for name_axis, value in zip("XYZ", offset):
        if abs(value) > TOL_MM:
            params.append(qty("translation" + name_axis, mm(value)))
    if axis != "Z":
        # Cached mateConnector spec: transform rotates the primary Z about X or Y.
        params.extend([boolean("transform", True),
                       enum("rotationType", "Rotation axis", "ABOUT_Y" if axis == "X" else "ABOUT_X"),
                       qty("rotation", "90.0 deg" if axis == "X" else "-90.0 deg")])
    elif abs(turn_deg) > EPS_ANGLE:
        params.append(qty("rotation", "%r deg" % round(turn_deg, 9)))
    return {"btType": "BTMMateConnector-66", "featureType": "mateConnector", "name": name, "parameters": params}


def mate_feature(name, mate_type, connectors, suppressed, limits=None, kind=None):
    """A mate between two connector features, as the entities they created. All names: sitting."""
    queries = [{"btType": "BTMIndividualQuery-138", "queryString": 'query = qCreatedBy(makeId("%s"), EntityType.BODY);' % fid}
               for fid in connectors]
    params = [{"btType": "BTMParameterQueryList-148", "parameterId": "matedEntities", "queries": queries}]
    if limits:
        params.append(boolean("limitsEnabled", True))
        for key, value in limits.items():
            low, high, unit = LIMIT_PARAMS[kind][key]
            pair = list(value) if isinstance(value, (list, tuple)) else [None, value]
            for pid, v in zip((low, high), pair):
                if pid and v is not None:
                    params.append(qty(pid, mm(v) if unit == "mm" else "%r deg" % float(v)))
    return {"btType": "BTMMate-64", "featureType": "mate", "name": name, "suppressed": bool(suppressed), "mateType": mate_type,
            "parameters": params}


class AsmInfo:
    """One Assembly element the design made: its instances by name, and the instance-id path of every leaf part."""

    def __init__(self, eid, label):
        self.eid, self.label = eid, label
        self.ids, self.recipes, self.leaves = {}, {}, {}


class SourceElements:
    def add(self, eid, kind):
        pass  # The owning source document is already recorded.


class AssemblyRun:
    """Builds one assembly design in the document. Every element it makes is recorded in `elements` (and leftovers.json) the
    moment it exists, so a failure can delete them and a stopped run leaves their ids for the next run's sweep."""

    def __init__(self, client, did, wid, design, shared, log, elements):
        self.client, self.did, self.wid, self.design, self.log, self.elements = client, did, wid, design, log, elements
        self.components = design.get("components") or {}
        self.configuration = design.get("part_configuration")
        if self.configuration:
            self.studios_key = design["id"]
        self.studios = shared.setdefault("studios" + getattr(self, "studios_key", ""), {})  # recipe id -> (Builder, library) of a Part Studio built for an assembly

    def call(self, method, path, body=None):
        status, out = self.client.call(method, path, body=body)
        return status, out

    def new_element(self, kind, name):
        path = (ASM_NEW if kind == "Assembly" else "/partstudios/d/%s/w/%s") % (self.did, self.wid)
        status, out = self.call("POST", path, {"name": name})
        retried = kind == "Assembly" and status == 500
        if retried:
            status, out = self.call("POST", path, {"name": name})
        if status != 200 or not isinstance(out, dict) or not out.get("id"):
            raise RuntimeError("creating the %s %s failed (%s): %s; sent fields ['name']" % (kind, name, status, scrub_ids(str(out))[:300] + (" (retried once after 500)" if retried else "")))
        self.elements.add(out["id"], kind)
        return out["id"]

    def part_studio(self, recipe):
        if recipe not in self.studios:
            comp = self.components.get(recipe)
            if comp is None:
                raise NotScripted("component %s is not a part recipe of this spec" % recipe)
            why = static_reason(comp["ops"])
            if why:
                raise NotScripted("component %s: %s" % (recipe, why))
            builder = Builder(self.client, self.did, self.wid, self.new_element("Part Studio", recipe), self.log)
            configured = self.configuration and self.configuration["recipe"] == recipe
            if configured:
                post_configuration(self.client, self.did, self.wid, builder.eid, self.configuration["payload"])
                status, table = self.call("GET", "/elements/d/%s/w/%s/e/%s/configuration" % (self.did, self.wid, builder.eid))
                if status != 200 or table.get("configurationParameters") != self.configuration["payload"]["configurationParameters"]:
                    raise RuntimeError("configuration table read-back failed")
            ops = comp["ops"]
            for i, op in enumerate(ops):
                if configured and op.get("type") == "extrude":
                    op = dict(op, distance_expression=self.configuration["depth_parameter"]["expression"])

                builder.next_op = ops[i + 1] if i + 1 < len(ops) else None
                builder.run(op)
            measured, library = builder.measure()
            expected = comp.get("expect")
            if configured:
                expected = json.loads(json.dumps(expected))
                height = self.configuration["values_mm"][self.configuration["payload"]["configurationParameters"][0]["defaultValue"]]
                expected["volume"] *= height / 10
                expected["bbox"][1][2] = height
            check_expect(expected, measured)
            self.studios[recipe] = (builder, str(library))
        return self.studios[recipe][0]

    def post(self, info, suffix, body, what):
        status, out = self.call("POST", ASM_BASE % (self.did, self.wid, info.eid) + suffix, body)
        self.log.append({"element": info.eid, "call": suffix, "what": what, "status": status, "posted": body, "response": out})
        if status != 200 or not (isinstance(out, dict) or (suffix in (ASM_INSTANCES, ASM_TRANSFORMED, ASM_TRANSFORMS) and out in (None, "", b""))):
            feat = body.get("feature")
            sent = sorted(feat) + ["parameters=" + ",".join(p["parameterId"] for p in feat.get("parameters") or [])] if feat else sorted(body)
            raise RuntimeError("%s failed (%s): %s; sent fields %s" % (what, status, scrub_ids(str(out))[:300], sent))
        return out

    def feature(self, info, feat):
        out = self.post(info, ASM_FEATURES, {"feature": feat}, "adding %s" % feat["name"])
        state = (out.get("featureState") or {}).get("featureStatus")
        if state not in ("OK", "INFO", None):
            raise RuntimeError("%s regenerated with status %s; sent fields %s" % (feat["name"], state, sorted(feat)))
        return out["feature"]["featureId"]

    def state(self, info, field, value, names):
        if not names:
            return
        if field != "suppressed":
            raise NotScripted("builder cannot change %s after insertion through the public API" % field)
        self.post(info, ASM_MODIFY, {"suppressionStates": {
            info.ids[n]: {"value": str(bool(value)).lower()} for n in names}},
            "setting suppression on %s" % ", ".join(names))

    def move(self, info, placements, force=False):
        """Absolute transforms, one call per distinct transform; an identity placement is where an instance starts."""
        groups = {}
        for name, (rot, t) in placements.items():
            if force or not is_identity(rot, t):
                groups.setdefault(tuple(transform_16(rot, t)), []).append(name)
        for flat, names in groups.items():
            self.post(info, ASM_TRANSFORMS, {"occurrences": [{"path": [info.ids[n]]} for n in names], "transform": list(flat),
                                             "isRelative": False}, "placing %s" % ", ".join(names))

    def new_instance_id(self, info, out, before, name):
        """The id of the instance an insert just made: from the insert's answer, else the one new rootAssembly.instances id."""
        after = {i["id"] for i in self.definition(info).get("instances") or []}
        iid = next((out[k] for k in ASM_INSTANCE_ID if isinstance(out.get(k), str)), None) if isinstance(out, dict) else None
        if iid is None:
            added = after - before
            if len(added) != 1:
                raise RuntimeError("inserting %s: expected exactly one new rootAssembly.instances id, found %d" % (name, len(added)))
            iid = added.pop()
        return iid

    def mirrored_studio(self, recipe, mirror):
        """(Builder, part id) of a new Part Studio named for the mirrored part: the seed recipe's features, checked against its
        answer key, then a Part Studio Mirror of the seed body across the default plane through the origin normal to the mirror
        axis, as a NEW body. The mirror feature keeps its seed, so the assembly inserts only the mirrored part (partId)."""
        comp = self.components.get(recipe)
        if comp is None:
            raise NotScripted("component %s is not a part recipe of this spec" % recipe)
        builder = Builder(self.client, self.did, self.wid, self.new_element("Part Studio", mirror["part"]), self.log)
        ops = comp["ops"]
        for i, op in enumerate(ops):
            builder.next_op = ops[i + 1] if i + 1 < len(ops) else None
            builder.run(op)
        expected = comp.get("expect") or {}
        check_expect(expected, builder.measure()[0])
        seeds = builder.resolve([("bodies", None)])[0]["ids"]
        if len(seeds) != 1:
            raise RuntimeError("mirrored part %s: the seed Part Studio has %d bodies, expected one" % (mirror["part"], len(seeds)))
        axis = "XYZ".index(mirror["plane"]["normal"])
        plane_ids = builder.plane_spec(AXIS_BASE[mirror["plane"]["normal"]])[1]
        builder.add(feature("mirror", "Mirror " + mirror["part"], [
            enum("patternType", "MirrorType", "PART"), qlist("entities", [ids_query(seeds)]),
            qlist("mirrorPlane", [ids_query(plane_ids)]), enum("operationType", "NewBodyOperationType", "NEW")]))
        made = [b for b in builder.resolve([("bodies", None)])[0]["ids"] if b not in seeds]
        if len(made) != 1:
            raise RuntimeError("mirrored part %s: the Mirror made %d new bodies, expected one" % (mirror["part"], len(made)))
        status, box = self.client.call("GET", "/parts/d/%s/w/%s/e/%s/partid/%s/boundingboxes" % (self.did, self.wid, builder.eid, made[0]))
        if status != 200 or not isinstance(box, dict):
            raise RuntimeError("mirrored part %s: boundingboxes failed (%s): %s" % (mirror["part"], status, scrub_ids(str(box))[:300]))
        part = {"min": [box["low" + c] * 1000 for c in "XYZ"], "max": [box["high" + c] * 1000 for c in "XYZ"]}
        if expected.get("bbox"):
            try:
                check_expect({"bbox": reflected_bbox(expected["bbox"], axis)}, part)
            except RuntimeError as exc:
                raise RuntimeError("mirrored part %s: %s" % (mirror["part"], exc))
        if expected.get("volume") is not None:
            measured, _ = builder.measure()
            check_expect({"volume": 2 * float(expected["volume"])}, measured)
        return builder, made[0]

    @staticmethod
    def origin_ids(builder):
        if not hasattr(builder, "origin_ids_cache"):
            builder.origin_ids_cache = builder.resolve([("origin", None)])[0]["ids"]
        return builder.origin_ids_cache

    def build_assembly(self, plan, label, subs):
        for file, sub_plan in plan["subs"]:
            subs[file] = self.build_assembly(sub_plan, file, subs)
        # Appearance recipes own their source studios: never recolor another assembly's source.
        if plan["appearances"]:
            self.studios = {}
            for app in plan["appearances"]:
                self.part_studio(app["recipe"]).app_appearance({}, {"target": "part", "color": app["color"]})
        source = None
        if any(i.get("external") for i in plan["inserts"]):
            status, doc = self.call("POST", "/documents", {"name": label + " source", "ownerType": 0, "isPublic": False})
            if status != 200 or not isinstance(doc, dict) or not doc.get("id"):
                raise RuntimeError("creating source document failed (%s): %s" % (status, scrub_ids(str(doc))[:300]))
            did, wid = doc["id"], doc["defaultWorkspace"]["id"]
            self.elements.add(did, "Document")
            source = AssemblyRun(self.client, did, wid, self.design, {}, self.log,
                                 Elements(self.elements.path, did, wid, self.design["id"]))
            # The document owns its studios; deleting it also cleans up interrupted source builds.
            source.elements = SourceElements()
            for ins in plan["inserts"]:
                source.part_studio(ins["ref"])
            version = source.version("initial")
        info = AsmInfo(self.new_element("Assembly", label), label)
        placed = set()
        for ins in plan["inserts"]:
            if ins["kind"] == "part":
                owner = source if ins.get("external") else self
                builder = owner.part_studio(ins["ref"])
                body = {"documentId": owner.did, "elementId": builder.eid, "isWholePartStudio": True}
                if ins.get("configuration"):
                    status, encoded = self.call("POST", "/elements/d/%s/e/%s/configurationencodings" % (owner.did, builder.eid),
                                                {"parameters": [{"parameterId": "ConfigInput", "parameterValue": ins["configuration"]}]})
                    if status != 200 or not encoded.get("queryParam", "").startswith("configuration="):
                        raise RuntimeError("encoding part configuration failed (%s)" % status)
                    body["configuration"] = encoded["queryParam"].split("=", 1)[1]
                if ins.get("external"):
                    body["versionId"] = version
            else:
                body = {"documentId": self.did, "elementId": subs[ins["ref"]].eid, "isAssembly": True}
            body.update(isFixed=ins["grounded"], isHidden=ins["hidden"], isSuppressed=ins["suppressed"])
            before = {i["id"] for i in self.definition(info).get("instances") or []}
            rot, t = ins.get("home") or (ins["R"], ins["t"])
            if ins["grounded"] and not is_identity(rot, t):
                # Onshape refuses to transform a fixed instance: insert it at its pose.
                out = self.post(info, ASM_TRANSFORMED, {"transformGroups": [{"instances": [body], "transform": transform_16(rot, t)}]},
                                "inserting %s" % ins["name"])
                placed.add(ins["name"])
            else:
                out = self.post(info, ASM_INSTANCES, body, "inserting %s" % ins["name"])
            iid = self.new_instance_id(info, out, before, ins["name"])
            if ins.get("configuration"):
                actual = next((i for i in self.definition(info).get("instances", []) if i["id"] == iid), {})
                if actual.get("configuration") != body["configuration"]:
                    raise RuntimeError("instance configuration read-back mismatch")
            info.ids[ins["name"]], info.recipes[ins["name"]] = iid, ins["ref"] if ins["kind"] == "part" else None
            if ins["kind"] == "part":
                info.leaves[ins["name"]] = [iid]
            else:
                for rel, ids in subs[ins["ref"]].leaves.items():
                    info.leaves[ins["name"] + "/" + rel] = [iid] + ids
        for edit in plan["source_edits"]:
            builder = source.part_studio(edit["recipe"])
            features = [entry["response"] for entry in builder.log if entry.get("element") == builder.eid
                        and isinstance(entry.get("response"), dict) and entry["response"].get("featureId")]
            for feature in reversed(features):
                builder.remove(feature["featureId"])
            for op in self.components[edit["becomes"]]["ops"]:
                builder.run(op)
            measured, _ = builder.measure()
            check_expect(self.components[edit["becomes"]].get("expect"), measured)
            updated = source.version("updated")
            ref = {"documentId": source.did, "elementId": builder.eid}
            ids = [info.ids[i["name"]] for i in plan["inserts"] if i["ref"] == edit["recipe"]]
            status, _ = self.call("POST", "/elements/d/%s/w/%s/e/%s/updatereferences" % (self.did, self.wid, info.eid),
                                  {"referenceUpdates": [{"fromReference": dict(ref, versionId=version),
                                                         "toReference": dict(ref, versionId=updated), "idsToUpdate": ids}]})
            if status != 200:
                status, _ = self.call("POST", "/documents/d/%s/w/%s/e/%s/latestdocumentreferences" % (self.did, self.wid, info.eid), {"elements": [info.eid]})
            if status != 200:
                raise RuntimeError("updating references failed")
            instances = self.definition(info).get("instances", [])
            if any(not any(i["id"] == iid and i.get("documentVersion") == updated and i.get("documentId") == source.did
                           for i in instances) for iid in ids):
                raise RuntimeError("reference version read-back failed")
            linked = Builder(self.client, source.did, source.wid, builder.eid, self.log)
            linked.version_id = updated
            measured, _ = linked.measure()
            check_expect(self.components[edit["becomes"]].get("expect"), measured)
        self.move(info, {i["name"]: i.get("home") or (i["R"], i["t"]) for i in plan["inserts"] if i["name"] not in placed})
        for mirror in plan["mirrors"]:
            comp = mirror["component"]
            axis = "XYZ".index(mirror["plane"]["normal"])
            offset = float(mirror["plane"]["offset"])
            recipe = info.recipes[comp]
            if mirror["mode"] == "new_part":
                seed = next(i for i in plan["inserts"] if i["name"] == comp)
                builder, part_id = self.mirrored_studio(recipe, mirror)
                body = {"documentId": self.did, "elementId": builder.eid, "partId": part_id, "isWholePartStudio": False,
                        "isFixed": False, "isHidden": False, "isSuppressed": False}
                before = {i["id"] for i in self.definition(info).get("instances") or []}
                out = self.post(info, ASM_INSTANCES, body, "inserting %s" % mirror["name"])
                iid = self.new_instance_id(info, out, before, mirror["name"])
                info.ids[mirror["name"]], info.recipes[mirror["name"]] = iid, mirror["part"]
                info.leaves[mirror["name"]] = [iid]
                self.move(info, {mirror["name"]: mirrored_part_pose(mirror, seed["R"], seed["t"])})
                continue
            lo, hi = self.components[recipe]["expect"]["bbox"]
            point = [(a + b) / 2 for a, b in zip(lo, hi)]
            point[axis] = hi[axis]
            row = self.studios[recipe][0].resolve([
                ("face", {"contains": point, "normal": "+" + "XYZ"[axis]})])[0]
            # A connector's XY plane is normal to the selected planar face.
            connector = self.feature(info, connector_feature(
                "Mirror plane", "face", [info.ids[comp]], row["ids"],
                [0, 0, offset - hi[axis]], 0, False))
            plane = occurrence_parameter("mirrorPlane", [], [])
            plane["queries"][0]["queryString"] = 'query = qCreatedBy(makeId("%s"), EntityType.BODY);' % connector
            seed = occurrence_parameter("seedInstances", [info.ids[comp]], [])
            strategy = {"btType": "BTMParameterArray-2025", "parameterId": "actionTypeArray", "items": [
                {"btType": "BTMArrayParameterItem-1843", "parameters": [
                    {"btType": "BTMParameterString-149", "parameterId": "seedInstanceKey", "value": info.ids[comp]},
                    enum("actionType", "Mirror action type", "COPY_AND_TRANSFORM"),
                    enum("placementType", "Mirror placement type", "ORIGIN_" + ("YZ", "ZX", "XY")[axis]),
                    {"btType": "BTMParameterReferencePartStudio-3302", "parameterId": "elementReference",
                     "configuration": []}]}]}
            before = {i["id"] for i in self.definition(info).get("instances") or []}
            self.feature(info, {"btType": "BTMFeature-134", "featureType": "assemblyMirror",
                               "name": "Component mirror", "parameters": [seed, plane, strategy]})
            root = self.definition(info)
            added = {i["id"] for i in root.get("instances") or []} - before
            if len(added) != 1:
                raise RuntimeError("assembly Mirror: expected one new instance, found %d" % len(added))
            iid = added.pop()
            info.ids[mirror["name"]] = iid
            info.recipes[mirror["name"]] = recipe
            info.leaves[mirror["name"]] = [iid]
            rotation = [list(r) for r in IDENTITY]
            rotation[axis][axis] = -1
            translation = [0.0] * 3
            translation[axis] = 2 * offset
            problems = placement_problems({"instances": [{"path": mirror["name"], "R": rotation, "t": translation}]},
                info.leaves, {tuple(o["path"]): o for o in root.get("occurrences") or []},
                {i["id"]: i for i in root.get("instances") or []})
            if problems:
                raise RuntimeError("assembly Mirror: " + "; ".join(problems))
        for pattern in plan["patterns"]:
            comp = pattern["component"]
            # A subassembly seed remains a single root occurrence. Resolve direction
            # geometry on its first leaf, retaining the complete occurrence path.
            circular = pattern.get("circular")
            direction_comp = comp if circular else plan["inserts"][0]["name"]
            leaf = next(k for k in info.leaves if k == direction_comp or k.startswith(direction_comp + "/"))
            path = info.leaves[leaf]
            recipe = info.recipes[direction_comp]
            if recipe is None:
                sub_plan = next(p for f, p in plan["subs"] if f == next(
                    i["ref"] for i in plan["inserts"] if i["name"] == direction_comp))
                recipe = sub_plan["inserts"][0]["ref"]
            builder = self.studios[recipe][0]
            lo, hi = self.components[recipe]["expect"]["bbox"]
            axis = "Z" if circular else pattern["dir1"]["axis"]
            point = [(a + b) / 2 for a, b in zip(lo, hi)]
            point["XYZ".index(axis)] = hi["XYZ".index(axis)]
            row = builder.resolve([("face", {"contains": point, "normal": "+" + axis})])[0]
            seed = occurrence_parameter("seeds", [info.ids[comp]], [])
            d = circular or pattern["dir1"]
            before = {i["id"] for i in self.definition(info).get("instances") or []}
            if circular:
                seed_insert = next(i for i in plan["inserts"] if i["name"] == comp)
                # The +Z face centroid is in the unturned seed's coordinates.
                offset = [-seed_insert["t"][i] - point[i] for i in range(3)]
                connector = self.feature(info, connector_feature(
                    "Circular pattern axis", "face", path, row["ids"], offset, 0.0, False))
                axis_query = {"btType": "BTMParameterQueryWithOccurrenceList-67", "parameterId": "axis",
                              "queries": [{"btType": "BTMIndividualQuery-138", "queryString":
                                  'query = qCreatedBy(makeId("%s"), EntityType.BODY);' % connector}]}
                parameters = [enum("patternType", "Pattern type", "CIRCULAR"), seed, axis_query,
                              qty("angle", "%s deg" % d["angle"]), boolean("equalSpacing", True),
                              qty("instanceCount", str(d["count"]))]
            else:
                parameters = [enum("patternType", "Pattern type", "LINEAR"), seed,
                              occurrence_parameter("direction", path, row["ids"]),
                              qty("distance", mm(d["spacing"])), qty("instanceCount", str(d["count"])),
                              boolean("equalSpacing", False), boolean("flipPrimary", False)]
            self.feature(info, {"btType": "BTMFeature-134", "featureType": "pattern", "name": "Component pattern",
                               "parameters": parameters})
            if info.recipes[comp] is not None:
                # Part patterns retain the existing unnumbered seed placement check.
                continue
            # Pattern occurrences are created by the feature, not /instances.
            # The answer key numbers the seed as #1 and preserves child paths.
            root = self.definition(info)
            added = {i["id"] for i in root.get("instances") or []} - before
            if len(added) != d["count"] - 1:
                raise RuntimeError("pattern %s: expected %d new instances, found %d" %
                                   (comp, d["count"] - 1, len(added)))
            poses = {o["path"][0]: o["transform"] for o in root.get("occurrences") or [] if len(o["path"]) == 1}
            axis_index = "XYZ".index(axis)
            copies = sorted(added, key=lambda iid: (math.atan2(poses[iid][4], poses[iid][0]) % (2 * math.pi))
                            if circular else poses[iid][4 * axis_index + 3])
            leaves = [(name[len(comp):], ids[1:]) for name, ids in info.leaves.items()
                      if name == comp or name.startswith(comp + "/")]
            for n, iid in enumerate([info.ids[comp]] + copies, 1):
                for suffix, child_ids in leaves:
                    info.leaves["%s#%d%s" % (comp, n, suffix)] = [iid] + child_ids
        for m in plan["mates"]:
            if m["mate_type"] == "TANGENT":
                queries = []
                for side, pid in (("a", "firstEntityQuery"), ("b", "secondEntityQuery")):
                    comp = m[side]["component"]
                    row = self.studios[info.recipes[comp]][0].resolve([("face", m[side]["face"])])[0]
                    queries.append(occurrence_parameter(pid, [info.ids[comp]], row["ids"]))
                self.feature(info, {"btType": "BTMFeature-134", "featureType": "geometryMate", "name": m["name"],
                                    "parameters": queries + [boolean("autoExtend", True),
                                                            boolean("flipAlignment", m["solution"] == "inside")]})
                continue
            ends = []
            for side in ("a", "b"):
                comp = m[side]["component"]
                row = self.studios[info.recipes[comp]][0].resolve([(m["kind"], m[side][m["kind"]])])[0]
                ends.append(self.feature(info, connector_feature(
                    "%s %s" % (m["name"], side), m["kind"], [info.ids[comp]], row["ids"],
                    [0.0, 0.0, m["offset"] if side == "a" else 0.0], 0.0, m["flip"] and side == "a")))
            self.feature(info, mate_feature(m["name"], m["mate_type"], ends, m["suppressed"]))
        for j in plan["joints"]:
            ends = []
            for side, name, offset, turn in (("fixed", j["fixed"], j["offset"], j["turn_deg"]), ("moving", j["moving"], [0.0] * 3, 0.0)):
                builder = self.studios[info.recipes[name]][0]
                ends.append(self.feature(info, connector_feature("%s %s" % (j["name"], side), "origin", [info.ids[name]],
                                                                 self.origin_ids(builder), offset, turn, False, j["axis"])))
            self.feature(info, mate_feature(j["name"], j["mate_type"], ends, False, j["limits"], j["kind"]))
            if j["posed"] != j["home"]:
                self.move(info, {j["moving"]: j["posed"]}, force=True)
        return info

    def version(self, name):
        status, out = self.call("POST", "/documents/d/%s/versions" % self.did,
                                {"documentId": self.did, "workspaceId": self.wid, "name": name, "description": "Assembly source"})
        if status != 200 or not isinstance(out, dict) or not out.get("id"):
            raise RuntimeError("creating source version failed")
        return out["id"]

    def definition(self, info):
        status, out = self.call("GET", ASM_BASE % (self.did, self.wid, info.eid))
        root = out.get("rootAssembly") if isinstance(out, dict) else None
        if status != 200 or not isinstance(root, dict):
            raise RuntimeError("reading the assembly back failed (%s): %s" % (status, scrub_ids(str(out))[:300]))
        return root

    def verify(self, info, key):
        root = self.definition(info)
        occurrences = {tuple(o.get("path") or []): o for o in root.get("occurrences") or []}
        instances = {i.get("id"): i for i in root.get("instances") or []}
        problems = placement_problems(key, info.leaves, occurrences, instances)
        if problems:
            raise RuntimeError("placement check failed (%d of %d): %s" % (len(problems), len(key["instances"]), "; ".join(problems[:6])))
        read_back, skipped = len(key["instances"]), not_compared(key)
        defaults = sum(1 for i in key["instances"] if not i.get("suppressed") and tuple(info.leaves.get(i["path"]) or ()) not in occurrences)
        text = "pass (%d read back, %d not compared)" % (read_back, skipped)
        if defaults:
            text += "; %d at the %s" % (defaults, DEFAULT_OCCURRENCE)
        return text, {"read_back": read_back, "not_compared": skipped}

    def build(self):
        """(element id of the top Assembly, FeatureScript library version, placement report text, {read_back, not_compared})."""
        plan = analyse_assembly(self.design["ops"], self.components)
        info = self.build_assembly(plan, self.design["id"], {})
        report, counts = self.verify(info, self.design.get("assembly_key") or derive_key(plan))
        library = next(iter(self.studios.values()))[1] if self.studios else ""
        return info.eid, library, report, counts


def is_assembly(design):
    return any(op.get("type") == "assembly" for op in design.get("ops") or [])


def clean_up(client, elements, shared, row, log):
    """Delete what a failed design made (Elements.cleanup: assembly elements first, newest first, then the Part Studios). A Part
    Studio of an earlier design that this design only reused is not in `elements`, so it stays. Returns the stop reason when a
    throttle or the call budget ended the clean-up (the rest stays in leftovers.json), else None."""
    if elements is None or not elements.made:
        return None
    before = set(elements.ids())
    errors, halted = elements.cleanup(client)
    gone = before - set(elements.ids())
    for recipe in [r for r, (b, _l) in shared.get("studios", {}).items() if b.eid in gone]:
        del shared["studios"][recipe]
    if errors:
        row["error"] += "; cleanup: " + "; ".join(errors)
    if halted:
        log("%s left in the document: %s (also in %s)" % (row["id"], " ".join(elements.ids()), LEFTOVERS_NAME))
        return errors[-1]
    return None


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
    privacy_check_files(root, [bundle.name])  # before anything is taken out of it
    with zipfile.ZipFile(bundle) as z:
        steps = [n for n in z.namelist() if n.endswith("/export.step")]  # kept as written: Dutchman's own member name
        manifest = json.loads(z.read("manifest.json")) if "manifest.json" in z.namelist() else {}
        if any(e.get("type") == "ASSEMBLY" for e in manifest.get("elements", [])):
            return [bundle.name], calls
        if len(steps) != 1:
            raise RuntimeError("bundle holds %d STEP members" % len(steps))
        (root / (design_id + ".step")).write_bytes(z.read(steps[0]))
    return [bundle.name, design_id + ".step"], calls


ACTIVE_RUN = None  # (run folder, verified) of the run in progress: what the last-resort sweep covers


def last_resort_sweep(active=None):
    """Sweep the run folder of a run that ends in any way, a crash in the run's own end included: every file the checks
    have not cleared is scanned and a hit is removed, and the three text outputs are byte-scanned. Never raises."""
    active = active or ACTIVE_RUN
    if not active:
        return
    root, verified = active
    try:
        sweep_folder(root, verified)
    except BaseException:
        pass
    for name in TEXT_OUTPUTS:
        try:
            if (Path(root) / name).is_file():
                scan_text_output(Path(root) / name)
        except BaseException:
            pass


def run(client, output, designs=None, dutchman=None, document_name=None, document=None):
    global ACTIVE_RUN
    ACTIVE_RUN = None
    require_output_outside_profile(output)  # before the folder is made and before any API call
    designs = DESIGNS if designs is None else designs
    state = dict(results=[], trace=[], stopped=None)
    verified = {}
    active = None
    try:
        root = new_output_folder(output, SCRIPT_NAME + "-Onshape-" + BUILDER_VERSION)
        active = ACTIVE_RUN = (root, verified)
        log_path = root / "run.log"
        log_path.write_text(scrub(root) + "\n", encoding="utf-8")

        def log(text):
            with log_path.open("a", encoding="utf-8") as handle:
                handle.write(scrub(text) + "\n")
        try:
            run_designs(client, output, root, log, designs, dutchman, document_name, document, state, verified)
        except BaseException as exc:
            # every exit path ends in the same sweep and the same files: the exception goes on to the caller
            state["stopped"] = "aborted by %s" % type(exc).__name__
            if not state["results"] and designs:
                state["results"].append(dict(id=designs[0]["id"], app="Onshape", version="", build="", status="failed",
                                             error="%s: %s" % (type(exc).__name__, exc), files=[], output=root.name,
                                             build_calls=client.calls, seconds=0.0))
            for row in state["results"]:
                if row["status"] == "failed" and not row["error"]:
                    row["error"] = "run aborted by %s" % type(exc).__name__
            try:
                finish_run(client, output, root, log, state, verified)
            except Exception:
                pass
            raise
        return finish_run(client, output, root, log, state, verified)
    finally:
        # whatever happened above, in the run or in its own end, no file the checks have not cleared stays in the folder
        # (the account strings are still set: the sweep needs them)
        last_resort_sweep(active)
        set_account(())


def run_designs(client, output, root, log, designs, dutchman, document_name, document, state, verified):
    leftovers = Path(output) / LEFTOVERS_NAME
    results, trace = state["results"], state["trace"]
    stopped = None
    first = did = wid = None
    try:
        sweep_leftovers(client, leftovers, document, log)  # before any other call
        try:
            status, info = client.call("GET", "/users/sessioninfo")
            strings = identity_strings(info) if status == 200 else []
        except (Throttled, BudgetExceeded):
            raise
        except Exception:
            strings = []
        set_account(strings)
        if not strings:
            log("identity patterns: OS user only")
        if document:
            status, doc = client.call("GET", "/documents/" + document)
            if status != 200 or not isinstance(doc, dict):
                raise RuntimeError("reading the document failed (%s): %s" % (status, str(doc)[:300]))
            if doc.get("public") is not False:
                raise RuntimeError("document %s is public (public=%r); not adding to it" % (document, doc.get("public")))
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
        log("document %s workspace %s" % (did, wid))
    except (Throttled, BudgetExceeded) as exc:
        stopped = str(exc)
        log("stopped before the first design: %s" % stopped)
        if designs:
            # one row carries the stop, so the results are never empty and the throttle text reaches whoever reads them
            results.append(dict(id=designs[0]["id"], app="Onshape", version="", build="", status="failed", error=stopped,
                                files=[], output=root.name, build_calls=client.calls, seconds=0.0))
        designs = []
        state["stopped"] = stopped
    shared = {"first": first}  # the document's own Part Studio, until a part design takes it; the Part Studios built for assemblies
    for index, design in enumerate(designs):
        if hasattr(client, "begin_recipe") and client.begin_recipe(design["id"]):
            log("%s deferred: rate limit bucket spent" % design["id"])
            continue
        started, calls_before = time.monotonic(), client.calls
        row = dict(id=design["id"], app="Onshape", version="", build="", status="failed", error="", files=[],
                   output=root.name)
        if (design.get("expect") or {}).get("note"):
            # what the answer key records as not applied for this app (S02i: the bend transition), whatever the outcome
            row["answer_key_note"] = design["expect"]["note"]
        results.append(row)  # in the results from the start, so an abort still reports it
        elements = None
        try:
            check(design)
            if is_assembly(design):
                # Part Studios and Assembly elements, each recorded in leftovers.json the moment it exists
                elements = Elements(leftovers, did, wid, design["id"])
                eid, library, report, counts = AssemblyRun(client, did, wid, design, shared, trace, elements).build()
                row.update(version=("REST" if library == "REST" else "FeatureScript " + library), build=library, element=eid, placements=report, placement=counts)
                log("%s placements: %s" % (design["id"], report))
                elements.release()  # they stay in the document; a later design may reuse the Part Studios
                if dutchman:
                    files, fetch_calls = fetch_bundle(dutchman, "https://cad.onshape.com/documents/%s/w/%s/e/%s" % (did, wid, eid),
                                                      root, design["id"])
                    row.update(files=files, fetch_calls=fetch_calls)
                    row["files"] = privacy_check_files(root, files, verified)
                row["status"] = "ok"
            elif design.get("model"):
                # a drawing companion: its model in a Part Studio of its own, then the drawing (never fetched by Dutchman)
                left = getattr(client, "max_calls", None)
                left = None if left is None else left - client.calls
                if left is not None and left < DRAWING_CALL_RESERVE:
                    raise Skipped("call budget left %d is below the drawing reserve %d" % (left, DRAWING_CALL_RESERVE))
                elements = Elements(leftovers, did, wid, design["id"])
                row.update(build_drawing(client, did, wid, design, root, trace, elements))
                row["files"] = privacy_check_files(root, row["files"], verified)
                elements.release()  # they stay in the document: the bundle and the exports come from them
                row["status"] = "ok"
            else:
                if shared["first"]:
                    eid, shared["first"] = shared["first"], None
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
                row.update(version=("REST" if library == "REST" else "FeatureScript " + library), build=library, measured=measured, element=eid)
                check_expect(design.get("expect"), measured)
                url = "https://cad.onshape.com/documents/%s/w/%s/e/%s" % (did, wid, eid)
                if dutchman:
                    files, fetch_calls = fetch_bundle(dutchman, url, root, design["id"])
                    row.update(files=files, fetch_calls=fetch_calls)
                    row["files"] = privacy_check_files(root, files, verified)
                row["status"] = "ok"
        except NotScripted as exc:
            row.update(status="not_scripted", error=str(exc))
            stopped = clean_up(client, elements, shared, row, log) or stopped
        except Skipped as exc:
            # the portal's results rows know ok, failed, not_scripted and skipped_built: a drawing the budget cannot cover
            # is not scripted in this run, and its error says how to run it
            row.update(status="not_scripted", error="%s; run it with --max-calls %d or more" % (exc, DRAWING_CALL_RESERVE + 8))
        except (BudgetExceeded, Throttled) as exc:
            # stop the whole run: no later design and no cleanup call; what the design made stays in leftovers.json
            row.update(status="failed", error=str(exc))
            if not getattr(exc, "bucket_local", False):
                stopped = str(exc)
            if elements is not None and elements.made:
                log("%s left in the document: %s (also in %s)" % (design["id"], " ".join(elements.ids()), LEFTOVERS_NAME))
        except Exception as exc:
            row.update(status="failed", error=str(exc) if isinstance(exc, PrivacyError) else "%s: %s" % (type(exc).__name__, exc))
            if isinstance(exc, PrivacyError):
                row["files"] = exc.kept
            stopped = clean_up(client, elements, shared, row, log) or stopped
        row["build_calls"] = client.calls - calls_before
        row["seconds"] = round(time.monotonic() - started, 4)
        log("%s %s calls=%d%s" % (row["id"], row["status"], row["build_calls"], ": " + row["error"] if row["error"] else ""))
        if stopped:
            state["stopped"] = stopped
            break


def finish_run(client, output, root, log, state, verified):
    """The end of every run, normal or not: sweep the run folder, write the results and the trace, byte-scan them and the
    log, report what the privacy scan removed (kinds only), print the console text."""
    results, trace, stopped = state["results"], state["trace"], state["stopped"]
    notes = []
    try:
        problems, removed = sweep_folder(root, verified)
    except Exception:
        problems, removed = ["the run folder could not be swept"], []
    notes += problems
    if removed:
        gone = set(removed)
        for row in results:
            lost = [name for name in row.get("files", []) if name in gone]
            if lost:
                row["files"] = [name for name in row["files"] if name not in gone]
                row["status"] = "failed"
                row["error"] = (row["error"] + "; " if row["error"] else "") + "privacy: %d kept file(s) removed by the sweep" % len(lost)
    # nothing leaves this machine with a local path in it: the run folder is only ever named by its own name
    results = [scrub_value(local_free(row, root, output)) for row in results]
    trace = scrub_value(local_free(trace, root, output))
    results_text = scrub(json.dumps(results, indent=2))
    trace_text = scrub(json.dumps(trace, indent=1))
    removed_text = set()
    for name, text in (("results.json", results_text), ("trace.json", trace_text)):
        try:
            (root / name).write_text(text, encoding="utf-8")
        except Exception as exc:
            notes.append("%s could not be written (%s)" % (name, type(exc).__name__))
            continue
        kinds = scan_text_output(root / name)
        if kinds:
            removed_text.add(name)
            notes.append("%s removed by the privacy scan (%s)" % (name, ", ".join(sorted(kinds))))
    log("API calls: %d\nFixture Builder output folder: %s" % (client.calls, root))
    message = finish_message(results, root / "results.json")
    if "results.json" in removed_text:
        message = message.split("Next:")[0] + "results.json was removed by the privacy scan: do not send it."
    if stopped:
        message = "Stopped: %s\n%s" % (local_free(stopped, root, output), message)
    log(message)
    for note in notes:
        log("privacy: " + note)
    kinds = scan_text_output(root / "run.log")
    if kinds:
        notes.append("run.log removed by the privacy scan (%s)" % ", ".join(sorted(kinds)))
    print("API calls: %d" % client.calls)
    print("Fixture Builder output folder: " + scrub(root))
    for note in notes:
        print("privacy: " + scrub(note))
    print(scrub(message))  # a console script: no dialog and no Explorer/Finder window
    return results


def local_free(value, root, output):
    """The run folder and the output folder, where a text names them, become <run folder> and <output folder>."""
    if isinstance(value, str):
        for folder, label in ((root, "<run folder>"), (output, "<output folder>")):
            texts = {str(Path(folder).resolve())}
            if Path(folder).is_absolute():
                texts.add(str(folder))
            for text in sorted(texts, key=len, reverse=True):
                value = value.replace(text, label)
        return value
    if isinstance(value, list):
        return [local_free(item, root, output) for item in value]
    if isinstance(value, dict):
        return {key: local_free(item, root, output) for key, item in value.items()}
    return value


def finish_message(rows, results_path):
    """The outcome and the next step, in plain words. Onshape builds in the cloud, so there is no zip: send results.json."""
    def count(status):
        return sum(1 for row in rows if row["status"] == status)
    return ("%d recipe%s: %d built, %d failed, %d not scripted (details in run.log).\n"
            "Next: send this file to Dutchy in a Discord direct message:\n%s"
            % (len(rows), "" if len(rows) == 1 else "s", count("ok"), count("failed"), count("not_scripted"), scrub(results_path)))


def read_key(path):
    with open(os.path.expanduser(path)) as f:
        return f.read().strip().strip('"').strip("'")


def main(argv=None):
    try:
        return _main(argv)
    except SystemExit:
        last_resort_sweep()
        raise
    except KeyboardInterrupt:
        last_resort_sweep()
        # run() has already written the results of the run
        print("interrupted", file=sys.stderr)
        return 130
    except OutputFolderError as exc:
        print("error: " + scrub(exc), file=sys.stderr)
        return 1
    except BaseException:
        last_resort_sweep()
        # no traceback leaves the script with a profile path in it; run() has already written the results of the run
        print("error: " + scrub(traceback.format_exc()), file=sys.stderr)
        return 1


def _main(argv):
    parser = argparse.ArgumentParser(description="Build the fixture recipes in one new private Onshape document.")
    parser.add_argument("output", nargs="?", default=default_output(),
                        help="output folder (default: %s, outside your user profile)" % default_output())
    parser.add_argument("--only", nargs="*", help="recipe design ids to build, e.g. P01a P04a")
    parser.add_argument("--max-calls", type=int, default=60, help="stop before spending more API calls (default 60)")
    parser.add_argument("--access-key-file", help="file holding the API access key (default: ONSHAPE_ACCESS_KEY)")
    parser.add_argument("--secret-key-file", help="file holding the API secret key (default: ONSHAPE_SECRET_KEY)")
    parser.add_argument("--dutchman", help="dutchman executable: also fetch <id>.onshape-bundle and <id>.step")
    parser.add_argument("--document", help="add the Part Studios to this existing private document id instead of a new one")
    args = parser.parse_args(argv)
    try:
        require_output_outside_profile(args.output)  # before the keys are read and before any API call
    except ValueError as exc:
        parser.error(scrub(exc))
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
