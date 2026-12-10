"""Recording stand-in for the Onshape REST API used by the Onshape Fixture Builder.

It answers document, Part Studio, feature and bodydetails requests with the shapes the runtime reads. Measurements return
the design's answer key: coverage certifies dispatch, not geometry.

An assembly design (one that carries `components`) also gets the Assembly endpoints: create an Assembly element,
insert an instance (a Part Studio or another Assembly), transform and fix / hide / suppress occurrences, add mate
connectors and mates, read the assembly back (every nested occurrence with its world transform), and delete an
element. Each component's Part Studio is its own Application, named by the recipe id the runtime gives it. The mock
keeps the placements that were posted and does not solve mates: a mate only has to name connectors that exist.
`fail(name, status)` makes the next call of that endpoint answer with the status (name: create_assembly,
create_part_studio, instances, transforms, occurrences, connector, mate, read, delete).
"""
import json
import math
import re


def compose(a, b):
    """The 4x4 product a * b of two row-major 16-number transforms."""
    return [sum(a[4 * i + k] * b[4 * k + j] for k in range(4)) for i in range(4) for j in range(4)]


IDENTITY_16 = [1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 0.0, 1.0]


def perpendicular(n):
    a = (1.0, 0.0, 0.0) if abs(n[0]) < 0.9 else (0.0, 1.0, 0.0)
    x = (n[1] * a[2] - n[2] * a[1], n[2] * a[0] - n[0] * a[2], n[0] * a[1] - n[1] * a[0])
    length = sum(c * c for c in x) ** 0.5
    return [c / length for c in x]


def is_fit_spline(entity):
    return str((entity.get("geometry") or {}).get("btType", "")).startswith("BTCurveGeometryInterpolatedSpline")


def region_sketches(feat):
    """The sketch feature ids a feature's sketch-region queries select."""
    return [q["featureId"] for p in feat.get("parameters") or [] for q in p.get("queries") or []
            if str(q.get("btType", "")).startswith("BTMIndividualSketchRegionQuery") and q.get("featureId")]


def curve_ends(entity):
    """(start, end) in metres of a bounded sketch curve, None for a closed one (a circle) or a closed fit spline, and
    "unknown" for a geometry this check does not model. A fit spline closes on itself only when it is periodic AND its
    last fit point repeats its first; a periodic spline whose points stay open forms no region in Onshape."""
    g = entity.get("geometry") or {}
    t = str(g.get("btType", ""))
    if is_fit_spline(entity):
        p = g.get("interpolationPoints") or []
        start, end = tuple(p[:2]), tuple(p[-2:])
        if g.get("isPeriodic") and len(p) >= 6 and math.dist(start, end) <= 1e-9:
            return None
        return start, end
    if t.startswith("BTCurveGeometryLine"):
        s, e = entity["startParam"], entity["endParam"]
        return ((g["pntX"] + g["dirX"] * s, g["pntY"] + g["dirY"] * s), (g["pntX"] + g["dirX"] * e, g["pntY"] + g["dirY"] * e))
    if t.startswith("BTCurveGeometryCircle"):
        if "startParam" not in entity:
            return None
        return tuple((g["xCenter"] + g["radius"] * math.cos(a), g["yCenter"] + g["radius"] * math.sin(a))
                     for a in (entity["startParam"], entity["endParam"]))
    return "unknown"


def has_closed_loop(entities, tol=1e-7):
    """Whether a sketch's curves bound a region: a closed curve, or bounded curves whose ends meet in a cycle."""
    vertices, parent = [], []

    def vertex(p):
        for i, v in enumerate(vertices):
            if math.dist(p, v) <= tol:
                return i
        vertices.append(p)
        parent.append(len(parent))
        return len(vertices) - 1

    def root(i):
        while parent[i] != i:
            i = parent[i]
        return i

    for e in entities:
        if e.get("isConstruction") or not e.get("geometry"):
            continue
        ends = curve_ends(e)
        if ends is None or ends == "unknown":
            return True
        a, b = root(vertex(ends[0])), root(vertex(ends[1]))
        if a == b:
            return True  # the curve ends on itself or on a chain already joined to its start
        parent[a] = b
    return False


# The model-to-view convention the runtime posts dimensions with: view -> ((axis, sign) of u, (axis, sign) of v).
VIEW_AXES = {"front": ((0, 1), (2, 1)), "top": ((0, 1), (1, 1)), "right": ((1, 1), (2, 1))}
VIEW_NAMES = {"base": "front", "top": "top", "right": "right", "iso": "isometric", "section": "section"}
INCH_M = 0.0254


class DrawingState:
    """The drawing endpoints: a drawing element, the views a modify request made, its dimensions and exports.

    Geometry comes from the model's answer key: the part's bounding box, the holes of its recipe (patterns expanded) and a
    shell's pocket, projected as the runtime reads them (front (x, z), top (x, y), right (y, z), metres).
    Switches for tests: `fail_item` {messageName: errorDescription} makes the first item of that message come back Failed;
    `active_polls` answers a modify status or a translation status ACTIVE that many times first; `bare_views` leaves the
    logical id, orientation and matrix out of the views list (the DRAWING_JSON export still names them);
    `error_state` is the errorState value the exported view of that name carries; `throttle_poll` N answers the Nth status poll
    (modify or translation) with 429 and a Retry-After of 82800; `throttle_delete` answers every element DELETE that way;
    `delete_status` {element id: status} answers a DELETE of that element with that status (a 200 removes it); `deleted`
    lists the elements deleted. A 429 is handed to `Application.on_throttle` when a test sets it, as the real client raises.
    """

    def __init__(self, app):
        self.app = app
        self.fail_item = {}
        self.active_polls = 0
        self.bare_views = False
        self.error_state = {}
        self.throttle_poll = None
        self.throttle_delete = False
        self.delete_status = {}
        self.configurations = {}  # element id -> posted configuration table
        self.deleted = []
        self.status_polls = 0
        self.formats = ["PDF", "DXF", "DRAWING_JSON", "STEP"]
        self.drawings = {}  # element id -> {"views": [...], "dims": [...], "properties": {...}}
        self.created = []  # bodies of the create calls
        self.modifies = {}  # request id -> output
        self.polls = {}
        self.translations = {}  # id -> (format, bytes)
        self.downloads = {}
        self.uploaded = []  # {"propertyId": ..., "value": ...} posted to the metadata

    # ----- the model's geometry, in view metres -----
    def box(self):
        lo, hi = (self.app.model.get("expect") or {}).get("bbox") or [[0, 0, 0], [10, 10, 10]]
        return [0.0 if v is None else v for v in lo], [0.0 if v is None else v for v in hi]

    def hole_circles(self):
        """(x, y, radius) mm of every hole circle the recipe's holes and their patterns make."""
        ops = self.app.model.get("ops", [])
        circles = []
        for o in ops:
            if o["type"] != "hole":
                continue
            x, y = o["at"][0], o["at"][1]
            places = []
            patterns = [p for p in ops if p["type"] in ("pattern_rect", "pattern_circ") and p.get("feature") == o.get("name")]
            if not patterns:
                places.append((x, y))
            for p in patterns:
                if p["type"] == "pattern_rect":
                    places += [(x + i * p["dir1"]["spacing"], y + j * p["dir2"]["spacing"])
                               for i in range(p["dir1"]["count"]) for j in range(p["dir2"]["count"])]
                else:
                    r = math.hypot(x, y)
                    places += [(round(r * math.cos(2 * math.pi * i / p["count"]), 6), round(r * math.sin(2 * math.pi * i / p["count"]), 6))
                               for i in range(p["count"])]
            for place in places:
                circles.append((place[0], place[1], o["dia"] / 2.0))
                if o.get("hole_type") == "counterbore":
                    circles.append((place[0], place[1], o["cb_dia"] / 2.0))
        return circles

    def disc(self):
        sketch = next((o for o in self.app.model.get("ops", []) if o["type"] == "sketch"), None)
        return next((e for e in (sketch or {}).get("entities", []) if e["type"] == "circle"), None)

    def pocket(self):
        shell = next((o for o in self.app.model.get("ops", []) if o["type"] == "shell"), None)
        return shell["thickness"] if shell else None

    def edges(self, view):
        lo, hi = self.box()
        (au, su), (av, sv) = VIEW_AXES[view]
        out = []

        def rect(x0, y0, x1, y1, prefix):
            corners = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
            for i in range(4):
                (a0, a1), (b0, b1) = corners[i], corners[(i + 1) % 4]
                out.append({"type": "line", "visible": True, "uniqueId": "%s-%s%d" % (view, prefix, i), "data": {
                    "start": list(coords(a0, a1)), "end": list(coords(b0, b1))}})

        def coords(p, q):
            return p / 1000.0, q / 1000.0, 0.0
        disc = self.disc()
        if view == "top" and disc:
            out.append({"type": "circle", "visible": True, "uniqueId": "top-disc", "data": {
                "center": [disc["c"][0] / 1000.0, disc["c"][1] / 1000.0, 0.0], "radius": disc["r"] / 1000.0, "axisDir": [0, 0, 1]}})
        else:
            a0, a1 = sorted((su * lo[au], su * hi[au]))
            b0, b1 = sorted((sv * lo[av], sv * hi[av]))
            rect(a0, b0, a1, b1, "box")
        if view == "top":
            for i, (x, y, r) in enumerate(self.hole_circles()):
                out.append({"type": "circle", "visible": True, "uniqueId": "top-hole%d" % i, "data": {
                    "center": [x / 1000.0, y / 1000.0, 0.0], "radius": r / 1000.0, "axisDir": [0, 0, 1]}})
            wall = self.pocket()
            if wall:
                rect(lo[0] + wall, lo[1] + wall, hi[0] - wall, hi[1] - wall, "pocket")
        return out

    # ----- calls -----
    def call(self, method, path, query, body, raw):
        if method == "GET" and re.fullmatch(r"/parts/d/\w+/w/\w+/e/\w+", path):
            return 200, [{"partId": "JHD", "name": "Part 1"}]
        if method == "POST" and re.fullmatch(r"/drawings/d/\w+/w/\w+/create", path):
            self.created.append(body)
            deid = self.app.next_id("DR")
            self.drawings[deid] = {"views": [], "dims": [], "model": body["elementId"], "name": body["drawingName"]}
            return 200, {"id": deid}
        match = re.fullmatch(r"/elements/d/\w+/w/\w+/e/(\w+)", path)
        if method == "DELETE" and match:
            if self.throttle_delete:
                return 429, {"Retry-After": "82800"}
            if match[1] in self.app.assemblies or match[1] in self.app.studios:
                # an element of an assembly design: the assembly half of the mock answers (its own failure switches)
                if match[1] not in self.delete_status:
                    return None
            status = self.delete_status.get(match[1], 200)
            if status == 200:
                self.deleted.append(match[1])
                self.drawings.pop(match[1], None)
            return status, {}
        match = re.fullmatch(r"/drawings/modify/status/(\w+)", path)
        if method == "GET" and match:
            return (429, {"Retry-After": "82800"}) if self.throttled_poll() else self.modify_status(match[1])
        match = re.fullmatch(r"/drawings/d/\w+/w/\w+/e/(\w+)/(modify|views|translationformats|translations)", path)
        if match and match[1] in self.drawings:
            deid, what = match[1], match[2]
            if what == "modify" and method == "POST":
                return self.modify(deid, body)
            if what == "views" and method == "GET":
                return 200, {"items": self.view_items(deid)}
            if what == "translationformats" and method == "GET":
                return 200, [{"name": n, "couldBeAssembly": False} for n in self.formats]
            if what == "translations" and method == "POST":
                return self.translate(deid, body)
        match = re.fullmatch(r"/drawings/d/\w+/w/\w+/e/(\w+)/views/(\w+)/jsongeometry", path)
        if match and method == "GET":
            view = next(v for v in self.drawings[match[1]]["views"] if v["viewId"] == match[2])
            return 200, {"bodyData": self.edges(VIEW_NAMES_BACK[view["name"]]) if view["name"] in VIEW_NAMES_BACK else []}
        match = re.fullmatch(r"/metadata/d/\w+/w/\w+/e/(\w+)", path)
        if match and match[1] in self.drawings:
            if method == "GET":
                names = ["Name", "Description", "Title", "Drawn by", "Part number"]
                return 200, {"properties": [{"name": n, "propertyId": "P_" + n.replace(" ", "_"), "value": ""} for n in names]}
            self.uploaded.extend(body["properties"])
            return 200, {"properties": body["properties"]}
        match = re.fullmatch(r"/translations/(\w+)", path)
        if match and method == "GET" and match[1] in self.translations:
            if self.throttled_poll():
                return 429, {"Retry-After": "82800"}
            if self.polls.get(match[1], 0) < self.active_polls:
                self.polls[match[1]] = self.polls.get(match[1], 0) + 1
                return 200, {"id": match[1], "requestState": "ACTIVE", "resultExternalDataIds": []}
            return 200, {"id": match[1], "requestState": "DONE", "resultExternalDataIds": ["X" + match[1]]}
        match = re.fullmatch(r"/documents/d/\w+/externaldata/X(\w+)", path)
        if match and method == "GET":
            assert raw, "a file download is a raw call"
            return 200, self.translations[match[1]][1]
        return None

    def throttled_poll(self):
        """Count one status poll; true when it is the one `throttle_poll` names."""
        self.status_polls += 1
        return self.throttle_poll is not None and self.status_polls == self.throttle_poll

    # ----- modify -----
    def modify(self, deid, body):
        drawing = self.drawings[deid]
        results = []
        for request in body["jsonRequests"]:
            name = request["messageName"]
            assert request["formatVersion"] == "2021-01-01", request
            failure = self.fail_item.get(name)
            items = request.get("views") or request.get("annotations") or []
            for index, item in enumerate(items):
                if failure and index == 0:
                    results.append({"status": "Failed", "errorDescription": failure})
                    continue
                logical = item.get("logicalId") or self.app.next_id("L")
                if name == "onshapeCreateViews":
                    n = len(drawing["views"]) + 1
                    drawing["views"].append(dict(item, logicalId=logical, viewId="V%s%d" % (deid, n), name=logical))
                elif name == "onshapeCreateAnnotations":
                    drawing["dims"].append(item)
                elif name == "onshapeEditViews":
                    view = next(v for v in drawing["views"] if v["logicalId"] == item["logicalId"])
                    view["labelDefinition"] = item["labelDefinition"]
                results.append({"status": "OK", "logicalId": logical})
        failed = [r for r in results if r["status"] != "OK"]
        mrid = self.app.next_id("M")
        self.modifies[mrid] = {"status": "OK" if not failed else "Failed", "statusCode": 200 if not failed else 400, "changeId": "c",
                               "results": results}
        return 200, {"id": mrid}

    def modify_status(self, mrid):
        if self.polls.get(mrid, 0) < self.active_polls:
            self.polls[mrid] = self.polls.get(mrid, 0) + 1
            return 200, {"id": mrid, "requestState": "ACTIVE", "output": ""}
        return 200, {"id": mrid, "requestState": "DONE", "output": json.dumps(self.modifies[mrid])}

    def view_items(self, deid):
        items = []
        for view in self.drawings[deid]["views"]:
            if view["viewType"] == "Section":
                kind = "section"
            else:
                kind = view["logicalId"]
            pos = view["position"]
            item = {"viewId": view["viewId"], "parentViewId": "" if view["viewType"] == "TopLevel" else self.parent_id(deid, view),
                    "viewMatrix": [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]}
            if not self.bare_views:
                item.update(logicalId=view["logicalId"], orientation=VIEW_NAMES.get(kind, kind),
                            viewToPaperMatrix=self.matrix(view))
            items.append(item)
        return items

    def parent_id(self, deid, view):
        parent = view.get("parentView", {}).get("logicalId") or view.get("parentViewId")
        for other in self.drawings[deid]["views"]:
            if other["logicalId"] == parent or other["viewId"] == parent:
                return other["viewId"]
        return ""

    @staticmethod
    def matrix(view):
        scale = view.get("scale") or {"numerator": 1, "denumerator": 1}
        s = scale["numerator"] / scale["denumerator"]
        return {"items": [s, 0, 0, view["position"]["x"] * INCH_M, 0, s, 0, view["position"]["y"] * INCH_M, 0, 0, s, 0]}

    # ----- translations -----
    def translate(self, deid, body):
        assert body["storeInDocument"] is False, body
        assert body["formatName"] in self.formats, body
        tid = self.app.next_id("T")
        self.translations[tid] = (body["formatName"], self.render(deid, body))
        return 200, {"id": tid, "requestState": "ACTIVE", "resultExternalDataIds": []}

    def render(self, deid, body):
        name = body["formatName"]
        drawing = self.drawings[deid]
        if name == "PDF":
            return b"%PDF-1.4\n% mock " + body.get("destinationName", "").encode() + b"\n%%EOF\n"
        if name == "DXF":
            return b"0\nSECTION\n2\nENTITIES\n0\nENDSEC\n0\nEOF\n"
        if name != "DRAWING_JSON":
            return b"mock"
        views = []
        for view in drawing["views"]:
            kind = "section" if view["viewType"] == "Section" else view["logicalId"]
            views.append({"viewId": view["viewId"], "name": view["logicalId"], "type": view["viewType"],
                          "orientation": VIEW_NAMES.get(kind, kind), "viewToPaperMatrix": self.matrix(view),
                          "errorState": {"value": self.error_state.get(kind, 0), "description": ""}})
        notes = []
        for dim in drawing["dims"]:
            p2p = dim["pointToPointDimension"]
            a, b = p2p["point1"]["coordinate"], p2p["point2"]["coordinate"]
            notes.append({"type": dim["type"], "pointToPointDimension": {
                "measurement": math.dist(a, b) * 1000.0, "isDangling": False, "point1": p2p["point1"], "point2": p2p["point2"]}})
        return json.dumps({"sheets": [{"active": True, "name": "Sheet 1", "views": views, "annotations": notes}]}).encode()


VIEW_NAMES_BACK = {"base": "front", "top": "top", "right": "right"}


def assembly_bodydetails(model):
    """Independent topology for the six analytic assembly source recipes (SI).

    Constructed from source sketches/extrusions, never from requested picks.
    """
    ops = model.get("ops", [])
    sketch = next((o for o in ops if o.get("type") == "sketch"), {})
    entities = sketch.get("entities", [])
    if not entities:
        return None
    profile = entities[0]
    extrude = next((o for o in ops if o.get("type") == "extrude"), None)
    revolve = next((o for o in ops if o.get("type") == "revolve"), None)
    if not extrude and not revolve:
        return None
    faces, edges, vertices = [], [], []
    def face(name, typ, origin, axis, **extra):
        faces.append({"id": name, "surface": {"type": typ, "origin": [v/1000 for v in origin],
                      "normal" if typ == "PLANE" else "axis": axis, **extra}})
    def circle(name, center, radius):
        edges.append({"id": name, "curve": {"type": "CIRCLE", "origin": [v/1000 for v in center],
                      "axis": [0, 0, 1], "radius": radius/1000}})
    if revolve and profile.get("type") == "rect_2pt":
        r0, r1 = sorted([profile["p1"][0], profile["p2"][0]])
        z0, z1 = sorted([profile["p1"][2], profile["p2"][2]])
        for r in (r0, r1):
            face("cylinder-%s" % r, "CYLINDER", [0,0,z0], [0,0,1], radius=r/1000)
            for z in (z0,z1): circle("circle-%s-%s" % (r,z), [0,0,z], r)
    elif extrude and profile.get("type") == "circle":
        z0, z1 = profile["c"][2], profile["c"][2] + extrude["distance"]
        face("cylinder", "CYLINDER", profile["c"], [0,0,1], radius=profile["r"]/1000)
        for z in (z0,z1): circle("circle-%s" % z, [*profile["c"][:2],z], profile["r"])
    elif extrude and profile.get("type") == "rect_center":
        x,y,z0 = profile["c"]
        z1 = z0 + extrude["distance"]
        lo,hi = [x-profile["w"]/2,y-profile["h"]/2,z0], [x+profile["w"]/2,y+profile["h"]/2,z1]
        for axis in (0,1):
            for side,bounds in enumerate((lo,hi)):
                origin = [(a+b)/2 for a,b in zip(lo,hi)]; origin[axis]=bounds[axis]
                normal=[0,0,0];normal[axis]=(-1,1)[side]
                face("plane-%s-%s" % (axis,side), "PLANE", origin, normal)
        for x in (lo[0],hi[0]):
            for y in (lo[1],hi[1]):
                for z in (z0,z1): vertices.append({"id": "vertex-%s-%s-%s" % (x,y,z), "point": [x/1000,y/1000,z/1000]})
        for axis in range(3):
            others = [i for i in range(3) if i != axis]
            for a in (0,1):
                for b in (0,1):
                    start=list(lo); end=list(lo)
                    for i,side in zip(others,(a,b)):
                        start[i]=end[i]=(lo,hi)[side][i]
                    end[axis]=hi[axis]
                    direction=[0,0,0]; direction[axis]=1
                    edges.append({"id": "edge-%d-%d-%d" % (axis,a,b),
                                  "curve": {"type": "LINE", "origin": [v/1000 for v in start], "direction": direction},
                                  "geometry": {"startPoint": [v/1000 for v in start], "endPoint": [v/1000 for v in end]}})
        for hole in (o for o in ops if o.get("type") == "hole"):
            r=hole["dia"]/2
            face("hole", "CYLINDER", hole["at"], [0,0,1], radius=r/1000)
            for z in (z0,z1): circle("hole-circle-%s" % z, [*hole["at"][:2],z], r)
    else:
        return None
    face("bottom", "PLANE", [0,0,z0], [0,0,-1])
    face("top", "PLANE", [0,0,z1], [0,0,1])
    return {"bodies": [{"id": "body0", "type": "SOLID", "faces": faces, "edges": edges, "vertices": vertices}]}


class Application:
    def __init__(self, design=None):
        self.feature_state = {}  # Optional server diagnostics for offline tests.
        self.design = design or {}
        # a drawing companion builds the model it shows: its Part Studio answers from the model's operations and answer key
        self.model = self.design.get("model") or self.design
        self.calls = 0
        self.log = []
        self.ids = 0
        self.holes = [op for op in self.model.get("ops", []) if op.get("type") == "hole"]
        self.drawing = DrawingState(self)
        self.on_throttle = None  # called (method, path, status, retry_after) on a 429; the real client raises there
        # Normals of the planes a selector or feature named: the Top and Front ids the runtime hard-codes, then
        # whatever a plane selector or a construction plane returned.
        self.plane_normals = {"JDC": (0.0, 0.0, 1.0), "JCC": (0.0, -1.0, 0.0)}
        self.plane_names = {"Top": (0.0, 0.0, 1.0), "Front": (0.0, -1.0, 0.0), "Right": (1.0, 0.0, 0.0)}
        self.cplanes = {}
        self.thicken = None  # a posted Sheet metal model THICKEN: {"id", "down", "t"}; the default side is below the sketch
        self.feature_types = {}  # feature id -> feature type
        self.bodies = 1  # solid bodies in the Part Studio; a Split Solid adds one
        self.id_planes = {}  # id of a face or construction plane -> its plane, as evPlane reports it
        self.sketches = {}  # feature id of a sketch -> {"plane": plane or None, "entities": [...]}
        self.studios = {}  # element id of a component's Part Studio -> its Application
        self.assemblies = {}  # element id of an Assembly -> {"name", "instances": {id: {...}}, "features": {id: feature}}
        self.configurations = {}  # element id -> posted configuration table
        self.deleted = []  # element ids removed by DELETE /elements
        self.made = []  # element ids of every Part Studio of a component and every Assembly, in creation order
        self.failures = {}  # endpoint name -> [status, times left]
        self.asm_log = []  # (endpoint name, posted body) of every assembly call
        self.omit_default_occurrences = False  # True: a GET leaves out an instance still at its default (identity, not fixed, not hidden)

    def fail(self, name, status=500, times=1):
        self.failures[name] = [status, times]

    def trip(self, name):
        """(status, body) when a test switched endpoint `name` to failing (each answer spends one of its `times`), else None."""
        entry = self.failures.get(name)
        if not entry or entry[1] == 0:
            return None
        if entry[1] is not None:
            entry[1] -= 1
        return entry[0], {"message": "mock failure of %s" % name, "status": entry[0]}

    def insert_instance(self, asm, body):
        """Add one instance as Onshape inserts it, at the identity; None when its element does not exist."""
        source = body["elementId"]
        if source in self.assemblies:
            kind = "Assembly"
        elif source in self.studios and body.get("isWholePartStudio"):
            kind = "Part Studio"
        elif source in self.studios and body.get("isWholePartStudio") is False and \
                body.get("partId") == (getattr(self.studios[source], "mirrored", None) or {}).get("body"):
            kind = "Part"  # one part of a Part Studio: the mock knows only the body a Part Studio Mirror made
        else:
            return None
        iid = self.next_id("I")
        asm["instances"][iid] = {"id": iid, "type": kind, "elementId": source, "name": iid, "suppressed": body.get("isSuppressed", False),
                                 "partId": body.get("partId"),
                                 "fixed": body.get("isFixed", False), "hidden": body.get("isHidden", False), "transform": IDENTITY_16,
                                 "documentId": body["documentId"], "documentVersion": body.get("versionId"),
                                 "configuration": body.get("configuration")}
        return iid

    def mirrored_seed(self, name):
        """The part recipe a new mirrored part named `name` is mirrored from (assembly mirror mode new_part), else None."""
        recipes = {}

        def walk(value):
            if isinstance(value, dict):
                insert = value.get("insert")
                if isinstance(insert, dict) and insert.get("recipe"):
                    recipes[insert.get("name") or insert["recipe"]] = insert["recipe"]
                mirror = value.get("mirror")
                if isinstance(mirror, dict) and mirror.get("mode") == "new_part" and mirror.get("part") == name:
                    found.append(mirror["component"])
                for child in value.values():
                    walk(child)
            elif isinstance(value, list):
                for child in value:
                    walk(child)
        found = []
        walk(self.design.get("ops") or [])
        return recipes.get(found[0]) if found else None

    def plane_normal(self, pid):
        """The normal of a default or construction plane id this Part Studio, or another Part Studio of the run, resolved."""
        if pid in self.plane_normals:
            return self.plane_normals[pid]
        parent = getattr(self, "parent", None)
        for studio in (parent.studios.values() if parent else ()):
            if pid in studio.plane_normals:
                return studio.plane_normals[pid]
        return None

    def next_id(self, prefix):
        self.ids += 1
        return "%s%d" % (prefix, self.ids)

    def call(self, method, path, query=None, body=None, raw=False):
        self.calls += 1
        self.log.append((method, path))
        answer = self.drawing.call(method, path, query, body, raw)
        if answer is not None:
            if answer[0] == 429 and self.on_throttle:
                self.on_throttle(method, path, 429, answer[1].get("Retry-After"))
            return answer
        if method == "POST" and path.startswith("/metadata/"):
            return 200, {}
        if path == "/users/sessioninfo" and method == "GET":
            # a made-up account: the builder must keep its name and e-mail out of every kept file
            return 200, {"id": "u" * 24, "name": "Alex Example", "firstName": "Alex", "lastName": "Example",
                         "email": "alex.example@example.com"}
        if method == "POST" and path.endswith("/versions"):
            self.asm_log.append(("version", body))
            failed = self.trip("version")
            if failed:
                return failed
            import copy
            vid = self.next_id("V")
            if not hasattr(self, "versions"):
                self.versions = {}
            self.versions[vid] = copy.deepcopy(self.studios)
            return 200, {"id": vid}
        if method == "DELETE" and path.startswith("/documents/"):
            for eid in list(self.studios):
                if getattr(self, "studio_documents", {}).get(eid) == path.rsplit("/", 1)[1]:
                    del self.studios[eid]
                    self.deleted.append(eid)
            return 200, {}
        if method == "POST" and (path.endswith("/updatereferences") or path.endswith("/latestdocumentreferences")):
            self.asm_log.append(("update_references", body))
            failed = self.trip("update_references")
            if failed:
                return failed
            eid = path.split("/e/")[1].split("/")[0]
            if path.endswith("/latestdocumentreferences"):
                latest = next(reversed(self.versions))
                for instance in self.assemblies[eid]["instances"].values():
                    if instance.get("documentVersion"):
                        instance["documentVersion"] = latest
            for update in body.get("referenceUpdates", []):
                for iid in update["idsToUpdate"]:
                    # The definition names an instance's version documentVersion; a reference names it versionId.
                    to = dict(update["toReference"])
                    if "versionId" in to:
                        to["documentVersion"] = to.pop("versionId")
                    self.assemblies[eid]["instances"][iid].update(to)
            return 200, {}
        if path.startswith("/documents/") and method == "GET":
            return 200, {"id": path.rsplit("/", 1)[1], "public": False, "defaultWorkspace": {"id": "w" * 24}}
        if path == "/documents" and method == "POST":
            assert body.get("isPublic") is False
            assert body.get("ownerType", 0) == 0
            self.document_count = getattr(self, "document_count", 0) + 1
            did = "d" * 24 if self.document_count == 1 else self.next_id("D")
            return 200, {"id": did, "public": False, "defaultWorkspace": {"id": "w" * 24}, "defaultElementId": "e" * 24}
        snapshot = re.match(r"/(?:partstudios|parts)/d/\w+/v/(\w+)/e/(\w+)/", path)
        if snapshot:
            return self.versions[snapshot[1]][snapshot[2]].call(method, path.replace("/v/" + snapshot[1], "/w/" + "w" * 24), query, body)
        studio = re.match(r"/(?:partstudios|parts)/d/\w+/w/\w+/e/(\w+)/", path)
        if studio and studio[1] in self.studios:
            child = self.studios[studio[1]]
            if method == "POST" and path.endswith("/features") and body["feature"].get("featureType") == "extrude":
                for component in (self.design.get("components") or {}).values():
                    depth = next((op.get("distance") for op in component["ops"] if op.get("type") == "extrude"), None)
                    expressions = [p.get("expression") for p in body["feature"].get("parameters", [])]
                    current_depth = next((op.get("distance") for op in child.model.get("ops", []) if op.get("type") == "extrude"), None)
                    if (depth is not None and depth != current_depth and
                            repr(round(float(depth), 9)) + " mm" in expressions and
                            component["ops"][0] == child.model.get("ops", [{}])[0]):
                        child.model = component
            return child.call(method, path, query, body)
        if re.fullmatch(r"/partstudios/d/\w+/w/\w+", path):
            failed = self.trip("create_part_studio")
            if failed:
                return failed
            eid = self.next_id("E")
            component = (self.design.get("components") or {}).get(body.get("name"))
            seed = self.mirrored_seed(body.get("name"))
            if component is None and seed:
                # A new mirrored part's Part Studio: the seed's features, then a Part Studio Mirror.
                component = self.design["components"][seed]
            if component:
                self.studios[eid] = Application(dict(component, id=body["name"]))
                self.studios[eid].parent = self
                if not hasattr(self, "studio_documents"):
                    self.studio_documents = {}
                self.studio_documents[eid] = path.split("/d/")[1].split("/")[0]
                self.made.append(eid)
            return 200, {"id": eid}
        if path.endswith("/configurationencodings") and method == "POST":
            self.asm_log.append(("configurationencodings", body))
            failed = self.trip("configurationencodings")
            if failed:
                return failed
            value = body["parameters"][0]["parameterValue"]
            return 200, {"encodedId": value, "queryParam": "configuration=ConfigInput%3D" + value}
        configuration = re.fullmatch(r"/elements/d/\w+/w/\w+/e/(\w+)/configuration", path)
        if configuration and method == "GET":
            return 200, self.configurations.get(configuration[1], {})
        if configuration and method == "POST":
            failed = self.trip("configuration")
            if failed:
                return failed
            parameters = body.get("configurationParameters", [])
            if any(p.get("parameterId") == "ConfigInput" for p in parameters):
                parameter = parameters[0]
                active = body.get("currentConfiguration", [])
                options = parameter.get("options", [])
                ids = [o.get("option") for o in options]
                if (body.get("btType") != "BTConfigurationUpdateCall-2933"
                        or parameter.get("btType") != "BTMConfigurationParameterEnum-105"
                        or parameter.get("enumName") != "ConfigInput_conf"
                        or "parameterType" in parameter
                        or ids != ["Default", "Tall"]
                        or any(o.get("btType") != "BTMEnumOption-592" for o in options)
                        or parameter.get("defaultValue") not in ids
                        or active != [{"btType": "BTMParameterEnum-145",
                                       "enumName": "ConfigInput_conf",
                                       "parameterId": "ConfigInput",
                                       "value": parameter.get("defaultValue")}]):
                    return 400, {"message": "invalid configuration table: expected typed enum input and currentConfiguration"}
            self.configurations[configuration[1]] = json.loads(json.dumps(body))
            studio = self.studios.get(configuration[1])
            if studio:
                height = 12 if body["currentConfiguration"][0]["value"] == "Tall" else 10
                studio.model = json.loads(json.dumps(studio.model))
                studio.model["expect"]["bbox"][1][2] = height
                for op in studio.model.get("ops", []):
                    if op.get("type") == "extrude":
                        op["distance"] = height
                studio.model["expect"]["volume"] *= height / 10
            return 200, json.loads(json.dumps(body))
        if path.startswith(("/assemblies/", "/elements/")):
            return self.assembly_call(method, path, body)
        if "/features/featureid/" in path and method == "DELETE":
            if self.thicken and path.endswith("/" + self.thicken["id"]):
                self.thicken = None
            return 200, {"featureState": {"featureStatus": "OK"}}
        if path.endswith("/features") and method == "GET":
            return 200, {"features": list(getattr(self, "rest_features", {}).values())}
        if path.endswith("/features") and method == "POST":
            assert "BTCurveGeometryInterpolatedSpline'" not in repr(body)
            feat = json.loads(json.dumps(dict(body["feature"], featureId=self.next_id("F"))))
            # Trust selections for feature simulation, retaining the posted query string.
            self.resolve_queries(feat)
            if not hasattr(self, "rest_features"):
                self.rest_features = {}
            self.rest_features[feat["featureId"]] = json.loads(json.dumps(feat))
            if feat.get("featureType") == "cPlane":
                self.record_cplane(feat)
            if feat.get("featureType") == "newSketch":
                ids = feat["parameters"][0]["queries"][0].get("deterministicIds") or [None]
                self.sketches[feat["featureId"]] = {"plane": self.id_planes.get(ids[0]), "entities": feat["entities"]}
            if feat.get("featureType") == "sheetMetalStart":
                q = {x["parameterId"]: x for x in feat["parameters"]}
                if q["process"]["value"] == "THICKEN":
                    self.thicken = {"id": feat["featureId"], "down": not q["oppositeDirection"]["value"],
                                    "t": float(q["thickness"]["expression"].split()[0])}
            self.feature_types[feat["featureId"]] = feat.get("featureType")
            if feat.get("featureType") == "mirror" and \
                    {x["parameterId"]: x for x in feat["parameters"]}["patternType"]["value"] == "PART":
                p = {x["parameterId"]: x for x in feat["parameters"]}
                normal = self.plane_normal(p["mirrorPlane"]["queries"][0]["deterministicIds"][0])
                if normal is None or p["operationType"]["value"] != "NEW" or self.bodies != 1:
                    return 400, {"message": "mock: a part mirror of the one body across a known plane, as a new body"}
                self.bodies += 1
                self.mirrored = {"body": "body%d" % (self.bodies - 1), "axis": max(range(3), key=lambda i: abs(normal[i]))}
            if feat.get("featureType") == "splitPart":
                p = {x["parameterId"]: x for x in feat["parameters"]}
                if p["splitType"]["value"] == "PART" and "keepBothSides" not in p:
                    self.bodies += 1
            return 200, {"feature": feat, "featureState": {"featureStatus": self.status(feat), **self.feature_state}}
        if method == "GET" and path.endswith("/boundingboxes"):
            measured = self.measure()
            mirrored = getattr(self, "mirrored", None)
            if mirrored and "/partid/%s/" % mirrored["body"] in path:
                # The mirrored body: the seed reflected across the plane through the origin.
                axis = mirrored["axis"]
                measured = dict(measured, min=list(measured["min"]), max=list(measured["max"]))
                measured["min"][axis], measured["max"][axis] = -measured["max"][axis], -measured["min"][axis]
            return 200, {prefix + axis: measured[key][i] / 1000.0
                         for prefix, key in (("low", "min"), ("high", "max"))
                         for i, axis in enumerate("XYZ")}
        if method == "GET" and path.endswith("/massproperties"):
            measured = self.measure()
            volume = (measured["volume"] or (1 if self.thicken else 0)) / 1e9 * (2 if getattr(self, "mirrored", None) else 1)
            centroid = [(a + b) / 2000 for a, b in zip(measured["min"], measured["max"])]
            if any(kind.startswith("sheetMetal") for kind in self.feature_types.values()):
                # Live: a sheet metal Part Studio's massproperties answered its centroid as the origin.
                centroid = [0.0] * 3 + [-1e-06] * 3 + [1e-06] * 3
            return 200, {"bodies": {"-all-": {"volume": [volume, volume, volume], "centroid": centroid}}}
        if method == "GET" and path.endswith("/bodydetails"):
            # Explicit topology fixtures model curves independently of selector requests.
            analytic = assembly_bodydetails(self.model) if hasattr(self, "parent") else None
            if analytic and self.bodies > 1:
                for i in range(1, self.bodies):
                    copy = json.loads(json.dumps(analytic["bodies"][0]))
                    copy["id"] = "body%d" % i
                    axis = (getattr(self, "mirrored", None) or {}).get("axis", 0)
                    for collection in ("faces", "edges", "vertices"):
                        for entity in copy[collection]:
                            entity["id"] = "body%d-%s" % (i, entity["id"])
                            for geometry in (entity, entity.get("surface", {}), entity.get("curve", {}), entity.get("geometry", {})):
                                for key in ("point", "origin", "normal", "axis", "direction", "startPoint", "endPoint"):
                                    if key in geometry:
                                        geometry[key][axis] *= -1
                    analytic["bodies"].append(copy)
            return 200, self.model.get("bodydetails") or analytic or {"bodies": [
                {"id": "body%d" % i, "type": "SOLID",
                 "faces": [{"id": "face%d" % n} for n in range(self.model.get("expect", {}).get("faces", 0))] if i == 0 else [],
                 "edges": [], "vertices": []}
                for i in range(self.model.get("expect", {}).get("solids", self.bodies))]}
        raise AssertionError("unexpected Onshape call %s %s" % (method, path))

    def resolve_queries(self, value):
        """Trust query predicates; attach stub ids for feature simulation, retaining queryString."""
        if isinstance(value, dict):
            text = value.get("queryString", "")
            if text and "deterministicIds" not in value:
                pid = self.next_id("J")
                named = re.fullmatch(r'query=qCreatedBy\(makeId\("([^"\n]+)"\), EntityType.FACE\);', text)
                if named:
                    pid = named[1]
                    if pid in self.plane_names:
                        self.plane_normals[pid] = self.plane_names[pid]
                    elif pid in self.cplanes:
                        self.id_planes[pid] = self.cplanes[pid]
                if "qParallelPlanes(" in text:
                    vectors = re.findall(r'vector\(([^)]+)\)', text)
                    origin, normal = [[float(v) for v in row.split(",")] for row in vectors[:2]]
                    self.id_planes[pid] = {"origin": origin, "normal": normal, "x": perpendicular(normal)}
                value["deterministicIds"] = [pid]
            for child in list(value.values()):
                self.resolve_queries(child)
        elif isinstance(value, list):
            for child in value:
                self.resolve_queries(child)

    def assembly_call(self, method, path, body):
        """The Assembly endpoints. Returns (status, body)."""
        match = re.fullmatch(r"/assemblies/d/\w+/w/\w+", path)
        if match and method == "POST":
            self.asm_log.append(("create_assembly", body))
            failed = self.trip("create_assembly")
            if failed:
                return failed
            eid = self.next_id("A")
            self.assemblies[eid] = {"name": body["name"], "instances": {}, "features": {}}
            self.made.append(eid)
            return 200, {"id": eid}
        match = re.fullmatch(r"/elements/d/\w+/w/\w+/e/(\w+)", path)
        if match and method == "DELETE":
            self.asm_log.append(("delete", match[1]))
            failed = self.trip("delete")
            if failed:
                return failed
            self.assemblies.pop(match[1], None)
            self.studios.pop(match[1], None)
            self.deleted.append(match[1])
            return 200, {}
        match = re.fullmatch(r"/assemblies/d/\w+/w/\w+/e/(\w+)(/\w+)?", path)
        if not match or match[1] not in self.assemblies:
            return 404, {"message": "no such assembly %s" % path}
        asm, suffix = self.assemblies[match[1]], match[2]
        if method == "GET" and suffix is None:
            self.asm_log.append(("read", match[1]))
            failed = self.trip("read")
            return failed or (200, self.assembly_definition(match[1]))
        if method != "POST":
            raise AssertionError("unexpected Onshape call %s %s" % (method, path))
        if suffix == "/transformedinstances":
            self.asm_log.append(("transformedinstances", body))
            failed = self.trip("instances")
            if failed:
                return failed
            for group in body["transformGroups"]:
                for instance in group["instances"]:
                    iid = self.insert_instance(asm, instance)
                    if iid is None:
                        return 404, {"message": "no element %s to insert" % instance["elementId"]}
                    asm["instances"][iid]["transform"] = list(group["transform"])
            return 200, ""
        if suffix == "/instances":
            self.asm_log.append(("instances", body))
            failed = self.trip("instances")
            if failed:
                return failed
            if self.insert_instance(asm, body) is None:
                return 404, {"message": "no element %s to insert" % body["elementId"]}
            return 200, ""
        if suffix == "/occurrences":
            return 404, {"message": "unknown endpoint"}
        if suffix == "/modify":
            self.asm_log.append(("modify", body))
            for iid, state in body["suppressionStates"].items():
                asm["instances"][iid]["suppressed"] = state["value"] == "true"
            return 200, {}
        if suffix == "/occurrencetransforms":
            self.asm_log.append(("transforms", body))
            failed = self.trip("transforms")
            if failed:
                return failed
            if any(asm["instances"][occ["path"][0]].get("fixed") for occ in body["occurrences"]):
                return 400, {"message": "Attempt to transform a fixed instance(s) failed.", "code": 9999, "status": 400}
            for occ in body["occurrences"]:
                inst = asm["instances"][occ["path"][0]]
                inst["transform"] = (compose(body["transform"], inst["transform"]) if body.get("isRelative")
                                     else list(body["transform"]))
            return 200, ""
        if suffix == "/features":
            assert "BTCurveGeometryInterpolatedSpline'" not in repr(body)
            feat = dict(body["feature"], featureId=self.next_id("M"))
            assembly_types = {"geometryMate": "BTMGeometryMate-1260",
                              "pattern": "BTMAssemblyPatternFeature-2241"}
            expected_type = assembly_types.get(feat["featureType"])
            if expected_type and feat.get("btType") != expected_type:
                return 400, {"message": "Feature has invalid type"}
            name = "connector" if feat["featureType"] == "mateConnector" else "mate"
            self.asm_log.append((name, body))
            failed = self.trip(name)
            if failed:
                return failed
            def valid_occurrences(value):
                if isinstance(value, list):
                    return all(valid_occurrences(v) for v in value)
                if not isinstance(value, dict):
                    return True
                if value.get("btType") in ("BTMInferenceQueryWithOccurrence-1083", "BTMIndividualQueryWithOccurrence-811"):
                    ids = value.get("deterministicIds", [])
                    path = value.get("path", [])
                    if value.get("queryString") and not ids:
                        return False
                    if ids:
                        if not path or path[0] not in asm["instances"]:
                            return False
                        source = asm["instances"][path[0]]
                        for child in path[1:]:
                            source = self.assemblies[source["elementId"]]["instances"][child]
                        studio = self.studios.get(source["elementId"])
                        if studio is None:
                            return False
                        topology = studio.call("GET", "/bodydetails")[1]
                        known = {e["id"] for b in topology.get("bodies", [])
                                 for kind in ("faces", "edges", "vertices") for e in b.get(kind, [])}
                        if not set(ids) <= known:
                            return False
                        for b in topology.get("bodies", []):
                            for face in b.get("faces", []):
                                surface = face.get("surface", {})
                                if surface.get("type") == "PLANE":
                                    studio.id_planes[face["id"]] = {
                                        "origin": [1000 * x for x in surface["origin"]],
                                        "normal": surface["normal"]}
                return all(valid_occurrences(v) for v in value.values())
            if not valid_occurrences(feat):
                return 200, {"feature": feat, "featureState": {"featureStatus": "ERROR"}}
            if name == "connector":
                path = feat["parameters"][1]["queries"][0]["path"]
                if not path or path[0] not in asm["instances"]:
                    return 404, {"message": "connector on no instance %s" % path}
            elif feat["featureType"] == "mate":
                params = {p["parameterId"]: p for p in feat["parameters"]}
                if "mateType" in feat or params.get("mateType", {}).get("btType") != "BTMParameterEnum-145":
                    return 400, {"message": "mate type is a BTMParameterEnum-145 parameter"}
                connectors = params.get("mateConnectorsQuery", {})
                if connectors.get("btType") != "BTMParameterQueryWithOccurrenceList-67":
                    return 400, {"message": "mate requires mateConnectorsQuery"}
                queries = connectors.get("queries", [])
                if len(queries) != 2:
                    return 400, {"message": "mate requires two connector queries"}
                for q in queries:
                    if (q.get("btType") != "BTMFeatureQueryWithOccurrence-157"
                            or q.get("path") != [] or q.get("queryData") != ""
                            or "queryString" in q):
                        return 400, {"message": "mate requires an assembly connector feature query"}
            if feat["featureType"] == "assemblyMirror":
                params = {p["parameterId"]: p for p in feat["parameters"]}
                strategy = {p["parameterId"]: p for p in params["actionTypeArray"]["items"][0]["parameters"]}
                if strategy["actionType"]["value"] != "COPY_AND_TRANSFORM":
                    return 400, {"message": "mock supports instance mirrors only"}
                seed = asm["instances"][params["seedInstances"]["queries"][0]["path"][0]]
                query = params["mirrorPlane"]["queries"][0]
                connector = asm["features"][query["featureId"]]
                cp = {p["parameterId"]: p for p in connector["parameters"]}
                face_id = cp["originQuery"]["queries"][0]["deterministicIds"][0]
                face = self.studios[seed["elementId"]].id_planes[face_id]
                axis = max(range(3), key=lambda i: abs(face["normal"][i]))
                # Assume COPY_AND_TRANSFORM exposes an improper occurrence transform.
                # The connector's local Z follows the selected positive face normal.
                offset = face["origin"][axis] + float(cp.get("translationZ", {"expression": "0 mm"})["expression"].split()[0])
                transform = list(seed["transform"])
                for j in range(4):
                    transform[4 * axis + j] *= -1
                transform[4 * axis + 3] += 2 * offset / 1000
                iid = self.next_id("I")
                asm["instances"][iid] = dict(seed, id=iid, name=iid, transform=transform, fixed=False)
            if feat["featureType"] == "pattern" and asm["instances"][
                    feat["parameters"][1]["queries"][0]["path"][0]]["type"] == "Assembly":
                params = {p["parameterId"]: p for p in feat["parameters"]}
                seed = asm["instances"][params["seeds"]["queries"][0]["path"][0]]
                circular = params["patternType"]["value"] == "CIRCULAR"
                if circular:
                    angle = float(params["angle"]["expression"].split()[0])
                    query = params["axis"]["queries"][0]
                    connector = asm["features"][query["featureId"]]
                    cp = {p["parameterId"]: p for p in connector["parameters"]}
                    origin_query = cp["originQuery"]["queries"][0]
                    source = asm["instances"][origin_query["path"][0]]
                    world = source["transform"]
                    for child in origin_query["path"][1:]:
                        source = self.assemblies[source["elementId"]]["instances"][child]
                        world = compose(world, source["transform"])
                    studio = self.studios[source["elementId"]]
                    lo, hi = studio.model["expect"]["bbox"]
                    center = [(a + b) / 2 for a, b in zip(lo, hi)]
                    center[2] = hi[2]  # supported connector: positive Z face centroid
                    center = [(v + float(cp.get("translation" + axis, {}).get("expression", "0").split()[0])) / 1000
                              for axis, v in zip("XYZ", center)]
                    pivot = [world[4*i+3] + sum(world[4*i+j] * center[j] for j in range(3)) for i in range(3)]
                else:
                    # The direction query selects the positive normal of a source face.
                    query = params["direction"]["queries"][0]
                    source = asm["instances"][query["path"][0]]
                    for iid in query["path"][1:]:
                        source = self.assemblies[source["elementId"]]["instances"][iid]
                    studio = self.studios[source["elementId"]]
                    face = studio.id_planes[query["deterministicIds"][0]]
                    axis = max(range(3), key=lambda i: abs(face["normal"][i]))
                    spacing = float(params["distance"]["expression"].split()[0]) / 1000
                for n in range(1, int(params["instanceCount"]["expression"])):
                    iid = self.next_id("I")
                    transform = list(seed["transform"])
                    if circular:
                        theta = math.radians(n * angle / int(params["instanceCount"]["expression"]))
                        c, sn = math.cos(theta), math.sin(theta)
                        turn = [c, -sn, 0, pivot[0] - c*pivot[0] + sn*pivot[1],
                                sn, c, 0, pivot[1] - sn*pivot[0] - c*pivot[1],
                                0, 0, 1, 0, 0, 0, 0, 1]
                        transform = compose(turn, transform)
                    else:
                        transform[4 * axis + 3] += n * spacing
                    asm["instances"][iid] = dict(seed, id=iid, name=iid, transform=transform, fixed=False)
            asm["features"][feat["featureId"]] = feat
            return 200, {"feature": feat, "featureState": {"featureStatus": self.status(feat)}}
        raise AssertionError("unexpected Onshape call %s %s" % (method, path))

    def assembly_definition(self, eid):
        """GET of an Assembly: its instances, and every occurrence (nested ones too) with its transform in the top assembly."""
        occurrences = []

        def walk(element, prefix, parent):
            for iid, inst in self.assemblies[element]["instances"].items():
                world = compose(parent, inst["transform"])
                if (self.omit_default_occurrences and list(inst["transform"]) == list(IDENTITY_16) and not inst["fixed"]
                        and not inst["hidden"]):
                    if inst["type"] == "Assembly":
                        walk(inst["elementId"], prefix + [iid], world)
                    continue
                occurrences.append({"path": prefix + [iid], "transform": world, "fixed": inst["fixed"], "hidden": inst["hidden"]})
                if inst["type"] == "Assembly":
                    walk(inst["elementId"], prefix + [iid], world)
        walk(eid, [], IDENTITY_16)
        top = self.assemblies[eid]["instances"]
        return {"rootAssembly": {"instances": [dict(i) for i in top.values()], "occurrences": occurrences,
                                 "features": list(self.assemblies[eid]["features"].values())}}

    def status(self, feat):
        """The regeneration status of a posted feature; a test overrides it to send INFO, WARNING or ERROR. CONVERT of a
        solid fails: every face of the slab becomes a wall and the walls collide. A fit-point spline sketch answers WARNING, as
        Onshape does over REST; a feature that selects the region of a spline sketch with no closed loop answers ERROR."""
        if feat.get("featureType") == "mate":
            embedded = {c.get("featureId"): c for c in feat.get("mateConnectors", [])}
            parameters = {p["parameterId"]: p for p in feat["parameters"]}
            for query in parameters["mateConnectorsQuery"]["queries"]:
                c = embedded.get(query.get("featureId"), {})
                if c.get("featureType") != "mateConnector" or not c.get("implicit") or not c.get("isHidden"):
                    return "ERROR"
        if feat.get("featureType") == "newSketch" and any(is_fit_spline(e) for e in feat.get("entities") or []):
            return "WARNING"
        for fid in region_sketches(feat):
            entities = (self.sketches.get(fid) or {}).get("entities") or []
            if any(is_fit_spline(e) for e in entities) and not has_closed_loop(entities):
                return "ERROR"
        if feat.get("featureType") == "sweep":
            q = {x["parameterId"]: x for x in feat["parameters"]}
            path = str(q.get("path", {}))
            profiles = region_sketches(feat)
            for fid, sketch in self.sketches.items():
                if 'makeId("%s")' % fid not in path:
                    continue
                for entity in sketch["entities"]:
                    if not is_fit_spline(entity):
                        continue
                    pts = entity["geometry"]["interpolationPoints"]
                    for profile in profiles:
                        posted = self.rest_features.get(profile, {})
                        plane = str(posted.get("parameters", []))
                        # XZ spline at a circle on XY: radial growth makes its
                        # initial tangent oblique to the profile normal (+Z).
                        path_plane = str(self.rest_features.get(fid, {}).get("parameters", []))
                        if ('JDC' in plane or '"Top"' in plane) and ('JCC' in path_plane or '"Front"' in path_plane) and len(pts) > 4 and abs(pts[2] - pts[0]) > 1e-9:
                            return "ERROR"
        if feat.get("featureType") == "fillet":
            q = {x["parameterId"]: x for x in feat["parameters"]}
            if q.get("isVariable", {}).get("value"):
                # opFillet: smoothTransition is required once isVariable is set, and fillet.fs shows isVariable, vertexSettings and
                # smoothTransition only while blendControlType is RADIUS.
                if "smoothTransition" not in q or q.get("blendControlType", {}).get("value") != "RADIUS":
                    return "ERROR"
            if q.get("blendControlType", {}).get("value", "RADIUS") == "RADIUS" and "radius" not in q:
                return "ERROR"  # a RADIUS fillet, variable or not, regenerates with an error without its edge radius
        if feat.get("featureType") == "circularPattern":
            q = {x["parameterId"]: x for x in feat["parameters"]}
            axis = q["axis"]["queries"][0].get("queryString", "")
            if "qCoaxial(" in axis and "GeometryType.CIRCLE" in axis:
                return "ERROR"  # qCoaxial filters cylindrical faces, not circular edges
            ids = q["instanceFunction"]["featureIds"]
            if any(self.feature_types.get(i) == "hole" for i in ids) and not q.get("fullFeaturePattern", {}).get("value"):
                return "ERROR"  # a hole is made again at each instance ("Reapply features")
            if not q.get("equalSpace", {}).get("value") and abs(float(q["angle"]["expression"].split()[0])) >= 360:
                return "ERROR"  # the angle is the step between instances: every instance lands on the seed
        if feat.get("featureType") == "sheetMetalStart":
            if next(x for x in feat["parameters"] if x["parameterId"] == "process")["value"] == "CONVERT":
                return "ERROR"
            if {"flipDirectionUp", "kFactorRolled", "defaultBendReliefStyle", "defaultBendReliefDepthScale",
                "defaultBendReliefScale"} - {x["parameterId"] for x in feat["parameters"]}:
                return "ERROR"  # the UI posts these; a model without them fails its precondition
            if next(x for x in feat["parameters"] if x["parameterId"] == "process")["value"] == "THICKEN" and \
                    "bends" not in {x["parameterId"] for x in feat["parameters"]}:
                return "ERROR"  # Thicken needs its "Edges or cylinders to bend" selection, empty or not
        return "OK"

    def sketch_point(self, fid, name):
        """World position, in mm, of a sketch point or circle centre, where Onshape puts it: a sketch's origin is the world
        origin projected onto its plane, and the plane's x axis is the sketch x axis. None for a sketch on a default plane."""
        sketch = self.sketches.get(fid)
        if not sketch or not sketch["plane"]:
            return None
        plane = sketch["plane"]
        n = plane["normal"]
        origin = [c * sum(a * b for a, b in zip(plane["origin"], n)) for c in n]
        x = plane["x"]
        y = [n[1] * x[2] - n[2] * x[1], n[2] * x[0] - n[0] * x[2], n[0] * x[1] - n[1] * x[0]]
        entity = next(e for e in sketch["entities"] if e["entityId"] == name)
        g = entity.get("geometry") or {}
        lx, ly = (entity["x"], entity["y"]) if "x" in entity else (g["xCenter"], g["yCenter"])
        return [origin[i] + 1000.0 * (lx * x[i] + ly * y[i]) for i in range(3)]

    def record_cplane(self, feat):
        """The plane a posted offset construction plane makes: its base normal, moved by the offset (flipped when opposite)."""
        p = {x["parameterId"]: x for x in feat["parameters"]}
        base = self.plane_normals[p["entities"]["queries"][0]["deterministicIds"][0]]
        offset = float(p["offset"]["expression"].split()[0]) * (-1 if p["oppositeDirection"]["value"] else 1)
        self.cplanes[feat["featureId"]] = {"origin": [c * offset for c in base], "x": [1, 0, 0] if list(base) == [0, 0, 1] else perpendicular(base), "normal": list(base)}

    def measure(self):
        expect = self.model.get("expect") or {}
        lo, hi = expect.get("bbox") or [[0, 0, 0], expect.get("size", [1000, 1000, 1000])]
        free = lambda row: [0.0 if v is None else v for v in row]
        lo, hi = free(lo), free(hi)
        if self.thicken and self.thicken["down"]:
            lo, hi = [lo[0], lo[1], -self.thicken["t"]], [hi[0], hi[1], 0.0]
        volume = expect.get("volume") or 0
        if self.model.get("id") in ("P20a", "P20b"):
            volume = self.rectangular_extrude_volume()
        return {"volume": volume, "min": lo, "max": hi}

    def rectangular_extrude_volume(self):
        """Integrate posted rectangular prisms and scoped cuts, independently of the key."""
        bodies = []
        for feat in getattr(self, "rest_features", {}).values():
            if feat.get("featureType") != "extrude":
                continue
            p = {v["parameterId"]: v for v in feat["parameters"]}
            fid, = region_sketches(feat)
            sketch = self.sketches[fid]
            plane = sketch["plane"] or {"origin": [0, 0, 0], "x": [1, 0, 0], "normal": [0, 0, 1]}
            x, n = plane["x"], plane["normal"]
            y = [n[1]*x[2]-n[2]*x[1], n[2]*x[0]-n[0]*x[2], n[0]*x[1]-n[1]*x[0]]
            points = []
            for entity in sketch["entities"]:
                for u, v in curve_ends(entity):
                    points.append([plane["origin"][i] + 1000*(u*x[i]+v*y[i]) for i in range(3)])
            low = [min(pt[i] for pt in points) for i in range(3)]
            high = [max(pt[i] for pt in points) for i in range(3)]
            sign = -1 if p["oppositeDirection"]["value"] else 1
            depth = float(p["depth"]["expression"].split()[0]) if p["endBound"]["value"] == "BLIND" else 1e6
            end = low[2] + sign*depth
            low[2], high[2] = min(low[2], end), max(high[2], end)
            if p["operationType"]["value"] == "NEW":
                bodies.append([feat["featureId"], low, high, 0])
            else:
                scope = repr(p.get("booleanScope", {}))
                for body in bodies:
                    if p["defaultScope"]["value"] or body[0] in scope:
                        body[3] += math.prod(max(0, min(high[i], body[2][i])-max(low[i], body[1][i])) for i in range(3))
        return sum(math.prod(hi[i]-lo[i] for i in range(3))-removed for _, lo, hi, removed in bodies)


def prepare_design(application, design, directory, module=None):
    """No seeded state: every Onshape design starts from an empty Part Studio."""
    return None
