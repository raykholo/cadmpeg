"""Generate original Inventor 2016+ iLogic and late-bound pywin32 builders.

No CAD installation or third party Python module is needed to import this emitter.
All dimensions in the spec are mm; Inventor database length units are cm.
"""
from __future__ import annotations
import copy
import json
try:
    from . import version_guard
except ImportError:
    # Tests also load this emitter directly by path.
    import sys
    from pathlib import Path
    if str(Path(__file__).resolve().parent) not in sys.path:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
    import version_guard

# The builder version is <date>.<n> (our rule, 2026-11-21); the rule lives in version_guard.py. The date is
# the real build date, or the last published date when that is later, never in the future. On the last
# published date the counter continues from it; on a later date it restarts at 1.
# When a version is published, set LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.12.15.1'
LAST_PUBLISHED = '2026.12.01.1'

SUPPORTED_OPS = frozenset({"sketch", "extrude", "revolve", "hole", "fillet",
    "fillet_variable", "chamfer", "pattern_rect", "pattern_circ", "shell",
    "loft", "sweep", "thread", "assembly", "sheetmetal", "app_specific"})


def _kind(op):
    for key in ("type", "kind", "operation"):
        if key in op:
            return op[key]
    if op.get("op") in SUPPORTED_OPS | {"assembly", "drawing", "sheetmetal", "app_specific"}:
        return op["op"]
    for key in SUPPORTED_OPS | {"assembly", "drawing", "sheetmetal", "app_specific"}:
        if key in op and isinstance(op[key], dict):
            return key
    return "unknown"


def _designs(spec):
    recipes = spec.get("recipes", []) if isinstance(spec, dict) else spec
    by_id = {r["id"]: r for r in recipes}
    resolved = {}
    def resolve(recipe, name, visiting=()):
        key = recipe["id"] + name
        if key in resolved:
            return copy.deepcopy(resolved[key])
        if key in visiting:
            raise ValueError("cyclic recipe inheritance: " + key)
        variant = (recipe.get("variants") or {"": {"ops": recipe.get("ops", [])}})[name]
        ops = []
        if variant.get("from"):
            ops = resolve(recipe, variant["from"], visiting + (key,))
        elif variant.get("base", recipe.get("base")):
            base_id = variant.get("base", recipe.get("base"))
            candidates = [(r, v) for r in recipes for v in r.get("variants", {}) if r["id"] + v == base_id]
            if not candidates and base_id in by_id:
                base_recipe = by_id[base_id]
                candidates = [(base_recipe, next(iter(base_recipe["variants"])))]
            if len(candidates) != 1:
                raise ValueError("Unknown base design " + base_id)
            ops = resolve(*candidates[0], visiting + (key,))
        for edit in variant.get("edit", []):
            index = edit.get("index", edit.get("op_index"))
            if index is None:
                index = next(i for i, op in enumerate(ops) if op.get("name") == edit.get("name", edit.get("target")))
            if edit.get("delete"):
                del ops[index]
            elif edit.get("suppress"):
                ops[index]["suppressed_in_tree"] = True    # booklet 1.90: stays in the tree (core.py does the same)
            elif "replace" in edit:
                ops[index] = copy.deepcopy(edit["replace"])
            else:
                ops[index].update(copy.deepcopy(edit.get("set", edit.get("params", edit.get("changes", {})))))
        ops.extend(copy.deepcopy(variant.get("ops", [])))
        resolved[key] = ops
        return copy.deepcopy(ops)
    designs = []
    for recipe in recipes:
        if recipe.get("app", "inventor").lower() != "inventor":
            continue
        for name, variant in (recipe.get("variants") or {"": {"ops": recipe.get("ops", [])}}).items():
            ops = []
            for raw in resolve(recipe, name):
                kind = _kind(raw)
                op = copy.deepcopy(raw.get(kind, raw))
                op["type"] = kind
                if raw.get("suppressed_in_tree"):
                    op["suppressed_in_tree"] = True
                ops.append(op)
            designs.append({"id": recipe["id"] + name, "ops": ops,
                            "scripted": variant.get("scripted", recipe.get("scripted", True)),
                            "why_not": variant.get("why_not", recipe.get("why_not", ""))})
    # A27b is the Pin helper consumed by A27a, so emit it before the assembly.
    if {"A27a", "A27b"} <= {d["id"] for d in designs}:
        helper = next(d for d in designs if d["id"] == "A27b")
        designs.remove(helper)
        designs.insert(next(i for i, d in enumerate(designs) if d["id"] == "A27a"), helper)
    return designs


# Inventor release years: the major version is the year minus 1996 (20 is 2016, 26 is 2022, 29 is 2025).
def min_versions(spec):
    """{design id: Inventor release year} for the designs the generated runtime refuses on an older Inventor."""
    def needs(value):
        if isinstance(value, dict):
            year = 0
            if value.get("op") == "model_state":
                year = 2022
            if value.get("width_type") in ("width", "offset"):
                year = 2025
            return max([year] + [needs(v) for v in value.values()])
        if isinstance(value, list):
            return max([0] + [needs(v) for v in value])
        return 0
    return {d["id"]: needs(d["ops"]) for d in _designs(spec) if needs(d["ops"])}


def design_ids(spec):
    """Report designs in native dependency order, including the A27 Pin helper."""
    return [d['id'] for d in _designs(spec)]


def emit(spec):
    version_guard.check_version_date(BUILDER_VERSION, LAST_PUBLISHED)
    designs = _designs(spec)
    class Gap(Exception):
        pass
    namespace = {"NotScripted": Gap, "SUPPORTED": SUPPORTED_OPS}
    exec(_PREFLIGHT, namespace)
    for design in designs:
        try:
            namespace["check"](design)
        except Gap as exc:
            design.update(scripted=False, why_not=str(exc))
    for design in designs:
        # Inventor 2016-2021: a dimension on every line of an open path leaves the document refusing the sheet metal style edit
        # and the contour flange itself (E_FAIL, measured on 2016 for S08 and S09); the path is positioned by its points.
        ops = design["ops"]
        marked = [index for index in range(len(ops) - 1)
                  if ops[index]["type"] == "sketch" and ops[index + 1]["type"] == "sheetmetal" and ops[index + 1].get("action") == "contour_flange"]
        if marked:
            design["open_path_sketches"] = marked
    payload = json.dumps(designs, ensure_ascii=True, separators=(",", ":"))
    python = _PY.replace("__PREFLIGHT__", _PREFLIGHT).replace("__DESIGNS__", repr(payload)).replace("@@BUILDER_VERSION@@", BUILDER_VERSION)
    chunks = [payload[i:i+900] for i in range(0, len(payload), 900)]
    expression = "String.Concat(New String() {" + ",\n".join('"' + chunk.replace('"', '""') + '"' for chunk in chunks) + "})"
    vb = _VB.replace("__DESIGNS__", expression).replace("@@BUILDER_VERSION@@", BUILDER_VERSION) + _COM_PROXY
    return {"builders/dist/inventor/build_inventor.py": python,
            "builders/dist/inventor/build_inventor.vb": vb}


# One Python preflight source drives generation-time eligibility and runtime
# checks. Embed the same checks in the generated script to cover custom inputs.
_PREFLIGHT = r'''
APP_GAPS = {}
COLORS = {"red": (255, 0, 0), "green": (0, 160, 0), "blue": (0, 0, 255), "yellow": (255, 220, 0), "orange": (255, 128, 0), "white": (255, 255, 255), "black": (0, 0, 0), "grey": (128, 128, 128), "gray": (128, 128, 128)}
SHEET_GAPS = {
    "hem": "hem needs one flange_free_edge, a single/double/teardrop/rolled type and a -/+ X/Y/Z fold direction",
    "contour_edge": "a contour flange attached to an edge needs a straight edge that touches the sketch plane",
    "flange_override": "this flange override is not implemented",
    "bend_position": "FlangeDefinition has no bend-position member (HeightDatumType is the only placement option the Inventor API exposes)",
}
HEM_TYPES = {"single", "double", "teardrop", "rolled"}
RELIEF_SHAPES = {"default", "round", "straight", "tear"}
FLANGE_KEYS = {"edges", "height", "angle", "direction", "height_datum", "bend_position", "bend_radius", "corner_relief", "corner_relief_size", "corner_gap",
               "bend_relief", "bend_relief_width", "bend_relief_depth", "bend_transition", "width_type", "width", "offset", "from_corner", "offset1", "offset2"}
COIL_SIZES = {"pitch_revolution", "revolution_height", "pitch_height", "spiral"}


def coil_check(p):
    if p.get("size_type") not in COIL_SIZES:
        raise NotScripted("coil size type " + str(p.get("size_type")))
    if not isinstance(p.get("axis"), str) and "line" not in p.get("axis", {}):
        raise NotScripted("coil axis needs an origin axis or two world points")
    if p.get("taper", 0) != 0 or p.get("ends", "default") != "default":
        raise NotScripted("coil taper/ends overrides: not scripted")


def items(collection):
    return (collection.Item(i) for i in range(1, collection.Count + 1))

ASM_KEYS = ("insert", "constraint", "pattern", "component", "place", "subassembly", "motion", "mirror",
            "suppress_constraint", "flexible", "move_child", "edit_source", "ipart")
MOTION_KINDS = ("rigid", "revolute", "slider", "cylindrical", "planar", "ball")
MOTION_LIMITS = {"rigid": set(), "revolute": {"rotation_deg"}, "slider": {"travel_mm"}, "cylindrical": {"travel_mm", "rotation_deg"},
                 "planar": {"u_mm", "v_mm", "rotation_deg"}, "ball": {"cone_half_angle_deg"}}
MOTION_POSE = {"rigid": set(), "revolute": {"angle_deg"}, "slider": {"travel_mm"}, "cylindrical": {"travel_mm", "angle_deg"},
               "planar": {"u_mm", "v_mm", "angle_deg"}, "ball": {"tilt_deg", "tilt_axis"}}


def asm_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def asm_vec(value):
    return isinstance(value, list) and len(value) == 3 and all(asm_number(v) for v in value)


def asm_check(op):
    """Refuse a malformed assembly op (A11 and up keys included) before anything is built."""
    import re
    if not any(key in op for key in ASM_KEYS):
        raise NotScripted("assembly action: native adapter not implemented")
    ident = lambda text: isinstance(text, str) and re.fullmatch(r"[A-Za-z0-9_-]+", text) is not None
    if "place" in op:
        p = op["place"]
        kinds = [k for k in ("part", "sub", "ipart") if k in p]
        if len(kinds) != 1 or not ident(p[kinds[0]]) or not ident(p.get("name")) or not asm_vec(p.get("at")):
            raise NotScripted("assembly place needs one of part/sub/ipart, a name and an at point")
        turn = p.get("turn", [])
        if not isinstance(turn, list) or len(turn) > 1 or any(not (isinstance(t, list) and len(t) == 2 and t[0] in ("X", "Y", "Z") and asm_number(t[1])) for t in turn):
            raise NotScripted("assembly place turn: one [axis, degrees] turn is scripted")
        if "ipart" in p and not ident(p.get("member")):
            raise NotScripted("assembly place of an iPart needs a member name")
        if "copy_as" in p and (not ident(p["copy_as"]) or "part" not in p):
            raise NotScripted("assembly place copy_as needs a part and a plain file name")
    if "subassembly" in op:
        s = op["subassembly"]
        if not ident(s.get("name")) or not isinstance(s.get("ops"), list) or not s["ops"]:
            raise NotScripted("assembly subassembly needs a file name and ops")
        for inner in s["ops"]:
            if inner.get("type") != "assembly" or not any(k in inner for k in ("place", "constraint", "subassembly", "component")):
                raise NotScripted("a subassembly holds place, constraint, component and subassembly ops only")
            asm_check(inner)
    if "motion" in op:
        m = op["motion"]
        kind = m.get("kind")
        if kind not in MOTION_KINDS or not ident(m.get("moving")) or not ident(m.get("fixed")) or not asm_vec(m.get("at")) or m.get("axis") not in ("X", "Y", "Z"):
            raise NotScripted("assembly motion needs a kind, moving, fixed, at and axis")
        if set(m.get("limits", {})) - MOTION_LIMITS[kind] or set(m.get("pose", {})) - MOTION_POSE[kind]:
            raise NotScripted("assembly motion " + str(kind) + ": limit or pose key it does not have")
        for key, value in m.get("limits", {}).items():
            if key != "cone_half_angle_deg" and not (isinstance(value, list) and len(value) == 2 and all(asm_number(v) for v in value)):
                raise NotScripted("assembly motion limit " + key + " needs [min, max]")
        if kind == "planar" and m["axis"] != "Z":
            raise NotScripted("assembly motion planar: only a Z normal is scripted")
        if m.get("pose", {}).get("tilt_axis", "X") not in ("X", "Y", "Z"):
            raise NotScripted("assembly motion ball tilt_axis must be X, Y or Z")
        if "offset" in m and not asm_vec(m["offset"]):
            raise NotScripted("assembly motion offset must be a point")
    if "mirror" in op:
        m = op["mirror"]
        plane = m.get("plane", {})
        if not ident(m.get("component")) or not ident(m.get("name")) or not ident(m.get("part_name")) or plane.get("base") not in ("YZ", "XZ", "XY") or not asm_number(plane.get("offset")) or not asm_vec(m.get("at")):
            raise NotScripted("assembly mirror needs component, name, part_name, plane and at")
    if "suppress_constraint" in op and not ident(op["suppress_constraint"]):
        raise NotScripted("assembly suppress_constraint names an earlier constraint")
    if "flexible" in op and not (ident(op["flexible"].get("component")) and isinstance(op["flexible"].get("on"), bool)):
        raise NotScripted("assembly flexible needs a component and on")
    if "move_child" in op:
        m = op["move_child"]
        if not ident(m.get("component")) or not ident(m.get("child")) or not asm_vec(m.get("by")):
            raise NotScripted("assembly move_child needs component, child and by")
    if "edit_source" in op:
        e = op["edit_source"]
        if not ident(e.get("component")) or not asm_number(e.get("height")) or e["height"] <= 0:
            raise NotScripted("assembly edit_source needs a component and a height")
    if "ipart" in op:
        i = op["ipart"]
        members = i.get("members")
        if not ident(i.get("name")) or not ident(i.get("from")) or not ident(i.get("parameter")) or not isinstance(members, list) or len(members) < 2 or any(not (ident(x.get("name")) and asm_number(x.get("value"))) for x in members):
            raise NotScripted("assembly ipart needs a name, a source part, a parameter and two or more members")
    if "pattern" in op and "circular" in op["pattern"]:
        c = op["pattern"]["circular"]
        if op["pattern"].get("component") is None or not isinstance(c.get("count"), int) or c["count"] < 2 or c.get("total_deg") != 360 or c.get("orient", "rotate") != "rotate" or c.get("axis") not in ("X", "Y", "Z"):
            raise NotScripted("assembly circular pattern: only a whole turn with rotating copies is scripted")



DRAWING_VIEW_TYPES = {"base", "projected", "iso", "section"}
DRAWING_ORIENTATIONS = {"Front", "Back", "Top", "Bottom", "Left", "Right", "show_L"}
DRAWING_SHEET_SIZES = {"A4", "A3", "Letter"}
DRAWING_DIM_TYPES = {"linear", "aligned", "radius", "angle"}


def drawing_scale(text):
    """'1:2' -> 0.5, '2:1' -> 2.0; None for anything else."""
    parts = str(text).split(":")
    try:
        if len(parts) == 2 and float(parts[0]) > 0 and float(parts[1]) > 0:
            return float(parts[0]) / float(parts[1])
    except ValueError:
        pass
    return None


def drawing_sheets(op):
    """The drawing's sheets as dicts: size, orientation, views, dimensions (one sheet unless the op carries sheets[])."""
    if op.get("sheets"):
        return [{"size": s.get("size"), "orientation": s.get("orientation"), "views": s.get("views", []), "dimensions": s.get("dimensions", [])} for s in op["sheets"]]
    return [{"size": op.get("sheet"), "orientation": op.get("orientation"), "views": op.get("views", []), "dimensions": op.get("dimensions", [])}]


def drawing_check(op):
    for key in ("parts_list", "balloons", "centerlines"):
        if op.get(key):
            raise NotScripted("drawing " + key + ": not scripted on Inventor")
    if not isinstance(op.get("model"), str) or not op["model"] or not all(c.isalnum() or c in "_-" for c in op["model"]):
        raise NotScripted("drawing needs the model recipe it shows")
    if op.get("standard", "ISO") != "ISO" or op.get("units", "mm") != "mm":
        raise NotScripted("drawing: only the ISO standard in millimeters is scripted")
    for sheet in drawing_sheets(op):
        if sheet["size"] is not None and sheet["size"] not in DRAWING_SHEET_SIZES:
            raise NotScripted("drawing sheet size " + str(sheet["size"]) + ": only A4, A3 and Letter are scripted")
        if sheet["orientation"] not in (None, "landscape", "portrait"):
            raise NotScripted("drawing sheet orientation " + str(sheet["orientation"]))
        views = sheet["views"]
        if not views or views[0].get("type") != "base":
            raise NotScripted("drawing: the first view of a sheet must be its base view")
        for view in views:
            if view.get("type") not in DRAWING_VIEW_TYPES:
                raise NotScripted("drawing view " + str(view.get("type")) + ": not scripted")
            if view.get("scale") is not None and drawing_scale(view["scale"]) is None:
                raise NotScripted("drawing view scale " + str(view["scale"]))
            if view.get("orientation") is not None and view["orientation"] not in DRAWING_ORIENTATIONS:
                raise NotScripted("drawing view orientation " + str(view["orientation"]))
            if view.get("type") == "section" and (not isinstance(view.get("line"), dict) or view["line"].get("direction") != "vertical" or not isinstance(view["line"].get("x"), (int, float))):
                raise NotScripted("drawing section view: only a vertical cut line at a model x is scripted")
        for dim in sheet["dimensions"]:
            if dim.get("type") not in DRAWING_DIM_TYPES:
                raise NotScripted("drawing dimension " + str(dim.get("type")) + ": not scripted")
            if dim["type"] == "angle" and not (isinstance(dim.get("edges"), list) and len(dim["edges"]) == 2):
                raise NotScripted("drawing angle dimension needs its two edges")
            if dim["type"] in ("linear", "aligned", "radius") and not isinstance(dim.get("value"), (int, float)):
                raise NotScripted("drawing dimension needs its value")
            if "between" in dim and not (isinstance(dim["between"], list) and len(dim["between"]) == 2 and all(isinstance(p, list) and len(p) == 3 for p in dim["between"])):
                raise NotScripted("drawing dimension between needs two [x, y, z] points")
    block = op.get("title_block", "default")
    if block != "default" and not (isinstance(block, dict) and isinstance(block.get("title"), str)):
        raise NotScripted("drawing title block: default or {title, designer}")


def check(design):
    if not design.get("scripted", True):
        raise NotScripted(design.get("why_not") or "Recipe marked not scripted")
    surfaces = set()
    sketches = set()
    for op in design["ops"]:
        kind = op["type"]
        if kind == "sketch" and op.get("name"):
            sketches.add(op["name"])
        if kind == "thread" and op.get("spec", {}).get("modeled", False):
            raise NotScripted("Inventor ThreadFeatures.Add creates cosmetic threads; modeled threads are not supported")
        if kind == "drawing":
            drawing_check(op)
            continue
        if kind not in SUPPORTED:
            raise NotScripted(kind + ": native adapter not implemented")
        if kind == "app_specific":
            if op.get("app") != "inventor" or op.get("op") not in {"work_plane", "parameter", "mirror", "coil", "sketch3d", "split", "interpolation_spline_sketch", "view_representation", "appearance", "model_state"}:
                reason = ""
                raise NotScripted(reason + "app_specific " + str(op.get("op")) + ": " + APP_GAPS.get(op.get("op"), "native adapter not implemented"))
            if op["op"] == "coil":
                coil_check(op["params"])
            if op["op"] == "appearance":
                target = op["params"].get("target")
                if op["params"].get("color") not in COLORS:
                    raise NotScripted("appearance color " + str(op["params"].get("color")) + ": only the named plain colors are scripted")
                if not (target == "part" or (isinstance(target, dict) and ("face" in target or "component" in target))):
                    raise NotScripted("appearance target: only the part, one face or one component are scripted")
            if op["op"] == "model_state" and not (isinstance(op["params"].get("suppress"), list) and op["params"].get("active") in ("master", op["params"].get("name"))):
                raise NotScripted("model_state needs a name, a suppress list and active master or the new state")
            if op["op"] == "split" and (not (isinstance(op["params"].get("tool"), dict) or (isinstance(op["params"].get("tool"), str) and (op["params"]["tool"] in surfaces or (op["params"].get("method") == "face" and op["params"]["tool"] in sketches)))) or op["params"].get("method") not in {"solid", "trim", "face"}):
                raise NotScripted("split requires a work-plane tool, an earlier surface or (face mode only) an earlier named sketch, and solid, trim or face mode")
            if op["op"] == "sketch3d":
                for entity in op["params"]["entities"]:
                    if entity.get("type") != "line":
                        raise NotScripted("3D sketch entity " + str(entity.get("type")) + ": only 3D lines are scripted")
        if kind == "fillet_variable" and (op.get("intermediate_points") or op.get("transition", "default") != "default"):
            raise NotScripted("variable fillet intermediate points/transition: native adapter not implemented")
        if kind == "sheetmetal":
            params = op.get("app", {})
            action = op.get("action")
            if action not in {"base_flange", "face", "flange", "flat_pattern", "corner_round", "contour_flange", "bend", "unfold", "refold", "cut", "hem"}:
                raise NotScripted("sheetmetal " + str(action) + ": " + SHEET_GAPS.get(action, "native adapter not implemented"))
            if action == "corner_round" and not params.get("corners"):
                raise NotScripted("sheetmetal corner_round needs corner points")
            if action == "cut" and params.get("extent") != "through_all":
                raise NotScripted("sheetmetal cut: only through_all is scripted")
            if action in {"unfold", "refold"} and params.get("bend") != "flange_bend":
                raise NotScripted("sheetmetal unfold/refold: requires an unambiguous flange_bend reference")
            if action == "contour_flange" and (params.get("extent", "distance") not in {"distance", "edge"} or (params.get("extent", "distance") == "distance" and "width" not in params) or (params.get("extent") == "edge" and not isinstance(params.get("edge"), dict))):
                raise NotScripted("sheetmetal contour_flange by edge extent: " + SHEET_GAPS["contour_edge"])
            if action == "hem":
                edge = params.get("edge")
                direction = str(params.get("direction", ""))
                if not (isinstance(edge, dict) and "edge" in edge) or params.get("hem_type") not in HEM_TYPES or direction[-1:] not in ("X", "Y", "Z") or direction[:1] not in ("-", "+"):
                    raise NotScripted("sheetmetal hem: " + SHEET_GAPS["hem"])
                for key in ("gap", "length"):
                    if params.get(key, "default") != "default" and not isinstance(params[key], (int, float)):
                        raise NotScripted("sheetmetal hem " + key + " must be a number or default")
            if action == "flange":
                unknown = sorted(set(params) - FLANGE_KEYS)
                if unknown:
                    raise NotScripted("sheetmetal flange overrides " + ", ".join(unknown) + ": " + SHEET_GAPS["flange_override"])
                if params.get("bend_position", "default") != "default":
                    raise NotScripted("sheetmetal flange bend_position: " + SHEET_GAPS["bend_position"])
                if params.get("height_datum", "default") not in ("default", "alternative_default_record_option"):
                    raise NotScripted("sheetmetal flange height_datum " + str(params["height_datum"]) + ": " + SHEET_GAPS["flange_override"])
                if params.get("bend_relief", "default") not in RELIEF_SHAPES:
                    raise NotScripted("sheetmetal flange bend_relief " + str(params["bend_relief"]) + ": " + SHEET_GAPS["flange_override"])
                if params.get("bend_relief_width", "default") != "default" and not isinstance(params["bend_relief_width"], (int, float)):
                    raise NotScripted("sheetmetal flange bend_relief_width must be a number or default")
                kind_of_width = params.get("width_type")
                if kind_of_width == "width" and not all(key in params for key in ("width", "offset", "from_corner")):
                    raise NotScripted("sheetmetal flange width needs width, offset and from_corner")
                if kind_of_width == "offset" and not all(key in params for key in ("offset1", "offset2")):
                    raise NotScripted("sheetmetal flange offset width needs offset1 and offset2")
                if kind_of_width not in (None, "width", "offset"):
                    raise NotScripted("sheetmetal flange width_type " + str(kind_of_width) + ": " + SHEET_GAPS["flange_override"])
            if params.get("save_state", "folded") != "folded":
                raise NotScripted("sheetmetal flat pattern saved state: native adapter not implemented")
        if kind == "assembly":
            asm_check(op)
        if kind == "sketch":
            for entity in op.get("entities", []):
                ek = entity.get("type", entity.get("kind"))
                if ek is None:
                    ek = next(iter(entity))
                if ek not in {"rect_center", "rect_2pt", "circle", "line", "arc", "point"}:
                    raise NotScripted("sketch entity " + str(ek) + ": native adapter not implemented")
        if kind == "sketch":
            for corner in op.get("fillets", []):
                if "at" not in corner or "r" not in corner:
                    raise NotScripted("sketch fillets need at and r")
        if kind in {"extrude", "revolve", "sweep", "loft"} and isinstance(op.get("profile"), (dict, list)):
            picks = op["profile"] if isinstance(op["profile"], list) else [op["profile"]]
            if not picks or not all(isinstance(p, dict) and len(p.get("pick", [])) == 3 for p in picks):
                raise NotScripted("profile region picks need a world point per region")
            if len({p.get("sketch") for p in picks}) != 1:
                raise NotScripted("profile region picks across several sketches: one sketch per feature")
        if kind == "extrude" and op.get("surface"):
            if op.get("extent", "distance") != "distance" or op.get("profile", "last") != "last" or not op.get("name"):
                raise NotScripted("extrude surface: only a named surface from the last sketch with a distance is scripted")
            surfaces.add(op["name"])
        if kind == "extrude" and op.get("direction") == "two_sides" and "distance2" not in op:
            raise NotScripted("extrude two_sides needs distance2")
        if kind == "extrude" and "distance2" in op and op.get("direction") != "two_sides":
            raise NotScripted("extrude distance2 without two_sides")
        if kind == "extrude" and op.get("extent", "distance") not in {"distance", "through_all", "to_face", "between"}:
            raise NotScripted("extrude extent " + str(op.get("extent")) + ": native adapter not implemented")
        if kind == "extrude" and op.get("extent") == "to_face" and "to_face" not in op and "to_plane" not in op:
            raise NotScripted("extrude to_face needs to_face or to_plane")
        if kind == "extrude" and op.get("extent") == "between" and not ("from_plane" in op and "to_plane" in op):
            raise NotScripted("extrude between needs from_plane and to_plane")

'''


_PY = r'''# Generated by builders/gen/emit_inventor.py. Original code; Inventor 2016+.
"""Run with Python 3 and pywin32 on Windows: python build_inventor.py [output-dir]."""
import copy
import json
import math
import os
from pathlib import Path
import re
import shutil
import sys
import time
import datetime
import zipfile
import zlib

# Every run writes to a NEW folder <script name>-Inventor-<builder version> (then -2, -3, ...) inside the
# output folder. An existing folder is never reused, cleared or overwritten.
SCRIPT_NAME = "build_inventor"
BUILDER_VERSION = "@@BUILDER_VERSION@@"
RECIPE_SECONDS = 120
# HeightDatumTypeEnum kHeightDatumInner and BendTransitionEnum kArcBendTransition / kStraightLineBendTransition.
HEIGHT_DATUM_INNER = 75522
BEND_TRANSITION_ARC = 28164
BEND_TRANSITION_STRAIGHT = 28163

# Optional positional COM arguments must be VT_ERROR/DISP_E_PARAMNOTFOUND on Windows.
COM_MISSING = None
if sys.platform == "win32":
    from pythoncom import Missing as COM_MISSING

DESIGNS = json.loads(__DESIGNS__)
PRIVACY = ("Author", "Company", "Manager", "Last Saved By", "Designer", "Engineer", "Checked By", "Creator")
SUPPORTED = {"sketch", "extrude", "revolve", "hole", "fillet", "fillet_variable", "chamfer", "pattern_rect", "pattern_circ", "shell", "loft", "sweep", "thread", "assembly", "sheetmetal", "app_specific"}

class NotScripted(Exception):
    pass


__PREFLIGHT__

# --- Assembly recipes A11 and up: placements, subassemblies, joints, mirror, flexible, iPart ---
# Measured on Inventor 2016 (assembly-v2/feasibility/INVENTOR-PROBES.md); lengths in the API are cm, angles rad.
JOINT_TYPES = {"rigid": 102401, "revolute": 102402, "slider": 102403, "cylindrical": 102404, "planar": 102405, "ball": 102406}
AXES = {"X": (1, 0, 0), "Y": (0, 1, 0), "Z": (0, 0, 1)}
IDENTITY = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]
POINT_KEYS = {"c", "p", "p1", "p2", "a", "b", "through", "contains", "at", "pick", "tangent", "ends"}
LIMIT_NOTE = {
    "planar": "limits not stored: Inventor's planar joint refuses every limit and position property (E_FAIL, measured on 2016)",
    "ball": "limits not stored: Inventor's ball joint refuses every limit and position property (E_FAIL, measured on 2016)",
}


def rot3(axis, degrees):
    c, s = math.cos(math.radians(degrees)), math.sin(math.radians(degrees))
    return {"X": [[1, 0, 0], [0, c, -s], [0, s, c]], "Y": [[c, 0, s], [0, 1, 0], [-s, 0, c]], "Z": [[c, -s, 0], [s, c, 0], [0, 0, 1]]}[axis]


def mul3(a, b):
    return [[sum(a[i][k]*b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def app3(a, v):
    return [sum(a[i][k]*v[k] for k in range(3)) for i in range(3)]


def add3(a, b, sign=1):
    return [x + sign*y for x, y in zip(a, b)]


def read_pose(matrix):
    """(rotation, translation in mm) of an Inventor Matrix (1-based Cell(row, column); column 4 is the translation in cm)."""
    return ([[float(matrix.Cell(i+1, j+1)) for j in range(3)] for i in range(3)], [float(matrix.Cell(i+1, 4))*10 for i in range(3)])


def pose_text(pose):
    return "t=(%s) R=%s" % (", ".join("%.4f" % v for v in pose[1]), [[round(v, 6) for v in row] for row in pose[0]])


def same_pose(a, b, tolerance=0.005):
    return all(abs(x - y) <= tolerance for x, y in zip(a[1], b[1])) and all(abs(x - y) <= 1e-5 for ra, rb in zip(a[0], b[0]) for x, y in zip(ra, rb))


def same_rotation(a, b):
    return all(abs(x - y) <= 1e-5 for ra, rb in zip(a[0], b[0]) for x, y in zip(ra, rb))


def origin_axes(moved):
    """From the displacement (cm) a (1, 2) cm origin offset caused: the world unit vectors of the origin's x and y axes, or None."""
    x_axis, y_axis = None, None
    for index, value in enumerate(moved):
        unit = [0.0, 0.0, 0.0]
        unit[index] = 1.0 if value > 0 else -1.0
        if abs(abs(value) - 1) < 0.02:
            x_axis = unit
        elif abs(abs(value) - 2) < 0.02:
            y_axis = unit
        elif abs(value) > 0.02:
            return None
    return None if x_axis is None or y_axis is None else (x_axis, y_axis)


def pv(value):
    """A joint property comes back as a Parameter (Value in cm / rad) or as a plain number."""
    return float(getattr(value, "Value", value))


def mirror_ops(value, axis_index, key=None):
    """The ops of a part with one coordinate negated: the part's mirror image across its own origin plane."""
    if isinstance(value, dict):
        return {k: mirror_ops(v, axis_index, k) for k, v in value.items()}
    if isinstance(value, list):
        if key in POINT_KEYS and len(value) == 3 and all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in value):
            out = list(value)
            out[axis_index] = -out[axis_index]
            return out
        return [mirror_ops(v, axis_index, key) for v in value]
    if isinstance(value, str) and key == "normal" and value[:1] in "+-" and value[-1:] == "XYZ"[axis_index]:
        return ("-" if value[0] == "+" else "+") + value[1:]
    return value


WRITTEN_THIS_RUN = set()   # the helper files (subassemblies, iParts, mirrored parts, private copies) this run has written


def reusable(target):
    """True when an earlier twin of THIS run wrote the file (twins share a sub file). A file from before the run may come from an
    older builder version, so it is deleted here and the caller writes it again; it is never linked."""
    target = Path(target)
    if str(target.resolve()) in WRITTEN_THIS_RUN and target.is_file():
        return True
    if target.exists():
        target.unlink()
    return False


def written(target):
    WRITTEN_THIS_RUN.add(str(Path(target).resolve()))


def inventor_operation(method):
    """Keep the application error and identify the operation that failed."""
    def wrapped(self, *args, **kwargs):
        self.step = method.__name__
        try:
            return method(self, *args, **kwargs)
        except (NotScripted, RecipeBudget):
            raise
        except Exception as exc:
            raise RuntimeError("Inventor operation failed: %s (at %s)" % (exc, self.step)) from exc
    return wrapped


class Builder:
    def __init__(self, app, doc, root=None, sheetmetal=False):
        self.step = '  init  '
        self.app, self.doc = app, doc
        self.root = Path(root) if root is not None else Path.cwd()
        self.cd = sheet_metal_definition(doc) if sheetmetal else doc.ComponentDefinition
        self.tg = app.TransientGeometry
        self.refs = {}
        self.last = None
        self.profile = None
        self.sketch = None
        self.index = 0
        self.open_path_sketches = []
        self.surfaces = set()
        self.planes = {}
        self.joints = []
        self.projected = []
        self.started = time.monotonic()
        self.parts, self.poses, self.sub_of = {}, {}, {}   # placed name -> part/sub file, expected (R, t mm), the sub's name
        self.sub_defs, self.ipart_rows = {}, {}
        self.files, self.notes = [], []   # extra files this recipe ships (relative names), notes for the results row

    def legacy(self):
        return int(self.app.SoftwareVersion.Major) < 22

    def check_clock(self):
        # One recipe never runs for more than 2 minutes (checked between steps): it is stopped, recorded as skipped, and the batch carries on.
        # A single call that hangs inside Inventor cannot be interrupted from a script; the parts option limits what that costs.
        if time.monotonic() - self.started > RECIPE_SECONDS:
            raise RecipeBudget("skipped: stopped after %d seconds, over the time budget of one recipe; Inventor was too slow on it" % RECIPE_SECONDS)

    def join_point(self, xy):
        """Point2d for a sketch position; on Inventor 2016-2021 the existing SketchPoint already there, so lines connect."""
        if self.legacy():
            x, y = self.local(xy)
            for existing in self.joints:
                place = existing.Geometry
                if abs(place.X*10 - x) < 1e-4 and abs(place.Y*10 - y) < 1e-4:
                    return existing
        return self.p2(xy)

    def remember_points(self, *points):
        if self.legacy():
            self.joints += [pt for pt in points if pt is not None]

    def touch_projected(self, point):
        """2016-2021 close a profile at a line that ends on a projected edge only with a coincident constraint."""
        if not self.legacy():
            return
        for edge in self.projected:
            try:
                a, b, q = edge.StartSketchPoint.Geometry, edge.EndSketchPoint.Geometry, point.Geometry
                dx, dy = b.X - a.X, b.Y - a.Y
                length2 = dx*dx + dy*dy
                if length2 == 0:
                    continue
                t = ((q.X - a.X)*dx + (q.Y - a.Y)*dy)/length2
                if 1e-6 < t < 1 - 1e-6 and math.hypot(q.X - a.X - t*dx, q.Y - a.Y - t*dy)*10 < 1e-4:
                    self.sketch.GeometricConstraints.AddCoincident(point, edge)
            except Exception:
                pass

    def p(self, xyz):
        return self.app.TransientGeometry.CreatePoint(*(float(v) / 10 for v in xyz))

    def local(self, xyz):
        if len(xyz) == 3:
            point = self.sketch.ModelToSketchSpace(self.p(xyz))
            return [point.X*10, point.Y*10]
        return xyz

    def p2(self, xy):
        return self.app.TransientGeometry.CreatePoint2d(*(float(v) / 10 for v in self.local(xy)))

    @staticmethod
    def outline(path):
        """Polygon (mm sketch space) approximating one closed profile path."""
        points = []
        for entity in items(path):
            # Curve is clipped at profile intersections and follows path order.
            geometry = entity.Curve
            # Read each curve once: a COM call per point (thousands per circle) took minutes on Inventor 2016.
            if hasattr(geometry, "SweepAngle"):
                c, a0, sweep, radius = geometry.Center, geometry.StartAngle, geometry.SweepAngle, geometry.Radius
                cx, cy = c.X, c.Y
                step = min(0.001, 2*math.acos(max(-1, 1-1e-6/(radius*10))))
                count = max(2, math.ceil(abs(sweep)/step))
                points += [[(cx + radius*math.cos(a0 + sweep*i/count))*10, (cy + radius*math.sin(a0 + sweep*i/count))*10] for i in range(count)]
            elif hasattr(geometry, "Radius"):
                c, radius = geometry.Center, geometry.Radius
                cx, cy = c.X, c.Y
                step = min(0.001, 2*math.acos(max(-1, 1-1e-6/(radius*10))))
                count = math.ceil(2*math.pi/step)
                points += [[(cx + radius*math.cos(2*math.pi*i/count))*10, (cy + radius*math.sin(2*math.pi*i/count))*10] for i in range(count)]
            elif hasattr(geometry, "StartPoint"):
                points.append([geometry.StartPoint.X*10, geometry.StartPoint.Y*10])
            else:
                raise NotScripted("profile region picks over spline sketch entities: not scripted")
        return points

    @staticmethod
    def inside(polygon, point):
        hit = False
        for i in range(len(polygon)):
            (x1, y1), (x2, y2) = polygon[i], polygon[i-1]
            if (y1 > point[1]) != (y2 > point[1]) and point[0] < (x2-x1)*(point[1]-y1)/(y2-y1) + x1:
                hit = not hit
        return hit

    @staticmethod
    def area(polygon):
        return abs(sum(polygon[i-1][0]*polygon[i][1] - polygon[i][0]*polygon[i-1][1] for i in range(len(polygon))))/2

    @staticmethod
    def on_boundary(polygon, point):
        # Curve tessellation has at most 1e-6 mm sag. Reject picks within the
        # selector tolerance instead of assigning a near-boundary pick by luck.
        for i, a in enumerate(polygon):
            b = polygon[i-1]
            dx, dy = b[0]-a[0], b[1]-a[1]
            length2 = dx*dx+dy*dy
            t = 0 if length2 == 0 else max(0, min(1, ((point[0]-a[0])*dx+(point[1]-a[1])*dy)/length2))
            if math.hypot(point[0]-a[0]-t*dx, point[1]-a[1]-t*dy) <= 0.000101:
                return True
        return False

    def region_profile(self, ref):
        picks = ref if isinstance(ref, list) else [ref]
        name = picks[0].get("sketch")
        sketch = self.profile if name is None else self.ref(name)
        previous, self.sketch = self.sketch, sketch
        try:
            local_picks = [self.local(pick["pick"]) for pick in picks]
            self.step = 'AddForSolid'
            profile = sketch.Profiles.AddForSolid(False)
            paths = [profile.Item(i) for i in range(1, profile.Count + 1)]
            polygons = [self.outline(path) for path in paths]
            keep = {}
            for point in local_picks:
                if any(self.on_boundary(polygon, point) for polygon in polygons):
                    raise ValueError("Region pick lies on or within tolerance of a profile boundary")
                around = [i for i, polygon in enumerate(polygons) if self.inside(polygon, point)]
                if not around:
                    raise ValueError("Region pick matched no closed region")
                target = min(around, key=lambda i: self.area(polygons[i]))
                keep[target] = True
                nested = [j for j in range(len(paths)) if j != target and self.area(polygons[j]) < self.area(polygons[target]) and not self.on_boundary(polygons[target], polygons[j][0]) and self.inside(polygons[target], polygons[j][0])]
                for j in nested:
                    if not any(k != j and self.area(polygons[j]) < self.area(polygons[k]) < self.area(polygons[target]) and self.inside(polygons[k], polygons[j][0]) for k in nested):
                        keep.setdefault(j, False)
            for index, adds in keep.items():
                if bool(profile.Item(index + 1).AddsMaterial) != adds:
                    profile.Item(index + 1).AddsMaterial = adds
            for index in range(len(paths) - 1, -1, -1):
                if index not in keep:
                    profile.Item(index + 1).Delete()
            return profile
        finally:
            self.sketch = previous

    def get_profile(self, ref, surface=False):
        if isinstance(ref, (dict, list)):
            return self.region_profile(ref)
        value = self.profile if ref in (None, "last") else self.ref(ref)
        if surface and hasattr(value, "Profiles"):
            self.step = 'AddForSurface'
            return value.Profiles.AddForSurface()  # an open path becomes a surface profile
        self.step = 'AddForSolid'
        return value.Profiles.AddForSolid() if hasattr(value, "Profiles") else value

    def sketch_fillet(self, sketch, corner):
        self.step = 'sketch fillet'
        at = self.local(corner["at"])
        touching = []
        for line in self.lines:
            ends = [line.StartSketchPoint.Geometry, line.EndSketchPoint.Geometry]
            if any(abs(e.X*10 - at[0]) < 1e-4 and abs(e.Y*10 - at[1]) < 1e-4 for e in ends):
                touching.append((line, self.tg.CreatePoint2d((ends[0].X + ends[1].X)/2, (ends[0].Y + ends[1].Y)/2)))
        if len(touching) != 2:
            raise ValueError("Sketch fillet corner matched %d lines; expected exactly two" % len(touching))
        self.step = 'AddByFillet'
        return sketch.SketchArcs.AddByFillet(touching[0][0], touching[1][0], corner["r"]/10, touching[0][1], touching[1][1])

    def objects(self, values, kind="Object"):
        result = getattr(self.app.TransientObjects, "Create" + kind + "Collection")()
        for value in values:
            result.Add(value)
        return result

    def sketch_curves(self, source):
        self.step = 'sketch curves'
        # SketchEntities includes points as well as curves.
        entities = source.SketchEntities3D if source.Type == 83936256 else source.SketchEntities
        return self.objects([e for e in items(entities)
                             if e.Type not in (83896576, 83937792) and not e.Construction])

    def bodies_volume(self):
        try:
            return sum(float(body.Volume(0.0001)) for body in self.cd.SurfaceBodies)
        except (AttributeError, TypeError):
            return None

    def plane(self, plane):
        if isinstance(plane, str):
            return self.cd.WorkPlanes.Item({"YZ": 1, "XZ": 2, "XY": 3}[plane])
        if "normal" in plane:
            normal = plane["normal"]
            basis = {"X": "YZ", "Y": "XZ", "Z": "XY"}[normal]
            offset = plane["origin"]["XYZ".index(normal)]
        else:
            basis, offset = plane["base"], plane["offset"]
        key = (basis, offset)
        if key in self.planes:
            return self.planes[key]
        # The XZ origin plane's native normal points -Y on newer Inventor and +Y on 2016: try the newer sign, measure
        # where the plane landed and redo it on the other side when it is not at the asked position.
        sign = -1 if basis == "XZ" else 1
        axis_index = {"YZ": 0, "XZ": 1, "XY": 2}[basis]
        self.step = 'AddByPlaneAndOffset'
        value = self.cd.WorkPlanes.AddByPlaneAndOffset(self.plane(basis), sign*offset/10)
        if abs(getattr(value.Plane.RootPoint, "XYZ"[axis_index])*10 - offset) > 0.001:
            value.Delete()
            self.step = 'AddByPlaneAndOffset'
            value = self.cd.WorkPlanes.AddByPlaneAndOffset(self.plane(basis), -sign*offset/10)
        self.planes[key] = value
        return value

    def axis(self, axis):
        return self.cd.WorkAxes.Item({"X": 1, "Y": 2, "Z": 3}[axis])

    def ref(self, name):
        return self.last if name in (None, "last") else self.refs[str(name)]

    def select(self, selector):
        self.step = 'select'
        if int(self.app.SoftwareVersion.Major) < 22 and not self.doc.Update2(False):
            # Inventor 2016 answers False while a profile sketch waits to be used (S09); a second plain Update decides.
            try:
                self.doc.Update()
            except Exception as exc:
                raise RuntimeError("Inventor document update failed before selection: " + str(exc))
        kind = next(key for key in ("edge", "face", "vertex") if key in selector)
        self.step = kind + " select: " + str(selector)
        if "body" in selector:
            raise NotScripted("body-scoped B-rep selectors: native adapter not implemented")
        occurrence = self.ref(selector["component"]) if "component" in selector else None
        query = selector[kind]
        location = query if kind == "vertex" else query["through" if kind == "edge" else "contains"]
        point = self.p(location)
        if occurrence is None:
            matches = self.scan_bodies(self.cd.SurfaceBodies, kind, query, location, point)
        else:
            # The occurrence's own SurfaceBodies are proxies in ASSEMBLY space: a point given in the assembly frame matches there.
            # Definition.SurfaceBodies is the part's own frame (a point given in the part's frame, e.g. a ring placed off to the side).
            matches = self.scan_bodies(occurrence.SurfaceBodies, kind, query, location, point)
            if not matches:
                matches = [occurrence.CreateGeometryProxy(m) for m in self.scan_bodies(occurrence.Definition.SurfaceBodies, kind, query, location, point)]
        if len(matches) != 1:
            self.step = kind + " select: " + str(selector)
            raise ValueError("Geometric selector matched %d entities; expected exactly one" % len(matches))
        return matches[0]

    def scan_bodies(self, bodies, kind, query, location, point):
        """The entities of `kind` in `bodies` that hold `point` and fit the selector's normal, direction and tangent."""
        matches = []
        for body in items(bodies):
            collection = {"edge": body.Edges, "face": body.Faces, "vertex": body.Vertices}[kind]
            for entity in items(collection):
                if min_distance(self.app, entity, point) > 0.00001:
                    continue
                if kind == "edge" and query.get("dir"):
                    try:
                        direction = entity.Geometry.Direction
                    except Exception:
                        continue
                    vector = [direction.X, direction.Y, direction.Z]
                    axis = "XYZ".index(query["dir"])
                    if abs(abs(vector[axis]) - 1) > 1e-6:
                        continue
                if kind == "edge" and query.get("tangent"):
                    geometry = entity.Geometry
                    try:
                        vector = geometry.Direction
                        tangent = [vector.X, vector.Y, vector.Z]
                    except Exception:
                        normal, center = geometry.Normal, geometry.Center
                        radial = [point.X-center.X, point.Y-center.Y, point.Z-center.Z]
                        tangent = [normal.Y*radial[2]-normal.Z*radial[1], normal.Z*radial[0]-normal.X*radial[2], normal.X*radial[1]-normal.Y*radial[0]]
                    expected = query["tangent"]
                    magnitude = math.sqrt(sum(v*v for v in tangent) * sum(v*v for v in expected))
                    if magnitude == 0 or abs(abs(sum(a*b for a,b in zip(tangent,expected))/magnitude)-1) > 1e-6:
                        continue
                if kind == "face" and query.get("normal"):
                    normal = face_outward_normal(entity)   # Evaluator.GetNormalAtPoint raises Type mismatch through pywin32 on 2016
                    if normal is None:
                        normal = entity.Evaluator.GetNormalAtPoint([v / 10 for v in location])
                        if len(normal) == 1 and isinstance(normal[0], (list, tuple)):
                            normal = normal[0]
                    desired = query["normal"]
                    axis = "XYZ".index(desired[-1])
                    sign = -1 if desired.startswith("-") else 1
                    if abs(normal[axis] * sign - 1) > 1e-6:
                        continue
                matches.append(entity)
        return matches

    def remember(self, op, value):
        self.last = value
        self.refs[op["type"]] = value
        if "name" in op:
            self.refs[str(op["name"])] = value
        self.refs[str(self.index)] = value
        self.index += 1
        return value

    def sm_style(self, params, relief, new_style=True):
        self.step = 'sm style'
        if "thickness" not in params:
            return  # an edge-attached contour flange keeps the sheet metal style of the part
        self.thickness = float(params["thickness"])
        if new_style:
            style = sheet_metal_style(sheet_metal_style(self.cd.ActiveSheetMetalStyle).Copy("FixtureRule"))
            style.Thickness = str(params["thickness"])+" mm"
            style.BendRadius = str(params.get("bend_radius",1))+" mm"
            style.CornerReliefShape = relief[params.get("corner_relief","round")]
            style.CornerReliefSize = str(params.get("corner_relief_size",4))+" mm"
            style.GapSize = str(params.get("corner_gap",0.5))+" mm"
            self.step = 'AddLinearUnfoldMethod'
            style.UnfoldMethod = self.cd.UnfoldMethods.AddLinearUnfoldMethod("FixtureUnfold", str(params.get("k_factor",0.44)))
            style.Activate()
        self.cd.UseSheetMetalStyleThickness = False
        self.cd.Thickness.Expression = str(params["thickness"])+" mm"

    def appearance_asset(self, color):
        self.step = 'appearance asset'
        """A document-owned copy of a library appearance whose diffuse color is the named plain color."""
        title = "Fixture " + color
        for asset in items(self.doc.AppearanceAssets):
            if asset.DisplayName == title:
                return asset
        libraries = self.app.AssetLibraries
        for index in range(1, libraries.Count + 1):
            for candidate in items(libraries.Item(index).AppearanceAssets):
                try:
                    candidate.Item("generic_diffuse")
                except Exception:
                    continue
                copy = candidate.CopyTo(self.doc, True)
                copy.DisplayName = title
                diffuse = typed_object(copy.Item("generic_diffuse"), "ColorAssetValue")
                diffuse.Value = self.app.TransientObjects.CreateColor(*COLORS[color])
                return copy
        raise NotScripted("appearance: no library appearance with a generic_diffuse color was found")

    def appearance(self, params):
        self.step = 'appearance'
        asset = self.appearance_asset(params["color"])
        target = params["target"]
        if target == "part":
            self.doc.ActiveAppearance = asset
        elif "face" in target:
            self.select(target).Appearance = asset
        else:
            self.ref(target["component"]).Appearance = asset
        return asset

    def edge_ends(self, edge):
        self.step = 'edge ends'
        a, b = edge.StartVertex.Point, edge.StopVertex.Point
        return a, b

    def edge_width(self, selector):
        self.step = 'edge width'
        """Width and extent direction of a contour flange that spans a whole straight edge starting on the sketch plane."""
        edge = self.select(selector)
        a, b = self.edge_ends(edge)
        length = a.DistanceTo(b)*10
        normal = self.sketch.PlanarEntityGeometry.Normal
        origin = self.sketch.PlanarEntityGeometry.RootPoint
        def side(point):
            return ((point.X-origin.X)*normal.X + (point.Y-origin.Y)*normal.Y + (point.Z-origin.Z)*normal.Z)*10
        da, db = side(a), side(b)
        if min(abs(da), abs(db)) > 1e-4 or length < 1e-4:
            raise NotScripted("sheetmetal contour_flange by edge extent: " + SHEET_GAPS["contour_edge"])
        far = db if abs(da) < abs(db) else da
        return length, (20993 if far > 0 else 20994)

    def flange_overrides(self, definition, params):
        self.step = 'flange overrides'
        """Height datum, bend relief options, bend transition and width extents of an edge flange."""
        major = int(self.app.SoftwareVersion.Major)
        if params.get("height_datum", "default") != "default":
            direction = 20993  # kPositiveExtentDirection: the side of the selected edge
            definition.SetDistanceHeightExtent(params["height"]/10, direction, HEIGHT_DATUM_INNER)
        shapes = {"default": 27907, "round": 27906, "straight": 27905, "tear": 27908}
        wanted = {key: params[key] for key in ("bend_relief", "bend_relief_width", "bend_relief_depth", "bend_transition") if key in params}
        if (params.get("bend_relief", "default") != "default" or params.get("bend_relief_width", "default") != "default"
                or "bend_relief_depth" in params or "bend_transition" in params):
            options = definition.BendOptions
            if "bend_relief" in wanted:
                options.BendReliefShape = shapes[params["bend_relief"]]
            if "bend_relief_depth" in params:
                options.BendReliefDepth = params["bend_relief_depth"]/10
            if params.get("bend_relief_width", "default") != "default":
                try:
                    options.BendReliefWidth = params["bend_relief_width"]/10
                except Exception:
                    # Inventor 2016 refuses a width the default depth (half a thickness) cannot hold with E_INVALIDARG: deepen the relief to one thickness.
                    if "bend_relief_depth" in params:
                        raise
                    options.BendReliefDepth = getattr(self, "thickness", 1.0)/10
                    options.BendReliefWidth = params["bend_relief_width"]/10
            if "bend_transition" in params:
                # "arc unless default then straight line": try the arc transition, fall back to a straight line.
                try:
                    options.BendTransition = BEND_TRANSITION_ARC
                except Exception:
                    options.BendTransition = BEND_TRANSITION_STRAIGHT
            definition.BendOptions = options
        if params.get("width_type") in ("width", "offset"):
            if major < 29:
                raise NotScripted("flange width extents need Inventor 2025+ (FlangeEdgeSet was added in 2025)")
            self.step = 'AddFlangeEdgeSet'
            edge_set = definition.AddFlangeEdgeSet(self.objects([self.select(e) for e in params["edges"]], "Edge"))
            if params["width_type"] == "width":
                corner = self.select({"vertex": params["from_corner"]})
                edge_set.SetWidthOffsetWidthExtent(params["width"]/10, params["offset"]/10, corner, True)
            else:
                edge = self.select(params["edges"][0])
                edge_set.SetOffsetdWidthExtent(edge.StartVertex, params["offset1"]/10, edge.StopVertex, params["offset2"]/10)

    def free_edge(self, selector):
        self.step = 'free edge'
        """The hem names the flange's free edge by a point on it. Inventor measures a flange's height from the far face of the
        base (the booklet's point is one thickness higher), so when nothing sits on that point the edge one thickness lower is it."""
        try:
            return self.select(selector)
        except ValueError as exc:
            if "matched 0 " not in str(exc):
                raise
            query, thickness, found = selector["edge"], getattr(self, "thickness", 1.0), []
            for axis in range(3):
                if query.get("dir") and axis == "XYZ".index(query["dir"]):
                    continue
                for delta in (-thickness, thickness):
                    through = [value + (delta if k == axis else 0) for k, value in enumerate(query["through"])]
                    try:
                        found.append(self.select({"edge": dict(query, through=through)}))
                    except ValueError:
                        pass
            if len(found) != 1:
                raise
            return found[0]

    def hem(self, params):
        self.step = 'hem'
        """Hem on a free flange edge; the fold side is checked on the finished body and flipped once if wrong."""
        features = self.cd.Features
        edge = self.free_edge(params["edge"])
        direction = params["direction"]
        axis, sign = "XYZ".index(direction[-1]), (-1 if direction.startswith("-") else 1)
        coordinate = params["edge"]["edge"]["through"][axis]
        thickness = getattr(self, "thickness", 1.0)
        kind = params["hem_type"]
        gap = thickness if params.get("gap", "default") == "default" else params["gap"]
        length = 4*thickness if params.get("length", "default") == "default" else params["length"]
        last = None
        for flip in (False, True):
            definition = features.HemFeatures.CreateHemDefinition(self.objects([edge], "Edge"))
            if kind == "single":
                definition.SetSingleHemType(gap/10, length/10)
            elif kind == "double":
                definition.SetDoubleHemType(gap/10, length/10)
            elif kind == "teardrop":
                definition.SetTeardropHemType(thickness/10, math.radians(270))
            else:
                definition.SetRolledHemType(thickness/10, math.radians(180))
            definition.IsOnEdgeSide = (sign > 0) != flip
            try:
                self.step = 'Add'
                feature = features.HemFeatures.Add(definition)
            except Exception as exc:
                last = exc
                continue
            body = self.cd.SurfaceBodies.Item(1).RangeBox
            top = [body.MaxPoint.X, body.MaxPoint.Y, body.MaxPoint.Z][axis]*10
            if (top > coordinate + 0.05) == (sign > 0):
                self.refs["hem"] = feature
                return feature
            feature.Delete()
            last = NotScripted("hem folded to the " + ("+" if sign < 0 else "-") + direction[-1] + " side instead of " + direction)
        raise last

    def sheetmetal(self, op):
        self.step = 'sheetmetal'
        params, action = op.get("app", {}), op["action"]
        features = self.cd.Features
        relief = {"round": 28417, "square": 28418, "tear": 28419}
        if action == "bend":
            definition = features.BendFeatures.CreateBendDefinition(self.objects([self.select(e) for e in params["edges"]], "Edge"))
            self.step = 'Add'
            return features.BendFeatures.Add(definition)
        if action in {"unfold", "refold"}:
            if self.cd.Bends.Count != 1 or "flange" not in self.refs:
                raise NotScripted("sheetmetal flange_bend requires exactly one bend in the part")
            if action == "unfold":
                self.refs["stationary_selector"] = params["stationary_face"]
            if "stationary_selector" not in self.refs:
                raise NotScripted("sheetmetal refold needs a preceding unfold stationary face")
            face = self.select(self.refs["stationary_selector"]) if action == "unfold" else self.refs["stationary_face"]
            self.refs["stationary_face"] = face
            collection = features.UnfoldFeatures if action == "unfold" else features.RefoldFeatures
            self.step = 'Add'
            return collection.Add(face, self.objects(list(items(self.cd.Bends))))
        if action == "cut":
            definition = features.CutFeatures.CreateCutDefinition(self.get_profile(params.get("profile", "last")))
            definition.SetThroughAllExtent(20994)
            self.step = 'Add'
            return features.CutFeatures.Add(definition)
        if action == "corner_round":
            edges = [self.select({"edge": {"through": corner, "dir": "Z"}}) for corner in params["corners"]]
            definition = features.CornerRoundFeatures.CreateCornerRoundDefinition(self.objects(edges, "Edge"), params["r"]/10)
            self.step = 'Add'
            return features.CornerRoundFeatures.Add(definition)
        if action == "contour_flange":
            self.sm_style(params, relief)
            path = features.CreateSpecifiedPath(self.sketch_curves(self.sketch))
            definition = features.ContourFlangeFeatures.CreateContourFlangeDefinition(path)
            direction = 20993
            width = params.get("width")
            if params.get("extent") == "edge":
                width, direction = self.edge_width(params["edge"])
            definition.SetDistanceExtent(width/10, direction)
            if "thickness_side" in params:
                definition.ExtentDirection = 20993
            if params.get("extent") != "edge":
                self.step = 'Add'
                return features.ContourFlangeFeatures.Add(definition)
            # failure_policy: retry on the other material side, then let the application's own error stand.
            try:
                self.step = 'Add'
                return features.ContourFlangeFeatures.Add(definition)
            except Exception:
                definition.ExtentDirection = 20994 if getattr(definition, "ExtentDirection", 20993) == 20993 else 20993
                self.step = 'Add'
                return features.ContourFlangeFeatures.Add(definition)
        if action in {"base_flange", "face"}:
            self.sm_style(params, relief, action == "base_flange")
            definition = features.FaceFeatures.CreateFaceFeatureDefinition(self.get_profile(params.get("profile","last")))
            desired = params.get("direction", "+Z")
            normal = self.sketch.PlanarEntityGeometry.Normal
            component = [normal.X,normal.Y,normal.Z]["XYZ".index(desired[-1])]
            sign = -1 if desired.startswith("-") else 1
            if abs(component) < 0.999999:
                raise NotScripted("sheetmetal face direction must be normal to its sketch")
            definition.Direction = 20993 if component*sign > 0 else 20994
            self.step = 'Add'
            return features.FaceFeatures.Add(definition)
        if action == "flange":
            definition = features.FlangeFeatures.CreateFlangeDefinition(self.objects([self.select(e) for e in params["edges"]],"Edge"), str(params["angle"])+" deg", params["height"]/10)
            if params.get("direction", "+Z") != "+Z":
                raise NotScripted("sheetmetal flange direction override: native adapter not implemented")
            if "bend_radius" in params:
                definition.BendRadius = params["bend_radius"]/10
            if "corner_relief" in params:
                corners = definition.CornerOptions
                corners.CornerReliefShape = relief[params["corner_relief"]]
                corners.CornerReliefSize = params["corner_relief_size"]/10
                definition.CornerOptions = corners
            if "corner_gap" in params:
                definition.MiterGap = params["corner_gap"]/10
            self.flange_overrides(definition, params)
            self.step = 'Add'
            value = features.FlangeFeatures.Add(definition)
            self.refs["flange"] = value
            return value
        if action == "hem":
            return self.hem(params)
        self.cd.Unfold()
        self.cd.FlatPattern.ExitEdit()
        return self.cd.FlatPattern

    def assembly(self, op):
        self.step = 'assembly'
        for key in ("place", "subassembly", "motion", "mirror", "suppress_constraint", "flexible", "move_child", "edit_source", "ipart"):
            if key in op:
                return getattr(self, "asm_" + key)(op)
        if "insert" in op:
            insert = op["insert"]
            name = insert.get("name", insert.get("recipe", "component"))
            if "file" in insert:
                raise NotScripted("assembly external files: supply a generated recipe reference for privacy")
            target = self.root / (insert["recipe"] + ".ipt")
            if not target.is_file():
                raise NotScripted("assembly dependency unavailable: " + insert["recipe"])
            matrix = self.tg.CreateMatrix()
            at = insert.get("at", [0,0,0])
            if at == "off_to_side_default":
                at = [70,0,0]
            elif at == "default":
                at = [0,0,0]
            matrix.SetTranslation(self.tg.CreateVector(*(v/10 for v in at)), False)
            self.step = 'Add'
            occurrence = self.cd.Occurrences.Add(str(target), matrix)
            occurrence.Grounded = insert.get("grounded", False)
            self.refs[name] = occurrence
            self.refs[insert["recipe"]] = occurrence
            return occurrence
        if "constraint" in op:
            constraint = op["constraint"]
            a, b = self.select(constraint["a"]), self.select(constraint["b"])
            constraints = self.cd.Constraints
            kind = constraint["type"]
            offset = constraint.get("offset", 0)/10
            if kind == "mate":
                self.step = 'AddMateConstraint'
                return constraints.AddMateConstraint(a, b, offset)
            if kind == "flush":
                self.step = 'AddFlushConstraint'
                return constraints.AddFlushConstraint(a, b, offset)
            if kind == "insert":
                self.step = 'AddInsertConstraint'
                return constraints.AddInsertConstraint(a, b, constraint.get("axes_opposed", True), offset)
            if kind == "angle":
                self.step = 'AddAngleConstraint'
                return constraints.AddAngleConstraint(a, b, str(constraint["angle"])+" deg")
            if kind == "tangent":
                self.step = 'AddTangentConstraint'
                return constraints.AddTangentConstraint(a, b, constraint.get("solution", "outside") == "inside", offset)
            raise NotScripted("assembly constraint " + kind)
        if "pattern" in op:
            pattern = op["pattern"]
            if "circular" in pattern:
                return self.circular_pattern(pattern)
            d1, d2 = pattern["dir1"], pattern.get("dir2")
            args = [self.objects([self.ref(pattern["component"])]), self.axis(d1["axis"]), not d1.get("flip",False), d1["spacing"]/10, d1["count"]]
            if d2:
                args += [self.axis(d2["axis"]), not d2.get("flip",False), d2["spacing"]/10, d2["count"]]
            self.step = 'AddRectangularPattern'
            made = self.cd.OccurrencePatterns.AddRectangularPattern(*args)
            if pattern["component"] in self.poses:
                R0, t0 = self.poses[pattern["component"]]
                want = []
                for i in range(d1["count"]):
                    for j in range(d2["count"] if d2 else 1):
                        shift = [0.0, 0.0, 0.0]
                        shift["XYZ".index(d1["axis"])] += i*d1["spacing"]*(-1 if d1.get("flip") else 1)
                        if d2:
                            shift["XYZ".index(d2["axis"])] += j*d2["spacing"]*(-1 if d2.get("flip") else 1)
                        want.append((R0, add3(t0, shift)))
                self.check_pattern(made, self.ref(pattern["component"]), want)
            return made
        if "component" in op:
            occurrence = self.ref(op["component"])
            if "grounded" in op:
                occurrence.Grounded = op["grounded"]
            if "visible" in op:
                occurrence.Visible = op["visible"]
            if "suppressed" in op:
                if op["suppressed"]:
                    occurrence.Suppress()
                else:
                    occurrence.Unsuppress()
            return occurrence
        raise NotScripted("assembly action: native adapter not implemented")

    # ---- assembly recipes A11 and up ----
    def expect_pose(self, name, occurrence, want, what):
        self.step = 'expect pose'
        got = read_pose(occurrence.Transformation)
        if not same_pose(got, want):
            raise RuntimeError("%s of %s read back %s, wanted %s" % (what, name, pose_text(got), pose_text(want)))

    def matrix_for(self, pose):
        self.step = 'matrix for'
        """A Matrix holding (R, t mm): the columns of R are the images of the part's X, Y and Z axes."""
        matrix = self.tg.CreateMatrix()
        R = pose[0]
        matrix.SetCoordinateSystem(self.tg.CreatePoint(*(v/10 for v in pose[1])),
                                   *(self.tg.CreateVector(R[0][j], R[1][j], R[2][j]) for j in range(3)))
        return matrix

    def asm_place(self, op):
        self.step = 'asm place'
        p = op["place"]
        name = p["name"]
        turn = p.get("turn") or []
        R = rot3(turn[0][0], turn[0][1]) if turn else [row[:] for row in IDENTITY]
        t = [float(v) for v in p["at"]]
        matrix = self.tg.CreateMatrix()
        if turn:
            matrix.SetToRotation(math.radians(turn[0][1]), self.tg.CreateVector(*AXES[turn[0][0]]), self.tg.CreatePoint(0, 0, 0))
        matrix.SetTranslation(self.tg.CreateVector(*(v/10 for v in t)), False)
        if "ipart" in p:
            factory = self.root / (p["ipart"] + ".ipt")
            row = self.ipart_rows.get(p["ipart"], {}).get(p["member"])
            if row is None:
                raise NotScripted("assembly place: iPart " + p["ipart"] + " has no member " + p["member"])
            self.step = 'AddiPartMember'
            occurrence = self.cd.Occurrences.AddiPartMember(str(factory), matrix, row)
            folder = self.root / p["ipart"]
            made = sorted(folder.glob("*.ipt")) if folder.is_dir() else []
            if not made:
                raise RuntimeError("AddiPartMember wrote no member file under " + p["ipart"])
            self.files += [p["ipart"] + "/" + f.name for f in made]
            part = p["ipart"] + "/" + p["member"]
        else:
            if "sub" in p:
                part, target = p["sub"], self.root / (p["sub"] + ".iam")
            else:
                part = p["part"]
                target = self.root / (part + ".ipt")
                if "copy_as" in p:
                    private = self.root / (p["copy_as"] + ".ipt")
                    if not reusable(private):  # a copy made by an earlier twin of this run is the same file; an older one is replaced
                        if not target.is_file():
                            raise NotScripted("assembly dependency unavailable: " + part)
                        shutil.copyfile(str(target), str(private))
                        written(private)
                    self.files.append(p["copy_as"] + ".ipt")
                    target = private
            if not target.is_file():
                raise NotScripted("assembly dependency unavailable: " + part)
            self.step = 'Add'
            occurrence = self.cd.Occurrences.Add(str(target), matrix)
        occurrence.Grounded = bool(p.get("grounded", False))
        try:
            occurrence.Name = name  # the recipe's own name, so the file shows block2 and sub/pin
        except Exception:
            self.notes.append("occurrence " + name + " keeps Inventor's own name")
        self.refs[name] = occurrence
        self.parts[name] = part
        self.poses[name] = (R, t)
        if "sub" in p:
            self.sub_of[name] = p["sub"]
        self.expect_pose(name, occurrence, (R, t), "placement")
        return occurrence

    @staticmethod
    def layout(ops):
        """{child name: (R, t mm)} of the parts a subassembly's own ops place (no COM)."""
        found = {}
        for inner in ops:
            p = inner.get("place")
            if p:
                turn = p.get("turn") or []
                found[p["name"]] = (rot3(turn[0][0], turn[0][1]) if turn else [row[:] for row in IDENTITY], [float(v) for v in p["at"]])
        return found

    def new_document(self, kind):
        self.step = 'new document'
        return typed_document(add_template_document(self.app, kind, True, self.notes), kind == 12291)

    def save_new(self, doc, target, assembly=False):
        self.step = 'save new'
        """Update, blank the personal properties, save as target and close without a save prompt."""
        try:
            if not doc.Update2(False):
                raise RuntimeError("Inventor document update failed")
            blank_properties(doc)
            if assembly:
                activate_master_lod(doc, int(self.app.SoftwareVersion.Major))
            doc.SaveAs(str(target), False)
        finally:
            try:
                doc.Close(True)
            except Exception:
                pass

    def asm_subassembly(self, op):
        self.step = 'asm subassembly'
        s = op["subassembly"]
        name = s["name"]
        self.sub_defs[name] = self.layout(s["ops"])
        target = self.root / (name + ".iam")
        self.files.append(name + ".iam")
        if reusable(target):
            return target  # an earlier twin of this run made this very file
        doc = self.new_document(12291)
        child = Builder(self.app, doc, self.root)
        child.sub_defs, child.ipart_rows = self.sub_defs, self.ipart_rows
        activate_master_lod(doc, int(self.app.SoftwareVersion.Major))
        try:
            for inner in s["ops"]:
                child.run(inner)
        except Exception:
            doc.Close(True)
            raise
        self.files += child.files
        self.notes += child.notes
        self.save_new(doc, target, True)
        written(target)
        return target

    def joint_face(self, occurrence, axis, at, extreme=None):
        self.step = 'joint face'
        """A planar face of the occurrence whose normal is parallel to the axis and whose plane holds the point `at` (mm)."""
        want, point = AXES[axis], [v/10 for v in at]
        found = []
        for body in items(occurrence.SurfaceBodies):
            for face in items(body.Faces):
                try:
                    plane = face.Geometry
                    n, r = plane.Normal, plane.RootPoint
                    normal, root = [n.X, n.Y, n.Z], [r.X, r.Y, r.Z]
                except Exception:
                    continue  # not a plane
                if abs(abs(sum(a*b for a, b in zip(normal, want))) - 1) > 1e-6:
                    continue
                if extreme is None and abs(sum((p - q)*c for p, q, c in zip(point, root, normal))) > 1e-4:
                    continue
                found.append((sum(a*b for a, b in zip(root, want)), face))
        if not found:
            raise RuntimeError("no planar face normal to %s through (%s) on %s" % (axis, ", ".join("%g" % v for v in at), getattr(occurrence, "Name", "?")))
        if extreme is not None:
            found.sort(key=lambda item: abs(item[0]*10 - extreme))
        return found[0][1]

    def motion_pose(self, kind, home, m):
        self.step = 'motion pose'
        """The expected (R, t mm) of the moving part after the joint is at its pose."""
        R0, t0 = home
        pose, at, axis = m["pose"], m["at"], m["axis"]
        unit = AXES[axis]
        if kind == "revolute" or kind == "cylindrical":
            R = mul3(rot3(axis, pose.get("angle_deg", 0)), R0)
            t = add3(app3(rot3(axis, pose.get("angle_deg", 0)), add3(t0, at, -1)), at)
            return R, add3(t, [u*pose.get("travel_mm", 0) for u in unit]) if kind == "cylindrical" else t
        if kind == "slider":
            return R0, add3(t0, [u*pose.get("travel_mm", 0) for u in unit])
        if kind == "planar":
            return mul3(rot3("Z", pose.get("angle_deg", 0)), R0), add3(t0, [pose.get("u_mm", 0), pose.get("v_mm", 0), 0])
        if kind == "ball" and pose:
            turn = rot3(pose["tilt_axis"], pose["tilt_deg"])
            return mul3(turn, R0), add3(app3(turn, add3(t0, at, -1)), at)
        return R0, t0

    def asm_motion(self, op):
        self.step = 'asm motion'
        m = op["motion"]
        kind, axis = m["kind"], m["axis"]
        name_moving, name_fixed = m["moving"], m["fixed"]
        moving, fixed = self.ref(name_moving), self.ref(name_fixed)
        home = self.poses[name_moving]
        want = self.motion_pose(kind, home, m)
        unit = AXES[axis]
        # A slider travels along its origin's X axis (measured on 2016: X-normal faces slid along world Z, Z-normal faces along world X),
        # so its faces are normal to a different axis than the travel; the other joints turn or slide about the faces' own normal.
        face_axis = axis if kind != "slider" else ("Z" if axis != "Z" else "X")
        moving_face, fixed_face = self.joint_face(moving, face_axis, m["at"]), self.joint_face(fixed, face_axis, m["at"])
        n_moving, n_fixed = face_outward_normal(moving_face), face_outward_normal(fixed_face)
        # A joint's origin is the CENTER of its face with Z along the face's outward normal (the intent's point is not used), and
        # the solver turns the first (moving) origin onto the second. The joint's positive angle and travel run along the FIXED
        # face's outward normal, so a fixed face that looks against the recipe's axis gets its angle, travel and limits negated.
        direction = 1 if kind == "slider" or sum(a*b for a, b in zip(n_fixed, unit)) >= 0 else -1   # a slider's sign is found by trying
        opposed = sum(a*b for a, b in zip(n_moving, n_fixed)) < 0
        limits, pose = m.get("limits", {}), m.get("pose", {})
        checks = []   # (label, read back, wanted)
        point = self.tg.CreatePoint(*(v/10 for v in m["at"]))

        def define(flip_origin, flip_align, offset):
            """A joint definition with the flips, the fixed origin's in-plane offset (cm) and the positions and limits set."""
            first = self.cd.CreateGeometryIntent(moving_face, point)   # the moving part first: the solver moves the FIRST origin's occurrence
            second = self.cd.CreateGeometryIntent(fixed_face, point)
            definition = self.cd.Joints.CreateAssemblyJointDefinition(JOINT_TYPES[kind], first, second)
            if flip_origin:
                definition.FlipOriginDirection = True
            if flip_align:
                definition.FlipAlignmentDirection = True
            if offset is not None:
                definition.SetOriginTwoAsOffset(offset[0], offset[1])
            del checks[:]
            if kind in ("revolute", "cylindrical"):
                if limits.get("rotation_deg"):
                    lo, hi = sorted((direction*limits["rotation_deg"][0], direction*limits["rotation_deg"][1]))
                    definition.HasAngularPositionLimits = True
                    definition.AngularPositionStartLimit = "%g deg" % lo
                    definition.AngularPositionEndLimit = "%g deg" % hi
                    checks.extend([("angular start limit", "AngularPositionStartLimit", math.radians(lo)), ("angular end limit", "AngularPositionEndLimit", math.radians(hi))])
                angle = direction*pose.get("angle_deg", 0)
                definition.AngularPosition = "%g deg" % angle
                checks.append(("angular position", "AngularPosition", math.radians(angle)))
            if kind in ("slider", "cylindrical"):
                if limits.get("travel_mm"):
                    lo, hi = sorted((direction*limits["travel_mm"][0], direction*limits["travel_mm"][1]))
                    definition.HasLinearPositionStartLimit = True
                    definition.HasLinearPositionEndLimit = True
                    definition.LinearPositionStartLimit = "%g mm" % lo
                    definition.LinearPositionEndLimit = "%g mm" % hi
                    checks.extend([("linear start limit", "LinearPositionStartLimit", lo/10), ("linear end limit", "LinearPositionEndLimit", hi/10)])
                travel = direction*pose.get("travel_mm", 0)
                definition.LinearPosition = "%g mm" % travel
                checks.append(("linear position", "LinearPosition", travel/10))
            return definition

        def attempt(flip_origin, flip_align, offset=None):
            """Add the joint, read its values back, solve, and return (joint, the moving part's pose)."""
            definition = define(flip_origin, flip_align, offset)
            self.step = 'Add'
            joint = self.cd.Joints.Add(definition)
            for label, member, wanted in checks:
                got = pv(getattr(joint.Definition, member))
                if abs(got - wanted) > 1e-6:
                    raise RuntimeError("joint %s read back %.9g, wanted %.9g (Inventor refuses an out-of-range value silently)" % (label, got, wanted))
            self.solve()
            return joint, read_pose(moving.Transformation)

        def discard(joint):
            joint.Delete()
            moving.SetTransformWithoutConstraints(self.matrix_for(home))
            self.solve()

        if kind in LIMIT_NOTE and limits:
            self.notes.append(name_moving + " " + LIMIT_NOTE[kind])

        def fit():
            """Flips, then the fixed origin's offset: the joint whose solved pose is the recipe's, and that pose."""
            if kind in ("planar", "ball"):
                return attempt(False, False)
            # The flips decide how the part sits after the solve (a flipped origin turns it over, a flipped alignment turns it 180
            # degrees about the axis). Try the predicted setting first and keep the first whose rotation is the recipe's.
            order = [(opposed, False), (opposed, True), (not opposed, False), (not opposed, True)]
            joint, got = None, None
            for flip_origin, flip_align in order:
                joint, got = attempt(flip_origin, flip_align)
                if same_rotation(got, want):
                    break
                if (flip_origin, flip_align) != order[-1]:
                    discard(joint)
            if same_rotation(got, want) and not same_pose(got, want):
                # The two face centers differ: shift the fixed origin in its own frame. Its x and y axes are found by solving once
                # with a known offset (1 cm, 2 cm) and reading which way the part went.
                base = got
                discard(joint)
                probe_joint, probed = attempt(flip_origin, flip_align, (1.0, 2.0))
                discard(probe_joint)
                moved = [(p - q)/10 for p, q in zip(probed[1], base[1])]   # cm
                axes = origin_axes(moved)
                if axes is None:
                    raise RuntimeError("the %s joint solved %s to %s, wanted %s (a (1, 2) cm offset of the fixed origin moved the part by %s cm, so the offset axes are unknown)"
                                       % (kind, name_moving, pose_text(base), pose_text(want), ", ".join("%.4f" % v for v in moved)))
                need = [(w - g)/10 for w, g in zip(want[1], base[1])]
                offset = (sum(n*a for n, a in zip(need, axes[0])), sum(n*a for n, a in zip(need, axes[1])))
                joint, got = attempt(flip_origin, flip_align, offset)
            return joint, got

        if kind == "slider":
            # Which way the fixed origin's x axis (the travel) runs is found by solving once with a known offset (1 cm, 2 cm).
            first, base = attempt(opposed, False)
            discard(first)
            trial, probed = attempt(opposed, False, (1.0, 2.0))
            discard(trial)
            axes = origin_axes([(p - q)/10 for p, q in zip(probed[1], base[1])])
            along = None if axes is None else sum(a*b for a, b in zip(axes[0], unit))
            if along is None or abs(abs(along) - 1) > 1e-6:
                raise RuntimeError("the slider joint solved %s to %s, wanted %s (its travel runs along %s, not the recipe's %s axis; faces normal to %s)"
                                   % (name_moving, pose_text(base), pose_text(want), "an unknown axis" if axes is None else axes[0], axis, face_axis))
            direction = 1 if along > 0 else -1
        joint, got = fit()
        if not same_pose(got, want):
            if kind in ("planar", "ball"):
                # These joints have no position property: put the part at the pose without constraints and read it back.
                moving.SetTransformWithoutConstraints(self.matrix_for(want))
                updated = self.doc.Update2(False)
                problems = self.joint_problems(joint, updated)
                if problems:
                    raise RuntimeError("%s: after the pose was set the %s joint is not sound: %s" % (name_moving, kind, "; ".join(problems)))
                self.notes.append("%s: the %s joint has no position property, so the pose is set with SetTransformWithoutConstraints. Proven: the part reads back at the pose, "
                                  "the joint still exists, is not suppressed and is up to date, and the assembly update reported no conflict. NOT proven: that the joint's "
                                  "own solver would reach this pose (Inventor stores none for a %s joint)" % (name_moving, kind, kind))
            elif kind == "rigid" and home[0] != IDENTITY:
                self.rigid_by_constraints(joint, moving, fixed, m, want)
            else:
                raise RuntimeError("the %s joint solved %s to %s, wanted %s" % (kind, name_moving, pose_text(got), pose_text(want)))
            if not same_pose(read_pose(moving.Transformation), want):
                raise RuntimeError("%s did not hold its %s pose: read back %s, wanted %s" % (name_moving, kind, pose_text(read_pose(moving.Transformation)), pose_text(want)))
        self.poses[name_moving] = want
        return joint

    HEALTH_UP_TO_DATE = None   # HealthStatusEnum.kUpToDateHealth, read from Inventor's type library at run time; the mock tests set it

    def up_to_date_health(self):
        self.step = 'up to date health'
        """kUpToDateHealth from the type library EnsureDispatch generated, so no enum value is hard-coded; None when it can't be read."""
        if self.HEALTH_UP_TO_DATE is not None:
            return self.HEALTH_UP_TO_DATE
        try:
            import win32com.client
            return int(win32com.client.constants.kUpToDateHealth)
        except Exception:
            return None

    def joint_problems(self, joint, updated):
        self.step = 'joint problems'
        """What is wrong with the assembly after a pose was set without constraints: the joint gone, suppressed or not up to
        date, another joint or a constraint sick, or an update that reported a conflict. Empty when all is sound."""
        problems = []
        if not updated:
            problems.append("the assembly update reported a conflict")
        name = str(joint.Name)
        if not any(str(other.Name) == name for other in items(self.cd.Joints)):
            problems.append("the joint %s is gone" % name)
        if bool(joint.Suppressed):
            problems.append("the joint %s is suppressed" % name)
        owners = [("joint", other) for other in items(self.cd.Joints)]
        try:
            owners += [("constraint", other) for other in items(self.cd.Constraints)]
        except Exception:
            self.notes.append("the assembly's constraints could not be listed to check their health")
        up_to_date = self.up_to_date_health()
        if up_to_date is None:
            self.notes.append("joint and constraint health NOT checked: kUpToDateHealth could not be read from Inventor's type library")
            owners = []
        for label, other in owners:
            try:
                health = health_status(other)
            except Exception:
                self.notes.append("the health of a %s could not be read" % label)
                continue
            if health != up_to_date and not (label == "constraint" and bool(getattr(other, "Suppressed", False))):
                problems.append("%s %s has health %d (not up to date)" % (label, getattr(other, "Name", "?"), health))
        return problems

    def solve(self):
        self.step = 'solve'
        try:
            self.doc.Update()
        except Exception:
            pass
        self.doc.Update2(False)

    def rigid_by_constraints(self, joint, moving, fixed, m, want):
        self.step = 'rigid by constraints'
        """The rigid joint solved a turned part to another turn: delete it and use Mate + two Flush constraints instead."""
        self.notes.append(m["moving"] + ": the rigid joint un-turned the part, so it is held by one Mate and two Flush constraints")
        joint.Delete()
        moving.SetTransformWithoutConstraints(self.matrix_for(want))
        self.solve()
        axis, at = m["axis"], m["at"]
        constraints = self.cd.Constraints
        constraints.AddMateConstraint(self.joint_face(moving, axis, at), self.joint_face(fixed, axis, at), 0.0)
        for side in "XY":
            top = max(sum(v*c for v, c in zip(self.face_root(face), AXES[side])) for body in items(fixed.SurfaceBodies) for face in items(body.Faces) if self.face_normal_along(face, side))
            keep_fixed = self.joint_face(fixed, side, m["at"], extreme=top*10)
            keep_moving = self.joint_face(moving, side, m["at"], extreme=top*10)
            constraints.AddFlushConstraint(keep_moving, keep_fixed, 0.0)
        self.solve()

    @staticmethod
    def face_root(face):
        r = face.Geometry.RootPoint
        return [r.X, r.Y, r.Z]

    @staticmethod
    def face_normal_along(face, axis):
        try:
            n = face.Geometry.Normal
        except Exception:
            return False
        return abs(abs(sum(a*b for a, b in zip([n.X, n.Y, n.Z], AXES[axis]))) - 1) < 1e-6

    def asm_mirror(self, op):
        self.step = 'asm mirror'
        m = op["mirror"]
        source = self.parts[m["component"]]
        design = next((d for d in DESIGNS if d["id"] == source), None)
        if design is None:
            raise NotScripted("assembly mirror: no recipe " + source + " to mirror")
        index = {"YZ": 0, "XZ": 1, "XY": 2}[m["plane"]["base"]]
        target = self.root / (m["part_name"] + ".ipt")
        self.files.append(m["part_name"] + ".ipt")
        if not reusable(target):
            # Inventor's assembly has no mirror call: the mirror image is a new part file, the same ops with one coordinate negated.
            doc = self.new_document(12290)
            made = Builder(self.app, doc, self.root)
            try:
                for inner in mirror_ops(copy.deepcopy(design["ops"]), index):
                    made.run(inner)
            except Exception:
                doc.Close(True)
                raise
            self.save_new(doc, target)
            written(target)
        return self.asm_place({"type": "assembly", "place": {"part": m["part_name"], "name": m["name"], "at": m["at"], "grounded": False}})

    def asm_suppress_constraint(self, op):
        self.step = 'asm suppress constraint'
        constraint = self.ref(op["suppress_constraint"])
        constraint.Suppressed = True
        if not constraint.Suppressed:
            raise RuntimeError("the constraint did not take the suppressed state")
        return constraint

    def asm_flexible(self, op):
        self.step = 'asm flexible'
        f = op["flexible"]
        occurrence = self.ref(f["component"])
        occurrence.Flexible = f["on"]
        if bool(occurrence.Flexible) != f["on"]:
            raise RuntimeError("the subassembly did not take Flexible = " + str(f["on"]))
        return occurrence

    def asm_move_child(self, op):
        self.step = 'asm move child'
        m = op["move_child"]
        name, child = m["component"], m["child"]
        occurrence = self.ref(name)
        if not bool(occurrence.Flexible):
            raise RuntimeError(name + " must be flexible before a part inside it is moved")
        local = self.sub_defs[self.sub_of[name]][child]
        new = (local[0], add3(local[1], m["by"]))
        proxy = next((sub for sub in items(occurrence.SubOccurrences) if str(sub.Name).split(":")[0] == child), None)
        if proxy is None:
            raise RuntimeError("no part " + child + " inside " + name)
        proxy.SetTransformWithoutConstraints(self.matrix_for(new))
        self.solve()
        got = read_pose(proxy.Transformation)
        Rs, ts = self.poses[name]
        top = (mul3(Rs, new[0]), add3(app3(Rs, new[1]), ts))
        # The probe read the sub's own frame back; accept the top frame too, fail on anything else.
        if not (same_pose(got, new) or same_pose(got, top)):
            raise RuntimeError("%s/%s read back %s, wanted %s" % (name, child, pose_text(got), pose_text(new)))
        return proxy

    def asm_edit_source(self, op):
        self.step = 'asm edit source'
        e = op["edit_source"]
        occurrence = self.ref(e["component"])
        source = typed_document(occurrence.Definition.Document, False)
        extrude = source.ComponentDefinition.Features.ExtrudeFeatures.Item(1)
        typed_object(extrude.Definition.Extent, "DistanceExtent").Distance.Expression = "%g mm" % e["height"]
        source.Update()
        blank_properties(source)
        source.Save()
        self.doc.Update2(False)
        top = float(occurrence.RangeBox.MaxPoint.Z)*10
        wanted = self.poses[e["component"]][1][2] + e["height"]
        if abs(top - wanted) > 0.01:
            raise RuntimeError("%s is %.4f high after the source edit, wanted %.4f" % (e["component"], top, wanted))
        return source

    def asm_ipart(self, op):
        self.step = 'asm ipart'
        i = op["ipart"]
        name, members = i["name"], i["members"]
        design = next((d for d in DESIGNS if d["id"] == i["from"]), None)
        if design is None:
            raise NotScripted("assembly ipart: no recipe " + i["from"])
        target = self.root / (name + ".ipt")
        self.files.append(name + ".ipt")
        self.ipart_rows[name] = {member["name"]: position for position, member in enumerate(members, 1)}
        if reusable(target):
            return target
        stale = self.root / name     # member files an older builder version wrote for this iPart
        if stale.is_dir():
            shutil.rmtree(str(stale))
        doc = self.new_document(12290)
        made = Builder(self.app, doc, self.root)
        try:
            for inner in design["ops"]:
                made.run(inner)
            # The extrusion's distance becomes the table's parameter column.
            typed_object(doc.ComponentDefinition.Features.ExtrudeFeatures.Item(1).Definition.Extent, "DistanceExtent").Distance.Name = i["parameter"]
            factory = doc.ComponentDefinition.CreateFactory()
            sheet = factory.ExcelWorkSheet
            workbook = sheet.Parent
            try:
                sheet.Cells(1, 1).Value = "Member<defaultRow>1</defaultRow><filename></filename>"
                sheet.Cells(1, 2).Value = "Part Number [Project]"
                sheet.Cells(1, 3).Value = i["parameter"]
                for position, member in enumerate(members, 1):
                    sheet.Cells(position + 1, 1).Value = "%s-%02d" % (name, position)
                    sheet.Cells(position + 1, 2).Value = "%s-%02d" % (name, position)
                    sheet.Cells(position + 1, 3).Value = "%g mm" % member["value"]
                workbook.Save()
                workbook.Close(True)  # without this Inventor hangs at quit (the hidden Excel stays alive)
            except Exception:
                try:
                    workbook.Close(False)
                except Exception:
                    pass
                raise
            if int(factory.TableRows.Count) != len(members) or int(factory.TableColumns.Count) != 3:
                raise RuntimeError("the iPart table has %s rows and %s columns, wanted %d and 3" % (factory.TableRows.Count, factory.TableColumns.Count, len(members)))
        except Exception:
            doc.Close(True)
            raise
        self.save_new(doc, target)
        written(target)
        return target

    def circular_pattern(self, pattern):
        self.step = 'circular pattern'
        c = pattern["circular"]
        step = c["total_deg"]/c["count"]  # Inventor's angle is the SPACING between copies, not the whole turn
        parent = self.ref(pattern["component"])
        self.step = 'AddCircularPattern'
        made = self.cd.OccurrencePatterns.AddCircularPattern(self.objects([parent]), self.axis(c["axis"]), True, "%g deg" % step, str(c["count"]))
        if pattern["component"] in self.poses:
            R0, t0 = self.poses[pattern["component"]]
            want = [(mul3(rot3(c["axis"], step*k), R0), app3(rot3(c["axis"], step*k), t0)) for k in range(c["count"])]
            self.check_pattern(made, parent, want)
        return made

    def check_pattern(self, made, parent, want):
        self.step = 'check pattern'
        found = [read_pose(parent.Transformation)]
        for element in items(made.OccurrencePatternElements):
            for occurrence in items(element.Occurrences):
                pose = read_pose(occurrence.Transformation)
                if not any(same_pose(pose, other, 1e-4) for other in found):
                    found.append(pose)
        if len(found) != len(want) or not all(any(same_pose(w, f) for f in found) for w in want):
            raise RuntimeError("the pattern placed %d copies at %s, wanted %s" % (len(found), [tuple(round(v, 3) for v in f[1]) for f in found], [tuple(round(v, 3) for v in w[1]) for w in want]))

    @inventor_operation
    def run(self, op):
        self.step = 'run'
        self.check_clock()
        kind = op["type"]
        self.step = ".".join(str(op[k]) for k in ("type", "op", "action") if k in op)
        if kind == "app_specific":
            params = op["params"]
            if op["op"] == "work_plane":
                value = self.plane({"base": params["plane"], "offset": params["offset"]})
            elif op["op"] == "split":
                # a named surface: its WorkSurface is the last one in the part
                tool = self.cd.WorkSurfaces.Item(self.cd.WorkSurfaces.Count) if isinstance(params["tool"], str) and params["tool"] in self.surfaces else (self.ref(params["tool"]) if isinstance(params["tool"], str) and params["method"] == "face" else self.plane(params["tool"]))
                method = params["method"]
                if method == "face":
                    value = self.cd.Features.SplitFeatures.SplitFaces(tool, False, self.objects([self.select(s) for s in params["faces"]]))
                else:
                    solids = [b for b in items(self.cd.SurfaceBodies) if b.IsSolid]
                    if len(solids) != 1:
                        raise NotScripted("split body selection requires exactly one solid")
                    if method == "solid":
                        value = self.cd.Features.SplitFeatures.SplitBody(tool, solids[0])
                    else:
                        remove = params["remove"]
                        basis = params["tool"].get("base")
                        positive = remove.startswith("+")
                        if basis == "XZ":
                            positive = not positive
                        value = self.cd.Features.SplitFeatures.TrimSolid(tool, solids[0], positive)
                if isinstance(params["tool"], str) and params["tool"] in self.surfaces:
                    tool.Visible = False  # the surface is only the tool: the export keeps just the split solids
            elif op["op"] == "appearance":
                value = self.appearance(params)
            elif op["op"] == "model_state":
                if int(self.app.SoftwareVersion.Major) < 26:
                    raise NotScripted("needs Inventor 2022+; model states do not exist before 2022")
                states = self.cd.ModelStates
                primary = states.Item(1)
                self.step = 'Add'
                value = states.Add(params["name"])
                value.Activate()
                for name in params["suppress"]:
                    self.ref(name).Suppress()
                if params["active"] == "master":
                    primary.Activate()
            elif op["op"] == "view_representation":
                manager = self.cd.RepresentationsManager
                initial = manager.ActiveDesignViewRepresentation
                self.step = 'Add'
                value = manager.DesignViewRepresentations.Add(params["name"])
                value.Activate()
                for name in params["hide"]:
                    self.ref(name).Visible = False
                if params["active"] == "Default":
                    initial.Activate()
            elif op["op"] == "interpolation_spline_sketch":
                self.step = 'Add'
                value = self.cd.Sketches.Add(self.plane(params.get("plane", "XY")))
                self.sketch = value
                self.step = 'Add'
                spline = value.SketchSplines.Add(self.objects([self.p2(p) for p in params["points"]]))
                spline.Closed = params.get("closed", False)
                if params.get("dims", True):
                    value.GeometricConstraints.AddGround(spline)
                self.profile = value
            elif op["op"] == "sketch3d":
                self.step = 'Add'
                value = self.cd.Sketches3D.Add()
                first = None
                for entity in params["entities"]:
                    self.step = 'AddByTwoPoints'
                    line = value.SketchLines3D.AddByTwoPoints(self.p(entity["a"]), self.p(entity["b"]))
                    if params.get("dims", True):
                        value.GeometricConstraints3D.AddGround(line)
                    first = first or line
                self.refs[params["name"]] = value
                self.refs[params["name"] + ".path"] = first
            elif op["op"] == "coil":
                size = params["size_type"]
                second, third = {"pitch_revolution": ("pitch", "revolutions"), "revolution_height": ("revolutions", "height"),
                                 "pitch_height": ("pitch", "height"), "spiral": ("pitch", "revolutions")}[size]
                number = lambda key: float(params[key])/10 if key in ("pitch", "height") else float(params[key])
                method = {"pitch_revolution": "AddByPitchAndRevolution", "revolution_height": "AddByRevolutionAndHeight",
                          "pitch_height": "AddByPitchAndHeight", "spiral": "AddSpiral"}[size]
                axis = params["axis"]
                if isinstance(axis, str):
                    axis = self.axis(axis)
                else:
                    # A construction line in the profile sketch defines the native axis.
                    self.step = 'AddByTwoPoints'
                    axis = self.sketch.SketchLines.AddByTwoPoints(*(self.p2(p) for p in axis["line"]))
                    axis.Construction = True
                value = getattr(self.cd.Features.CoilFeatures, method)(self.get_profile("last"), axis, number(second), number(third), 20481, params.get("direction", "+") == "-", params.get("rotation", "default") != "default")
            elif op["op"] == "parameter":
                self.step = 'AddByExpression'
                value = self.cd.Parameters.UserParameters.AddByExpression(params["name"], str(params["value"])+" "+params.get("units", "mm"), params.get("units", "mm"))
            else:
                self.step = 'Add'
                parents = list(items(self.cd.SurfaceBodies)) if "bodies" in params else [self.ref(ref) for ref in params["features"]]
                value = self.cd.Features.MirrorFeatures.Add(self.objects(parents), self.plane(params["plane"]), False, 47361)
                if "bodies" in params and not value.MirrorOfBody:
                    raise RuntimeError("MirrorFeature.MirrorOfBody is False")
            return self.remember(op, value)
        if kind == "sheetmetal":
            return self.remember(op, self.sheetmetal(op))
        if kind == "assembly":
            return self.remember(op, self.assembly(op))
        f = self.cd.Features
        operation = {"new": 20485, "join": 20481, "cut": 20482, "intersect": 20483}.get(op.get("op", "join"), 20481)
        direction = {"+": 20993, "-": 20994, "sym": 20995}.get(op.get("direction", "-" if kind == "hole" else "+"), 20993)
        if kind == "sketch":
            plane = self.select(op["on_face"]) if "on_face" in op else self.plane(op.get("plane", "XY"))
            self.step = 'Add'
            sketch = self.cd.Sketches.Add(plane)
            self.sketch = sketch
            self.lines = []
            self.joints, self.projected = [], []
            for selector in op.get("project", []):
                self.step = 'AddByProjectingEntity'
                edge = sketch.AddByProjectingEntity(self.select(selector))
                if self.legacy():
                    try:
                        edge = typed_sketch_curve(edge)
                        self.projected.append(edge)
                        self.remember_points(edge.StartSketchPoint, edge.EndSketchPoint)
                    except Exception:
                        pass
            for entity in op.get("entities", []):
                ek = entity.get("type", entity.get("kind"))
                data = entity
                if ek is None:
                    ek = next(iter(entity))
                    data = entity[ek]
                if ek.startswith("rect_"):
                    if ek == "rect_center":
                        c, w, h = self.local(data["c"]), data["w"], data["h"]
                        a, b = [c[0]-w/2, c[1]-h/2], [c[0]+w/2, c[1]+h/2]
                    else:
                        a, b = self.local(data["p1"]), self.local(data["p2"])
                    # The enumerator's Item returns a generic SketchEntity: cast each to SketchLine before its end points are used.
                    self.step = 'AddAsTwoPointRectangle'
                    lines = [typed_object(line, "SketchLine") for line in items(sketch.SketchLines.AddAsTwoPointRectangle(self.p2(a), self.p2(b)))]
                    self.lines += lines
                    if op.get("dims", True):
                        self.step = 'AddTwoPointDistance'
                        width = sketch.DimensionConstraints.AddTwoPointDistance(lines[0].StartSketchPoint, lines[0].EndSketchPoint, 19201, self.p2([a[0], a[1]-5]))
                        if "width_expression" in op:
                            width.Parameter.Expression = op["width_expression"]
                        sketch.DimensionConstraints.AddTwoPointDistance(lines[1].StartSketchPoint, lines[1].EndSketchPoint, 19202, self.p2([b[0]+5, a[1]]))
                        sketch.GeometricConstraints.AddGround(lines[0].StartSketchPoint)
                elif ek == "circle":
                    self.step = 'AddByCenterRadius'
                    circle = sketch.SketchCircles.AddByCenterRadius(self.p2(data["c"]), data["r"]/10)
                    if op.get("dims", True):
                        sketch.DimensionConstraints.AddDiameter(circle, self.p2([self.local(data["c"])[0]+data["r"]+5, self.local(data["c"])[1]]))
                        sketch.GeometricConstraints.AddGround(circle.CenterSketchPoint)
                elif ek == "line":
                    # 2016-2021 do not join a new line to an existing endpoint at the same place, so the outline stays
                    # open and cannot become a profile: reuse that SketchPoint (join_point is p2 on newer versions).
                    self.step = 'AddByTwoPoints'
                    line = sketch.SketchLines.AddByTwoPoints(self.join_point(data["a"]), self.join_point(data["b"]))
                    self.remember_points(line.StartSketchPoint, line.EndSketchPoint)
                    self.lines.append(line)
                    line.Construction = data.get("construction", False)
                    if op.get("dims", True) and not (self.legacy() and self.index in self.open_path_sketches):
                        try:
                            sketch.DimensionConstraints.AddTwoPointDistance(line.StartSketchPoint, line.EndSketchPoint, 19203, self.p2(data["a"]))
                            if not op.get("project"):
                                sketch.GeometricConstraints.AddGround(line.StartSketchPoint)
                        except Exception:
                            # A joined outline can already be fully constrained; a refused dimension is not an error on 2016-2021.
                            if not self.legacy():
                                raise
                    self.touch_projected(line.StartSketchPoint)
                    self.touch_projected(line.EndSketchPoint)
                elif ek == "arc":
                    if "through" in data:
                        self.step = 'AddByThreePoints'
                        arc = sketch.SketchArcs.AddByThreePoints(self.join_point(data["a"]), self.p2(data["through"]), self.join_point(data["b"]))
                    else:
                        center = data.get("c", data.get("centre"))
                        if "a" in data:
                            a, b = data["a"], data["b"]
                        else:
                            c = self.local(center)
                            a, b = [[c[0]+data["r"]*math.cos(math.radians(data[k])), c[1]+data["r"]*math.sin(math.radians(data[k]))] for k in ("start_angle", "end_angle")]
                        self.step = 'AddByCenterStartEndPoint'
                        arc = sketch.SketchArcs.AddByCenterStartEndPoint(self.p2(center), self.join_point(a), self.join_point(b), data.get("counterclockwise", True))
                    self.remember_points(arc.StartSketchPoint, arc.EndSketchPoint)
                    if op.get("dims", True):
                        try:
                            sketch.DimensionConstraints.AddRadius(arc, self.p2(data.get("a", data.get("c", data.get("centre")))))
                            sketch.GeometricConstraints.AddGround(arc.CenterSketchPoint)
                        except Exception:
                            if not self.legacy():
                                raise
                    self.touch_projected(arc.StartSketchPoint)
                    self.touch_projected(arc.EndSketchPoint)
                else:
                    sketch.SketchPoints.Add(self.p2(data["p"]), True)
            for corner in op.get("fillets", []):
                self.sketch_fillet(sketch, corner)
            self.profile = sketch
            if "name" in op:
                self.refs[op["name"] + ".profile"] = sketch
            return self.remember(op, sketch)
        if kind == "extrude":
            if op.get("axis") and direction != 20995:
                normal = self.sketch.PlanarEntityGeometry.Normal
                if [normal.X, normal.Y, normal.Z]["XYZ".index(op["axis"])] < 0:
                    direction = 20994 if direction == 20993 else 20993
            def extrude_once():
                profile = self.get_profile(op.get("profile", "last"), bool(op.get("surface")))
                definition = f.ExtrudeFeatures.CreateExtrudeDefinition(profile, 20484 if op.get("surface") else operation)  # 20484 = kSurfaceOperation
                extent = op.get("extent", "distance")
                if extent == "through_all":
                    definition.SetThroughAllExtent(direction)
                elif extent == "to_face":
                    target = self.select(op["to_face"]) if "to_face" in op else self.plane(op["to_plane"])
                    definition.SetToExtent(target, False)
                elif extent == "between":
                    definition.SetFromToExtent(self.plane(op["from_plane"]), False, self.plane(op["to_plane"]), False)
                elif op.get("direction") == "two_sides":
                    definition.SetDistanceExtent(op["distance"]/10, 20993)
                    definition.SetDistanceExtentTwo(op["distance2"]/10)
                else:
                    definition.SetDistanceExtent(op.get("distance_expression",op["distance"]/10), direction)
                if "taper" in op:
                    definition.TaperAngle = str(op["taper"]) + " deg"
                if op.get("body_scope"):
                    affected = self.app.TransientObjects.CreateObjectCollection()
                    for i in range(1, self.cd.SurfaceBodies.Count + 1):
                        body = self.cd.SurfaceBodies.Item(i)
                        if op["body_scope"] == "all" or body.RangeBox.MinPoint.X > 0:
                            affected.Add(body)
                    expected = 2 if op["body_scope"] == "all" else 1
                    if affected.Count != expected:
                        raise RuntimeError("Cut scope matched an unexpected number of bodies")
                    try:
                        definition.SetAffectedBodies(affected)
                    except AttributeError:
                        # Inventor 2016 has no SetAffectedBodies (DISP_E_UNKNOWNNAME); its definition takes the property.
                        definition.AffectedBodies = affected
                self.step = 'Add'
                return f.ExtrudeFeatures.Add(definition)
            try:
                result = extrude_once()
            except NotScripted:
                raise
            except Exception:
                # 2016-2017 refuse to extrude a polyline outline that has a dimension on every line (E_FAIL, measured on 2016 for D04a
                # and D06a): take the dimensions off and extrude it again.
                outline = self.profile
                try:
                    dimensioned = self.legacy() and outline is not None and outline.DimensionConstraints.Count > 0
                except Exception:
                    dimensioned = False
                if not dimensioned:
                    raise
                while outline.DimensionConstraints.Count > 0:
                    outline.DimensionConstraints.Item(1).Delete()
                result = extrude_once()
        elif kind == "revolve":
            profile = self.get_profile(op.get("profile", "last"))
            if op.get("direction") == "two_sides":
                if op["angle"] != op["angle2"]:
                    raise NotScripted("Inventor 2016 API has no two-direction angle setter (RevolveFeature.ExtentTwo is read-only)")
                direction = 20995
            self.step = 'AddByAngle'
            result = f.RevolveFeatures.AddByAngle(profile, self.axis(op.get("axis", "Z")), str(op.get("angle", 360) * (2 if op.get("direction") == "two_sides" else 1)) + " deg", direction, operation)
        elif kind == "hole":
            face = self.select(op.get("face", op.get("on_face")))
            self.step = 'Add'
            sketch = self.cd.Sketches.Add(face)
            points = op["at"] if isinstance(op["at"][0], (list, tuple)) else [op["at"]]
            self.step = 'Add'
            placement = f.HoleFeatures.CreateSketchPlacementDefinition(self.objects([sketch.SketchPoints.Add(sketch.ModelToSketchSpace(self.p(at)), True) for at in points]))
            subtype = {"simple": "Drilled", "counterbore": "CBore", "countersink": "CSink"}[op.get("hole_type", op.get("kind", "simple"))]
            args = [placement, op["dia"]/10]
            if op.get("through_all"):
                args += [direction]
            else:
                args += [op["depth"]/10, direction]
            if subtype == "CBore":
                args += [op["cb_dia"]/10, op["cb_depth"]/10]
            if subtype == "CSink":
                args += [op["cs_dia"]/10, str(op["cs_angle"]) + " deg"]
            if not op.get("through_all"):
                args += [op.get("tip", "angle") == "flat", str(op.get("tip_angle", 118)) + " deg"]
            name = "Add" + subtype + ("ByThroughAllExtent" if op.get("through_all") else "ByDistanceExtent")
            before = self.bodies_volume()
            result = getattr(f.HoleFeatures, name)(*args)
            if int(self.app.SoftwareVersion.Major) < 22 and before is not None and abs(self.bodies_volume() - before) < 1e-6:
                # Inventor 2016 takes the hole direction against the sketch normal on some faces: redo it the other way round.
                # Deleting the hole invalidates the face and the sketch it used (a Sketches.Add on the old face is E_FAIL, measured on
                # 2016 for P03a): select the face again and sketch on that.
                result.Delete()
                index = 2 if op.get("through_all") else 3
                face = self.select(op.get("face", op.get("on_face")))
                self.step = 'Add'
                sketch = self.cd.Sketches.Add(face)
                args[0] = f.HoleFeatures.CreateSketchPlacementDefinition(self.objects([sketch.SketchPoints.Add(sketch.ModelToSketchSpace(self.p(at)), True) for at in points]))
                args[index] = 20994 if args[index] == 20993 else 20993
                result = getattr(f.HoleFeatures, name)(*args)
        elif kind == "fillet":
            self.step = 'AddSimple'
            result = f.FilletFeatures.AddSimple(self.objects([self.select(e) for e in op["edges"]], "Edge"), op["r"]/10)
        elif kind == "fillet_variable":
            edge = self.select(op["edge"])
            start, end = op["r_start"], op["r_end"]
            if edge.StartVertex is None or edge.StopVertex is None:
                raise NotScripted("variable fillet requires an open edge with endpoints")
            first = edge.StartVertex.Point
            def distance(a, b):
                return math.sqrt(sum((x-y)**2 for x, y in zip(a, b)))
            if distance([first.X*10, first.Y*10, first.Z*10], start["at"]) > 1e-4:
                start, end = end, start
            last = edge.StopVertex.Point
            if distance([first.X*10, first.Y*10, first.Z*10], start["at"]) > 1e-4 or distance([last.X*10, last.Y*10, last.Z*10], end["at"]) > 1e-4:
                raise NotScripted("variable fillet radius locations must be the selected edge endpoints")
            definition = f.FilletFeatures.CreateFilletDefinition()
            definition.AddVariableRadiusEdgeSet(self.objects([edge], "Edge"), start["r"]/10, end["r"]/10)
            self.step = 'Add'
            result = f.FilletFeatures.Add(definition)
        elif kind == "chamfer":
            edges = self.objects([self.select(op["edge"])], "Edge")
            mode = op.get("mode", "distance")
            if mode == "distance":
                self.step = 'AddUsingDistance'
                result = f.ChamferFeatures.AddUsingDistance(edges, op["d1"]/10)
            else:
                face = self.select(op["ref_face"]) if "ref_face" in op else edges.Item(1).Faces.Item(1)
                if op.get("flip", False):
                    adjacent = [candidate for candidate in items(edges.Item(1).Faces) if candidate is not face and candidate != face]
                    if len(adjacent) != 1:
                        raise ValueError("Chamfer flip requires exactly two adjacent faces")
                    face = adjacent[0]
                if mode == "two_distances":
                    self.step = 'AddUsingTwoDistances'
                    result = f.ChamferFeatures.AddUsingTwoDistances(edges, face, op["d1"]/10, op["d2"]/10)
                elif mode == "distance_angle":
                    self.step = 'AddUsingDistanceAndAngle'
                    result = f.ChamferFeatures.AddUsingDistanceAndAngle(edges, face, op["d1"]/10, str(op["angle"]) + " deg")
                else:
                    raise NotScripted("chamfer mode " + mode)
        elif kind == "pattern_rect":
            d1, d2 = op["dir1"], op.get("dir2")
            args = [self.objects([self.ref(op.get("feature"))]), self.axis(d1["axis"]), not d1.get("flip", False), d1["count"], d1["spacing"]/10]
            if int(self.app.SoftwareVersion.Major) < 22:
                self.step = 'Add'
                result = f.RectangularPatternFeatures.Add(*args)
                if d2:
                    # Inventor 2016's two-direction call builds the first direction only (measured on P07a: 3 holes, not 3 x 2, with
                    # every argument form and with the directions swapped): pattern the row, then pattern the feature and the row.
                    # This path runs for every major below 22 (2016 and 2017); 2017 is not measured.
                    args = [self.objects([self.ref(op.get("feature")), result]), self.axis(d2["axis"]), not d2.get("flip", False), d2["count"], d2["spacing"]/10]
                    self.step = 'Add'
                    result = f.RectangularPatternFeatures.Add(*args)
            else:
                definition = f.RectangularPatternFeatures.CreateDefinition(*args)
                if d2:
                    definition.YDirectionEntity = self.axis(d2["axis"])
                    definition.NaturalYDirection = not d2.get("flip", False)
                    definition.YCount = d2["count"]
                    definition.YSpacing = d2["spacing"]/10
                self.step = 'AddByDefinition'
                result = f.RectangularPatternFeatures.AddByDefinition(definition)
            for index in op.get("suppressed_occurrences", []):
                result.PatternElements.Item(index).Suppressed = True
        elif kind == "pattern_circ":
            args = (self.objects([self.ref(op.get("feature"))]), self.axis(op["axis"]), True, op["count"], str(op.get("angle", 360)) + " deg", True)
            if int(self.app.SoftwareVersion.Major) < 22:
                self.step = 'Add'
                result = f.CircularPatternFeatures.Add(*args)
            else:
                self.step = 'AddByDefinition'
                result = f.CircularPatternFeatures.AddByDefinition(f.CircularPatternFeatures.CreateDefinition(*args))
        elif kind == "shell":
            definition = f.ShellFeatures.CreateShellDefinition(self.objects([self.select(s) for s in op.get("remove_faces", [])], "Face"), op["thickness"]/10, {"inside": 41217, "outside": 41218, "both": 41219}[op.get("direction", "inside")])
            self.step = 'Add'
            result = f.ShellFeatures.Add(definition)
        elif kind == "loft":
            definition = f.LoftFeatures.CreateLoftDefinition(self.objects([self.get_profile(r) for r in op["profiles"]]), operation)
            self.step = 'Add'
            if "rail" in op:
                rail = self.cd.Sketches3D.Add().SketchLines3D.AddByTwoPoints(self.p(op["rail"][0]), self.p(op["rail"][1]))
                definition.LoftRails.Add(rail)
            result = f.LoftFeatures.Add(definition)
        elif kind == "sweep":
            definition = f.SweepFeatures.CreateSweepDefinition(104449, self.get_profile(op["profile"]), f.SweepFeatures.CreatePath(self.sketch_curves(self.ref(op["path"])).Item(1)) if "twist" in op else f.CreateSpecifiedPath(self.sketch_curves(self.ref(op["path"]))), operation)
            self.step = 'Add'
            if "twist" in op:
                definition.TwistAngle = str(op["twist"]) + " deg"
            result = f.SweepFeatures.Add(definition)
        elif kind == "thread":
            spec = op["spec"]
            if not isinstance(spec, dict):
                raise NotScripted("thread.spec requires family, designation, class and internal")
            # Inventor's thread table names numbered sizes without the "#" ("10-32 UNF", not "#10-32 UNF").
            info = f.ThreadFeatures.CreateStandardThreadInfo(spec.get("internal", False), spec.get("right_handed", True), spec["family"], str(spec["designation"]).lstrip("#"), spec.get("class", "6g"))
            if "start_edge" not in spec:
                raise NotScripted("thread.spec.start_edge geometric selector is required")
            self.step = 'Add'
            result = f.ThreadFeatures.Add(self.select(op["face"]), self.select(spec["start_edge"]), info, spec.get("reversed", False), spec.get("full_length", True), spec.get("length_expression", spec.get("length", 0)/10), spec.get("offset", 0)/10)
        else:
            raise NotScripted(kind + ": native adapter not implemented")
        if op.get("suppressed_in_tree"):
            result.Suppressed = True
            if not result.Suppressed:
                raise RuntimeError("Feature suppression read-back failed")
            if not self.doc.Update2(False):
                raise RuntimeError("Inventor document update failed")
        return self.remember(op, result)


NEUTRAL_AUTHOR = "Fixture Builder"
NEUTRAL_PROPERTIES = ("Author", "Last Saved By")   # these two carry the neutral name, every other privacy property is blank


def blank_properties(doc):
    """Summary Information Author and Last Saved By get the neutral name, Company, Manager and the other names are blanked."""
    for prop_set in items(doc.PropertySets):
        for prop in items(prop_set):
            if prop.Name in PRIVACY:
                try:
                    prop.Value = NEUTRAL_AUTHOR if prop.Name in NEUTRAL_PROPERTIES else ""
                except Exception:
                    if prop.Name != "Last Saved By":
                        raise


def safe_token(value):
    return re.sub(r"[^A-Za-z0-9_.-]", "-", str(value)) or "unknown"


def export_step(app, doc, target):
    translator = typed_object(app.ApplicationAddIns.ItemById("{90AF7F40-0C01-11D5-8E83-0010B541CD80}"), "TranslatorAddIn")
    context = app.TransientObjects.CreateTranslationContext()
    context.Type = 13059
    options = app.TransientObjects.CreateNameValueMap()
    if not translator.HasSaveCopyAsOptions(doc, context, options):
        raise RuntimeError("STEP translator has no save options")
    for index in range(1, options.Count + 1):
        if options.Name(index) == "ApplicationProtocolType":
            options.Remove("ApplicationProtocolType")
            break
    options.Add("ApplicationProtocolType", 3)  # AP214, supported by Inventor 2018.
    medium = app.TransientObjects.CreateDataMedium()
    medium.FileName = str(target)
    translator.SaveCopyAs(doc, context, options, medium)
    sanitize_step(target)


def step_fields(text):
    """The top-level comma separated fields of a STEP header entity's argument list (quotes and parentheses respected)."""
    fields, depth, quoted, start = [], 0, False, 0
    for index, char in enumerate(text):
        if char == "'":
            quoted = not quoted
        elif not quoted and char == "(":
            depth += 1
        elif not quoted and char == ")":
            depth -= 1
        elif not quoted and depth == 0 and char == ",":
            fields.append(text[start:index].strip())
            start = index + 1
    fields.append(text[start:].strip())
    return fields


def sanitize_step(target):
    """The STEP header's FILE_NAME holds the full output path, the author and the organization (the Windows user's names): the bare file
    name, 'Fixture Builder' for both, and no authorization text, so a custom output folder never travels in the file."""
    path = Path(target)
    data = path.read_bytes()
    found = re.search(rb"FILE_NAME\s*\((.*?)\)\s*;", data[:1 << 17], re.S)
    if not found:
        return
    fields = step_fields(found.group(1).decode("latin-1"))
    if len(fields) < 4:
        return
    fields[0] = "'" + path.name.replace("'", "") + "'"
    fields[2] = fields[3] = "('" + NEUTRAL_AUTHOR + "')"
    if len(fields) >= 7:
        fields[6] = "''"
    entity = "FILE_NAME(" + ",".join(fields) + ");"
    path.write_bytes(data[:found.start()] + entity.encode("latin-1", "replace") + data[found.end():])


def error_text(exc, root):
    # Preserve application error text except filesystem paths (privacy contract).
    info = getattr(exc, "excepinfo", None)
    message = info[2] if info and len(info) > 2 and info[2] else str(exc)
    text = message.replace(str(root), "<output>")
    text = re.sub(r"[A-Za-z]:[\\/][^\r\n\"']+", "<path>", text)
    return re.sub(r"\\\\[^\\\s\"']+\\[^\r\n\"']*", "<path>", text)   # a UNC path (\\\\server\\share\\...)


def typed_document(doc, assembly):
    """Documents.Add and ComponentOccurrence.Definition.Document hand back a generic Document, which has no ComponentDefinition.
    Cast it to its part or assembly type before any subtype member is used."""
    return typed_object(doc, "AssemblyDocument" if assembly else "PartDocument")


def typed_object(obj, interface):
    """Cast a generic COM object (Document, SketchEntity) to the interface whose members are used next."""
    import win32com.client
    return win32com.client.CastTo(obj, interface)


def sheet_metal_style(style):
    """Styles arrive through the generic Style interface, including copies."""
    return typed_object(style, "SheetMetalStyle")


def sheet_metal_definition(doc):
    """Convert the part, then reacquire and cast its definition before using sheet-metal members.

    Autodesk documents the subtype in its SheetMetalStyle sample:
    https://help.autodesk.com/cloudhelp/2026/ENU/Inventor-API/files/SheetMetalStyle_Sample.htm
    """
    try:
        doc.SubType = "{9C464203-9BAE-11D3-8BAD-0060B0CE6BB4}"
    except Exception as exc:
        raise RuntimeError("Sheet-metal initialization: setting PartDocument.SubType failed") from exc
    try:
        return typed_object(doc.ComponentDefinition, "SheetMetalComponentDefinition")
    except Exception as exc:
        raise RuntimeError("Sheet-metal initialization: re-reading ComponentDefinition and casting to SheetMetalComponentDefinition failed") from exc


def typed_sketch_curve(entity):
    """Sketch.AddByProjectingEntity returns a generic SketchEntity: cast a projected line or arc so its end points can be read.
    The type numbers come from Inventor's own type library at run time."""
    import win32com.client
    constants = win32com.client.constants
    kind = {int(constants.kSketchLineObject): "SketchLine", int(constants.kSketchArcObject): "SketchArc"}.get(int(entity.Type))
    if kind is None:
        raise ValueError("projected entity type %s has no end points to join" % entity.Type)
    return typed_object(entity, kind)


def health_status(item):
    """An AssemblyJoint or AssemblyConstraint's health: HealthStatus on Inventor 2016 (the property named Health does not exist there)."""
    try:
        return int(item.HealthStatus)
    except Exception:
        return int(item.Health)


def face_outward_normal(face):
    """[x, y, z] of a planar face's outward normal, or None for another surface. Plane.Normal is the plane's own direction;
    Face.IsParamReversed says whether the material side is the other way (a block's bottom face: Normal +Z, reversed)."""
    try:
        n = face.Geometry.Normal
        sign = -1.0 if face.IsParamReversed else 1.0
        return [sign*n.X, sign*n.Y, sign*n.Z]
    except Exception:
        return None


def min_distance(app, entity, point):
    """MeasureTools.GetMinimumDistance: pywin32 returns (distance, point1, point2) because the two points are optional [out] arguments."""
    result = app.MeasureTools.GetMinimumDistance(entity, point)
    return result[0] if isinstance(result, tuple) else result


FALLBACK_NOTE = "used the default template (no standard metric template found); units set to millimeters"


def metric_template(app, doc_type):
    """The metric template of that document type, or "" when this install has none (inch-only or custom company templates)."""
    # Autodesk SystemOfMeasureEnum: default 8961, metric 8962, English 8963.
    try:
        template = app.FileManager.GetTemplateFile(doc_type, 8962)
        return str(template) if template and Path(str(template)).is_file() else ""
    except Exception:
        return ""


def default_template(app, doc_type):
    """Inventor's own default template of that document type (default system of measure), or "" (Documents.Add then takes its built-in default)."""
    try:
        template = app.FileManager.GetTemplateFile(doc_type)
        if not template or not Path(str(template)).is_file():
            return ""
        if doc_type == 12292 and not str(template).lower().endswith(".idw"):
            return ""   # Inventor 2016's default drawing template is a .dwg: a document made from it cannot be saved as .idw (measured), so Documents.Add gets an empty name
        return str(template)
    except Exception:
        return ""


UNITS_TYPE_ENUM = {"kMillimeterLengthUnits": 11269, "kDegreeAngleUnits": 11279, "kKilogramMassUnits": 11283}   # UnitsTypeEnum, Inventor API reference


def units_const(name):
    """The type library's value, else the documented one (a library the late-bound COM client did not generate)."""
    try:
        return api_const(name)
    except RuntimeError:
        return UNITS_TYPE_ENUM[name]


def set_millimeters(doc):
    """Length mm, angle degrees, mass kilograms (the metric template's own baseline) on a document made from a template that is not metric.
    Parameter expressions in the builder name their unit (AddByExpression "20 mm") and every geometry call is in Inventor's database cm,
    so only displayed values depend on these."""
    units = doc.UnitsOfMeasure
    wanted = (("LengthUnits", "kMillimeterLengthUnits"), ("AngleUnits", "kDegreeAngleUnits"), ("MassUnits", "kKilogramMassUnits"))
    for name, const in wanted:
        setattr(units, name, units_const(const))
    for name, const in wanted:
        if int(getattr(units, name)) != units_const(const):
            raise RuntimeError("%s did not read back as %s" % (name, const))


def add_template_document(app, doc_type, visible, notes, template=None, fallback=None):
    """Documents.Add from the template chosen once for this run (see resolve_template), else from the metric template when it exists, else from
    Inventor's default template set to millimeters (noted in the row).
    template: an already chosen metric template of a document type GetTemplateFile cannot name (drawings), "" when there is none;
    fallback: the template to set to millimeters instead of Inventor's default one."""
    chosen = TEMPLATES.get(doc_type) if template is None else None
    blank = False
    if chosen is not None:
        template = chosen["path"] if chosen["metric"] else ""
        fallback = None if chosen["metric"] else chosen["path"]
        blank = not chosen["path"]
    elif template is None:
        template = metric_template(app, doc_type)
    if template:
        return app.Documents.Add(doc_type, template, visible)
    try:
        doc = app.Documents.Add(doc_type, "" if blank else (fallback or default_template(app, doc_type)), visible)
    except Exception as exc:
        raise TemplateFailure("No template available for document type %s: this Inventor has no metric template and its default template could not make a document (%s)"
                           % (doc_type, str(exc) or type(exc).__name__), doc_type) from exc
    try:
        set_millimeters(doc)
    except Exception as exc:
        try:
            doc.Close(True)
        except Exception:
            pass
        raise RuntimeError("Could not set millimeters on the document made from Inventor's default template for document type %s (%s)"
                           % (doc_type, str(exc) or type(exc).__name__)) from exc
    if FALLBACK_NOTE not in notes:
        notes.append(FALLBACK_NOTE)
    return doc


def drawing_template_args(app):
    """The drawing template arguments of add_template_document: none when the run chose one (preflight), else the project's own."""
    return () if 12292 in TEMPLATES else (drawing_template(app), any_idw_template(app))


# --- Volunteer-run lessons (2026-12-01): one preflight, a template chain, parts, the Desktop hand-off ---
# Everything below runs inside this Python process: no other program is started and no second script is run.
PART_SIZE_DEFAULT = 20
PARTS_FILE = "fixture-parts.json"
TEMPLATE_KINDS = {12290: ("part", (".ipt",), "FIXTURE_TEMPLATE_PART"), 12291: ("assembly", (".iam",), "FIXTURE_TEMPLATE_ASSEMBLY"),
                  12292: ("drawing", (".idw",), "FIXTURE_TEMPLATE_DRAWING")}
TEMPLATE_SEARCH_DEPTH = 5
TEMPLATE_SEARCH_ENTRIES = 4000
STEP_TRANSLATOR_ID = "{90AF7F40-0C01-11D5-8E83-0010B541CD80}"
TEMPLATES = {}   # document type -> the template chosen once for this run: {"path": ..., "metric": bool, "step": the chain step that found it}


class PreflightStop(Exception):
    """A precondition is broken: nothing is built, and the message says exactly what to do."""


class TemplateFailure(RuntimeError):
    """The chosen template cannot make a document: the same error would hit every recipe, so the run stops once."""
    def __init__(self, message, doc_type=12290):
        super().__init__(message)
        self.doc_type = doc_type


class RecipeBudget(RuntimeError):
    """One recipe used up its time budget: it is stopped between two steps, recorded as skipped, and the run carries on."""


def is_metric_name(path):
    text = str(path).lower()
    return "metric" in text or "(mm)" in text or "_mm" in text


def template_search_roots(app, env=None):
    """Folders where Inventor's templates live, from Inventor itself and the machine-wide Windows folders (never the user's profile)."""
    env = os.environ if env is None else env
    roots = []
    try:
        roots.append(str(app.DesignProjectManager.ActiveDesignProject.TemplatesPath or ""))
    except Exception:
        pass
    try:
        install = str(app.InstallPath or "")
        if install:
            roots.append(os.path.join(install, "Templates"))
            roots.append(os.path.join(os.path.dirname(install.rstrip("\\/")), "Templates"))
    except Exception:
        pass
    for variable, tail in (("PROGRAMDATA", "Autodesk"), ("PUBLIC", os.path.join("Documents", "Autodesk")), ("PROGRAMFILES", "Autodesk")):
        base = str(env.get(variable, "")).strip()
        if base:
            roots.append(os.path.join(base, tail))
    seen, found = set(), []
    for root in roots:
        if root.strip() and root.strip() != "." and root.lower() not in seen:
            seen.add(root.lower())
            found.append(root)
    return found


def find_templates(roots, suffixes, depth=TEMPLATE_SEARCH_DEPTH, limit=TEMPLATE_SEARCH_ENTRIES):
    """Template files under the roots: recursive, case-insensitive, bounded by folder depth and by the number of directory entries looked at.
    Best first: a metric name, then Standard, then the name."""
    suffixes = tuple(s.lower() for s in suffixes)
    found, looked = [], [0]
    def walk(folder, level):
        if level > depth or looked[0] >= limit:
            return
        try:
            with os.scandir(folder) as entries:
                children = list(entries)
        except OSError:
            return
        for entry in children:
            looked[0] += 1
            if looked[0] >= limit:
                return
            try:
                if entry.is_dir(follow_symlinks=False):
                    walk(entry.path, level + 1)
                elif entry.name.lower().endswith(suffixes):
                    found.append(entry.path)
            except OSError:
                continue
    for root in roots:
        walk(root, 0)
    return sorted(found, key=lambda path: (not is_metric_name(path), not os.path.basename(path).lower().startswith("standard"), path.lower()))


def pick_template_file(kind, suffixes):
    """One file picker for a template. None when no window can be shown (Tk comes with Python)."""
    try:
        import tkinter
        from tkinter import filedialog
        window = tkinter.Tk()
        window.withdraw()
        window.attributes("-topmost", True)
        try:
            chosen = filedialog.askopenfilename(title="Pick an Inventor %s template" % kind, filetypes=[("Inventor %s template" % kind, " ".join("*" + s for s in suffixes))])
        finally:
            window.destroy()
        return chosen or None
    except Exception:
        return None


def step_configured(app, doc_type, ctx):
    name = TEMPLATE_KINDS[doc_type][2]
    value = str(ctx["env"].get(name, "")).strip().strip('"')
    if not value:
        return None
    if not Path(value).is_file():
        raise PreflightStop("%s names a file that is not there. Fix the name or clear the setting, then run this again." % name)
    return {"path": value, "metric": is_metric_name(value)}


def step_default(app, doc_type, ctx):
    """Inventor's own answer: the metric template of that kind, then its default template (a drawing: the project's ISO.idw, then any .idw)."""
    if doc_type == 12292:
        path = drawing_template(app)
        if path:
            return {"path": path, "metric": True}
        path = any_idw_template(app)
        return {"path": path, "metric": False} if path else None
    path = metric_template(app, doc_type)
    if path:
        return {"path": path, "metric": True}
    path = default_template(app, doc_type)
    return {"path": path, "metric": False} if path else None


def step_search(app, doc_type, ctx):
    found = find_templates(template_search_roots(app, ctx["env"]), TEMPLATE_KINDS[doc_type][1])
    return {"path": found[0], "metric": is_metric_name(found[0])} if found else None


def step_remembered(app, doc_type, ctx):
    """The choice made on an earlier run, else one file picker (never when nobody is at the screen)."""
    kind, suffixes, _ = TEMPLATE_KINDS[doc_type]
    memory = Path(ctx["memory"]) if ctx.get("memory") else None
    remembered = {}
    try:
        if memory is not None and memory.is_file():
            remembered = json.loads(memory.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        remembered = {}
    path = str(remembered.get(kind, "")) if isinstance(remembered, dict) else ""
    if path and Path(path).is_file():
        return {"path": path, "metric": is_metric_name(path)}
    if ctx.get("unattended"):
        return None
    path = ctx["pick"](kind, suffixes)
    if not path or not Path(path).is_file():
        return None
    if memory is not None:
        try:
            remembered = remembered if isinstance(remembered, dict) else {}
            remembered[kind] = str(path)
            memory.write_text(json.dumps(remembered), encoding="utf-8")
        except OSError:
            pass
    return {"path": str(path), "metric": is_metric_name(path)}


def step_blank(app, doc_type, ctx):
    """The API's own blank document (Documents.Add with no template name); the caller proves it by making one test document."""
    return {"path": "", "metric": False}


TEMPLATE_STEPS = (("configured", step_configured), ("default", step_default), ("search", step_search), ("remembered", step_remembered), ("blank", step_blank))


def template_stop_message(doc_type):
    kind = TEMPLATE_KINDS[doc_type][0]
    return ("Inventor has no %s template that makes a document: nothing was built. Run the Inventor installer, choose Modify and add the templates "
            "(the Metric ones), or in Inventor use New and pick a %s template once, then run this again. You can also set %s to the template file."
            % (kind, kind, TEMPLATE_KINDS[doc_type][2]))


def template_works(app, doc_type, found):
    """Make one test document from the choice and close it again; a choice that cannot make one is not a choice."""
    TEMPLATES[doc_type] = found
    try:
        doc = add_template_document(app, doc_type, False, [])
    except Exception:
        TEMPLATES.pop(doc_type, None)
        return False
    try:
        doc.Close(True)
    except Exception:
        pass
    return True


def resolve_template(app, doc_type, ctx):
    """Resolve one template kind once per run: configured, default, a bounded search of the known folders, the remembered choice or one picker,
    the API's blank document. Each choice after Inventor's own default is proved with a test document. When all of that fails the run stops once,
    with the exact instruction."""
    for name, step in TEMPLATE_STEPS:
        found = step(app, doc_type, ctx)
        if not found:
            continue
        found = dict(found, step=name)
        if name == "default":
            TEMPLATES[doc_type] = found   # Inventor's own answer is trusted; a first recipe that cannot make a document stops the run (TemplateFailure)
            return found
        if template_works(app, doc_type, found):
            return found
    raise PreflightStop(template_stop_message(doc_type))


def will_run(design, major):
    """False for a recipe that is refused before it touches Inventor (not scripted, too old a version): it needs no template and no add-in."""
    if design.get("scripted", True) is False or major < 20:
        return False
    try:
        check(design)
    except NotScripted:
        return False
    return not (major < 26 and any(op.get("op") == "model_state" for op in design.get("ops", [])))


def needed_document_types(designs):
    types = set()
    for design in designs:
        if design.get("scripted", True) is False:
            continue
        ops = design.get("ops", [])
        types.add(12292 if any(op.get("type") == "drawing" for op in ops) else 12291 if any(op.get("type") == "assembly" for op in ops) else 12290)
    return sorted(types)


def addin_state(app, class_id):
    """True when the add-in is loaded (it is switched on here if it is off), False when it is missing or stays off, None when Inventor cannot say."""
    try:
        item = app.ApplicationAddIns.ItemById(class_id)
    except Exception:
        return False
    try:
        if bool(item.Activated):
            return True
    except Exception:
        return None
    try:
        item.Activate()
        return bool(item.Activated)
    except Exception:
        return False


def preflight(app, output, designs, ctx=None):
    """Everything the run depends on, checked once before recipe 1: the output folder, the translator add-ins, one template per document kind.
    The first broken precondition stops the run with one message that names the exact menu or setting."""
    ctx = dict(ctx or {})
    ctx.setdefault("env", os.environ)
    ctx.setdefault("pick", pick_template_file)
    ctx.setdefault("unattended", unattended())
    ctx.setdefault("memory", str(Path(output) / "fixture-templates.json"))
    probe = Path(output) / ("write-test-%d.tmp" % os.getpid())
    try:
        Path(output).mkdir(parents=True, exist_ok=True)
        probe.write_bytes(b"ok")
        probe.unlink()
    except OSError:
        raise PreflightStop("The output folder cannot be written to: nothing was built. Pick another folder outside your user profile (for example C:\\Users\\Public\\FixtureOut) and run this again.")
    if addin_state(app, STEP_TRANSLATOR_ID) is False:
        raise PreflightStop("Inventor's STEP translator add-in is off: nothing was built. In Inventor choose Tools > Add-Ins, select the STEP translator, "
                            "tick Loaded and Load Automatically, click OK, then run this again.")
    wanted = needed_document_types(designs)
    if 12292 in wanted and addin_state(app, PDF_TRANSLATOR_ID) is False:
        raise PreflightStop("Inventor's PDF translator add-in is off: nothing was built. In Inventor choose Tools > Add-Ins, select the PDF translator, "
                            "tick Loaded and Load Automatically, click OK, then run this again.")
    TEMPLATES.clear()
    for doc_type in wanted:
        resolve_template(app, doc_type, ctx)
    return {kind: TEMPLATES[doc_type]["step"] for doc_type, (kind, _, _) in TEMPLATE_KINDS.items() if doc_type in TEMPLATES}


def part_size_from_env(env=None):
    """FIXTURE_PART_SIZE: recipes per part (1 or more); "1" is not a size but a switch for the usual 20; empty or 0: one run."""
    value = str((os.environ if env is None else env).get("FIXTURE_PART_SIZE", "")).strip()
    if not value.isdigit() or int(value) <= 0:
        return 0
    return PART_SIZE_DEFAULT if value == "1" else int(value)


def part_number_from_env(env=None):
    value = str((os.environ if env is None else env).get("FIXTURE_PART", "")).strip()
    return int(value) if value.isdigit() else 0


def split_parts(ids, size):
    ids = list(ids)
    return [ids[i:i + size] for i in range(0, len(ids), size)] or [[]]


def read_parts_progress(output):
    try:
        data = json.loads((Path(output) / PARTS_FILE).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def plan_part(output, designs, size, number=0):
    """Which part this run builds: {"k", "n", "ids", "next"}. The parts are fixed by the recipe list and the size; the progress file in the output folder
    remembers which are done, so every run builds the next one that is not (FIXTURE_PART=k builds part k again)."""
    chunks = split_parts([design["id"] for design in designs], size)
    plan = {"builder": BUILDER_VERSION, "size": size, "ids": [i for chunk in chunks for i in chunk]}
    progress = read_parts_progress(output)
    done = [k for k in progress.get("done", []) if isinstance(k, int)] if all(progress.get(key) == value for key, value in plan.items()) else []
    if number:
        if number > len(chunks):
            raise PreflightStop("There are only %d parts: FIXTURE_PART must be 1 to %d." % (len(chunks), len(chunks)))
        k = number
    else:
        todo = [k for k in range(1, len(chunks) + 1) if k not in done]
        if not todo:
            raise PreflightStop("All %d parts are done and sent. To run again from part 1, delete %s in the output folder." % (len(chunks), PARTS_FILE))
        k = todo[0]
    return {"k": k, "n": len(chunks), "ids": chunks[k - 1], "done": done, "plan": plan}


def finish_part(output, part, skipped):
    """Record that the part's zip exists and say which part comes next (0: none)."""
    done = sorted(set(part["done"]) | {part["k"]})
    data = dict(part["plan"], done=done, skipped=sorted(set(skipped) | set(read_parts_progress(output).get("skipped", []))))
    try:
        (Path(output) / PARTS_FILE).write_text(json.dumps(data), encoding="utf-8")
    except OSError:
        pass
    later = [k for k in range(1, part["n"] + 1) if k not in done]
    return later[0] if later else 0


def check_zip(path):
    """Open the zip with the standard reader and check every CRC: a zip that does not pass is never handed over."""
    with zipfile.ZipFile(path) as archive:
        bad = archive.testzip()
    if bad is not None:
        raise RuntimeError("the zip is damaged at " + str(bad))


def desktop_folder():
    """The Desktop as Windows resolves it (the shell's known-folder call, then WScript.Shell SpecialFolders), "" when it cannot say.
    Never a path built from USERPROFILE or HOME, never a hard-coded one: Desktop may be redirected (OneDrive, a share)."""
    if sys.platform != "win32":
        return ""
    try:
        import ctypes
        class GUID(ctypes.Structure):
            _fields_ = [("a", ctypes.c_uint32), ("b", ctypes.c_uint16), ("c", ctypes.c_uint16), ("d", ctypes.c_ubyte * 8)]
        desktop = GUID(0xB4BFCC3A, 0xDB2C, 0x424C, (ctypes.c_ubyte * 8)(0xB0, 0x29, 0x7F, 0xE9, 0x9A, 0x87, 0xC6, 0x41))
        pointer = ctypes.c_void_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(desktop), 0, None, ctypes.byref(pointer)) == 0:
            try:
                value = ctypes.wstring_at(pointer.value)
            finally:
                ctypes.windll.ole32.CoTaskMemFree(pointer)
            if value and os.path.isdir(value):
                return value
    except Exception:
        pass
    try:
        import win32com.client
        value = str(win32com.client.Dispatch("WScript.Shell").SpecialFolders("Desktop"))
        if value and os.path.isdir(value):
            return value
    except Exception:
        pass
    return ""


def hand_off(zip_path, desktop=None):
    """Copy only the finished, checked zip to the Desktop (building stays in the neutral folder: Inventor stamps the save path into its files).
    Returns the path the person should attach: the Desktop copy, or the zip where it is when there is no Desktop or the copy fails."""
    zip_path = Path(zip_path)
    folder = desktop_folder() if desktop is None else desktop
    if not folder:
        return zip_path
    try:
        check_zip(zip_path)
        for number in range(1, 1000):
            target = Path(folder) / (zip_path.name if number == 1 else "%s-%d%s" % (zip_path.stem, number, zip_path.suffix))
            try:
                with open(zip_path, "rb") as source, open(target, "xb") as sink:
                    shutil.copyfileobj(source, sink)
            except FileExistsError:
                continue
            check_zip(target)
            return target
    except Exception:
        pass
    return zip_path


def tag_part(rows, part):
    """"part k of N" on every row of results.json."""
    if part:
        for row in rows:
            row["part"] = "part %d of %d" % (part["k"], part["n"])
    return rows


def repeated_failure(rows, count=3):
    """The first `count` recipes all failed with the same error and nothing has worked yet: one cause, so stop and say it once."""
    first = rows[:count]
    return (len(first) == count and all(r["status"] == "failed" and r["error"] for r in first) and len({r["error"] for r in first}) == 1
            and not any(r["status"] == "ok" for r in rows))


def new_output_folder(parent, base):
    # mkdir is atomic: the first name that does not exist yet is ours; nothing existing is touched.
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


def stamp():
    return datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


# Running a subset (small batches on a machine with little memory). Both are optional and read from the environment:
#   FIXTURE_RECIPES        recipe ids (separated by spaces, commas or lines; '#' starts a comment), or the path of a text file
#                          holding them. Only those recipes run, in the builder's own order. An unknown id stops the run first.
#   FIXTURE_SHARED_FOLDER  1: write into the output folder itself instead of a new folder, so several runs share one folder.
#                          results.json accumulates; a recipe already built (status ok, its files present) is not run again
#                          and gets a skipped_built row with built_in naming the folder.
def recipe_ids(text):
    ids = []
    for line in str(text).splitlines():
        for token in re.split(r"[\s,]+", line.split("#", 1)[0]):
            if token and token not in ids:
                ids.append(token)
    return ids


def recipe_filter_from_env(env=None):
    value = str((os.environ if env is None else env).get("FIXTURE_RECIPES", "")).strip()
    if not value:
        return None
    try:
        if Path(value).is_file():
            value = Path(value).read_text(encoding="utf-8-sig")
    except OSError:
        pass
    return recipe_ids(value)


def shared_folder_from_env(env=None):
    return str((os.environ if env is None else env).get("FIXTURE_SHARED_FOLDER", "")).strip() == "1"


def select_designs(designs, only):
    if only is None:
        return list(designs)
    known = {design["id"] for design in designs}
    unknown = [name for name in only if name not in known]
    if unknown:
        raise ValueError("Unknown recipe identifier(s): " + ", ".join(unknown))
    wanted = set(only)
    if "A27a" in wanted:
        wanted.add("A27b")
    for design in designs:   # a drawing needs the model it shows in the same folder: build that model first
        if design["id"] in only:
            wanted.update(op["model"] for op in design["ops"] if op.get("type") == "drawing" and op.get("model") in known)
    return [design for design in designs if design["id"] in wanted]


def load_prior_results(root):
    path = root / "results.json"
    try:
        rows = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return []
    return [row for row in rows if isinstance(row, dict) and "id" in row] if isinstance(rows, list) else []


def is_built(root, row):
    return row.get("status") == "ok" and bool(row.get("files")) and all((root / name).is_file() for name in row["files"])


def merge_results(prior, rows):
    merged = list(prior)
    for row in rows:
        at = next((i for i, old in enumerate(merged) if old["id"] == row["id"]), None)
        if row["status"] == "skipped_built":
            if at is None:
                merged.append(row)
        elif at is None:
            merged.append(row)
        else:
            merged[at] = row
    return merged


def activate_master_lod(doc, major):
    """Assemblies on 2016-2021 (Level of Detail era): make the Master Level of Detail the active one so a save
    never asks for a user-named Level of Detail. 2022 and newer use Model States instead; skip them."""
    if major >= 26:
        return False
    try:
        doc.ComponentDefinition.RepresentationsManager.LevelOfDetailRepresentations.Item(1).Activate()
        return True
    except Exception:
        return False


# --- Drawing recipes (D05 and up): a DrawingDocument of a model recipe built earlier in the same folder ---
# Every enum value comes from Inventor's own type library at run time (win32com.client.constants), never from a guessed number.
PDF_TRANSLATOR_ID = "{0AC6FD96-2F4D-42CE-8BE0-8AEA580399E4}"   # the PDF translator add-in's published class id
DXF_NOTE = ("DXF not exported: on Inventor 2016 the DXF translator opens the modal DXF File Export Options wizard and waits for a click, "
            "so an unattended run cannot write it; the sheet is exported as PDF and Inventor DWG instead")
ORIENTATION_CONSTANTS = {"Front": "kFrontViewOrientation", "show_L": "kFrontViewOrientation", "Back": "kBackViewOrientation", "Top": "kTopViewOrientation",
                         "Bottom": "kBottomViewOrientation", "Left": "kLeftViewOrientation", "Right": "kRightViewOrientation"}
SHEET_SIZE_CONSTANTS = {"A4": ("kA4DrawingSheetSize",), "A3": ("kA3DrawingSheetSize",), "Letter": ("kADrawingSheetSize", "kALetterDrawingSheetSize")}


def api_const(*names):
    """The first enum member of that name in Inventor's type library (EnsureDispatch generated it)."""
    import win32com.client
    constants = win32com.client.constants
    for name in names:
        try:
            return int(getattr(constants, name))
        except (AttributeError, TypeError, ValueError):
            continue
    raise RuntimeError("Inventor's type library has none of: " + ", ".join(names))


def set_option(options, name, value):
    for index in range(1, options.Count + 1):
        if options.Name(index) == name:
            options.Remove(name)
            break
    options.Add(name, value)


def drawing_template(app):
    """The metric ISO drawing template of the active project's templates folder, or "" when it has none. FileManager.GetTemplateFile cannot say it: on Inventor
    2016 it answers Standard.dwg for a drawing and an empty name when asked for the metric system of measure (measured)."""
    try:
        root = Path(str(app.DesignProjectManager.ActiveDesignProject.TemplatesPath or ""))
        if not str(root).strip() or str(root) == "." or not root.is_dir():
            return ""
        found = sorted(root.rglob("ISO.idw"), key=lambda path: (path.parent.name.lower() != "metric", str(path)))
    except Exception:
        return ""
    return str(found[0]) if found else ""


def any_idw_template(app):
    """Any .idw of the active project's templates folder (Standard.idw first), or "": the drawing template to set to millimeters when there is no ISO.idw."""
    try:
        root = Path(str(app.DesignProjectManager.ActiveDesignProject.TemplatesPath or ""))
        if not str(root).strip() or str(root) == "." or not root.is_dir():
            return ""
        found = sorted(root.rglob("*.idw"), key=lambda path: (path.name.lower() != "standard.idw", str(path)))
    except Exception:
        return ""
    return str(found[0]) if found else ""


def cm_point(app, x, y):
    return app.TransientGeometry.CreatePoint2d(float(x), float(y))


def drawing_title_texts(sheet):
    """Every text of the sheet's title block as the sheet shows it (prompted strings filled in), or [] when it has none."""
    block = sheet.TitleBlock
    if block is None:
        return []
    texts = []
    for box in items(block.Definition.Sketch.TextBoxes):
        try:
            texts.append(str(block.GetResultText(box)))
        except Exception:
            continue
    return texts


class DrawingBuilder:
    def __init__(self, app, root, design_id, log=None):
        self.step = '  init  '
        self.app, self.root, self.design_id = app, Path(root), design_id
        self.notes, self.files = [], []
        self.readback = []
        self.section_curves = []
        self.keepouts = []   # sheet rectangles (x0, y0, x1, y1) no dimension text goes in: the section line, its arrows and letters
        self.texts, self.pending_text, self.sheet_extent = [], None, (29.7, 21.0)   # where dimension texts already are on this sheet
        self.properties = {}   # drawing properties the title block reads, set again after the privacy blanking
        self.model_doc = None
        self.doc = None

    def open_model(self, name):
        self.step = 'open model'
        path = self.root / (name + ".ipt")
        if not path.is_file():
            path = self.root / (name + ".iam")
        if not path.is_file():
            raise NotScripted("drawing model unavailable: " + name + " (build it in the same folder first)")
        self.model_doc = self.app.Documents.Open(str(path), False)
        return self.model_doc

    def new_drawing(self):
        self.step = 'new drawing'
        kind = api_const("kDrawingDocumentObject")
        self.doc = typed_object(add_template_document(self.app, kind, False, self.notes, *drawing_template_args(self.app)), "DrawingDocument")
        return self.doc

    def close(self):
        self.step = 'close'
        for doc in (self.doc, self.model_doc):
            if doc is not None:
                try:
                    doc.Close(True)
                except Exception:
                    pass

    # ---- sheets and views ----
    def set_sheet(self, sheet, spec):
        self.step = 'set sheet'
        if spec["size"] is not None:
            sheet.Size = api_const(*SHEET_SIZE_CONSTANTS[spec["size"]])
        if spec["orientation"] is not None:
            sheet.Orientation = api_const("kLandscapePageOrientation" if spec["orientation"] == "landscape" else "kPortraitPageOrientation")

    def add_base(self, sheet, view, position, scale):
        self.step = 'add base'
        orientation = api_const(ORIENTATION_CONSTANTS[view.get("orientation", "Front")])
        style = api_const("kHiddenLineRemovedDrawingViewStyle")
        self.step = 'AddBaseView'
        return sheet.DrawingViews.AddBaseView(self.model_doc, position, scale, orientation, style)

    def add_iso(self, sheet, view, position):
        self.step = 'add iso'
        scale = drawing_scale(view.get("scale", "1:1"))
        self.step = 'AddBaseView'
        return sheet.DrawingViews.AddBaseView(self.model_doc, position, scale, api_const("kIsoTopRightViewOrientation"), api_const("kHiddenLineRemovedDrawingViewStyle"))

    def view_size(self, view):
        self.step = 'view size'
        return float(view.Width), float(view.Height)

    def straight_curves(self, view):
        self.step = 'straight curves'
        """[(model start cm, model end cm, sheet start, sheet end)] for every straight curve of the view (CurveType says which are straight:
        a circle's seam also has vertices)."""
        straight = api_const("kLineSegmentCurve")
        found = []
        for curve in items(view.DrawingCurves):
            try:
                if int(curve.CurveType) != straight:
                    continue
                edge = curve.ModelGeometry
                a, b = edge.StartVertex.Point, edge.StopVertex.Point
                s, e = curve.StartPoint, curve.EndPoint
                found.append(((a.X, a.Y, a.Z), (b.X, b.Y, b.Z), (s.X, s.Y), (e.X, e.Y)))
            except Exception:
                continue
        return found

    def circle_centres(self, view):
        self.step = 'circle centres'
        """[(model center cm, sheet center)] of every whole circle and arc of the view."""
        found = []
        wanted = (api_const("kCircleCurve"), api_const("kCircularArcCurve"))
        for curve in items(view.DrawingCurves):
            try:
                if int(curve.CurveType) not in wanted:
                    continue
                centre, middle = curve.ModelGeometry.Geometry.Center, curve.CenterPoint
                found.append(((centre.X, centre.Y, centre.Z), (middle.X, middle.Y)))
            except Exception:
                continue
        return found

    @staticmethod
    def fit_from_pairs(pairs):
        """{model axis: (sheet axis, factor, offset)} so that sheet = factor * model + offset holds for every (model, sheet) pair, or None."""
        fit = {}
        for sheet_axis in (0, 1):
            for axis in range(3):
                if axis in fit:
                    continue
                values = sorted({round(p[0][axis], 6) for p in pairs})
                if len(values) < 2:
                    continue
                low = next(p for p in pairs if round(p[0][axis], 6) == values[0])
                high = next(p for p in pairs if round(p[0][axis], 6) == values[-1])
                factor = (high[1][sheet_axis] - low[1][sheet_axis]) / (values[-1] - values[0])
                if abs(factor) < 1e-9:
                    continue
                offset = low[1][sheet_axis] - factor * values[0]
                if all(abs(factor * p[0][axis] + offset - p[1][sheet_axis]) < 1e-4 for p in pairs):
                    fit[axis] = (sheet_axis, factor, offset)
                    break
        return fit if sorted(v[0] for v in fit.values()) == [0, 1] else None

    def view_fit(self, view):
        self.step = 'view fit'
        """How the view maps the model onto the sheet, found from its own straight edges: {axis index: (sheet axis 0 or 1, factor, offset)}
        with sheet = factor * model(cm) + offset (cm). Two model axes lie in the sheet plane; the third is the direction the view looks along.
        A curve's start and end need not be in the model edge's order, so the two ways round are tried for a few of the longest edges."""
        segments = self.straight_curves(view)
        def fits(fit):
            def put(point):
                out = [0.0, 0.0]
                for axis, (sheet_axis, factor, offset) in fit.items():
                    out[sheet_axis] = factor * point[axis] + offset
                return out
            for ma, mb, sa, sb in segments:
                pa, pb = put(ma), put(mb)
                straight = abs(pa[0] - sa[0]) + abs(pa[1] - sa[1]) + abs(pb[0] - sb[0]) + abs(pb[1] - sb[1]) < 1e-3
                flipped = abs(pa[0] - sb[0]) + abs(pa[1] - sb[1]) + abs(pb[0] - sa[0]) + abs(pb[1] - sa[1]) < 1e-3
                if not (straight or flipped):
                    return False
            return all(abs(put(m)[0] - s[0]) + abs(put(m)[1] - s[1]) < 1e-3 for m, s in circles)
        circles = self.circle_centres(view)
        if not segments:
            fit = self.fit_from_pairs(circles)   # a disc and its holes: only circles, whose centers give the map
            if fit is not None:
                return fit
        longest = sorted(segments, key=lambda s: -math.dist(s[0], s[1]))[:6]
        for first in longest:
            for second in longest:
                for turn_first in (False, True):
                    for turn_second in (False, True):
                        pairs = []
                        for (ma, mb, sa, sb), turn in ((first, turn_first), (second, turn_second)):
                            pairs += [(ma, sb), (mb, sa)] if turn else [(ma, sa), (mb, sb)]
                        fit = self.fit_from_pairs(pairs)
                        if fit is not None and fits(fit):
                            return fit
        raise RuntimeError("the view's edges do not show a flat projection of the model")

    def circle_only_fits(self, view):
        self.step = 'circle only fits'
        """Candidate maps for a view that shows round edges only, seen edge-on: the circle centers give one model axis; the other sheet axis is
        constant over them and its factor is the view scale up to sign, its model axis one of the axes the centers do not vary along. The
        dimension's read-back decides which candidate is right."""
        pairs = self.circle_centres(view)
        if len(pairs) < 2:
            return []
        scale = float(view.Scale)
        partial = {}
        for sheet_axis in (0, 1):
            for axis in range(3):
                values = sorted({round(p[0][axis], 6) for p in pairs})
                if len(values) < 2 or axis in partial:
                    continue
                low = next(p for p in pairs if round(p[0][axis], 6) == values[0])
                high = next(p for p in pairs if round(p[0][axis], 6) == values[-1])
                factor = (high[1][sheet_axis] - low[1][sheet_axis]) / (values[-1] - values[0])
                offset = low[1][sheet_axis] - factor * values[0]
                if abs(factor) > 1e-9 and all(abs(factor * p[0][axis] + offset - p[1][sheet_axis]) < 1e-4 for p in pairs):
                    partial[axis] = (sheet_axis, factor, offset)
                    break
        if len(partial) != 1:
            return []
        used_sheet = next(iter(partial.values()))[0]
        other = 1 - used_sheet
        constant = pairs[0][1][other]
        if any(abs(p[1][other] - constant) > 1e-4 for p in pairs):
            return []
        candidates = []
        for axis in range(3):
            if axis in partial:
                continue
            for sign in (1, -1):
                fit = dict(partial)
                fit[axis] = (other, sign * scale, constant - sign * scale * pairs[0][0][axis])
                candidates.append(fit)
        return candidates

    def add_section(self, sheet, base, view, position):
        self.step = 'add section'
        fit = self.view_fit(base)
        axis = next((a for a, v in fit.items() if v[0] == 0), None)
        if axis != 0:
            raise RuntimeError("the cut line is at a model x: the base view must show the model's x across the sheet")
        x = fit[0][1] * (float(view["line"]["x"]) / 10) + fit[0][2]   # sheet cm of the model x
        top, bottom = float(base.Center.Y) + float(base.Height) / 2 + 1.0, float(base.Center.Y) - float(base.Height) / 2 - 1.0
        self.keepouts.append((x - 0.9, bottom - 0.4, x + 2.2, top + 0.4))
        self.step = 'Add'
        sketch = base.Sketches.Add()
        sketch.Edit()
        try:
            # A sketch on a view has its own coordinate space (its origin is not the sheet's: measured, a line given in sheet cm came out
            # shifted by the view's center). DrawingSketch.SheetToSketchSpace takes a sheet point to the sketch's own.
            start = sketch.SheetToSketchSpace(cm_point(self.app, x, top))
            end = sketch.SheetToSketchSpace(cm_point(self.app, x, bottom))
            sketch.SketchLines.AddByTwoPoints(start, end)
        finally:
            sketch.ExitEdit()
        label = str(view.get("label", "A-A"))
        self.step = 'AddSectionView'
        made = sheet.DrawingViews.AddSectionView(base, sketch, position, api_const("kHiddenLineRemovedDrawingViewStyle"))
        curves = int(made.DrawingCurves.Count)
        if curves == 0:
            raise RuntimeError("section view " + label + " has no drawing curves: the cut line at model x = " + str(view["line"]["x"]) + " does not cross the part")
        self.section_curves.append(label + " has " + str(curves) + " curves")
        return made

    def layout(self, sheet, spec):
        self.step = 'layout'
        views = spec["views"]
        self.keepouts = []
        width, height = float(sheet.Width), float(sheet.Height)
        gap = 1.5
        base_spec = views[0]
        scale = drawing_scale(base_spec.get("scale", "1:1"))
        base = self.add_base(sheet, base_spec, cm_point(self.app, width * 0.3, height * 0.35), scale)
        self.apply_label(base, base_spec)
        made = [(base_spec, base)]
        bw, bh = self.view_size(base)
        # Keep the view and the room under it (dimension texts, the section line's end) above the title block, which fills the bottom
        # right of the sheet up to 4.6 cm.
        low = 4.6 + 3.5 + bh / 2
        if float(base.Center.Y) < low:
            base.Center = cm_point(self.app, float(base.Center.X), low)
        bx, by = float(base.Center.X), float(base.Center.Y)
        beside, above, last_beside = 0, 0, base
        iso_specs = []
        for view in views[1:]:
            kind = view["type"]
            if kind == "projected":
                vertical = view.get("direction") == "vertical" or view.get("orientation") in ("Top", "Bottom")
                if vertical:
                    position = cm_point(self.app, bx, by + bh / 2 + gap + bh / 2) if above == 0 else cm_point(self.app, bx, by - bh / 2 - gap - bh / 2)
                    above += 1
                else:
                    position = cm_point(self.app, bx + bw / 2 + gap + bw / 2, by)
                    beside += 1
                scale_arg = [drawing_scale(view["scale"])] if view.get("scale") else []
                self.step = 'AddProjectedView'
                child = sheet.DrawingViews.AddProjectedView(base, position, api_const("kHiddenLineRemovedDrawingViewStyle"), *scale_arg)
                self.apply_label(child, view)
                made.append((view, child))
                if not vertical:
                    last_beside = child
            elif kind == "iso":
                iso_specs.append(view)   # placed last, in whatever free spot the other views leave
            elif kind == "section":
                x = float(last_beside.Center.X) + float(last_beside.Width) / 2 + gap + bw / 2 if last_beside is not base else bx + bw + 2 * gap + bw / 2
                made.append((view, self.add_section(sheet, base, view, cm_point(self.app, x, by))))
        for view in iso_specs:
            iso = self.add_iso(sheet, view, cm_point(self.app, width * 0.72, height * 0.7))
            made.append((view, iso))
            self.place_free(iso, [v for spec_view, v in made if v is not iso], width, height)
        return made

    def place_free(self, view, others, width, height):
        self.step = 'place free'
        """Move a view to the first free spot, top right first: not over another view (a section view's label sits above it: 1.2 cm more),
        inside the frame, clear of the title block."""
        w, h = float(view.Width), float(view.Height)
        boxes = []
        for other in others:
            ow, oh, cx, cy = float(other.Width), float(other.Height), float(other.Center.X), float(other.Center.Y)
            boxes.append((cx - ow / 2 - 0.5, cy - oh / 2 - 0.5, cx + ow / 2 + 0.5, cy + oh / 2 + 0.5 + 1.2))
        y = height - 2.0 - h / 2
        while y >= 2.0 + h / 2:
            x = width - 2.0 - w / 2
            while x >= 2.0 + w / 2:
                x0, y0, x1, y1 = x - w / 2, y - h / 2, x + w / 2, y + h / 2
                in_title_block = x1 > width - 18.5 and y0 < 4.6
                if not in_title_block and all(x1 <= a or x0 >= c or y1 <= b or y0 >= d for a, b, c, d in boxes):
                    view.Center = cm_point(self.app, x, y)
                    return
                x -= 1.0
            y -= 1.0
        raise RuntimeError("no free place on the sheet for the isometric view")

    def apply_label(self, view, spec):
        self.step = 'apply label'
        if spec.get("labels"):
            view.ShowLabel = True
            # the label ("VIEW1 ( 1 : 1 )") is printed above the view: no dimension text there
            cx, top = float(view.Center.X), float(view.Center.Y) + float(view.Height) / 2
            self.keepouts.append((cx - 2.6, top - 0.2, cx + 2.6, top + 1.7))

    # ---- dimensions ----
    class Shown:
        """One view with its drawing curves: each straight curve with its model ends (mm) and sheet ends (cm), each circle with its model
        center (mm) and radius; project() puts a model point (mm) on the sheet."""
        def __init__(self, view, fit):
            self.view, self.fit, self.lines, self.circles = view, fit, [], []
            straight, circle, arc = api_const("kLineSegmentCurve"), api_const("kCircleCurve"), api_const("kCircularArcCurve")
            for curve in items(view.DrawingCurves):
                try:
                    edge = curve.ModelGeometry
                    kind = int(curve.CurveType)
                except Exception:
                    continue
                if edge is None:
                    continue
                try:
                    if kind == straight:
                        a, b = edge.StartVertex.Point, edge.StopVertex.Point
                        self.lines.append((curve, [a.X * 10, a.Y * 10, a.Z * 10], [b.X * 10, b.Y * 10, b.Z * 10]))
                    elif kind in (circle, arc):
                        centre = edge.Geometry.Center
                        self.circles.append((curve, [centre.X * 10, centre.Y * 10, centre.Z * 10], float(edge.Geometry.Radius) * 10))
                except Exception:
                    continue

        def project(self, point):
            out = [0.0, 0.0]
            for axis, (sheet_axis, factor, offset) in self.fit.items():
                out[sheet_axis] = factor * point[axis] / 10 + offset
            return out

    def shown_views(self, views):
        self.step = 'shown views'
        result = []
        for view in views:
            try:
                result.append(self.Shown(view, self.view_fit(view)))
            except RuntimeError:
                result += [self.Shown(view, fit) for fit in self.circle_only_fits(view)]
        return result

    @staticmethod
    def same_place(a, b, tolerance=1e-4):
        return abs(a[0] - b[0]) <= tolerance and abs(a[1] - b[1]) <= tolerance

    @staticmethod
    def on_sheet_segment(point, a, b, tolerance=1e-4):
        dx, dy = b[0] - a[0], b[1] - a[1]
        length2 = dx * dx + dy * dy
        if length2 == 0:
            return False
        t = ((point[0] - a[0]) * dx + (point[1] - a[1]) * dy) / length2
        return -1e-6 <= t <= 1 + 1e-6 and math.hypot(a[0] + t * dx - point[0], a[1] + t * dy - point[1]) <= tolerance

    def intents_for(self, sheet, shown, point):
        self.step = 'intents for'
        """Every (curve, GeometryIntent) of that view that a model point means: a circle's center, a straight edge's end, or the edge it lies on."""
        place = shown.project(point)
        found = []
        for curve, centre, radius in shown.circles:
            middle = shown.project(centre)
            if self.same_place(place, middle):
                found.append((curve, sheet.CreateGeometryIntent(curve, api_const("kCenterPointIntent"))))
            elif abs(math.hypot(place[0] - middle[0], place[1] - middle[1]) - radius / 10 * float(shown.view.Scale)) <= 1e-4:
                # a point on the circle itself (the ends of a diameter): the intent is the sheet point on the curve
                found.append((curve, sheet.CreateGeometryIntent(curve, cm_point(self.app, place[0], place[1]))))
        for curve, start, end in shown.lines:
            a, b = curve.StartPoint, curve.EndPoint
            if self.same_place(place, (a.X, a.Y)):
                found.append((curve, sheet.CreateGeometryIntent(curve, api_const("kStartPointIntent"))))
            elif self.same_place(place, (b.X, b.Y)):
                found.append((curve, sheet.CreateGeometryIntent(curve, api_const("kEndPointIntent"))))
            elif self.on_sheet_segment(place, (a.X, a.Y), (b.X, b.Y)):
                found.append((curve, sheet.CreateGeometryIntent(curve)))
        return found

    TEXT_OFFSETS = ((0, 1), (0, -1), (-1, 0), (1, 0), (1, 1), (-1, 1), (1, -1), (-1, -1))
    TEXT_APART = 1.5   # cm between two dimension texts (a text such as 60,00 is about 1 cm wide)

    def text_fits(self, x, y):
        self.step = 'text fits'
        width, height = self.sheet_extent
        in_title_block = x > width - 18.5 and y < 4.6   # the ISO title block sits in the bottom right corner (measured on the A4 sheet)
        in_keepout = any(x0 <= x <= x1 and y0 <= y <= y1 for x0, y0, x1, y1 in self.keepouts)
        return 1.5 <= x <= width - 1.5 and 1.5 <= y <= height - 1.5 and not in_title_block and not in_keepout and \
            all(math.hypot(x - u, y - v) >= self.TEXT_APART for u, v in self.texts)

    def text_point(self, curve, anchor=None, vector=None, view=None):
        self.step = 'text point'
        """Where a dimension's text goes. Beside the view, on the side the measured length runs along (a horizontal length: under or over
        the view, a vertical one: left or right of it), stepped out until it is TEXT_APART from every text already on the sheet and
        inside the frame and clear of the title block; failing that, stepped out from the anchor in every direction.
        keep_text() books the place once the dimension is made."""
        if anchor is None:
            try:
                a, b = curve.StartPoint, curve.EndPoint
                anchor, vector = ((a.X + b.X) / 2, (a.Y + b.Y) / 2), (b.X - a.X, b.Y - a.Y)
            except AttributeError:
                c = curve.CenterPoint
                anchor = (c.X, c.Y)
        candidates = []
        if view is not None and vector is not None:
            half_w, half_h = float(view.Width) / 2, float(view.Height) / 2
            cx, cy = float(view.Center.X), float(view.Center.Y)
            for ring in (1.0, 2.0, 3.0, 4.0):
                for along in (0.0, 1.5, -1.5, 3.0, -3.0):
                    if abs(vector[0]) >= abs(vector[1]):
                        candidates += [(anchor[0] + along, cy - half_h - ring), (anchor[0] + along, cy + half_h + ring)]
                    else:
                        candidates += [(cx - half_w - ring, anchor[1] + along), (cx + half_w + ring, anchor[1] + along)]
        for ring in (1.0, 2.0, 3.0, 4.0):
            candidates += [(anchor[0] + dx * ring, anchor[1] + dy * ring) for dx, dy in self.TEXT_OFFSETS]
        for x, y in candidates:
            if self.text_fits(x, y):
                self.pending_text = (x, y)
                return cm_point(self.app, x, y)
        self.pending_text = (anchor[0] + 0.8, anchor[1] + 0.8)
        return cm_point(self.app, *self.pending_text)

    def keep_text(self):
        self.step = 'keep text'
        if self.pending_text is not None:
            self.texts.append(self.pending_text)
            self.pending_text = None

    def dimension_value_mm(self, dimension):
        self.step = 'dimension value mm'
        return float(dimension.ModelValue) * 10

    def between_dimension(self, sheet, shown_views, dim):
        self.step = 'between dimension'
        p, q = dim["between"]
        want = float(dim["value"])
        errors = []
        for shown in shown_views:
            attempts = []
            pp, qq = shown.project(p), shown.project(q)
            middle = ((pp[0] + qq[0]) / 2, (pp[1] + qq[1]) / 2)
            for curve, start, end in shown.lines:   # both points are the two ends of one straight edge: dimension the edge
                a, b = curve.StartPoint, curve.EndPoint
                ends = ((a.X, a.Y), (b.X, b.Y))
                if (self.same_place(pp, ends[0]) and self.same_place(qq, ends[1])) or (self.same_place(pp, ends[1]) and self.same_place(qq, ends[0])):
                    attempts.append((curve, [sheet.CreateGeometryIntent(curve)], middle, (qq[0] - pp[0], qq[1] - pp[1])))
            for curve, centre, radius in shown.circles:   # the two ends of a diameter: a diameter dimension on the circle
                centre_on_sheet = shown.project(centre)
                reach = radius / 10 * float(shown.view.Scale)
                if self.same_place(middle, centre_on_sheet) and abs(math.dist(pp, qq) - 2 * reach) <= 1e-4 and abs(math.dist(pp, centre_on_sheet) - reach) <= 1e-4:
                    attempts.append((curve, None, centre_on_sheet, (qq[0] - pp[0], qq[1] - pp[1])))
            first, second = self.intents_for(sheet, shown, p), self.intents_for(sheet, shown, q)
            circles = [c for c, centre, radius in shown.circles]
            for curve_p, intent_p in first:
                for curve_q, intent_q in second:
                    if curve_q is not curve_p or any(curve_p is c for c in circles):   # the two ends of a diameter are on one circle
                        attempts.append((curve_p, [intent_p, intent_q], middle, (qq[0] - pp[0], qq[1] - pp[1])))
            for curve, intents, anchor, vector in attempts:
                dimension = None
                try:
                    gen = sheet.DrawingDimensions.GeneralDimensions
                    if intents is None:
                        self.step = 'AddDiameter'
                        dimension = gen.AddDiameter(self.text_point(curve, anchor, vector, shown.view), sheet.CreateGeometryIntent(curve))
                    else:
                        self.step = 'AddLinear'
                        dimension = gen.AddLinear(self.text_point(curve, anchor, vector, shown.view), *intents)
                    read = self.dimension_value_mm(dimension)
                    if abs(read - want) <= 0.01:
                        return dimension, read
                    errors.append("read %.4f" % read)
                except Exception as exc:
                    errors.append(str(exc)[:80])
                if dimension is not None:
                    try:
                        dimension.Delete()
                    except Exception:
                        pass
        seen = "; ".join("%d lines, %d circles" % (len(s.lines), len(s.circles)) for s in shown_views)
        raise RuntimeError("no view shows a linear dimension of %s mm between %s and %s (%s; views hold %s)" % (want, p, q, "; ".join(errors[:3]) or "no view has an edge or circle at both points", seen or "no flat view"))

    def free_dimension(self, sheet, shown_views, dim):
        self.step = 'free dimension'
        """A dimension given by its value only (no points): the straight edge or circle of the first view that has that size."""
        if not shown_views:
            raise RuntimeError("the first view shows no projection to dimension")
        shown = shown_views[0]
        value = float(dim.get("value", 0))
        gen = sheet.DrawingDimensions.GeneralDimensions
        if dim["type"] == "radius":
            for curve, centre, radius in shown.circles:
                if abs(radius - value) < 0.01:
                    self.step = 'AddRadius'
                    dimension = gen.AddRadius(self.text_point(curve), sheet.CreateGeometryIntent(curve))
                    return dimension, float(dimension.ModelValue) * 10
            raise RuntimeError("no circle of radius %s mm in the first view" % value)
        if dim["type"] == "angle":
            lines = []
            for a, b in dim["edges"]:
                found = None
                for curve, start, end in shown.lines:
                    if (self.near2(start, a) and self.near2(end, b)) or (self.near2(start, b) and self.near2(end, a)):
                        found = curve
                        break
                if found is None:
                    raise RuntimeError("no edge of the first view runs between %s and %s" % (a, b))
                lines.append(found)
            (a1, b1), (a2, b2) = dim["edges"]
            expected = float(dim["value"]) if "value" in dim else self.angle_between(a1, b1, a2, b2)
            for opposite in (False, True):
                self.step = 'AddAngular'
                dimension = gen.AddAngular(self.text_point(lines[0]), sheet.CreateGeometryIntent(lines[0]), sheet.CreateGeometryIntent(lines[1]),
                                           COM_MISSING, COM_MISSING, COM_MISSING, opposite)
                read = math.degrees(float(dimension.ModelValue))
                if abs(read - expected) <= 0.01:
                    return dimension, read
                dimension.Delete()   # the other angle of the same two lines: ask for the opposite one
            raise RuntimeError("angle dimension reads %.4f or its supplement, the recipe's two edges make %.4f degrees" % (read, expected))
        for curve, start, end in shown.lines:
            if abs(math.dist(start, end) - value) > 0.01:
                continue
            a, b = curve.StartPoint, curve.EndPoint
            if dim["type"] == "linear" and abs(a.Y - b.Y) < 1e-6:
                kind = api_const("kHorizontalDimensionType")
            elif dim["type"] == "linear" and abs(a.X - b.X) < 1e-6:
                kind = api_const("kVerticalDimensionType")
            else:
                kind = api_const("kAlignedDimensionType")
            self.step = 'AddLinear'
            dimension = gen.AddLinear(self.text_point(curve, view=shown.view), sheet.CreateGeometryIntent(curve), COM_MISSING, kind)
            return dimension, self.dimension_value_mm(dimension)
        raise RuntimeError("no straight edge of %s mm in the first view" % value)

    @staticmethod
    def angle_between(a1, b1, a2, b2):
        """The angle the two edges make where they meet (degrees); the acute angle between their lines when they share no end."""
        for first, far1 in ((a1, b1), (b1, a1)):
            for second, far2 in ((a2, b2), (b2, a2)):
                if abs(first[0] - second[0]) < 1e-6 and abs(first[1] - second[1]) < 1e-6:
                    v1, v2 = (far1[0] - first[0], far1[1] - first[1]), (far2[0] - first[0], far2[1] - first[1])
                    return math.degrees(math.acos((v1[0] * v2[0] + v1[1] * v2[1]) / (math.hypot(*v1) * math.hypot(*v2))))
        turn = abs(math.degrees(math.atan2(b1[1] - a1[1], b1[0] - a1[0]) - math.atan2(b2[1] - a2[1], b2[0] - a2[0]))) % 180
        return min(turn, 180 - turn)

    @staticmethod
    def near2(model_point, xy, tolerance=0.01):
        """A model point (mm) is the sheet-recipe's [x, y] point: the model x and y match, whatever z."""
        return abs(model_point[0] - xy[0]) <= tolerance and abs(model_point[1] - xy[1]) <= tolerance

    def dimensions(self, sheet, made, spec):
        self.step = 'dimensions'
        shown_views = self.shown_views([view for view_spec, view in made if view_spec["type"] in ("base", "projected")])
        self.texts, self.sheet_extent = [], (float(sheet.Width), float(sheet.Height))
        for dim in spec["dimensions"]:
            if "between" in dim:
                dimension, read = self.between_dimension(sheet, shown_views, dim)
            else:
                dimension, read = self.free_dimension(sheet, shown_views, dim)
            self.keep_text()
            if "value" in dim and read is not None and abs(read - float(dim["value"])) > 0.01:
                raise RuntimeError("dimension reads %.4f, the recipe says %s" % (read, dim["value"]))
            self.readback.append("%g deg" % round(math.degrees(float(dimension.ModelValue)), 4) if dim["type"] == "angle" else "%g" % round(read, 4))

    # ---- title block ----
    def apply_properties(self):
        self.step = 'apply properties'
        for (group, name), value in self.properties.items():
            self.doc.PropertySets.Item(group).Item(name).Value = value

    def prompt_values(self, definition, block):
        self.step = 'prompt values'
        """One string per prompted text box of the title block definition, in the definition's order: the recipe's title and designer
        where the prompt asks for them, empty otherwise."""
        prompts = []
        for box in items(definition.Sketch.TextBoxes):
            text = str(getattr(box, "FormattedText", "") or "")
            if "<Prompt>" in text:
                label = re.sub(r"<[^>]+>", "", text).lower()
                if block and ("title" in label or ("name" in label and "design" not in label)):
                    prompts.append(block["title"])
                elif block and ("design" in label or "draw" in label or "author" in label):
                    prompts.append(block.get("designer", ""))
                else:
                    prompts.append("")
        return prompts

    def title_block(self, sheet, block):
        self.step = 'title block'
        if block == "default":
            if sheet.TitleBlock is None:
                # A sheet added to the drawing has no title block of its own: give it the one the template's first sheet carries.
                first = self.doc.Sheets.Item(1).TitleBlock
                definition = first.Definition if first is not None else self.doc.TitleBlockDefinitions.Item(1)
                sheet.AddTitleBlock(definition, COM_MISSING, self.prompt_values(definition, {}))
                self.notes.append("title block: the template's, added to sheet " + str(sheet.Name))
            else:
                self.notes.append("title block: the template's own, unchanged")
            if sheet.TitleBlock is None:
                raise RuntimeError("the sheet has no title block")
            return
        current = sheet.TitleBlock
        definition = current.Definition if current is not None else self.doc.TitleBlockDefinitions.Item(1)
        prompts = self.prompt_values(definition, block)
        if prompts:
            sheet.AddTitleBlock(definition, COM_MISSING, prompts)
        texts = drawing_title_texts(sheet)
        wanted = [block["title"]] + ([block["designer"]] if block.get("designer") else [])
        if not all(any(w in t for t in texts) for w in wanted):
            self.properties = {("Inventor Summary Information", "Title"): block["title"]}
            if block.get("designer"):
                self.properties[("Design Tracking Properties", "Designer")] = block["designer"]
            self.apply_properties()
            self.doc.Update()
            texts = drawing_title_texts(sheet)
            self.notes.append("title block text comes from the drawing's properties (the template's block has no prompted fields)")
        for w in wanted:
            if not any(w in t for t in texts):
                raise RuntimeError("title block does not show " + repr(w))
        self.readback_title = wanted

    # ---- the whole drawing ----
    @inventor_operation
    def build(self, op, root):
        self.step = 'build'
        self.open_model(op["model"])
        self.new_drawing()
        specs = drawing_sheets(op)
        for number, spec in enumerate(specs, 1):
            if number == 1:
                sheet = self.doc.ActiveSheet
                self.set_sheet(sheet, spec)
            else:
                size = api_const(*SHEET_SIZE_CONSTANTS[spec["size"]]) if spec["size"] else api_const("kA4DrawingSheetSize")
                orientation = api_const("kLandscapePageOrientation" if spec["orientation"] != "portrait" else "kPortraitPageOrientation")
                self.step = 'Add'
                sheet = self.doc.Sheets.Add(size, orientation)
            made = self.layout(sheet, spec)
            self.dimensions(sheet, made, spec)
            self.title_block(sheet, op.get("title_block", "default"))
            self.check_views(made, spec)
        return self

    def check_views(self, made, spec):
        self.step = 'check views'
        for view_spec, view in made:
            want = drawing_scale(view_spec["scale"]) if view_spec.get("scale") else None
            if want is not None and abs(float(view.Scale) - want) > 1e-6:
                raise RuntimeError("a view reads scale %s, the recipe says %s" % (view.Scale, view_spec["scale"]))

    # ---- files ----
    def export_pdf(self, target):
        self.step = 'export pdf'
        try:
            addin = self.app.ApplicationAddIns.ItemById(PDF_TRANSLATOR_ID)
            translator = typed_object(addin, "TranslatorAddIn") if addin is not None else None
        except Exception:
            translator = None
        if translator is None:
            raise RuntimeError("PDF translator add-in not available")
        context = self.app.TransientObjects.CreateTranslationContext()
        context.Type = api_const("kFileBrowseIOMechanism")
        options = self.app.TransientObjects.CreateNameValueMap()
        if translator.HasSaveCopyAsOptions(self.doc, context, options):
            set_option(options, "All_Color_AS_Black", 0)
            set_option(options, "Remove_Line_Weights", 0)
            set_option(options, "Vector_Resolution", 400)
            set_option(options, "Sheet_Range", api_const("kPrintAllSheets"))
        medium = self.app.TransientObjects.CreateDataMedium()
        medium.FileName = str(target)
        translator.SaveCopyAs(self.doc, context, options, medium)

    def save(self, root):
        self.step = 'save'
        blank_properties(self.doc)
        self.apply_properties()
        names = []
        idw = self.design_id + ".idw"
        self.doc.SaveAs(str(root / idw), False)
        names.append(idw)
        pdf = self.design_id + ".pdf"
        self.export_pdf(root / pdf)
        names.append(pdf)
        dwg = self.design_id + ".dwg"
        self.doc.SaveAsInventorDWG(str(root / dwg), True)
        names.append(dwg)
        self.notes.append(DXF_NOTE)
        self.files = names
        return names


def path_forms(root):
    """[(byte string, wide)]: the output folder as a saved file could carry it, ASCII and UTF-16, with either slash."""
    texts = {str(root), str(Path(root).resolve())}
    found = []
    for form in {variant for text in texts for variant in (text, text.replace("\\", "/"), text.replace("/", "\\"))}:
        if len(form) <= 3:
            continue
        for wide, encoding in ((False, "ascii"), (True, "utf-16-le")):
            try:
                found.append((form.encode(encoding), wide))
            except UnicodeEncodeError:
                continue
    return found


def blank_saved_paths(path, root):
    """A saved drawing stores the absolute path of its model and of itself (UTF-16, in the document's streams). The output folder is
    the volunteer's own (C:\\Users\\<name>\\...), and the file goes to Dutchy. Each occurrence is overwritten with a neutral path
    of the same length, so no length field or stream offset changes; the model is found again next to the drawing by its file name."""
    data = path.read_bytes()
    changed = data
    for needle, wide in path_forms(root):
        count = len(needle) // 2 if wide else len(needle)
        replacement = ("C:\\" + "_" * (count - 3)).encode("utf-16-le" if wide else "ascii")
        changed = re.sub(re.escape(needle), lambda match: replacement, changed, flags=re.IGNORECASE)
    if changed != data:
        path.write_bytes(changed)


def saved_path_leaks(path, root):
    """What of this machine's paths a saved file still holds: the output folder, or a profile folder other than Public; '' when clean."""
    data = path.read_bytes()
    for needle, wide in path_forms(root):
        if re.search(re.escape(needle), data, flags=re.IGNORECASE):
            return "the output folder"
    for wide, encoding in ((False, "ascii"), (True, "utf-16-le")):
        for match in re.finditer(re.escape(":\\Users\\".encode(encoding)), data, flags=re.IGNORECASE):
            name = data[match.end():match.end() + 24].decode(encoding, "ignore").lower()
            if not name.startswith("public"):
                return "a user profile folder"
    return ""


def build_drawing(app, design, root):
    """Build the drawing recipe: returns (files, notes). The model recipe's file must already be in the folder."""
    op = next(o for o in design["ops"] if o["type"] == "drawing")
    if len(design["ops"]) != 1:
        raise NotScripted("drawing recipe holds one drawing op")
    builder = DrawingBuilder(app, root, design["id"])
    try:
        builder.build(op, root)
        names = builder.save(Path(root))
    except NotScripted:
        raise
    except Exception as exc:
        if FALLBACK_NOTE in builder.notes:
            args = getattr(exc, "args", ())
            code = ("0x%08X" % (args[0] & 0xFFFFFFFF)) if args and isinstance(args[0], int) else (str(exc).strip()[:120] or type(exc).__name__)
            raise RuntimeError("drawing not built: no usable metric drawing template (%s)" % code) from exc
        raise
    finally:
        builder.close()
    for name in names:
        if name.endswith((".idw", ".dwg")):
            blank_saved_paths(Path(root) / name, root)
            leaked = saved_path_leaks(Path(root) / name, root)
            if leaked:
                raise RuntimeError(name + " carries a path from this machine (" + leaked + "): not shipped")
    builder.notes += ["section " + text for text in builder.section_curves]
    if builder.readback:
        builder.notes.append("dimensions read back (mm): " + ", ".join(builder.readback))
    return names, builder.notes


# --- Privacy: nothing of this machine's user profile goes into the zip ---
# The files go to Dutchy. A CAD file can carry the absolute path of the folder it was saved in (C:\\Users\\<name>\\...), sometimes
# inside a compressed stream. The default output folder is C:\\Users\\Public\\FixtureOut, a folder in the profile or OneDrive is refused,
# and every file a recipe keeps is scanned (raw bytes and zlib/gzip streams inside it, ASCII and UTF-16) before the row counts: a hit
# fails the row and its files are deleted. Counts only: the matched text is never printed or logged.
PUBLIC_OUTPUT = "C:\\Users\\Public\\FixtureOut"
PRIVACY_ENV = None   # tests give the environment to read (USERPROFILE, USERNAME); None reads the real one
SEPARATORS = rb"[\\/]"
# C:\Users\<anything>, not C:\Users\Public: also an 8.3 short name (JOSEPE~1) and a path that ends a sentence
# \Users\<name>\ with or without a drive letter, either slash; the shared profiles (Public, Default, All Users, Shared) are exempt
GENERIC_PROFILE = re.compile(rb"(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!(?:public|default|all users|shared)(?![A-Za-z0-9_~$.-]))[^\\/\s\"'<>|*?:\x00]", re.IGNORECASE)
SHARED_PROFILE = r"(?!(?:public|default|all users|shared)(?![A-Za-z0-9_~$.-]))"
PATH_CHARS = r"[^\\/\r\n\"'<>|*?:\x00]"
# the whole path tail after a folder: inner parts may hold spaces and brackets (Dropbox (Acme Corp)), the last part stops at a space
PATH_TAIL = r"(?:[\\/]" + PATH_CHARS + r"*(?=[\\/]))*(?:[\\/][^\\/\s\"'<>|*?:\x00]*)?"
# C:\Users\<name>: a name with a space (John Smith) when a separator follows it, else a name up to the next space; then the tail
PROFILE_TEXT = re.compile(r"(?:[A-Za-z]:)?[\\/]+Users[\\/]+" + SHARED_PROFILE + r"(?P<name>" + PATH_CHARS + r"+(?=[\\/])|[^\\/\s\"'<>|*?:\x00]+)(?P<tail>" + PATH_TAIL + r")", re.IGNORECASE)
UNC_TEXT = re.compile(r"\\\\[^\\/\s\"'<>|*?:\x00]+[\\/][^\\/\s\"'<>|*?:\x00]+")   # \\server\share
ONEDRIVE = re.compile(rb"OneDrive", re.IGNORECASE)
# a user name that is also an ordinary path part or word cannot be told from it: only the profile path is looked for then
COMMON_NAMES = {"public", "default", "system", "administrator", "admin", "user", "users", "guest", "test", "temp", "tmp", "owner", "home",
                "data", "work", "docs", "documents", "desktop", "downloads", "windows", "program", "files", "appdata", "local", "roaming",
                "autodesk", "inventor", "templates", "metric", "english", "fixture", "fixtures", "output", "results", "build", "builder"}


def redirected_documents(env):
    """The Documents folder when it is not under the profile (folder redirection): from the environment key FIXTURE_DOCUMENTS (tests) or,
    on Windows with the real environment, from the shell."""
    value = str(env.get("FIXTURE_DOCUMENTS", "")).strip()
    if value or env is not os.environ or sys.platform != "win32":
        return value
    try:
        import ctypes
        buffer = ctypes.create_unicode_buffer(1024)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buffer) == 0:   # CSIDL_PERSONAL
            return buffer.value
    except Exception:
        pass
    return ""


def profile_terms(env=None):
    """([paths], [names], [words]) of this machine from the Windows environment.
    paths: the profile, a network home, every OneDrive root, a redirected Documents folder.
    names (looked for as a path part): the user name, the profile folder's leaf (often not the user name: jsmith.ACME), the domain.
    words (looked for as a whole word): the computer name and the logon server."""
    env = (PRIVACY_ENV if PRIVACY_ENV is not None else os.environ) if env is None else env
    paths = []
    for value in [env.get(key, "") for key in ("USERPROFILE", "HOMESHARE", "OneDrive", "OneDriveConsumer", "OneDriveCommercial")] + [redirected_documents(env)]:
        value = str(value).strip().rstrip("\\/")
        if len(value) > 3 and value not in paths:
            paths.append(value)
    def guarded(value):
        value = str(value).strip().strip("\\/")
        return value if len(value) >= 3 and value.lower() not in COMMON_NAMES else ""
    names = []
    profile = str(env.get("USERPROFILE", "")).strip().rstrip("\\/").replace("/", "\\")
    for candidate in (env.get("USERNAME", ""), profile.rsplit("\\", 1)[-1] if "\\" in profile else "", env.get("USERDOMAIN", "")):
        value = guarded(candidate)
        if value and value.lower() not in [n.lower() for n in names]:
            names.append(value)
    words = []
    for candidate in (env.get("COMPUTERNAME", ""), str(env.get("LOGONSERVER", "")).lstrip("\\/")):
        value = guarded(candidate)
        if len(value) >= 4 and value.lower() not in [w.lower() for w in words + names]:
            words.append(value)
    return paths, names, words


def refuse_private_output(output, env=None):
    """The output folder must not be inside the user profile, OneDrive or a redirected Documents folder, nor have the user name, the profile
    leaf, the domain or the computer name as a path part: a clear refusal."""
    paths, names, words = profile_terms(env)
    text = str(output).replace("/", "\\").lower()
    inside = any(text == path.replace("/", "\\").lower() or text.startswith(path.replace("/", "\\").lower() + "\\") for path in paths)
    named = any(("\\" + name.lower() + "\\") in (text + "\\") for name in names + words)
    foreign = bool(PROFILE_TEXT.search(text + "\\"))
    if inside or named or foreign or "onedrive" in text:
        raise ValueError("The output folder is in your user profile or OneDrive, so the files would carry your name inside them. "
                         "Use " + PUBLIC_OUTPUT + " (or another folder outside your profile and OneDrive).")


def zlib_streams(data, limit=1 << 22, most=300000, state=None):
    """The inflated bytes of every zlib stream (header 78 01/5E/9C/DA) and gzip member (1F 8B) inside a file. Only offsets that can start
    one are tried, an offset inside a stream already read is skipped, and at most `most` candidates are tried, so a 50 MB file is not
    slow. Raw deflate without a header is not looked for: every offset would have to be tried."""
    tried, skip_to = 0, 0
    for match in re.finditer(rb"\x78[\x01\x5e\x9c\xda]|\x1f\x8b", data):
        start = match.start()
        if start < skip_to:
            continue
        if tried >= most:   # that many candidates that were not a stream: the rest of the file was not looked at, and that counts as a hit
            if state is not None:
                state["capped"] = True
            return
        try:
            inflater = zlib.decompressobj(15 if data[start] == 0x78 else 31)
            window = memoryview(data)[start:start + limit]   # a view, not a copy: a copy of 4 MB per candidate is the slow part
            out = inflater.decompress(window, 1 << 23)
            used = len(window) - len(inflater.unused_data)
        except Exception:
            tried += 1
            continue
        if len(out) >= 16:
            if len(out) >= 1024:   # skip past only a real stream: a tiny chance one must not hide a stream right behind it
                skip_to = start + max(used, 1)
            yield out
        else:
            tried += 1


def text_variants(text):
    """The text, lower, upper and as written: a regex on bytes only folds ASCII case, so the other cases are spelled out."""
    return {text, text.lower(), text.upper(), text.title()}


def spelled(value, encoding):
    """The value as bytes in that encoding, regex-escaped; None when the encoding cannot write it."""
    try:
        return re.escape(value.encode(encoding))
    except UnicodeEncodeError:
        return None


PRIVACY_ENCODINGS = ("latin-1", "utf-8", "utf-16-le")


def privacy_patterns(paths, names, words=()):
    """Patterns for the bytes as they are. A path or a name is built from the str and matched as latin-1, UTF-8 and UTF-16-LE bytes, so a
    Cyrillic or accented user name is found too (the UTF-16 form at either alignment: a regex on bytes finds it wherever it sits)."""
    patterns = [GENERIC_PROFILE, ONEDRIVE]
    for path in paths:
        for form in {path, path.replace("\\", "/"), path.replace("/", "\\")}:
            for variant in text_variants(form):
                for encoding in PRIVACY_ENCODINGS:
                    body = spelled(variant, encoding)
                    if body:
                        patterns.append(re.compile(body))
    for name in names:
        for variant in text_variants(name):
            for encoding in PRIVACY_ENCODINGS:
                body, back, forward = spelled(variant, encoding), spelled("\\", encoding), spelled("/", encoding)
                if body and back and forward:
                    separator = b"(?:" + back + b"|" + forward + b")"
                    patterns.append(re.compile(separator + body + separator))
    for word in words:   # a computer name or logon server: a whole word, wherever it stands
        for variant in text_variants(word):
            for encoding in PRIVACY_ENCODINGS:
                body = spelled(variant, encoding)
                if body:
                    patterns.append(re.compile(b"(?<![A-Za-z0-9])" + body + b"(?![A-Za-z0-9])"))
    return patterns


def privacy_words(paths, names, words=()):
    """The plain words (every spelling, every encoding) a file must hold for any pattern to match."""
    found = {b"users", b"onedrive", "users".encode("utf-16-le"), "onedrive".encode("utf-16-le")}
    for term in list(paths) + list(names) + list(words):
        for variant in text_variants(term):
            for encoding in PRIVACY_ENCODINGS:
                try:
                    found.add(variant.encode(encoding))
                except UnicodeEncodeError:
                    pass
    return found


def privacy_hits_in(data, paths, names, words=()):
    """How many times the profile path, the user name (or profile leaf, domain) as a path part, the computer name as a word, a foreign
    C:\\Users\\<name> or OneDrive appear in the bytes (counts only): in the bytes as they are (also a UTF-8 or UTF-16 spelling, at either
    alignment) and read as UTF-16 text. The busiest reading counts."""
    # nearly every file holds none of the words the patterns need: look for the plain words first and stop there
    lowered = data.lower()
    if not any(word in lowered or word in data for word in privacy_words(paths, names, words)):
        return 0
    patterns = privacy_patterns(paths, names, words)
    best = sum(len(pattern.findall(data)) for pattern in patterns)
    for raw in (data, data[1:]):
        wide = raw.decode("utf-16-le", "ignore").encode("latin-1", "ignore")
        best = max(best, sum(len(pattern.findall(wide)) for pattern in patterns))
    return best


def privacy_hits(path, env=None, stream_cap=300000):
    paths, names, words = profile_terms(env)
    data = Path(path).read_bytes()
    total = privacy_hits_in(data, paths, names, words)
    state = {}
    for stream in zlib_streams(data, most=stream_cap, state=state):
        total += privacy_hits_in(stream, paths, names, words)
    if state.get("capped"):
        total += 1   # fail closed: streams past the cap were never inflated
    if zipfile.is_zipfile(path):   # members of an archive (an .iam or .idw is not one, but a kept zip would be)
        with zipfile.ZipFile(path) as archive:
            for member in archive.namelist():
                try:
                    body = archive.read(member)
                except Exception:
                    total += 1   # a member that cannot be read counts as a hit
                    continue
                total += privacy_hits_in(body, paths, names, words)
                for stream in zlib_streams(body):
                    total += privacy_hits_in(stream, paths, names, words)
    return total


def scrub_text(text, env=None):
    """The profile path (and a network home, OneDrive roots, a redirected Documents folder) with the WHOLE path after it becomes
    %USERPROFILE%\\<path>, any other C:\\Users\\<name> too (a name with a space, an 8.3 name, a path that ends a sentence), \\\\server\\share
    becomes %UNC%, the user name, profile leaf and domain as a path part become %USERNAME%, the computer name %COMPUTERNAME%."""
    paths, names, words = profile_terms(env)
    def shortened(tail, marker):
        kept = tail.rstrip(".,;!)]}") if tail else ""
        return marker + ("\\<path>" if kept else "") + tail[len(kept):]
    text = UNC_TEXT.sub("%UNC%", text)
    for profile in sorted(paths, key=len, reverse=True):
        for form in {profile, profile.replace("\\", "/"), profile.replace("/", "\\"), profile.replace("\\", "\\\\")}:
            text = re.sub(re.escape(form) + r"(?P<tail>" + PATH_TAIL + r")", lambda match: shortened(match.group("tail"), "%USERPROFILE%"), text, flags=re.IGNORECASE)
    def foreign(match):
        # no tail: the name itself may carry the sentence's last punctuation
        tail, name = match.group("tail"), match.group("name")
        if tail:
            return shortened(tail, "%USERPROFILE%")
        kept = name.rstrip(".,;!)]}")
        return "%USERPROFILE%" + name[len(kept):]
    text = PROFILE_TEXT.sub(foreign, text)
    for name in names:
        text = re.sub(r"(?P<lead>[\\/])" + re.escape(name) + r"(?P<tail>(?=[\\/])" + PATH_TAIL + r")", lambda match: match.group("lead") + shortened(match.group("tail"), "%USERNAME%"), text, flags=re.IGNORECASE)
    for word in words:
        text = re.sub(r"(?<![A-Za-z0-9])" + re.escape(word) + r"(?![A-Za-z0-9])", lambda match: "%COMPUTERNAME%", text, flags=re.IGNORECASE)
    return text


def redact_profile(path, env=None):
    """In a log, JSON or text file: scrub_text."""
    Path(path).write_text(scrub_text(Path(path).read_text(encoding="utf-8", errors="replace"), env), encoding="utf-8")


def remove_file(path):
    """Fail closed: the file does not stay with its content. Unlink (three tries), and if it cannot be removed, truncate it."""
    for attempt in range(3):
        try:
            Path(path).unlink()
            return True
        except FileNotFoundError:
            return True
        except Exception:
            time.sleep(0.2 * (attempt + 1))
    try:
        with open(path, "wb"):
            pass
    except Exception:
        pass
    return not Path(path).exists() or Path(path).stat().st_size == 0


def file_leaks(path, env=None):
    """Hits in a file; a file that cannot be read or scanned counts as a hit (fail closed)."""
    try:
        return privacy_hits(path, env)
    except Exception:
        return 1


def privacy_check_row(root, row):
    """Scan every file the row keeps; a hit (or a file that cannot be scanned) fails the row and removes all its files. The whole list is
    always gone through. Returns the row."""
    if row["status"] != "ok":
        return row
    bad, hits = None, 0
    for name in row["files"]:
        target = Path(root) / name
        if not target.is_file():
            continue
        found = file_leaks(target)
        if found and bad is None:
            bad, hits = name, found
    if bad is not None:
        for kept in row["files"]:
            remove_file(Path(root) / kept)
        row.update(status="failed", files=[], error=bad + " carries the profile path or user name of this machine (" + str(hits) + " hits): its files were removed, not shipped")
    return row


TEXT_SUFFIXES = (".json", ".log", ".txt", ".csv", ".md", ".ini")


def sweep_output(root, rows):
    """Last look before the zip: EVERY file under the output folder (not only those the rows list; the zip itself excepted) is scrubbed if
    it is text and byte-scanned. A file with a hit is removed, and a row that listed it fails. Returns the files that could neither be
    removed nor emptied (a list; empty when all is clean)."""
    stuck = []
    names = {}
    for row in rows:
        for name in row.get("files", []):
            names[str(Path(name))] = row
    for target in sorted(Path(root).rglob("*")):
        try:
            if not target.is_file() or target.suffix.lower() == ".zip":
                continue
        except OSError:
            continue
        relative = str(target.relative_to(root))
        if target.suffix.lower() in TEXT_SUFFIXES:
            try:
                redact_profile(target)
            except Exception:
                pass
        if file_leaks(target):
            if not remove_file(target):
                stuck.append(relative)
            row = names.get(relative)
            if row is not None and row.get("status") == "ok":
                for kept in row["files"]:
                    if not remove_file(Path(root) / kept):
                        stuck.append(kept)
                row.update(status="failed", files=[], error=relative + " carries the profile path or user name of this machine: its files were removed, not shipped")
    return stuck


def run(app, output, designs=None):
    """Run every recipe (or the FIXTURE_RECIPES subset) with Inventor's own dialogs switched off (SilentOperation), then put the old value back."""
    previous = None
    changed = False
    old_user, user_changed = None, False
    try:
        if int(app.SoftwareVersion.Major) >= 20:  # older versions are refused without touching Inventor
            previous = app.SilentOperation
            app.SilentOperation = True
            changed = True
    except Exception:
        pass
    try:
        # Inventor writes its user name into every file it saves (Last Saved By): the neutral name for the run, the old one back after
        if int(app.SoftwareVersion.Major) >= 20:
            old_user = app.GeneralOptions.UserName
            app.GeneralOptions.UserName = NEUTRAL_AUTHOR
            user_changed = True
    except Exception:
        pass
    try:
        return run_recipes(app, output, designs)
    finally:
        if user_changed:
            try:
                app.GeneralOptions.UserName = old_user
            except Exception:
                pass
        if changed:
            try:
                app.SilentOperation = previous
            except Exception:
                pass


def finish_message(rows, zip_path, part=None, stopped=""):
    """The outcome and the next step, in plain words. The last line is always the full path of the file to attach."""
    def count(status):
        return sum(1 for row in rows if row["status"] == status)
    lines = ["%d recipe%s: %d built, %d failed, %d not scripted (details in run.log)."
             % (len(rows), "" if len(rows) == 1 else "s", count("ok"), count("failed"), count("not_scripted"))]
    skipped = [row["id"] for row in rows if row.get("skipped")]
    if skipped:
        lines.append("Skipped, over the %d second budget of one recipe: %s." % (RECIPE_SECONDS, ", ".join(skipped)))
    if stopped:
        lines.append(stopped)
    if part:
        lines.append("Part %d of %d is done." % (part["k"], part["n"]) + (" Attach the file below, then run this builder again for part %d." % part["next"] if part["next"] else " That was the last part."))
    lines.append("Attach this file in the DM:")
    lines.append(str(zip_path))
    return "\n".join(lines)


def unattended(shared=False):
    """No person is watching: FIXTURE_UNATTENDED=1, a shared-folder batch, or output that is not a console."""
    if os.environ.get("FIXTURE_UNATTENDED", "").strip() == "1" or shared:
        return True
    try:
        return not sys.stdout.isatty()
    except Exception:
        return True


def reveal_file(path):
    """Select the file in Explorer. Never raises, never waits."""
    try:
        import subprocess
        subprocess.Popen(["explorer", "/select," + str(path)])
    except Exception:
        pass


def finish_cleanup(state):
    """Whatever ended the run (it finished, an error, Ctrl+C): every file in the output folder gets its last look. If anything cannot be
    cleaned the console says so; a run that stopped early has no zip."""
    root = state.get("root")
    if root is None:
        return
    interrupted = sys.exc_info()[0] is not None
    stuck = []
    if not state.get("swept"):
        for text_file in ("results.json", "run.log"):
            if (root / text_file).is_file():
                try:
                    redact_profile(root / text_file)
                except Exception:
                    pass
        try:
            stuck = sweep_output(root, state.get("rows", []))
        except Exception:
            stuck = ["(the sweep itself failed)"]
    stuck = stuck or state.get("stuck", [])
    if stuck:
        print("Some files of this run carry your user profile and could not be removed: delete this folder, do not send it: " + scrub_text(str(root)))
    elif interrupted:
        print("This run stopped before it finished. The folder was cleaned but holds no zip: do not send it.")


def rpc_disconnected(exc):
    """Recognize signed or unsigned HRESULTs, including a COM exception's nested details."""
    codes = {0x800706BA, 0x800706BE}
    def contains(value):
        if isinstance(value, int):
            return value & 0xFFFFFFFF in codes
        if isinstance(value, (tuple, list)):
            return any(contains(item) for item in value)
        return False
    return (contains(getattr(exc, "hresult", None)) or contains(exc.args)
            or (exc.__cause__ is not None and rpc_disconnected(exc.__cause__)))


def start_inventor():
    """Use the same COM activation and visibility policy initially and after a disconnect."""
    import win32com.client
    started_here = False
    try:
        application = win32com.client.GetActiveObject("Inventor.Application")
    except Exception:
        application = win32com.client.Dispatch("Inventor.Application")
        started_here = True
    application = win32com.client.gencache.EnsureDispatch(application)
    if started_here:
        application.Visible = not unattended(shared_folder_from_env())
    return application


def run_recipes(app, output, designs=None, only=None, shared=None):
    state = {"root": None, "rows": [], "swept": False, "stuck": []}
    try:
        return run_recipes_inner(app, output, designs, only, shared, state)
    finally:
        finish_cleanup(state)


def run_recipes_inner(app, output, designs, only, shared, state):
    WRITTEN_THIS_RUN.clear()
    TEMPLATES.clear()
    refuse_private_output(output)
    only = recipe_filter_from_env() if only is None else only
    shared = shared_folder_from_env() if shared is None else shared
    selected = select_designs(DESIGNS if designs is None else designs, only)
    version = str(app.SoftwareVersion.DisplayVersion)
    build = str(app.SoftwareVersion.BuildIdentifier)
    major = int(app.SoftwareVersion.Major)
    folder_name = "Inventor-" + safe_token(version) + "-" + safe_token(build)
    part = None
    size = part_size_from_env()
    if size and shared:
        raise PreflightStop("FIXTURE_PART_SIZE (run in parts) and FIXTURE_SHARED_FOLDER cannot be used together: use one of them.")
    if size:
        part = plan_part(output, selected, size, part_number_from_env())
        selected = select_designs(selected, part["ids"])   # a drawing's model comes along into the same part
        folder_name += "-part-%d-of-%d" % (part["k"], part["n"])
    live = [design for design in selected if will_run(design, major)]
    if live:
        preflight(app, output, live)   # once, before recipe 1: output folder, add-ins, templates
    if shared:
        root = Path(output)
        root.mkdir(parents=True, exist_ok=True)
    else:
        root = new_output_folder(output, SCRIPT_NAME + "-Inventor-" + BUILDER_VERSION + ("-part-%d-of-%d" % (part["k"], part["n"]) if part else ""))
    state["root"] = root
    log_path = root / "run.log"
    if not (shared and log_path.is_file()):
        log_path.write_text(str(root) + "\n", encoding="utf-8")  # first line: the full output folder
    prior = load_prior_results(root) if shared else []
    built = {row["id"] for row in prior if is_built(root, row)}
    if only is not None or shared:
        with log_path.open("a", encoding="utf-8") as log:
            log.write(stamp() + " run mode: %d recipes selected%s\n" % (len(selected), ", shared folder" if shared else ""))
    if part:
        with log_path.open("a", encoding="utf-8") as log:
            log.write(stamp() + " part %d of %d: %d recipes\n" % (part["k"], part["n"], len(selected)))
    results = []
    stopped = ""
    state["rows"] = results
    for design in selected:
        if design["id"] in built:
            results.append(dict(id=design["id"], status="skipped_built", error="", built_in=root.name, files=[], app="Inventor",
                                version=version, build=build, seconds=0, output_folder=root.name))
            with log_path.open("a", encoding="utf-8") as log:
                log.write(stamp() + " " + design["id"] + " skipped_built: built in " + root.name + "\n")
            continue
        started = time.monotonic()
        with log_path.open("a", encoding="utf-8") as log:
            log.write(stamp() + " START " + design["id"] + "\n")  # heartbeat: an outside watcher sees where a run stopped
        row = dict(id=design["id"], status="failed", error="", files=[], app="Inventor", version=version, build=build, output_folder=root.name)
        failed_attempts = []
        for attempt in range(2):
            doc = None
            disconnected = False
            try:
                if not re.fullmatch(r"[A-Za-z0-9_-]+", design["id"]):
                    raise ValueError("Invalid recipe identifier")
                if major < 20:
                    raise NotScripted("needs Inventor 2016+")
                check(design)
                if major < 26 and any(op.get("op") == "model_state" for op in design["ops"]):
                    raise NotScripted("needs Inventor 2022+; app_specific model_state: model states do not exist before 2022")
                if any(op["type"] == "drawing" for op in design["ops"]):
                    names, notes = build_drawing(app, design, root)
                    row.update(status="ok", files=names, notes=list(dict.fromkeys(notes)))
                else:
                    is_assembly = any(op["type"] == "assembly" for op in design["ops"])
                    doc_type = 12291 if is_assembly else 12290
                    template_notes = []
                    doc = typed_document(add_template_document(app, doc_type, True, template_notes), is_assembly)
                    if is_assembly:
                        activate_master_lod(doc, major)
                    builder = Builder(app, doc, root, sheetmetal=any(op["type"] == "sheetmetal" for op in design["ops"]))
                    builder.notes += template_notes
                    builder.open_path_sketches = design.get("open_path_sketches", [])
                    builder.surfaces = {op["name"] for op in design["ops"] if op["type"] == "extrude" and op.get("surface")}
                    for position, op in enumerate(design["ops"], 1):
                        try:
                            builder.run(op)
                        except NotScripted:
                            raise
                        except Exception:
                            # Keep a separate chronological step entry as well as the contextual error.
                            name = ".".join(str(op[k]) for k in ("type", "op", "action") if k in op)
                            with log_path.open("a", encoding="utf-8") as log:
                                log.write(stamp() + " " + design["id"] + " failing step %d %s\n" % (position, name))
                            raise
                    if not doc.Update2(False):
                        raise RuntimeError("Inventor document update failed")
                    blank_properties(doc)
                    if is_assembly:
                        activate_master_lod(doc, major)
                    native, step = design["id"] + (".iam" if is_assembly else ".ipt"), design["id"] + ".step"
                    doc.SaveAs(str(root / native), False)
                    export_step(app, doc, root / step)
                    extra = [name for position, name in enumerate(builder.files) if name not in builder.files[:position]]
                    row.update(status="ok", files=[native, step] + extra)
                    if builder.notes:
                        row["notes"] = list(dict.fromkeys(builder.notes))
            except NotScripted as exc:
                row.update(status="not_scripted", error=error_text(exc, root))
            except TemplateFailure as exc:
                raise PreflightStop(template_stop_message(exc.doc_type))   # the first recipe decides: one message, not a failure per recipe
            except RecipeBudget as exc:
                row.update(status="failed", error=error_text(exc, root), skipped=True)
            except Exception as exc:
                disconnected = rpc_disconnected(exc)
                row.update(status="failed", error=error_text(exc, root))
            finally:
                if doc is not None and not disconnected:
                    try:
                        doc.Close(True)
                    except Exception as exc:
                        disconnected = rpc_disconnected(exc)
                        if row["status"] == "ok":
                            row.update(status="failed", error=error_text(exc, root))
            if not disconnected:
                break
            reason = "Inventor stopped responding during " + design["id"]
            row.update(status="failed", error=reason, files=[])
            failed_attempts.append(dict(status="failed", error=reason, attempt=attempt + 1))
            with log_path.open("a", encoding="utf-8") as log:
                log.write(stamp() + " " + reason + "; restarting Inventor\n")
            # Drop all document-bound objects before using the replacement application.
            doc = None
            builder = None
            TEMPLATES.clear()
            WRITTEN_THIS_RUN.clear()
            try:
                app = start_inventor()
            except Exception as exc:
                row["failed_attempts"] = failed_attempts
                row["seconds"] = round(time.monotonic() - started, 4)
                results.append(row)
                (root / "results.json").write_text(json.dumps(merge_results(prior, results), indent=2), encoding="utf-8")
                with log_path.open("a", encoding="utf-8") as log:
                    log.write(stamp() + " Inventor restart failed: " + error_text(exc, root) + "\n")
                raise PreflightStop("Could not restart Inventor after " + design["id"] + ": " + error_text(exc, root))
            with log_path.open("a", encoding="utf-8") as log:
                log.write(stamp() + " Inventor restarted after " + design["id"] + "\n")
            if attempt == 0:
                with log_path.open("a", encoding="utf-8") as log:
                    log.write(stamp() + " RETRY " + design["id"] + " (once only)\n")
                row = dict(id=design["id"], status="failed", error="", files=[], app="Inventor",
                           version=version, build=build, output_folder=root.name)
        if failed_attempts:
            row["failed_attempts"] = failed_attempts
        privacy_check_row(root, row)
        row["seconds"] = round(time.monotonic()-started, 4)
        results.append(row)
        with log_path.open("a", encoding="utf-8") as log:
            log.write(stamp() + " " + row["id"] + " " + row["status"] + (": " + row["error"] if row["error"] else "") + "\n")
        if shared:  # a batch that dies half way still leaves every finished recipe in results.json
            (root / "results.json").write_text(json.dumps(merge_results(prior, results), indent=2), encoding="utf-8")
        if repeated_failure(results):   # one cause for everything: say it once instead of failing every recipe the same way
            stopped = "Stopped after 3 recipes failed with the same error, so the rest were not tried: " + results[0]["error"]
            with log_path.open("a", encoding="utf-8") as log:
                log.write(stamp() + " " + stopped + "\n")
            break
    final = merge_results(prior, results) if shared else results
    tag_part(final, part)
    (root / "results.json").write_text(json.dumps(final, indent=2), encoding="utf-8")
    with log_path.open("a", encoding="utf-8") as log:
        log.write("Fixture Builder output folder: " + str(root) + "\n")
    state["rows"] = final
    state["stuck"] = sweep_output(root, final)
    (root / "results.json").write_text(scrub_text(json.dumps(final, indent=2)), encoding="utf-8")
    state["stuck"] = sweep_output(root, final) or state["stuck"]   # results.json has changed: the same look at it again
    state["swept"] = True
    zip_path = root / (folder_name + ".zip")
    with zipfile.ZipFile(zip_path, "w" if shared else "x", zipfile.ZIP_DEFLATED) as archive:
        # Files named by the rows, in their sub folders too (an iPart's member files live under its factory's name).
        names = {"results.json", "run.log"} | {name for row in final for name in row["files"]}
        for name in sorted(names):
            path = root / name
            if path.is_file() and path != zip_path:
                if name == "run.log":
                    archive.writestr(folder_name + "/" + name,
                                     scrub_text(path.read_text(encoding="utf-8").replace(str(root), folder_name)))
                else:
                    archive.write(path, folder_name + "/" + name)
    check_zip(zip_path)   # every CRC, with the standard reader, before anyone is told to send it
    shown = zip_path
    if not shared and os.environ.get("FIXTURE_UNATTENDED", "").strip() != "1":
        shown = hand_off(zip_path)   # only the finished, checked zip goes to the Desktop; the run folder stays neutral
    if part:
        part["next"] = finish_part(output, part, [row["id"] for row in final if row.get("skipped")])
    print(finish_message(final, shown, part, stopped))
    if not unattended(shared) and sys.platform == "win32":
        reveal_file(shown)  # a person at a console; a batch (shared folder, redirected output) never opens windows
    return results


if __name__ == "__main__":
    application = start_inventor()
    chosen = sys.argv[1] if len(sys.argv) > 1 else (PUBLIC_OUTPUT if sys.platform == "win32" else str(Path.cwd() / "inventor-fixtures"))
    try:
        refuse_private_output(chosen)
    except ValueError as exc:
        print(exc)
        sys.exit(2)
    try:
        run(application, chosen)
    except SystemExit:
        raise
    except PreflightStop as exc:
        print(scrub_text(str(exc)))   # one clear message, nothing built
        sys.exit(3)
    except BaseException:
        import traceback
        print(scrub_text(traceback.format_exc()))   # a traceback names the profile folder: it is scrubbed before it is shown
        sys.exit(1)
'''

_VB = r'''Option Explicit On
Option Strict Off
AddReference "System.IO.Compression.dll"
Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Text.RegularExpressions
' Generated original iLogic rule. Paste the entire file in the iLogic editor.
' Sub Main comes first: Inventor 2025's iLogic puts the rule's class around Sub Main and everything after it,
' so a member declared above Sub Main stays outside the class ("Statement is not valid in a namespace").
Sub Main()
    Dim major As Integer = CInt(ThisApplication.SoftwareVersion.Major)
    app = If(major < 22, ComProxy.Wrap(ThisApplication), ThisApplication)
    tg = app.TransientGeometry
    Dim output As String = InputBox("Output folder for fixture files", "Inventor fixtures", PublicOutput)
    If output = "" Then
        Return
    End If
    Try
        RefuseOutput(output)
    Catch ex As InvalidOperationException
        MsgBox(ex.Message)
        Return
    End Try
    ' Run with Inventor's own dialogs switched off (SilentOperation) and put the old value back at the end, also on error.
    Dim previousSilent As Object = Nothing
    Dim silentChanged As Boolean = False
    Try
        If major >= 20 Then
            previousSilent = app.SilentOperation
            app.SilentOperation = True
            silentChanged = True
        End If
    Catch ex As Exception
    End Try
    ' Inventor writes its user name into every file it saves (Last Saved By): the neutral name for the run, the old one back in Finally
    Dim previousUser As Object = Nothing
    Dim userChanged As Boolean = False
    Try
        If major >= 20 Then
            previousUser = app.GeneralOptions.UserName
            app.GeneralOptions.UserName = "Fixture Builder"
            userChanged = True
        End If
    Catch ex As Exception
    End Try
    Try
        RunRecipes(major, output)
    Catch ex As InvalidOperationException When ex.Message.StartsWith(StopPrefix)
        MsgBox(ScrubText(ex.Message), MsgBoxStyle.Exclamation, "Inventor fixtures")   ' a precondition is broken: one clear box, nothing built
    Catch ex As Exception
        MsgBox(ScrubText(ex.ToString()))   ' a stack trace names the profile folder: scrubbed before it is shown
    Finally
        If silentChanged Then
            Try
                app.SilentOperation = previousSilent
            Catch ex As Exception
            End Try
        End If
        If userChanged Then
            Try
                app.GeneralOptions.UserName = previousUser
            Catch ex As Exception
            End Try
        End If
        If outputRootNow <> "" AndAlso Not outputSwept Then
            ' a crash or Ctrl+C: every file of the run gets its last look all the same
            Try
                If SweepOutput(outputRootNow, New List(Of String)(), New List(Of Object)()) > 0 Then
                    MsgBox("Some files of this run carry your user profile and could not be removed: delete this folder, do not send it: " & ScrubText(outputRootNow))
                Else
                    MsgBox("This run stopped before it finished. The folder was cleaned but holds no zip: do not send it.")
                End If
            Catch ex As Exception
                MsgBox("The last look at this run's folder failed: delete this folder, do not send it.")
            End Try
        End If
    End Try
End Sub

Private app As Object
Private cd As Object
Private tg As Object
Private sk As Object
Private last As Object
Private lastProfile As Object
Private refs As Dictionary(Of String, Object)
Private opIndex As Integer
Private surfaceNames As New List(Of String)()
Private splitSketchNames As New List(Of String)()
Private openPathSketches As New List(Of Integer)()
Private smThickness As Double = 0
Private assemblyPoses As New Dictionary(Of String,Object)()
Private assemblyParts As New Dictionary(Of String,String)()
Private assemblySubs As New Dictionary(Of String,String)()
Private assemblyLayouts As New Dictionary(Of String,Object)()
Private assemblyNotes As New List(Of String)()
Private assemblyWritten As New HashSet(Of String)()
Private assemblyFiles As New List(Of String)()
Private allDesigns As Object
Private ipartRows As New Dictionary(Of String, Object)()
Private outputRoot As String
' Every run writes to a NEW folder <script name>-Inventor-<builder version> (then -2, -3, ...) inside the
' output folder. An existing folder is never reused, cleared or overwritten.
Private Const ScriptName As String = "build_inventor"
Private Const BuilderVersion As String = "@@BUILDER_VERSION@@"
Private planes As Dictionary(Of String, Object)
' Sketch points created so far in the current sketch, and projected lines (2016-2021 connect new geometry to them).
Private joints As New List(Of Object)()
Private projected As New List(Of Object)()
Private recipeWatch As System.Diagnostics.Stopwatch
Private Const RecipeSeconds As Integer = 120

Function Legacy() As Boolean
    ' Inventor 2016 to 2021 (major 20 to 21).
    Return CInt(app.SoftwareVersion.Major) < 22
End Function

Sub CheckClock()
    ' One recipe never runs for more than 2 minutes (checked between steps): it is stopped, recorded as skipped, and the batch carries on.
    ' A single call that hangs inside Inventor cannot be interrupted from a rule; the parts option limits what that costs.
    If recipeWatch IsNot Nothing AndAlso recipeWatch.Elapsed.TotalSeconds > RecipeSeconds Then
        Throw New TimeoutException("skipped: stopped after " & RecipeSeconds & " seconds, over the time budget of one recipe; Inventor was too slow on it")
    End If
End Sub

Function Stamp() As String
    Return DateTime.UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture)
End Function

Sub ActivateMasterLod(doc As Object, major As Integer)
    ' 2016-2021 assemblies: the Master Level of Detail must be active or a save asks for a user-named one.
    ' 2022 and newer use Model States instead, so skip them.
    If major >= 26 Then
        Return
    End If
    Try
        doc.ComponentDefinition.RepresentationsManager.LevelOfDetailRepresentations.Item(1).Activate()
    Catch ex As Exception
    End Try
End Sub

Sub RunRecipes(major As Integer, output As String)
    Dim serializer As New FixtureJson()
    Dim designs As Object = serializer.DeserializeObject(__DESIGNS__)
    allDesigns = designs
    Dim version As String = CStr(app.SoftwareVersion.DisplayVersion)
    Dim build As String = CStr(app.SoftwareVersion.BuildIdentifier)
    Dim folderName As String = "Inventor-" & Token(version) & "-" & Token(build)
    ' Optional subset and shared folder (environment: FIXTURE_RECIPES, FIXTURE_SHARED_FOLDER): see RecipeFilter.
    Dim only As List(Of String) = RecipeFilter()
    designs = SelectDesigns(designs, only)
    Dim sharedFolder As Boolean = (If(System.Environment.GetEnvironmentVariable("FIXTURE_SHARED_FOLDER"), "").Trim() = "1")
    Dim unattended As Boolean = sharedFolder OrElse (If(System.Environment.GetEnvironmentVariable("FIXTURE_UNATTENDED"), "").Trim() = "1")
    ' Run in parts: FIXTURE_PART_SIZE (recipes per part), else a question for a person; every part is its own folder and zip, "part k of N" in results.json.
    Dim partSize As Integer = 0
    Dim sizeText As String = If(System.Environment.GetEnvironmentVariable("FIXTURE_PART_SIZE"), "").Trim()
    If sizeText = "" AndAlso Not unattended Then
        sizeText = InputBox("Recipes per part? About 20 takes about 5 minutes, and every part gives its own zip to send. Leave empty to run everything in one go.", "Inventor fixtures", "")
    End If
    Integer.TryParse(sizeText.Trim(), partSize)
    If partSize = 1 AndAlso sizeText.Trim() = "1" Then
        partSize = PartSizeDefault
    End If
    Dim partK As Integer = 0
    Dim partN As Integer = 0
    Dim partDone As New List(Of Integer)()
    Dim partKey As String = ""
    If partSize > 0 Then
        If sharedFolder Then
            Throw New InvalidOperationException(StopPrefix & "Run in parts and FIXTURE_SHARED_FOLDER cannot be used together: use one of them.")
        End If
        Dim allIds As New List(Of String)()
        For Each entry As Object In designs
            allIds.Add(CStr(entry("id")))
        Next
        partN = Math.Max(1, CInt(Math.Ceiling(allIds.Count / CDbl(partSize))))
        partKey = BuilderVersion & "|" & CStr(partSize) & "|" & String.Join(",", allIds.ToArray())
        Dim progress As Dictionary(Of String, Object) = ReadParts(output, serializer)
        If progress.ContainsKey("key") AndAlso CStr(progress("key")) = partKey AndAlso progress.ContainsKey("done") Then
            For Each doneNumber As Object In CType(progress("done"), System.Collections.IEnumerable)
                partDone.Add(CInt(doneNumber))
            Next
        End If
        Integer.TryParse(If(System.Environment.GetEnvironmentVariable("FIXTURE_PART"), "").Trim(), partK)
        If partK > partN Then
            Throw New InvalidOperationException(StopPrefix & "There are only " & CStr(partN) & " parts: FIXTURE_PART must be 1 to " & CStr(partN) & ".")
        End If
        If partK <= 0 Then
            For candidate As Integer = 1 To partN
                If Not partDone.Contains(candidate) Then
                    partK = candidate
                    Exit For
                End If
            Next
        End If
        If partK <= 0 Then
            Throw New InvalidOperationException(StopPrefix & "All " & CStr(partN) & " parts are done and sent. To run again from part 1, delete " & PartsFile & " in the output folder.")
        End If
        Dim partIds As List(Of String) = allIds.GetRange((partK - 1) * partSize, Math.Min(partSize, allIds.Count - (partK - 1) * partSize))
        designs = SelectDesigns(designs, partIds)
        folderName &= "-part-" & CStr(partK) & "-of-" & CStr(partN)
    End If
    Preflight(output, designs, unattended, serializer)   ' once, before recipe 1: output folder, add-in, templates
    Dim root As String
    If sharedFolder Then
        Directory.CreateDirectory(output)
        root = output
    Else
        root = NewOutputFolder(output, ScriptName & "-Inventor-" & BuilderVersion & If(partK > 0, "-part-" & CStr(partK) & "-of-" & CStr(partN), ""))
    End If
    outputRootNow = root
    Dim logPath As String = System.IO.Path.Combine(root, "run.log")
    If Not (sharedFolder AndAlso System.IO.File.Exists(logPath)) Then
        System.IO.File.WriteAllText(logPath, root & vbCrLf, New System.Text.UTF8Encoding(False))
    End If
    outputRoot = root
    Dim prior As List(Of Object) = If(sharedFolder, LoadPriorResults(root, serializer), New List(Of Object)())
    Dim built As New Dictionary(Of String, Boolean)()
    For Each old As Object In prior
        If IsBuilt(root, old) Then
            built(CStr(old("id"))) = True
        End If
    Next
    If only IsNot Nothing OrElse sharedFolder Then
        System.IO.File.AppendAllText(logPath, Stamp() & " run mode: " & CStr(CType(designs, System.Collections.ICollection).Count) & " recipes selected" & If(sharedFolder, ", shared folder", "") & vbCrLf)
    End If
    Dim results As New List(Of Object)()
    Dim archiveFiles As New List(Of String)()
    Dim stoppedText As String = ""
    If partK > 0 Then
        System.IO.File.AppendAllText(logPath, Stamp() & " part " & CStr(partK) & " of " & CStr(partN) & vbCrLf)
    End If
    For Each design As Object In designs
        If built.ContainsKey(CStr(design("id"))) Then
            results.Add(New Dictionary(Of String, Object) From {{"id", design("id")}, {"status", "skipped_built"}, {"error", ""}, {"built_in", System.IO.Path.GetFileName(root)}, {"files", New String() {}}, {"app", "Inventor"}, {"version", version}, {"build", build}, {"seconds", 0}, {"output_folder", System.IO.Path.GetFileName(root)}})
            System.IO.File.AppendAllText(logPath, Stamp() & " " & CStr(design("id")) & " skipped_built: built in " & System.IO.Path.GetFileName(root) & vbCrLf)
            Continue For
        End If
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        recipeWatch = watch
        System.IO.File.AppendAllText(logPath, Stamp() & " START " & CStr(design("id")) & vbCrLf)
        Dim row As New Dictionary(Of String, Object) From {{"id", design("id")}, {"status", "failed"}, {"error", ""}, {"files", New String() {}}, {"app", "Inventor"}, {"version", version}, {"build", build}, {"output_folder", System.IO.Path.GetFileName(root)}}
        Dim doc As Object = Nothing
        Try
            If major < 20 Then
                Throw New NotSupportedException("needs Inventor 2016+")
            End If
            If Not Regex.IsMatch(CStr(design("id")), "^[A-Za-z0-9_-]+$") Then
                Throw New Exception("Invalid recipe identifier")
            End If
            If Not CBool(G(design, "scripted", True)) Then
                Throw New NotSupportedException(CStr(G(design, "why_not", "Recipe marked not scripted")))
            End If
            surfaceNames = New List(Of String)()
            splitSketchNames = New List(Of String)()
            For Each operation As Object In design("ops")
                Preflight(operation)
            Next
            Dim docType As Integer = 12290
            lastDocType = 12290
            For Each operation As Object In design("ops")
                If CStr(operation("type")) = "assembly" Then
                    docType = 12291
                End If
            Next
            Dim templateNotes As New List(Of String)()
            lastDocType = docType
            doc = AddTemplateDocument(docType, templateNotes)
            If docType = 12291 Then
                ActivateMasterLod(doc, major)
            End If
            For Each operation As Object In design("ops")
                If CStr(operation("type")) = "sheetmetal" Then
                    doc.SubType = "{9C464203-9BAE-11D3-8BAD-0060B0CE6BB4}"
                    Exit For
                End If
            Next
            tg = app.TransientGeometry
            cd = doc.ComponentDefinition
            assemblyPoses = New Dictionary(Of String,Object)()
            assemblyParts = New Dictionary(Of String,String)()
            assemblySubs = New Dictionary(Of String,String)()
            assemblyNotes = New List(Of String)()
            assemblyFiles = New List(Of String)()
            refs = New Dictionary(Of String, Object)()
            smThickness = 0
            last = Nothing
            lastProfile = Nothing
            sk = Nothing
            opIndex = 0
            openPathSketches = New List(Of Integer)()
            If design.ContainsKey("open_path_sketches") Then
                For Each pathIndex As Object In design("open_path_sketches")
                    openPathSketches.Add(CInt(pathIndex))
                Next
            End If
            planes = New Dictionary(Of String, Object)()
            joints = New List(Of Object)()
            projected = New List(Of Object)()
            For Each operation As Object In design("ops")
                Try
                    BuildOp(operation)
                Catch ex As NotSupportedException
                    Throw
                Catch ex As Exception
                    ' run.log names the failing step; the error text stays exactly the application's.
                    Dim stepName As String = CStr(operation("type"))
                    If operation.ContainsKey("op") Then stepName &= "." & CStr(operation("op"))
                    If operation.ContainsKey("action") Then stepName &= "." & CStr(operation("action"))
                    System.IO.File.AppendAllText(logPath, Stamp() & " " & CStr(design("id")) & " failing step " & CStr(opIndex + 1) & " " & stepName & vbCrLf)
                    Throw
                End Try
            Next
            If Not doc.Update2(False) Then
                Throw New Exception("Inventor document update failed")
            End If
            BlankProperties(doc)
            If docType = 12291 Then
                ActivateMasterLod(doc, major)
            End If
            Dim native As String = CStr(design("id")) & If(docType = 12291, ".iam", ".ipt")
            Dim stepFile As String = CStr(design("id")) & ".step"
            doc.SaveAs(System.IO.Path.Combine(root, native), False)
            ExportStep(doc, System.IO.Path.Combine(root, stepFile))
            Dim madeFiles As New List(Of String)() From {native, stepFile}
            For Each extra As String In assemblyFiles
                If Not madeFiles.Contains(extra) Then madeFiles.Add(extra)
            Next
            row("files") = madeFiles.ToArray()
            For Each fileName As String In madeFiles
                If Not archiveFiles.Contains(fileName) Then archiveFiles.Add(fileName)
            Next
            row("status") = "ok"
            templateNotes.AddRange(assemblyNotes)
            If templateNotes.Count > 0 Then
                row("notes") = templateNotes.ToArray()
            End If
        Catch ex As NotSupportedException
            row("status") = "not_scripted"
            row("error") = SafeError(ex.Message, root)
        Catch ex As TimeoutException
            row("error") = SafeError(ex.Message, root)
            row("skipped") = True
        Catch ex As Exception When ex.Message.StartsWith("No template available")
            Throw New InvalidOperationException(TemplateStopMessage(lastDocType))   ' the first recipe decides: one message, not a failure per recipe
        Catch ex As Exception
            row("error") = SafeError(ex.Message, root)
        Finally
            If doc IsNot Nothing Then
                Try
                    doc.Close(True)
                Catch ex As Exception
                    If CStr(row("status")) = "ok" Then
                        row("status") = "failed"
                        row("error") = SafeError(ex.Message, root)
                    End If
                End Try
            End If
        End Try
        PrivacyCheckRow(root, row, archiveFiles)
        row("seconds") = watch.Elapsed.TotalSeconds
        results.Add(row)
        System.IO.File.AppendAllText(logPath, Stamp() & " " & CStr(row("id")) & " " & CStr(row("status")) & If(CStr(row("error")) <> "", ": " & CStr(row("error")), "") & vbCrLf)
        If sharedFolder Then
            ' a batch that dies half way still leaves every finished recipe in results.json
            System.IO.File.WriteAllText(System.IO.Path.Combine(root, "results.json"), serializer.Serialize(MergeResults(prior, results)), New System.Text.UTF8Encoding(False))
        End If
        If RepeatedFailure(results) Then
            ' one cause for everything: say it once instead of failing every recipe the same way
            stoppedText = "Stopped after 3 recipes failed with the same error, so the rest were not tried: " & CStr(results(0)("error"))
            System.IO.File.AppendAllText(logPath, Stamp() & " " & stoppedText & vbCrLf)
            Exit For
        End If
    Next
    Dim finalRows As List(Of Object) = If(sharedFolder, MergeResults(prior, results), results)
    If partK > 0 Then
        For Each finalRow As Object In finalRows
            finalRow("part") = "part " & CStr(partK) & " of " & CStr(partN)
        Next
    End If
    If sharedFolder Then
        archiveFiles.Clear()
        For Each finalRow As Object In finalRows
            If CStr(finalRow("status")) = "ok" Then
                For Each fileName As Object In CType(finalRow("files"), System.Collections.IEnumerable)
                    archiveFiles.Add(CStr(fileName))
                Next
            End If
        Next
    End If
    System.IO.File.WriteAllText(System.IO.Path.Combine(root, "results.json"), serializer.Serialize(finalRows), New System.Text.UTF8Encoding(False))
    archiveFiles.Add("results.json")
    archiveFiles.Add("run.log")
    System.IO.File.AppendAllText(logPath, "Fixture Builder output folder: " & root & vbCrLf)
    Dim stuckFiles As Integer = SweepOutput(root, archiveFiles, finalRows)
    ' the sweep may have failed rows: results.json says so (and is looked at once more)
    System.IO.File.WriteAllText(System.IO.Path.Combine(root, "results.json"), ScrubText(serializer.Serialize(finalRows)), New System.Text.UTF8Encoding(False))
    stuckFiles += SweepOutput(root, archiveFiles, finalRows)
    outputSwept = True
    If stuckFiles > 0 Then
        MsgBox("Some files of this run carry your user profile and could not be removed: delete this folder, do not send it: " & ScrubText(root))
    End If
    Dim zipPath As String = System.IO.Path.Combine(root, folderName & ".zip")
    Using zipStream As New FileStream(zipPath, If(sharedFolder, FileMode.Create, FileMode.CreateNew))
        Using archive As New ZipArchive(zipStream, ZipArchiveMode.Create)
            For Each fileName As String In archiveFiles
                Dim zipEntry As ZipArchiveEntry = archive.CreateEntry(folderName & "/" & fileName, CompressionLevel.Optimal)
                Using source As New FileStream(System.IO.Path.Combine(root, fileName), FileMode.Open, FileAccess.Read, FileShare.Read), target As Stream = zipEntry.Open()
                    If fileName = "run.log" Then
                        Using writer As New StreamWriter(target, New System.Text.UTF8Encoding(False))
                            writer.Write(ScrubText(System.IO.File.ReadAllText(logPath).Replace(root, folderName)))
                        End Using
                    Else
                        source.CopyTo(target)
                    End If
                End Using
            Next
        End Using
    End Using
    Dim okCount As Integer = 0, failCount As Integer = 0, skipCount As Integer = 0
    For Each finalRow As Object In finalRows
        Select Case CStr(finalRow("status"))
            Case "ok" : okCount += 1
            Case "failed" : failCount += 1
            Case "not_scripted" : skipCount += 1
        End Select
    Next
    Dim skippedIds As New List(Of String)()
    For Each finalRow As Object In finalRows
        If finalRow.ContainsKey("skipped") Then
            skippedIds.Add(CStr(finalRow("id")))
        End If
    Next
    Dim extraText As String = ""
    If skippedIds.Count > 0 Then
        extraText = "Skipped, over the " & CStr(RecipeSeconds) & " second budget of one recipe: " & String.Join(", ", skippedIds.ToArray()) & "."
    End If
    If stoppedText <> "" Then
        extraText &= If(extraText <> "", vbLf, "") & stoppedText
    End If
    If partK > 0 Then
        Dim nextPart As Integer = 0
        partDone.Add(partK)
        For candidate As Integer = 1 To partN
            If Not partDone.Contains(candidate) AndAlso nextPart = 0 Then
                nextPart = candidate
            End If
        Next
        Dim progressData As New Dictionary(Of String, Object)()
        progressData("key") = partKey
        progressData("done") = partDone.ToArray()
        Try
            System.IO.File.WriteAllText(System.IO.Path.Combine(output, PartsFile), serializer.Serialize(progressData), New System.Text.UTF8Encoding(False))
        Catch ex As Exception
        End Try
        extraText &= If(extraText <> "", vbLf, "") & "Part " & CStr(partK) & " of " & CStr(partN) & " is done." & If(nextPart > 0, " Attach the file below, then run this rule again for part " & CStr(nextPart) & ".", " That was the last part.")
    End If
    ' The log keeps the neutral path; only the person's own box shows the Desktop path.
    System.IO.File.AppendAllText(logPath, FinishMessage(finalRows.Count, okCount, failCount, skipCount, zipPath, extraText).Replace(vbLf, vbCrLf) & vbCrLf)
    ' Unattended (FIXTURE_UNATTENDED=1 or a shared-folder batch): no Desktop copy, no Explorer window and no message box, only the log line above.
    If Not unattended Then
        Dim shownPath As String = HandOff(zipPath)
        Dim finishText As String = FinishMessage(finalRows.Count, okCount, failCount, skipCount, shownPath, extraText)
        ' A person is at the screen: show the zip in Explorer, then the message.
        Try
            System.Diagnostics.Process.Start("explorer.exe", "/select,""" & shownPath & """")
        Catch revealEx As Exception
        End Try
        MsgBox(finishText, MsgBoxStyle.Information, "Inventor fixtures")
    End If
End Sub

' --- Privacy: nothing of this machine's user profile goes into the zip (same rules as the Python builder) ---
' Default output C:\Users\Public\FixtureOut; a folder in the profile or OneDrive is refused; every file a recipe keeps is scanned (raw bytes,
' ASCII and UTF-16, and zlib/gzip streams inside it): a hit fails the row and deletes its files. Counts only, the match is never shown.
Const PublicOutput As String = "C:\Users\Public\FixtureOut"
Private outputRootNow As String = ""      ' the folder of the run in progress: Main sweeps it whatever ended the run
Private outputSwept As Boolean = False   ' the run's own final sweep happened
Function ProfilePaths() As List(Of String)
    ' the profile, a network home, every OneDrive root, a redirected Documents folder
    Dim found As New List(Of String)()
    Dim values As New List(Of String)()
    For Each key As String In New String() {"USERPROFILE", "HOMESHARE", "OneDrive", "OneDriveConsumer", "OneDriveCommercial"}
        values.Add(If(System.Environment.GetEnvironmentVariable(key), ""))
    Next
    Try
        values.Add(System.Environment.GetFolderPath(System.Environment.SpecialFolder.MyDocuments))
    Catch ex As Exception
    End Try
    For Each raw As String In values
        Dim value As String = raw.Trim().TrimEnd("\"c, "/"c)
        If value.Length > 3 AndAlso Not found.Contains(value) Then
            found.Add(value)
        End If
    Next
    Return found
End Function
Function GuardedName(raw As String) As String
    ' a name that is also an ordinary path part or word cannot be told from it: only the profile path is looked for then
    Dim value As String = If(raw, "").Trim().Trim("\"c, "/"c)
    If value.Length >= 3 AndAlso Not (Array.IndexOf(New String() {"public", "default", "system", "administrator", "admin", "user", "users", "guest", "test", "temp", "tmp", "owner", "home", "data", "work", "docs", "documents", "desktop", "downloads", "windows", "program", "files", "appdata", "local", "roaming", "autodesk", "inventor", "templates", "metric", "english", "fixture", "fixtures", "output", "results", "build", "builder"}, value.ToLowerInvariant()) >= 0) Then
        Return value
    End If
    Return ""
End Function
Function UserNames() As List(Of String)
    ' looked for as a path part: the user name, the profile folder's leaf (often not the user name: jsmith.ACME), the domain
    Dim found As New List(Of String)()
    Dim profile As String = If(System.Environment.GetEnvironmentVariable("USERPROFILE"), "").Trim().TrimEnd("\"c, "/"c).Replace("/", "\")
    Dim leaf As String = If(profile.Contains("\"), profile.Substring(profile.LastIndexOf("\"c) + 1), "")
    For Each candidate As String In New String() {If(System.Environment.GetEnvironmentVariable("USERNAME"), ""), leaf, If(System.Environment.GetEnvironmentVariable("USERDOMAIN"), "")}
        Dim value As String = GuardedName(candidate)
        If value <> "" AndAlso Not found.Exists(Function(x) String.Equals(x, value, StringComparison.OrdinalIgnoreCase)) Then
            found.Add(value)
        End If
    Next
    Return found
End Function
Function ComputerWords() As List(Of String)
    ' looked for as a whole word: the computer name and the logon server
    Dim found As New List(Of String)()
    For Each candidate As String In New String() {If(System.Environment.GetEnvironmentVariable("COMPUTERNAME"), ""), If(System.Environment.GetEnvironmentVariable("LOGONSERVER"), "").TrimStart("\"c, "/"c)}
        Dim value As String = GuardedName(candidate)
        If value.Length >= 4 AndAlso Not found.Exists(Function(x) String.Equals(x, value, StringComparison.OrdinalIgnoreCase)) Then
            found.Add(value)
        End If
    Next
    Return found
End Function
Sub RefuseOutput(output As String)
    Dim text As String = output.Replace("/", "\").ToLowerInvariant()
    Dim bad As Boolean = text.Contains("onedrive")
    For Each profile As String In ProfilePaths()
        Dim lowered As String = profile.Replace("/", "\").ToLowerInvariant()
        If text = lowered OrElse text.StartsWith(lowered & "\") Then
            bad = True
        End If
    Next
    Dim names As New List(Of String)(UserNames())   ' no LINQ: Inventor 2016's iLogic does not import System.Linq
    names.AddRange(ComputerWords())
    For Each name As String In names
        If (text & "\").Contains("\" & name.ToLowerInvariant() & "\") Then
            bad = True
        End If
    Next
    ' any other C:\Users\<name> (not Public, Default, All Users, Shared) is somebody's profile too
    If Regex.IsMatch(text & "\", "(?:[a-z]:)?[\\/]+users[\\/]+(?!(?:public|default|all users|shared)(?![a-z0-9_~$.-]))[^\\/\s""'<>|*?:]") Then
        bad = True
    End If
    If bad Then
        Throw New InvalidOperationException("The output folder is in your user profile or OneDrive, so the files would carry your name inside them. Use " & PublicOutput & " (or another folder outside your profile and OneDrive).")
    End If
End Sub
Function PrivacyHitsInText(text As String, patterns As List(Of Regex)) As Integer
    Dim count As Integer = 0
    For Each pattern As Regex In patterns
        count += pattern.Matches(text).Count
    Next
    Return count
End Function
Function PrivacyHitsInBytes(data As Byte(), patterns As List(Of Regex)) As Integer
    Dim latin As System.Text.Encoding = System.Text.Encoding.GetEncoding(28591)
    Dim best As Integer = PrivacyHitsInText(latin.GetString(data), patterns)
    best = Math.Max(best, PrivacyHitsInText(System.Text.Encoding.Unicode.GetString(data), patterns))
    best = Math.Max(best, PrivacyHitsInText(System.Text.Encoding.UTF8.GetString(data), patterns))   ' a Cyrillic or accented name in UTF-8
    If data.Length > 1 Then
        Dim shifted(data.Length - 2) As Byte
        Array.Copy(data, 1, shifted, 0, shifted.Length)
        best = Math.Max(best, PrivacyHitsInText(System.Text.Encoding.Unicode.GetString(shifted), patterns))
    End If
    Return best
End Function
Function PrivacyPatterns() As List(Of Regex)
    Dim patterns As New List(Of Regex)()
    Dim ci As RegexOptions = RegexOptions.IgnoreCase
    patterns.Add(New Regex("(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!(?:public|default|all users|shared)(?![A-Za-z0-9_~$.-]))[^\\/\s""'<>|*?:\x00]", ci))
    patterns.Add(New Regex("OneDrive", ci))
    For Each profile As String In ProfilePaths()
        For Each form As String In New String() {profile, profile.Replace("\", "/"), profile.Replace("/", "\")}
            patterns.Add(New Regex(Regex.Escape(form), ci))
        Next
    Next
    For Each name As String In UserNames()
        patterns.Add(New Regex("[\\/]" & Regex.Escape(name) & "[\\/]", ci))
    Next
    For Each word As String In ComputerWords()   ' a computer name or logon server: a whole word, wherever it stands
        patterns.Add(New Regex("(?<![A-Za-z0-9])" & Regex.Escape(word) & "(?![A-Za-z0-9])", ci))
    Next
    Return patterns
End Function
Function PrivacyHits(path As String) As Integer
    Dim patterns As List(Of Regex) = PrivacyPatterns()
    Dim data As Byte() = System.IO.File.ReadAllBytes(path)
    Dim total As Integer = PrivacyHitsInBytes(data, patterns)
    For position As Integer = 0 To data.Length - 3
        Dim isZlib As Boolean = data(position) = &H78 AndAlso (data(position + 1) = &H1 OrElse data(position + 1) = &H5E OrElse data(position + 1) = &H9C OrElse data(position + 1) = &HDA)
        Dim isGzip As Boolean = data(position) = &H1F AndAlso data(position + 1) = &H8B
        If isZlib OrElse isGzip Then
            Try
                Using source As New MemoryStream(data, position + If(isZlib, 2, 0), data.Length - position - If(isZlib, 2, 0))
                    Using inflater As Stream = If(isZlib, CType(New DeflateStream(source, CompressionMode.Decompress), Stream), CType(New GZipStream(source, CompressionMode.Decompress), Stream))
                        Using inflated As New MemoryStream()
                            Dim buffer(8191) As Byte
                            Dim got As Integer = inflater.Read(buffer, 0, buffer.Length)
                            While got > 0 AndAlso inflated.Length < 8388608
                                inflated.Write(buffer, 0, got)
                                got = inflater.Read(buffer, 0, buffer.Length)
                            End While
                            If inflated.Length >= 16 Then
                                total += PrivacyHitsInBytes(inflated.ToArray(), patterns)
                            End If
                        End Using
                    End Using
                End Using
            Catch ex As Exception
            End Try
        End If
    Next
    Return total
End Function
Function RemoveFile(path As String) As Boolean
    ' fail closed: the file does not stay with its content. Delete (three tries), and if it cannot be deleted, truncate it.
    For attempt As Integer = 1 To 3
        Try
            If System.IO.File.Exists(path) Then
                System.IO.File.Delete(path)
            End If
            Return True
        Catch ex As Exception
            System.Threading.Thread.Sleep(200 * attempt)
        End Try
    Next
    Try
        Using truncated As New FileStream(path, FileMode.Create)
        End Using
    Catch ex As Exception
    End Try
    Return Not System.IO.File.Exists(path) OrElse New FileInfo(path).Length = 0
End Function
Function FileLeaks(path As String) As Integer
    Try
        Return PrivacyHits(path)
    Catch ex As Exception
        Return 1   ' a file that cannot be read or scanned counts as a hit
    End Try
End Function
Sub PrivacyCheckRow(root As String, row As Object, archiveFiles As List(Of String))
    If CStr(row("status")) <> "ok" Then
        Return
    End If
    Dim bad As String = ""
    Dim hits As Integer = 0
    For Each name As String In CType(row("files"), String())
        Dim target As String = System.IO.Path.Combine(root, name)
        If Not System.IO.File.Exists(target) Then
            Continue For
        End If
        Dim found As Integer = FileLeaks(target)
        If found > 0 AndAlso bad = "" Then
            bad = name
            hits = found
        End If
    Next
    If bad <> "" Then
        For Each kept As String In CType(row("files"), String())
            RemoveFile(System.IO.Path.Combine(root, kept))
            archiveFiles.Remove(kept)
        Next
        row("status") = "failed"
        row("files") = New String() {}
        row("error") = bad & " carries the profile path or user name of this machine (" & hits & " hits): its files were removed, not shipped"
    End If
End Sub
Function SweepOutput(root As String, archiveFiles As List(Of String), rows As List(Of Object)) As Integer
    Dim stuck As Integer = 0
    ' last look before the zip: EVERY file under the output folder (the zip excepted), text files scrubbed first, then byte-scanned
    For Each target As String In Directory.GetFiles(root, "*", SearchOption.AllDirectories)
        If target.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
            Continue For
        End If
        If (Array.IndexOf(New String() {".json", ".log", ".txt", ".csv", ".md", ".ini"}, System.IO.Path.GetExtension(target).ToLowerInvariant()) >= 0) Then
            Try
                RedactProfile(target)
            Catch ex As Exception
            End Try
        End If
        If FileLeaks(target) > 0 Then
            If Not RemoveFile(target) Then
                stuck += 1
            End If
            Dim relative As String = target.Substring(root.Length).TrimStart("\"c, "/"c)
            archiveFiles.Remove(relative)
            For Each row As Object In rows   ' a row that listed the file is not ok any more, and ships none of its files
                If CStr(row("status")) = "ok" Then
                    Dim listed As Boolean = False
                    For Each name As Object In CType(row("files"), System.Collections.IEnumerable)
                        If String.Equals(CStr(name), relative, StringComparison.OrdinalIgnoreCase) Then
                            listed = True
                        End If
                    Next
                    If listed Then
                        For Each name As Object In CType(row("files"), System.Collections.IEnumerable)
                            If Not RemoveFile(System.IO.Path.Combine(root, CStr(name))) Then
                                stuck += 1
                            End If
                            archiveFiles.Remove(CStr(name))
                        Next
                        row("status") = "failed"
                        row("files") = New String() {}
                        row("error") = relative & " carries the profile path or user name of this machine: its files were removed, not shipped"
                    End If
                End If
            Next
        End If
    Next
    Return stuck
End Function
Const PathChars As String = "[^\\/\r\n""'<>|*?:\x00]"
' the whole path tail after a folder: inner parts may hold spaces and brackets (Dropbox (Acme Corp)), the last part stops at a space
Const PathTail As String = "(?:[\\/][^\\/\r\n""'<>|*?:\x00]*(?=[\\/]))*(?:[\\/][^\\/\s""'<>|*?:\x00]*)?"
Function ShortenTail(tail As String, marker As String) As String
    Dim kept As String = tail.TrimEnd("."c, ","c, ";"c, "!"c, ")"c, "]"c, "}"c)
    Return marker & If(kept.Length > 0, "\<path>", "") & tail.Substring(kept.Length)
End Function
Function ScrubText(text As String) As String
    ' \\server\share becomes %UNC%; the profile (network home, OneDrive roots, redirected Documents) with the WHOLE path after it becomes
    ' %USERPROFILE%\<path>; any other C:\Users\<name> too (a name with a space, an 8.3 name, a path that ends a sentence); the user name, profile
    ' leaf and domain as a path part become %USERNAME%; the computer name %COMPUTERNAME%
    Dim ci As RegexOptions = RegexOptions.IgnoreCase
    text = Regex.Replace(text, "\\\\[^\\/\s""'<>|*?:\x00]+[\\/][^\\/\s""'<>|*?:\x00]+", "%UNC%")
    Dim profiles As List(Of String) = ProfilePaths()
    profiles.Sort(Function(a, b) b.Length.CompareTo(a.Length))
    For Each profile As String In profiles
        For Each form As String In New String() {profile, profile.Replace("\", "/"), profile.Replace("\", "\\")}
            text = Regex.Replace(text, Regex.Escape(form) & "(?<tail>" & PathTail & ")", Function(m As Match) ShortenTail(m.Groups("tail").Value, "%USERPROFILE%"), ci)
        Next
    Next
    text = Regex.Replace(text, "(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!(?:public|default|all users|shared)(?![A-Za-z0-9_~$.-]))(?<name>" & PathChars & "+(?=[\\/])|[^\\/\s""'<>|*?:\x00]+)(?<tail>" & PathTail & ")", Function(m As Match) If(m.Groups("tail").Value <> "", ShortenTail(m.Groups("tail").Value, "%USERPROFILE%"), "%USERPROFILE%" & m.Groups("name").Value.Substring(m.Groups("name").Value.TrimEnd("."c, ","c, ";"c, "!"c, ")"c, "]"c, "}"c).Length)), ci)
    For Each name As String In UserNames()
        text = Regex.Replace(text, "(?<lead>[\\/])" & Regex.Escape(name) & "(?<tail>(?=[\\/])" & PathTail & ")", Function(m As Match) m.Groups("lead").Value & ShortenTail(m.Groups("tail").Value, "%USERNAME%"), ci)
    Next
    For Each word As String In ComputerWords()
        text = Regex.Replace(text, "(?<![A-Za-z0-9])" & Regex.Escape(word) & "(?![A-Za-z0-9])", "%COMPUTERNAME%", ci)
    Next
    Return text
End Function
Sub RedactProfile(path As String)
    System.IO.File.WriteAllText(path, ScrubText(System.IO.File.ReadAllText(path)), New System.Text.UTF8Encoding(False))
End Sub
Function FinishMessage(total As Integer, built As Integer, failed As Integer, notScripted As Integer, zipPath As String, extra As String) As String
    Return CStr(total) & " recipe" & If(total = 1, "", "s") & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " & CStr(notScripted) & " not scripted (details in run.log)." & vbLf & If(extra <> "", extra & vbLf, "") & "Attach this file in the DM:" & vbLf & zipPath
End Function

Function RecipeFilter() As List(Of String)
    ' FIXTURE_RECIPES: recipe ids separated by spaces, commas or lines ('#' starts a comment), or the path of a text file
    ' holding them. Nothing set: every recipe runs.
    Dim value As String = System.Environment.GetEnvironmentVariable("FIXTURE_RECIPES")
    If value Is Nothing OrElse value.Trim() = "" Then
        Return Nothing
    End If
    value = value.Trim()
    Try
        If System.IO.File.Exists(value) Then
            value = System.IO.File.ReadAllText(value)
        End If
    Catch ex As Exception
    End Try
    Dim ids As New List(Of String)()
    For Each line As String In value.Split(New Char() {ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries)
        Dim body As String = line
        If body.IndexOf("#"c) >= 0 Then
            body = body.Substring(0, body.IndexOf("#"c))
        End If
        For Each token As String In body.Split(New Char() {" "c, ","c, ChrW(9)}, StringSplitOptions.RemoveEmptyEntries)
            If Not ids.Contains(token) Then
                ids.Add(token)
            End If
        Next
    Next
    Return ids
End Function

Function SelectDesigns(designs As Object, only As List(Of String)) As Object
    ' Only the listed recipes, in the builder's own order; an unknown id stops the run before anything is built.
    If only Is Nothing Then
        Return designs
    End If
    If only.Contains("A27a") AndAlso Not only.Contains("A27b") Then
        only = New List(Of String)(only)
        only.Add("A27b")
    End If
    Dim picked As New List(Of Object)()
    Dim known As New List(Of String)()
    For Each design As Object In designs
        known.Add(CStr(design("id")))
        If only.Contains(CStr(design("id"))) Then
            picked.Add(design)
        End If
    Next
    Dim unknown As New List(Of String)()
    For Each name As String In only
        If Not known.Contains(name) Then
            unknown.Add(name)
        End If
    Next
    If unknown.Count > 0 Then
        Throw New Exception("Unknown recipe identifier(s): " & String.Join(", ", unknown.ToArray()))
    End If
    Return picked.ToArray()
End Function

Function LoadPriorResults(root As String, serializer As FixtureJson) As List(Of Object)
    Dim rows As New List(Of Object)()
    Dim resultsPath As String = System.IO.Path.Combine(root, "results.json")
    Try
        If System.IO.File.Exists(resultsPath) Then
            For Each row As Object In CType(serializer.DeserializeObject(System.IO.File.ReadAllText(resultsPath)), System.Collections.IEnumerable)
                If TypeOf row Is Dictionary(Of String, Object) AndAlso CType(row, Dictionary(Of String, Object)).ContainsKey("id") Then
                    rows.Add(row)
                End If
            Next
        End If
    Catch ex As Exception
        rows.Clear()
    End Try
    Return rows
End Function

Function IsBuilt(root As String, row As Object) As Boolean
    ' Built: status ok and every file it names is in the folder.
    Dim found As Integer = 0
    If CStr(row("status")) <> "ok" Then
        Return False
    End If
    For Each fileName As Object In CType(row("files"), System.Collections.IEnumerable)
        If Not System.IO.File.Exists(System.IO.Path.Combine(root, CStr(fileName))) Then
            Return False
        End If
        found += 1
    Next
    Return found > 0
End Function

Function MergeResults(prior As List(Of Object), rows As List(Of Object)) As List(Of Object)
    ' Earlier rows stay; a recipe run again replaces its row; skipped_built never replaces the ok row it points at.
    Dim merged As New List(Of Object)(prior)
    For Each row As Object In rows
        Dim at As Integer = -1
        For i As Integer = 0 To merged.Count - 1
            If CStr(merged(i)("id")) = CStr(row("id")) Then
                at = i
            End If
        Next
        If CStr(row("status")) = "skipped_built" Then
            If at < 0 Then
                merged.Add(row)
            End If
        ElseIf at < 0 Then
            merged.Add(row)
        Else
            merged(at) = row
        End If
    Next
    Return merged
End Function

Function NewOutputFolder(parent As String, baseName As String) As String
    ' Never reuse an existing folder: take the first of base, base-2, base-3, ... that does not exist.
    Directory.CreateDirectory(parent)
    Dim number As Integer = 1
    Do
        Dim candidate As String = System.IO.Path.Combine(parent, If(number = 1, baseName, baseName & "-" & CStr(number)))
        If Not Directory.Exists(candidate) AndAlso Not System.IO.File.Exists(candidate) Then
            Directory.CreateDirectory(candidate)
            Return candidate
        End If
        number += 1
    Loop
End Function

Function G(o As Object, key As String, fallback As Object) As Object
    If o.ContainsKey(key) Then
        Return o(key)
    End If
    Return fallback
End Function

Function Token(value As String) As String
    Return Regex.Replace(value, "[^A-Za-z0-9_.-]", "-")
End Function

Function SafeError(value As String, root As String) As String
    Dim text As String = Regex.Replace(value.Replace(root, "<output>"), "[A-Za-z]:[\\/][^\r\n""']+", "<path>")
    Return Regex.Replace(text, "\\\\[^\\\s""']+\\[^\r\n""']*", "<path>")   ' a UNC path
End Function

Sub Preflight(o As Object)
    If CStr(o("type")) = "sketch" AndAlso o.ContainsKey("name") Then
        splitSketchNames.Add(CStr(o("name")))
    End If
    If CStr(o("type")) = "drawing" Then
        Throw New NotSupportedException("drawing: the Python builder (build_inventor.py) builds drawings; the iLogic rule does not script them")
    End If
    Dim supported As String = "|sketch|extrude|revolve|hole|fillet|fillet_variable|chamfer|pattern_rect|pattern_circ|shell|loft|sweep|thread|assembly|sheetmetal|app_specific|"
    If Not supported.Contains("|" & CStr(o("type")) & "|") Then
        Throw New NotSupportedException(CStr(o("type")) & ": native adapter not implemented")
    End If
    If CStr(o("type")) = "app_specific" Then
        If CStr(o("app")) <> "inventor" OrElse Not "|work_plane|parameter|mirror|coil|sketch3d|split|interpolation_spline_sketch|view_representation|appearance|model_state|".Contains("|" & CStr(o("op")) & "|") Then
            Throw New NotSupportedException("app_specific " & CStr(o("op")) & ": native adapter not implemented")
        End If
    End If
    If CStr(o("type")) = "app_specific" AndAlso CStr(o("op")) = "model_state" AndAlso CInt(app.SoftwareVersion.Major) < 26 Then
        Throw New NotSupportedException("needs Inventor 2022+; app_specific model_state: model states do not exist before 2022")
    End If
    If CStr(o("type")) = "app_specific" AndAlso CStr(o("op")) = "coil" Then
        Dim p As Object = o("params")
        If Not "|pitch_revolution|revolution_height|pitch_height|spiral|".Contains("|" & CStr(p("size_type")) & "|") Then
            Throw New NotSupportedException("coil size type " & CStr(p("size_type")))
        End If
        If CDbl(G(p, "taper", 0)) <> 0 OrElse CStr(G(p, "ends", "default")) <> "default" Then
            Throw New NotSupportedException("coil taper/ends overrides: not scripted")
        End If
    End If
    If CStr(o("type")) = "app_specific" AndAlso CStr(o("op")) = "sketch3d" Then
        For Each entity As Object In o("params")("entities")
            If CStr(entity("type")) <> "line" Then
                Throw New NotSupportedException("3D sketch entity " & CStr(entity("type")) & ": only 3D lines are scripted")
            End If
        Next
    End If
    If CStr(o("type")) = "app_specific" AndAlso CStr(o("op")) = "split" Then
        Dim p As Object = o("params")
        If Not (TypeOf p("tool") Is Dictionary(Of String, Object) OrElse (TypeOf p("tool") Is String AndAlso (surfaceNames.Contains(CStr(p("tool"))) OrElse (CStr(p("method")) = "face" AndAlso splitSketchNames.Contains(CStr(p("tool"))))))) OrElse Not "|solid|trim|face|".Contains("|" & CStr(p("method")) & "|") Then
            Throw New NotSupportedException("split requires a work-plane tool, an earlier surface or (face mode only) an earlier named sketch, and solid, trim or face mode")
        End If
    End If
    If CStr(o("type")) = "fillet_variable" Then
        If G(o, "intermediate_points", New Object() {}).Length > 0 OrElse CStr(G(o, "transition", "default")) <> "default" Then
            Throw New NotSupportedException("variable fillet intermediate points/transition: native adapter not implemented")
        End If
    End If
    If CStr(o("type")) = "sheetmetal" Then
        Dim action As String = CStr(G(o, "action", "unknown"))
        Dim parameters As Object = G(o, "app", New Dictionary(Of String, Object)())
        If Not "|base_flange|face|flange|flat_pattern|corner_round|contour_flange|bend|unfold|refold|cut|hem|".Contains("|" & action & "|") Then
            Throw New NotSupportedException("sheetmetal " & action & ": native adapter not implemented")
        End If
        If action = "cut" AndAlso CStr(G(parameters, "extent", "")) <> "through_all" Then
            Throw New NotSupportedException("sheetmetal cut: only through_all is scripted")
        End If
        If (action = "unfold" OrElse action = "refold") AndAlso CStr(G(parameters, "bend", "")) <> "flange_bend" Then
            Throw New NotSupportedException("sheetmetal unfold/refold: requires an unambiguous flange_bend reference")
        End If
        If action = "corner_round" AndAlso G(parameters, "corners", New Object() {}).Length = 0 Then
            Throw New NotSupportedException("sheetmetal corner_round needs corner points")
        End If
        If action = "contour_flange" Then
            Dim contourExtent As String = CStr(G(parameters, "extent", "distance"))
            If contourExtent <> "distance" AndAlso contourExtent <> "edge" Then
                Throw New NotSupportedException("sheetmetal contour_flange by edge extent: a contour flange attached to an edge needs a straight edge that touches the sketch plane")
            End If
            If contourExtent = "distance" AndAlso Not parameters.ContainsKey("width") Then
                Throw New NotSupportedException("sheetmetal contour_flange by edge extent: a contour flange attached to an edge needs a straight edge that touches the sketch plane")
            End If
            If contourExtent = "edge" AndAlso Not parameters.ContainsKey("edge") Then
                Throw New NotSupportedException("sheetmetal contour_flange by edge extent: a contour flange attached to an edge needs a straight edge that touches the sketch plane")
            End If
        End If
        If action = "hem" Then
            Dim hemDirection As String = CStr(G(parameters, "direction", ""))
            If Not parameters.ContainsKey("edge") OrElse Not "|single|double|teardrop|rolled|".Contains("|" & CStr(G(parameters, "hem_type", "")) & "|") OrElse hemDirection.Length <> 2 OrElse Not "+-".Contains(hemDirection.Substring(0, 1)) OrElse Not "XYZ".Contains(hemDirection.Substring(1)) Then
                Throw New NotSupportedException("sheetmetal hem: hem needs one flange_free_edge, a single/double/teardrop/rolled type and a -/+ X/Y/Z fold direction")
            End If
        End If
        If action = "flange" Then
            Dim allowed As String = "|edges|height|angle|direction|height_datum|bend_position|bend_radius|corner_relief|corner_relief_size|corner_gap|bend_relief|bend_relief_width|bend_relief_depth|bend_transition|width_type|width|offset|from_corner|offset1|offset2|"
            For Each key As String In parameters.Keys
                If Not allowed.Contains("|" & key & "|") Then
                    Throw New NotSupportedException("sheetmetal flange overrides " & key & ": this flange override is not implemented")
                End If
            Next
            If CStr(G(parameters, "bend_position", "default")) <> "default" Then
                Throw New NotSupportedException("sheetmetal flange bend_position: FlangeDefinition has no bend-position member (HeightDatumType is the only placement option the Inventor API exposes)")
            End If
            If CStr(G(parameters, "height_datum", "default")) <> "default" AndAlso CStr(G(parameters, "height_datum", "default")) <> "alternative_default_record_option" Then
                Throw New NotSupportedException("sheetmetal flange height_datum " & CStr(parameters("height_datum")) & ": this flange override is not implemented")
            End If
            If Not "|default|round|straight|tear|".Contains("|" & CStr(G(parameters, "bend_relief", "default")) & "|") Then
                Throw New NotSupportedException("sheetmetal flange bend_relief " & CStr(parameters("bend_relief")) & ": this flange override is not implemented")
            End If
            Dim widthKind As String = CStr(G(parameters, "width_type", ""))
            If widthKind <> "" AndAlso widthKind <> "width" AndAlso widthKind <> "offset" Then
                Throw New NotSupportedException("sheetmetal flange width_type " & widthKind & ": this flange override is not implemented")
            End If
            If widthKind = "width" AndAlso Not (parameters.ContainsKey("width") AndAlso parameters.ContainsKey("offset") AndAlso parameters.ContainsKey("from_corner")) Then
                Throw New NotSupportedException("sheetmetal flange width needs width, offset and from_corner")
            End If
            If widthKind = "offset" AndAlso Not (parameters.ContainsKey("offset1") AndAlso parameters.ContainsKey("offset2")) Then
                Throw New NotSupportedException("sheetmetal flange offset width needs offset1 and offset2")
            End If
        End If
        If CStr(G(parameters, "save_state", "folded")) <> "folded" Then
            Throw New NotSupportedException("sheetmetal flat pattern saved state: native adapter not implemented")
        End If
    End If
    If CStr(o("type")) = "sketch" Then
        For Each entity As Object In o("entities")
            If Not "|rect_center|rect_2pt|circle|line|arc|point|".Contains("|" & CStr(entity("type")) & "|") Then
                Throw New NotSupportedException("sketch entity " & CStr(entity("type")) & ": native adapter not implemented")
            End If
        Next
    End If
    If CStr(o("type")) = "sketch" Then
        For Each corner As Object In G(o, "fillets", New Object() {})
            If Not corner.ContainsKey("at") OrElse Not corner.ContainsKey("r") Then
                Throw New NotSupportedException("sketch fillets need at and r")
            End If
        Next
    End If
    If "|extrude|revolve|sweep|loft|".Contains("|" & CStr(o("type")) & "|") AndAlso o.ContainsKey("profile") Then
        If TypeOf o("profile") Is Dictionary(Of String, Object) OrElse TypeOf o("profile") Is Object() Then
            Dim picks As Object() = If(TypeOf o("profile") Is Object(), o("profile"), New Object() {o("profile")})
            Dim names As New HashSet(Of String)()
            For Each pick As Object In picks
                If Not TypeOf pick Is Dictionary(Of String, Object) OrElse Not pick.ContainsKey("pick") OrElse pick("pick").Length <> 3 Then
                    Throw New NotSupportedException("profile region picks need a world point per region")
                End If
                names.Add(CStr(G(pick, "sketch", "")))
            Next
            If picks.Length = 0 OrElse names.Count <> 1 Then
                Throw New NotSupportedException("profile region picks across several sketches: one sketch per feature")
            End If
        End If
    End If
    If CStr(o("type")) = "extrude" Then
        If CBool(G(o, "surface", False)) Then
            If CStr(G(o, "extent", "distance")) <> "distance" OrElse CStr(G(o, "profile", "last")) <> "last" OrElse Not o.ContainsKey("name") Then
                Throw New NotSupportedException("extrude surface: only a named surface from the last sketch with a distance is scripted")
            End If
            surfaceNames.Add(CStr(o("name")))
        End If
        If CStr(G(o, "direction", "+")) = "two_sides" AndAlso Not o.ContainsKey("distance2") Then
            Throw New NotSupportedException("extrude two_sides needs distance2")
        End If
        If o.ContainsKey("distance2") AndAlso CStr(G(o, "direction", "+")) <> "two_sides" Then
            Throw New NotSupportedException("extrude distance2 without two_sides")
        End If
        If Not "|distance|through_all|to_face|between|".Contains("|" & CStr(G(o, "extent", "distance")) & "|") Then
            Throw New NotSupportedException("extrude extent " & CStr(o("extent")) & ": native adapter not implemented")
        End If
        If CStr(G(o, "extent", "distance")) = "to_face" AndAlso Not (o.ContainsKey("to_face") OrElse o.ContainsKey("to_plane")) Then
            Throw New NotSupportedException("extrude to_face needs to_face or to_plane")
        End If
        If CStr(G(o, "extent", "distance")) = "between" AndAlso Not (o.ContainsKey("from_plane") AndAlso o.ContainsKey("to_plane")) Then
            Throw New NotSupportedException("extrude between needs from_plane and to_plane")
        End If
    End If
End Sub

Function MetricTemplate(docType As Integer) As String
    ' https://help.autodesk.com/cloudhelp/2026/ENU/Inventor-API/files/SystemOfMeasureEnum.htm
    ' "" when this install has no metric template (inch-only or custom company templates).
    Const kMetricSystemOfMeasure As Integer = 8962
    Try
        Dim template As String = CStr(app.FileManager.GetTemplateFile(docType, kMetricSystemOfMeasure))
        If String.IsNullOrEmpty(template) OrElse Not System.IO.File.Exists(template) Then
            Return ""
        End If
        Return template
    Catch ex As Exception
        Return ""
    End Try
End Function

Function DefaultTemplate(docType As Integer) As String
    Try
        Dim template As String = CStr(app.FileManager.GetTemplateFile(docType))
        If String.IsNullOrEmpty(template) OrElse Not System.IO.File.Exists(template) Then
            Return ""
        End If
        Return template
    Catch ex As Exception
        Return ""
    End Try
End Function

Function UnitsEnum(name As String) As Integer
    For Each loaded As System.Reflection.Assembly In AppDomain.CurrentDomain.GetAssemblies()
        Dim enumType As Type = loaded.GetType("Inventor.UnitsTypeEnum", False)
        If enumType IsNot Nothing Then
            Return CInt([Enum].Parse(enumType, name))
        End If
    Next
    ' Interop not loaded: UnitsTypeEnum values from https://help.autodesk.com/cloudhelp/2026/ENU/Inventor-API/files/UnitsTypeEnum.htm
    Select Case name
        Case "kMillimeterLengthUnits"
            Return 11269
        Case "kDegreeAngleUnits"
            Return 11279
        Case "kKilogramMassUnits"
            Return 11283
    End Select
    Throw New Exception("Unknown units constant " & name)
End Function

' --- Volunteer-run lessons (2026-12-01): one preflight, a template chain, run in parts, the Desktop hand-off ---
' Everything runs inside Inventor: no other program is started and no second script is run.
Private templateChosen As New Dictionary(Of Integer, String)()   ' document type -> the template file chosen once for this run ("" = the API's blank document)
Private templateMetric As New Dictionary(Of Integer, Boolean)()
Private templateStep As New Dictionary(Of Integer, String)()
Private lastDocType As Integer = 12290
Private Const StopPrefix As String = "Stopped before recipe 1: "
Private Const PartSizeDefault As Integer = 20
Private Const PartsFile As String = "fixture-parts.json"
Private Const StepTranslatorId As String = "{90AF7F40-0C01-11D5-8E83-0010B541CD80}"
Private Const TemplateSearchDepth As Integer = 5
Private Const TemplateSearchEntries As Integer = 4000

Function TemplateKind(docType As Integer) As String
    If docType = 12291 Then
        Return "assembly"
    End If
    Return "part"
End Function

Function TemplateSuffix(docType As Integer) As String
    If docType = 12291 Then
        Return ".iam"
    End If
    Return ".ipt"
End Function

Function IsMetricName(path As String) As Boolean
    Dim text As String = path.ToLowerInvariant()
    Return text.Contains("metric") OrElse text.Contains("(mm)") OrElse text.Contains("_mm")
End Function

Function TemplateStopMessage(docType As Integer) As String
    Dim kind As String = TemplateKind(docType)
    Return StopPrefix & "Inventor has no " & kind & " template that makes a document: nothing was built. Run the Inventor installer, choose Modify and add the templates (the Metric ones), or in Inventor use New and pick a " & kind & " template once, then run this again. You can also set FIXTURE_TEMPLATE_" & kind.ToUpperInvariant() & " to the template file."
End Function

Function TemplateSearchRoots() As List(Of String)
    ' Where Inventor's templates live, from Inventor itself and the machine-wide Windows folders (never the user's profile).
    Dim roots As New List(Of String)()
    Try
        roots.Add(CStr(app.DesignProjectManager.ActiveDesignProject.TemplatesPath))
    Catch ex As Exception
    End Try
    Try
        Dim install As String = CStr(app.InstallPath)
        If Not String.IsNullOrEmpty(install) Then
            roots.Add(System.IO.Path.Combine(install, "Templates"))
            roots.Add(System.IO.Path.Combine(System.IO.Path.GetDirectoryName(install.TrimEnd("\"c, "/"c)), "Templates"))
        End If
    Catch ex As Exception
    End Try
    Dim common As String = If(System.Environment.GetEnvironmentVariable("PROGRAMDATA"), "")
    If Not String.IsNullOrEmpty(common) Then
        roots.Add(System.IO.Path.Combine(common, "Autodesk"))
    End If
    Dim publicRoot As String = If(System.Environment.GetEnvironmentVariable("PUBLIC"), "")
    If Not String.IsNullOrEmpty(publicRoot) Then
        roots.Add(System.IO.Path.Combine(System.IO.Path.Combine(publicRoot, "Documents"), "Autodesk"))
    End If
    Dim programs As String = If(System.Environment.GetEnvironmentVariable("PROGRAMFILES"), "")
    If Not String.IsNullOrEmpty(programs) Then
        roots.Add(System.IO.Path.Combine(programs, "Autodesk"))
    End If
    Dim kept As New List(Of String)()
    For Each root As String In roots
        If Not String.IsNullOrEmpty(root) AndAlso root.Trim() <> "" AndAlso root.Trim() <> "." AndAlso Not kept.Contains(root) Then
            kept.Add(root)
        End If
    Next
    Return kept
End Function

Function FindTemplates(roots As List(Of String), suffix As String) As List(Of String)
    ' Recursive, case-insensitive, bounded by folder depth and by the number of directory entries looked at. Best first: a metric name, Standard, the name.
    Dim ranked As New SortedDictionary(Of String, String)()
    Dim looked As Integer = 0
    Dim pending As New Stack(Of KeyValuePair(Of String, Integer))()
    For index As Integer = roots.Count - 1 To 0 Step -1
        pending.Push(New KeyValuePair(Of String, Integer)(roots(index), 0))
    Next
    Do While pending.Count > 0 AndAlso looked < TemplateSearchEntries
        Dim item As KeyValuePair(Of String, Integer) = pending.Pop()
        Dim files As String() = New String() {}
        Dim folders As String() = New String() {}
        Try
            files = Directory.GetFiles(item.Key)
            If item.Value < TemplateSearchDepth Then
                folders = Directory.GetDirectories(item.Key)
            End If
        Catch ex As Exception
        End Try
        looked += files.Length + folders.Length + 1
        For Each file As String In files
            If file.ToLowerInvariant().EndsWith(suffix) Then
                Dim key As String = If(IsMetricName(file), "0", "1") & If(System.IO.Path.GetFileName(file).ToLowerInvariant().StartsWith("standard"), "0", "1") & file.ToLowerInvariant()
                If Not ranked.ContainsKey(key) Then
                    ranked.Add(key, file)
                End If
            End If
        Next
        For Each folder As String In folders
            pending.Push(New KeyValuePair(Of String, Integer)(folder, item.Value + 1))
        Next
    Loop
    Return New List(Of String)(ranked.Values)
End Function

Function PickTemplateFile(docType As Integer) As String
    ' One file picker (a Windows dialog, loaded by name so the rule needs no extra reference). "" when it is cancelled or cannot be shown.
    Try
        Dim dialogType As Type = Type.GetType("System.Windows.Forms.OpenFileDialog, System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089")
        Dim dialog As Object = Activator.CreateInstance(dialogType)
        dialog.Title = "Pick an Inventor " & TemplateKind(docType) & " template"
        dialog.Filter = "Inventor " & TemplateKind(docType) & " template (*" & TemplateSuffix(docType) & ")|*" & TemplateSuffix(docType)
        If CInt(dialog.ShowDialog()) = 1 Then
            Return CStr(dialog.FileName)
        End If
    Catch ex As Exception
    End Try
    Return ""
End Function

Function TemplateWorks(docType As Integer, path As String, metric As Boolean, stepName As String) As Boolean
    ' Make one test document from the choice and close it again; a choice that cannot make one is not a choice.
    templateChosen(docType) = path
    templateMetric(docType) = metric
    templateStep(docType) = stepName
    Try
        Dim test As Object = AddTemplateDocument(docType, New List(Of String)(), False)
        Try
            test.Close(True)
        Catch ex As Exception
        End Try
        Return True
    Catch ex As Exception
        templateChosen.Remove(docType)
        templateMetric.Remove(docType)
        templateStep.Remove(docType)
        Return False
    End Try
End Function

Sub ResolveTemplate(docType As Integer, memoryFile As String, unattended As Boolean, serializer As FixtureJson)
    ' One template kind, once per run: configured, default, a bounded search of the known folders, the remembered choice or one picker, the API's
    ' blank document. Each choice after Inventor's own default is proved with a test document. When all of that fails the run stops once.
    Dim kind As String = TemplateKind(docType)
    Dim configured As String = If(System.Environment.GetEnvironmentVariable("FIXTURE_TEMPLATE_" & kind.ToUpperInvariant()), "").Trim().Trim(""""c)
    If configured <> "" Then
        If Not System.IO.File.Exists(configured) Then
            Throw New InvalidOperationException(StopPrefix & "FIXTURE_TEMPLATE_" & kind.ToUpperInvariant() & " names a file that is not there. Fix the name or clear the setting, then run this again.")
        End If
        If TemplateWorks(docType, configured, IsMetricName(configured), "configured") Then
            Return
        End If
    End If
    Dim metric As String = MetricTemplate(docType)
    If metric <> "" Then
        templateChosen(docType) = metric
        templateMetric(docType) = True
        templateStep(docType) = "default"
        Return
    End If
    Dim standard As String = DefaultTemplate(docType)
    If standard <> "" Then
        templateChosen(docType) = standard
        templateMetric(docType) = False
        templateStep(docType) = "default"
        Return
    End If
    Dim tried As Integer = 0
    For Each found As String In FindTemplates(TemplateSearchRoots(), TemplateSuffix(docType))
        tried += 1
        If tried > 5 Then
            Exit For
        End If
        If TemplateWorks(docType, found, IsMetricName(found), "search") Then
            Return
        End If
    Next
    Dim remembered As String = ""
    Dim memory As New Dictionary(Of String, Object)()
    Try
        If System.IO.File.Exists(memoryFile) Then
            memory = CType(serializer.DeserializeObject(System.IO.File.ReadAllText(memoryFile)), Dictionary(Of String, Object))
            If memory.ContainsKey(kind) Then
                remembered = CStr(memory(kind))
            End If
        End If
    Catch ex As Exception
        memory = New Dictionary(Of String, Object)()
    End Try
    If remembered <> "" AndAlso System.IO.File.Exists(remembered) AndAlso TemplateWorks(docType, remembered, IsMetricName(remembered), "remembered") Then
        Return
    End If
    If Not unattended Then
        Dim picked As String = PickTemplateFile(docType)
        If picked <> "" AndAlso System.IO.File.Exists(picked) AndAlso TemplateWorks(docType, picked, IsMetricName(picked), "remembered") Then
            Try
                memory(kind) = picked
                System.IO.File.WriteAllText(memoryFile, serializer.Serialize(memory), New System.Text.UTF8Encoding(False))
            Catch ex As Exception
            End Try
            Return
        End If
    End If
    If TemplateWorks(docType, "", False, "blank") Then
        Return
    End If
    Throw New InvalidOperationException(TemplateStopMessage(docType))
End Sub

Function AddinState(classId As String) As Integer
    ' 1 loaded (switched on here when it was off), 0 missing or stays off, -1 Inventor cannot say.
    Dim item As Object = Nothing
    Try
        item = app.ApplicationAddIns.ItemById(classId)
    Catch ex As Exception
        Return 0
    End Try
    Try
        If CBool(item.Activated) Then
            Return 1
        End If
    Catch ex As Exception
        Return -1
    End Try
    Try
        item.Activate()
        Return If(CBool(item.Activated), 1, 0)
    Catch ex As Exception
        Return 0
    End Try
End Function

Sub Preflight(output As String, designs As Object, unattended As Boolean, serializer As FixtureJson)
    ' Everything the run depends on, checked once before recipe 1: the output folder, the STEP translator, one template per document kind.
    ' The first broken precondition stops the run with one message that names the exact menu or setting.
    Try
        Directory.CreateDirectory(output)
        Dim probe As String = System.IO.Path.Combine(output, "write-test-" & CStr(System.Diagnostics.Process.GetCurrentProcess().Id) & ".tmp")
        Using test As New FileStream(probe, FileMode.Create, FileAccess.Write, FileShare.None, 1, System.IO.FileOptions.DeleteOnClose)
            test.WriteByte(1)
        End Using
    Catch ex As Exception
        Throw New InvalidOperationException(StopPrefix & "The output folder cannot be written to: nothing was built. Pick another folder outside your user profile (for example C:\Users\Public\FixtureOut) and run this again.")
    End Try
    If AddinState(StepTranslatorId) = 0 Then
        Throw New InvalidOperationException(StopPrefix & "Inventor's STEP translator add-in is off: nothing was built. In Inventor choose Tools > Add-Ins, select the STEP translator, tick Loaded and Load Automatically, click OK, then run this again.")
    End If
    Dim wantPart As Boolean = False
    Dim wantAssembly As Boolean = False
    For Each design As Object In designs
        If Not CBool(G(design, "scripted", True)) Then
            Continue For
        End If
        Dim isAssembly As Boolean = False
        Dim isDrawing As Boolean = False
        For Each operation As Object In design("ops")
            If CStr(operation("type")) = "assembly" Then
                isAssembly = True
            End If
            If CStr(operation("type")) = "drawing" Then
                isDrawing = True
            End If
        Next
        If isAssembly Then
            wantAssembly = True
        ElseIf Not isDrawing Then
            wantPart = True
        End If
    Next
    templateChosen.Clear()
    templateMetric.Clear()
    templateStep.Clear()
    Dim memoryFile As String = System.IO.Path.Combine(output, "fixture-templates.json")
    If wantPart Then
        ResolveTemplate(12290, memoryFile, unattended, serializer)
    End If
    If wantAssembly Then
        ResolveTemplate(12291, memoryFile, unattended, serializer)
    End If
End Sub

Function RepeatedFailure(rows As List(Of Object)) As Boolean
    ' The first 3 recipes all failed with the same error and nothing has worked yet: one cause, so stop and say it once.
    If rows.Count < 3 Then
        Return False
    End If
    For Each row As Object In rows
        If CStr(row("status")) = "ok" Then
            Return False
        End If
    Next
    For index As Integer = 0 To 2
        If CStr(rows(index)("status")) <> "failed" OrElse CStr(rows(index)("error")) = "" OrElse CStr(rows(index)("error")) <> CStr(rows(0)("error")) Then
            Return False
        End If
    Next
    Return True
End Function

Function ReadParts(output As String, serializer As FixtureJson) As Dictionary(Of String, Object)
    Try
        Dim partsPath As String = System.IO.Path.Combine(output, PartsFile)
        If System.IO.File.Exists(partsPath) Then
            Return CType(serializer.DeserializeObject(System.IO.File.ReadAllText(partsPath)), Dictionary(Of String, Object))
        End If
    Catch ex As Exception
    End Try
    Return New Dictionary(Of String, Object)()
End Function

Sub CheckZip(zipPath As String)
    ' Open the zip and read every entry to its end: a zip that does not pass is never handed over.
    Using zipRead As New FileStream(zipPath, FileMode.Open, FileAccess.Read, FileShare.Read), archive As New ZipArchive(zipRead, ZipArchiveMode.Read)
        For Each entry As ZipArchiveEntry In archive.Entries
            Dim total As Long = 0
            Dim buffer(65535) As Byte
            Using data As Stream = entry.Open()
                Dim count As Integer = data.Read(buffer, 0, buffer.Length)
                Do While count > 0
                    total += count
                    count = data.Read(buffer, 0, buffer.Length)
                Loop
            End Using
            If total <> entry.Length Then
                Throw New InvalidDataException("the zip is damaged at " & entry.FullName)
            End If
        Next
    End Using
End Sub

Function HandOff(zipPath As String) As String
    ' Copy only the finished, checked zip to the Desktop as Windows resolves it (building stays in the neutral folder: Inventor stamps the save path
    ' into its files). The path to attach: the Desktop copy, or the zip where it is when there is no Desktop or the copy fails.
    Try
        CheckZip(zipPath)
        Dim desktopFolder As String = System.Environment.GetFolderPath(System.Environment.SpecialFolder.DesktopDirectory)
        If String.IsNullOrEmpty(desktopFolder) OrElse Not Directory.Exists(desktopFolder) Then
            Return zipPath
        End If
        Dim stem As String = System.IO.Path.GetFileNameWithoutExtension(zipPath)
        For number As Integer = 1 To 999
            Dim target As String = System.IO.Path.Combine(desktopFolder, If(number = 1, stem, stem & "-" & CStr(number)) & ".zip")
            If Not System.IO.File.Exists(target) Then
                System.IO.File.Copy(zipPath, target, False)
                CheckZip(target)
                Return target
            End If
        Next
    Catch ex As Exception
    End Try
    Return zipPath
End Function

' The template chosen once for this run, else the metric template when it exists, else Inventor's default template set to millimeters, degrees
' and kilograms (noted in the row).
Function AddTemplateDocument(docType As Integer, notes As List(Of String), Optional visible As Boolean = True) As Object
    Dim template As String = ""
    Dim fallback As String = ""
    Dim blank As Boolean = False
    If templateChosen.ContainsKey(docType) Then
        If templateMetric(docType) Then
            template = templateChosen(docType)
        Else
            fallback = templateChosen(docType)
            blank = (fallback = "")
        End If
    Else
        template = MetricTemplate(docType)
    End If
    If template <> "" Then
        Return app.Documents.Add(docType, template, visible)
    End If
    Dim made As Object = Nothing
    Try
        made = app.Documents.Add(docType, If(blank, "", If(fallback <> "", fallback, DefaultTemplate(docType))), visible)
    Catch ex As Exception
        Throw New Exception("No template available for document type " & CStr(docType) & ": this Inventor has no metric template and its default template could not make a document (" & ex.Message & ")", ex)
    End Try
    Try
        Dim units As Object = made.UnitsOfMeasure
        units.LengthUnits = UnitsEnum("kMillimeterLengthUnits")
        units.AngleUnits = UnitsEnum("kDegreeAngleUnits")
        units.MassUnits = UnitsEnum("kKilogramMassUnits")
        If CInt(units.LengthUnits) <> UnitsEnum("kMillimeterLengthUnits") OrElse CInt(units.AngleUnits) <> UnitsEnum("kDegreeAngleUnits") Then
            Throw New Exception("the units did not read back as millimeters and degrees")
        End If
    Catch ex As Exception
        Try
            made.Close(True)
        Catch
        End Try
        Throw New Exception("Could not set millimeters on the document made from Inventor's default template for document type " & CStr(docType) & " (" & ex.Message & ")", ex)
    End Try
    notes.Add("used the default template (no standard metric template found); units set to millimeters")
    Return made
End Function


Function P3(a As Object) As Object
    Return app.TransientGeometry.CreatePoint(CDbl(a(0))/10, CDbl(a(1))/10, CDbl(a(2))/10)
End Function

Function Local2(a As Object) As Double()
    If a.Length = 3 Then
        Dim point As Object = sk.ModelToSketchSpace(P3(a))
        Return New Double() {point.X*10, point.Y*10}
    End If
    Return New Double() {CDbl(a(0)), CDbl(a(1))}
End Function

Function P2(a As Object) As Object
    Dim local As Double() = Local2(a)
    Return app.TransientGeometry.CreatePoint2d(local(0)/10, local(1)/10)
End Function

Function Plane(value As Object) As Object
    If TypeOf value Is String Then
        Select Case CStr(value)
            Case "YZ"
                Return cd.WorkPlanes.Item(1)
            Case "XZ"
                Return cd.WorkPlanes.Item(2)
            Case Else
                Return cd.WorkPlanes.Item(3)
        End Select
    End If
    Dim basis As String
    Dim offset As Double
    If value.ContainsKey("normal") Then
        Dim bases As String() = {"YZ", "XZ", "XY"}
        basis = bases("XYZ".IndexOf(CStr(value("normal"))))
        offset = CDbl(value("origin")("XYZ".IndexOf(CStr(value("normal")))))
    Else
        basis = CStr(value("base"))
        offset = CDbl(value("offset"))
    End If
    Dim key As String = basis & ":" & CStr(offset)
    If planes.ContainsKey(key) Then
        Return planes(key)
    End If
    ' The XZ origin plane's native normal points -Y on newer Inventor and +Y on 2016: try the newer sign, measure where the
    ' plane landed and redo it on the other side when it is not at the asked position.
    Dim signed As Double = If(basis = "XZ", -offset, offset)
    Dim result As Object = cd.WorkPlanes.AddByPlaneAndOffset(Plane(basis), signed/10)
    Dim root As Object = result.Plane.RootPoint
    Dim landed As Double = If(basis = "YZ", CDbl(root.X), If(basis = "XZ", CDbl(root.Y), CDbl(root.Z)))*10
    If Math.Abs(landed - offset) > 0.001 Then
        result.Delete()
        result = cd.WorkPlanes.AddByPlaneAndOffset(Plane(basis), -signed/10)
    End If
    planes(key) = result
    Return result
End Function

Function Axis(value As String) As Object
    Return cd.WorkAxes.Item("XYZ".IndexOf(value)+1)
End Function

Function Collection(values As IEnumerable(Of Object), Optional kind As String = "Object") As Object
    Dim result As Object
    Select Case kind
        Case "Edge"
            result = app.TransientObjects.CreateEdgeCollection()
        Case "Face"
            result = app.TransientObjects.CreateFaceCollection()
        Case Else
            result = app.TransientObjects.CreateObjectCollection()
    End Select
    For Each value As Object In values
        result.Add(value)
    Next
    Return result
End Function

Function Reference(value As Object) As Object
    If value Is Nothing OrElse CStr(value) = "last" Then
        Return last
    End If
    Return refs(CStr(value))
End Function

Function Profile(value As Object) As Object
    If TypeOf value Is Dictionary(Of String, Object) OrElse TypeOf value Is Object() Then
        Return RegionProfile(value)
    End If
    Dim result As Object = lastProfile
    If value IsNot Nothing AndAlso CStr(value) <> "last" Then
        result = Reference(value)
    End If
    Try
        Return result.Profiles.AddForSolid()
    Catch ex As System.MissingMemberException
        Return result
    End Try
End Function

Function Outline(profilePath As Object) As List(Of Double())
    Dim points As New List(Of Double())()
    For i As Integer = 1 To profilePath.Count
        CheckClock()
        Dim entry As Object = profilePath.Item(i)
        Dim geometry As Object = entry.Curve
        Dim curveType As Integer = CInt(entry.CurveType)
        If curveType = 5252 OrElse curveType = 5253 Then
            ' Circle2d / Arc2d. Geometry is clipped and oriented by the profile.
            ' Read the curve once: a 0.001 rad step makes thousands of points, and a COM call per point took minutes on Inventor 2016.
            Dim start As Double = 0
            Dim sweep As Double = 2*Math.PI
            If curveType = 5253 Then
                start = CDbl(geometry.StartAngle)
                sweep = CDbl(geometry.SweepAngle)
            End If
            Dim radius As Double = CDbl(geometry.Radius)
            Dim centreX As Double = CDbl(geometry.Center.X)
            Dim centreY As Double = CDbl(geometry.Center.Y)
            Dim stepAngle As Double = Math.Min(0.001, 2*Math.Acos(Math.Max(-1, 1-0.000001/(radius*10))))
            Dim count As Integer = Math.Max(2, CInt(Math.Ceiling(Math.Abs(sweep)/stepAngle)))
            For j As Integer = 0 To count-1
                Dim angle As Double = start + sweep*j/count
                points.Add(New Double() {(centreX+radius*Math.Cos(angle))*10, (centreY+radius*Math.Sin(angle))*10})
            Next
        ElseIf curveType = 5251 Then
            points.Add(New Double() {geometry.StartPoint.X*10, geometry.StartPoint.Y*10})
        Else
            Throw New NotSupportedException("profile region picks over unsupported sketch curves")
        End If
    Next
    Return points
End Function

Function Inside(polygon As List(Of Double()), point As Double()) As Boolean
    Dim hit As Boolean = False
    For i As Integer = 0 To polygon.Count-1
        Dim a As Double() = polygon(i)
        Dim b As Double() = polygon((i+polygon.Count-1) Mod polygon.Count)
        If (a(1)>point(1)) <> (b(1)>point(1)) Then
            If point(0) < (b(0)-a(0))*(point(1)-a(1))/(b(1)-a(1))+a(0) Then
                hit = Not hit
            End If
        End If
    Next
    Return hit
End Function

Function OnBoundary(polygon As List(Of Double()), point As Double()) As Boolean
    For i As Integer = 0 To polygon.Count-1
        Dim a As Double() = polygon(i)
        Dim b As Double() = polygon((i+polygon.Count-1) Mod polygon.Count)
        Dim dx As Double = b(0)-a(0)
        Dim dy As Double = b(1)-a(1)
        Dim length2 As Double = dx*dx+dy*dy
        Dim t As Double = 0
        If length2 <> 0 Then
            t = Math.Max(0, Math.Min(1, ((point(0)-a(0))*dx+(point(1)-a(1))*dy)/length2))
        End If
        If Math.Sqrt((point(0)-a(0)-t*dx)^2+(point(1)-a(1)-t*dy)^2) <= 0.000101 Then
            Return True
        End If
    Next
    Return False
End Function

Function PolygonArea(polygon As List(Of Double())) As Double
    Dim total As Double = 0
    For i As Integer = 0 To polygon.Count-1
        Dim a As Double() = polygon(i)
        Dim b As Double() = polygon((i+polygon.Count-1) Mod polygon.Count)
        total += b(0)*a(1)-a(0)*b(1)
    Next
    Return Math.Abs(total)/2
End Function

Function RegionProfile(value As Object) As Object
    Dim picks As Object() = If(TypeOf value Is Object(), value, New Object() {value})
    Dim source As Object = lastProfile
    If picks(0).ContainsKey("sketch") Then
        source = Reference(picks(0)("sketch"))
    End If
    Dim previous As Object = sk
    sk = source
    Try
        Dim localPicks As New List(Of Double())()
        For Each pick As Object In picks
            localPicks.Add(Local2(pick("pick")))
        Next
        Dim result As Object = source.Profiles.AddForSolid(False)
        Dim paths As New List(Of Object)()
        Dim polygons As New List(Of List(Of Double()))()
        For i As Integer = 1 To result.Count
            paths.Add(result.Item(i))
            polygons.Add(Outline(result.Item(i)))
        Next
        Dim keep As New Dictionary(Of Integer, Boolean)()
        For Each point As Double() In localPicks
            Dim target As Integer = -1
            For i As Integer = 0 To paths.Count-1
                If OnBoundary(polygons(i), point) Then
                    Throw New Exception("Region pick lies on or within tolerance of a profile boundary")
                End If
                If Inside(polygons(i), point) Then
                    If target = -1 OrElse PolygonArea(polygons(i)) < PolygonArea(polygons(target)) Then
                        target = i
                    End If
                End If
            Next
            If target = -1 Then
                Throw New Exception("Region pick matched no closed region")
            End If
            keep(target) = True
            For j As Integer = 0 To paths.Count-1
                If j <> target AndAlso PolygonArea(polygons(j)) < PolygonArea(polygons(target)) AndAlso Not OnBoundary(polygons(target), polygons(j)(0)) AndAlso Inside(polygons(target), polygons(j)(0)) Then
                    Dim immediate As Boolean = True
                    For k As Integer = 0 To paths.Count-1
                        If k <> j AndAlso PolygonArea(polygons(j)) < PolygonArea(polygons(k)) AndAlso PolygonArea(polygons(k)) < PolygonArea(polygons(target)) AndAlso Inside(polygons(k), polygons(j)(0)) AndAlso Inside(polygons(target), polygons(k)(0)) Then
                            immediate = False
                        End If
                    Next
                    If immediate AndAlso Not keep.ContainsKey(j) Then
                        keep(j) = False
                    End If
                End If
            Next
        Next
        For Each index As Integer In keep.Keys
            result.Item(index + 1).AddsMaterial = keep(index)
        Next
        For i As Integer = paths.Count-1 To 0 Step -1
            If Not keep.ContainsKey(i) Then
                result.Item(i + 1).Delete()
            End If
        Next
        Return result
    Finally
        sk = previous
    End Try
End Function

Sub SketchFillet(corner As Object, lines As List(Of Object))
    Dim at As Double() = Local2(corner("at"))
    Dim touching As New List(Of Object)()
    Dim points As New List(Of Object)()
    For Each line As Object In lines
        Dim a As Object = line.StartSketchPoint.Geometry
        Dim b As Object = line.EndSketchPoint.Geometry
        If (Math.Abs(a.X*10-at(0))<0.0001 AndAlso Math.Abs(a.Y*10-at(1))<0.0001) OrElse (Math.Abs(b.X*10-at(0))<0.0001 AndAlso Math.Abs(b.Y*10-at(1))<0.0001) Then
            touching.Add(line)
            points.Add(tg.CreatePoint2d((a.X+b.X)/2, (a.Y+b.Y)/2))
        End If
    Next
    If touching.Count <> 2 Then
        Throw New Exception("Sketch fillet corner must match exactly two lines")
    End If
    sk.SketchArcs.AddByFillet(touching(0), touching(1), CDbl(corner("r"))/10, points(0), points(1))
End Sub

Function SketchCurves(source As Object) As Object
    Dim curves As New List(Of Object)()
    Dim entities As Object
    If source.Type = 83936256 Then
        entities = source.SketchEntities3D
    Else
        entities = source.SketchEntities
    End If
    For i As Integer = 1 To entities.Count
        Dim entity As Object = entities.Item(i)
        If entity.Type <> 83896576 AndAlso entity.Type <> 83937792 Then
            If Not entity.Construction Then curves.Add(entity)
        End If
    Next
    Return Collection(curves)
End Function

Function SelectorWhy(kind As String, query As Object) As String
    Dim why As String = ""
    If kind = "edge" Then
        If query.ContainsKey("dir") Then why &= ", direction " & CStr(query("dir"))
        If query.ContainsKey("tangent") Then why &= ", tangent given"
    ElseIf kind = "face" Then
        If query.ContainsKey("normal") Then why &= ", normal " & CStr(query("normal"))
    End If
    Return why
End Function

Function SelectGeometry(selector As Object, Optional localOnly As Boolean = False) As Object
    If CInt(app.SoftwareVersion.Major) < 22 Then
        If Not cd.Document.Update2(False) Then
            ' Inventor 2016 answers False while a profile sketch waits to be used (S09); a second plain Update decides.
            Try
                cd.Document.Update()
            Catch ex As Exception
                Throw New Exception("Inventor document update failed before selection: " & ex.Message)
            End Try
        End If
    End If
    Dim kind As String = ""
    For Each key As String In selector.Keys
        If "|edge|face|vertex|".Contains("|" & key & "|") Then
            kind = key
        End If
    Next
    If selector.ContainsKey("body") Then
        Throw New NotSupportedException("body-scoped B-rep selectors: native adapter not implemented")
    End If
    Dim occurrence As Object = Nothing
    Dim bodies As Object = Nothing
    If selector.ContainsKey("component") Then
        occurrence = Reference(selector("component"))
        bodies = If(localOnly, occurrence.Definition.SurfaceBodies, occurrence.SurfaceBodies)
    Else
        bodies = cd.SurfaceBodies
    End If
    Dim query As Object = selector(kind)
    Dim location As Object = query
    If kind = "edge" Then
        location = query("through")
    ElseIf kind = "face" Then
        location = query("contains")
    End If
    Dim point As Object = P3(location)
    Dim matches As New List(Of Object)()
    Dim tested As Integer = 0
    Dim nearest As Double = -1
    For i As Integer = 1 To bodies.Count
        Dim body As Object = bodies.Item(i)
        Dim entities As Object
        Select Case kind
            Case "edge"
                entities = body.Edges
            Case "face"
                entities = body.Faces
            Case Else
                entities = body.Vertices
        End Select
        For j As Integer = 1 To entities.Count
            Dim entity As Object = entities.Item(j)
            Dim gap As Double = CDbl(app.MeasureTools.GetMinimumDistance(entity, point))
            tested += 1
            If nearest < 0 OrElse gap < nearest Then
                nearest = gap
            End If
            If gap > 0.00001 Then
                Continue For
            End If
            If kind = "edge" AndAlso query.ContainsKey("dir") Then
                Dim vector As Object
                Try
                    vector = entity.Geometry.Direction
                Catch
                    Continue For
                End Try
                Dim components As Double() = {vector.X, vector.Y, vector.Z}
                If Math.Abs(Math.Abs(components("XYZ".IndexOf(CStr(query("dir")))))-1) > 0.000001 Then
                    Continue For
                End If
            End If
            If kind = "edge" AndAlso query.ContainsKey("tangent") Then
                Dim tangent As Double()
                Try
                    Dim vector As Object = entity.Geometry.Direction
                    tangent = New Double() {vector.X, vector.Y, vector.Z}
                Catch
                    Dim normal As Object = entity.Geometry.Normal
                    Dim center As Object = entity.Geometry.Center
                    Dim radial As Double() = {point.X-center.X, point.Y-center.Y, point.Z-center.Z}
                    tangent = New Double() {normal.Y*radial(2)-normal.Z*radial(1), normal.Z*radial(0)-normal.X*radial(2), normal.X*radial(1)-normal.Y*radial(0)}
                End Try
                Dim expected As Object = query("tangent")
                Dim dot As Double = 0
                Dim magA As Double = 0
                Dim magB As Double = 0
                For k As Integer = 0 To 2
                    dot += tangent(k)*CDbl(expected(k))
                    magA += tangent(k)*tangent(k)
                    magB += CDbl(expected(k))*CDbl(expected(k))
                Next
                If magA*magB = 0 OrElse Math.Abs(Math.Abs(dot/Math.Sqrt(magA*magB))-1) > 0.000001 Then
                    Continue For
                End If
            End If
            If kind = "face" AndAlso query.ContainsKey("normal") Then
                Dim coordinates As Double() = {CDbl(location(0))/10, CDbl(location(1))/10, CDbl(location(2))/10}
                Dim normals(2) As Double
                If TypeOf entity.Evaluator Is ComProxy Then
                    Dim normalArgs As Object() = {coordinates, normals}
                    CType(entity.Evaluator, ComProxy).InvokeNamed("GetNormalAtPoint", normalArgs)
                    normals = CType(normalArgs(1), Double())
                Else
                    entity.Evaluator.GetNormalAtPoint(coordinates, normals)
                End If
                Dim desired As String = CStr(query("normal"))
                Dim sign As Integer = If(desired.StartsWith("-"), -1, 1)
                If Math.Abs(normals("XYZ".IndexOf(desired.Substring(desired.Length-1))) * sign - 1) > 0.000001 Then
                    Continue For
                End If
            End If
            matches.Add(entity)
        Next
    Next
    If kind = "face" AndAlso matches.Count > 1 AndAlso CoplanarFaces(matches) Then
        ' Faces of one plane (a flat pattern keeps the top of the sheet in several pieces) name the same sketch plane.
        matches = New List(Of Object)() From {matches(0)}
    End If
    If matches.Count = 0 AndAlso occurrence IsNot Nothing AndAlso Not localOnly Then
        Return SelectGeometry(selector, True)
    End If
    If matches.Count <> 1 Then
        Throw New Exception("Geometric selector matched " & matches.Count & " entities; expected exactly one (" & kind & " at (" & CStr(location(0)) & ", " & CStr(location(1)) & ", " & CStr(location(2)) & ") mm" & SelectorWhy(kind, query) & "; " & tested & " " & kind & "(s) tested, nearest " & Math.Round(nearest*10, 4) & " mm away)")
    End If
    If occurrence IsNot Nothing AndAlso localOnly Then
        Dim proxy As Object = Nothing
        If TypeOf occurrence Is ComProxy Then
            proxy = LegacyGeometryProxy(occurrence, matches(0))
        Else
            occurrence.CreateGeometryProxy(matches(0), proxy)
        End If
        Return proxy
    End If
    Return matches(0)
End Function

Function JoinPoint(a As Object) As Object
    ' The Point2d for a sketch position, or on Inventor 2016-2021 the existing SketchPoint already at that position.
    If Legacy() Then
        Dim local As Double() = Local2(a)
        For Each existing As Object In joints
            Dim place As Object = existing.Geometry
            If Math.Abs(CDbl(place.X)*10-local(0)) < 0.0001 AndAlso Math.Abs(CDbl(place.Y)*10-local(1)) < 0.0001 Then
                Return existing
            End If
        Next
    End If
    Return P2(a)
End Function

Sub RememberPoints(first As Object, second As Object, third As Object)
    If Not Legacy() Then
        Return
    End If
    For Each point As Object In New Object() {first, second, third}
        If point IsNot Nothing AndAlso Not joints.Contains(point) Then
            joints.Add(point)
        End If
    Next
End Sub

Sub NoteProjected(entity As Object)
    ' A projected edge: its end points are joinable, and a line that ends in its middle gets a coincident constraint.
    If Not Legacy() Then
        Return
    End If
    Try
        projected.Add(entity)
        RememberPoints(entity.StartSketchPoint, entity.EndSketchPoint, Nothing)
    Catch ex As Exception
    End Try
End Sub

Sub TouchProjected(point As Object)
    ' Inventor 2016-2021 only close a profile at a line that ends on a projected edge when a coincident constraint says so.
    If Not Legacy() Then
        Return
    End If
    For Each edge As Object In projected
        Try
            Dim a As Object = edge.StartSketchPoint.Geometry
            Dim b As Object = edge.EndSketchPoint.Geometry
            Dim p As Object = point.Geometry
            Dim dx As Double = CDbl(b.X)-CDbl(a.X)
            Dim dy As Double = CDbl(b.Y)-CDbl(a.Y)
            Dim length2 As Double = dx*dx+dy*dy
            If length2 = 0 Then
                Continue For
            End If
            Dim t As Double = ((CDbl(p.X)-CDbl(a.X))*dx+(CDbl(p.Y)-CDbl(a.Y))*dy)/length2
            Dim offX As Double = CDbl(p.X)-CDbl(a.X)-t*dx
            Dim offY As Double = CDbl(p.Y)-CDbl(a.Y)-t*dy
            If t > 0.000001 AndAlso t < 0.999999 AndAlso Math.Sqrt(offX*offX+offY*offY)*10 < 0.0001 Then
                sk.GeometricConstraints.AddCoincident(point, edge)
            End If
        Catch ex As Exception
        End Try
    Next
End Sub

Function ContourOnEdge(path As Object, selector As Object, setSide As Boolean) As Object
    ' A contour flange attached to an existing edge: the edge goes into CreateContourFlangeDefinition as its second argument
    ' (without it the flange is a base flange and Add is refused), the width extent is the whole edge or its measured length.
    Dim edge As Object = SelectGeometry(selector)
    Dim failures As String = ""
    For form As Integer = 1 To 4
        Try
            Dim edges As Object = Collection(New Object() {edge}, "Edge")
            Dim definition As Object
            If form <= 2 Then
                definition = cd.Features.ContourFlangeFeatures.CreateContourFlangeDefinition(path, edges)
            Else
                definition = InteropCall("ContourFlangeFeatures", cd.Features.ContourFlangeFeatures, "CreateContourFlangeDefinition", New Object() {path, edges})
            End If
            If form Mod 2 = 1 Then
                InteropCall("ContourFlangeDefinition", definition, "SetEdgeWidthExtent", New Object() {edge})
            Else
                Dim direction As Integer = 20993
                Dim width As Double = EdgeWidth(selector, direction)
                definition.SetDistanceExtent(width/10, direction)
            End If
            If setSide Then
                definition.ExtentDirection = 20993
            End If
            Try
                Return cd.Features.ContourFlangeFeatures.Add(definition)
            Catch
                ' failure_policy: retry on the other material side; the application's own error stands if that fails too.
                definition.ExtentDirection = If(CInt(definition.ExtentDirection) = 20993, 20994, 20993)
                Return cd.Features.ContourFlangeFeatures.Add(definition)
            End Try
        Catch ex As Exception
            failures &= " [form " & form & ": " & ex.Message & "]"
        End Try
    Next
    Throw New Exception("contour flange on an edge refused in every form:" & failures)
End Function

Function CoplanarFaces(faces As List(Of Object)) As Boolean
    Try
        Dim first As Object = faces(0).Geometry
        Dim n As Object = first.Normal
        For i As Integer = 1 To faces.Count - 1
            Dim other As Object = faces(i).Geometry
            Dim m As Object = other.Normal
            If Math.Abs(Math.Abs(n.X*m.X + n.Y*m.Y + n.Z*m.Z) - 1) > 0.000001 Then Return False
            If Math.Abs((other.RootPoint.X - first.RootPoint.X)*n.X + (other.RootPoint.Y - first.RootPoint.Y)*n.Y + (other.RootPoint.Z - first.RootPoint.Z)*n.Z) > 0.00001 Then Return False
        Next
        Return True
    Catch
        Return False
    End Try
End Function

Function TrimLeftWrongSide(parameters As Object) As Boolean
    ' True when the solid that is left lies on the side the recipe says to remove (checked on the range box along the tool's normal).
    Dim tool As Object = parameters("tool")
    If Not TypeOf tool Is Dictionary(Of String, Object) OrElse Not tool.ContainsKey("offset") Then Return False
    Dim axis As Integer = "XYZ".IndexOf(CStr(parameters("remove")).Substring(1, 1))
    Dim normalAxis As Integer = If(CStr(tool("base")) = "YZ", 0, If(CStr(tool("base")) = "XZ", 1, 2))
    If axis <> normalAxis Then Return False
    Dim place As Double = CDbl(tool("offset"))
    For i As Integer = 1 To cd.SurfaceBodies.Count
        If cd.SurfaceBodies.Item(i).IsSolid Then
            Dim box As Object = cd.SurfaceBodies.Item(i).RangeBox
            Dim low As Double = {CDbl(box.MinPoint.X), CDbl(box.MinPoint.Y), CDbl(box.MinPoint.Z)}(axis)*10
            Dim high As Double = {CDbl(box.MaxPoint.X), CDbl(box.MaxPoint.Y), CDbl(box.MaxPoint.Z)}(axis)*10
            If CStr(parameters("remove")).StartsWith("+") Then
                Return high > place + 0.001
            End If
            Return low < place - 0.001
        End If
    Next
    Return False
End Function

Function BodiesVolume() As Double
    Dim total As Double = 0
    Try
        cd.Document.Update2(False)
    Catch
    End Try
    For i As Integer = 1 To cd.SurfaceBodies.Count
        total += CDbl(cd.SurfaceBodies.Item(i).Volume(0.0001))
    Next
    Return total
End Function

Function InteropCall(typeName As String, target As Object, method As String, args As Object(), Optional readProperty As Boolean = False, Optional fallback As Func(Of Object) = Nothing) As Object
    ' Calls a member through the Inventor interop assembly's own type (a vtable call with typed arguments). The late-bound
    ' IDispatch route is refused with E_FAIL by some members on Inventor 2016.
    Dim interop As System.Reflection.Assembly = Nothing
    If fallback IsNot Nothing Then
        Dim gac As String = System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.Windows), "Microsoft.NET", "assembly", "GAC_MSIL", "Autodesk.Inventor.interop")
        Dim folders As String() = If(System.IO.Directory.Exists(gac), System.IO.Directory.GetDirectories(gac, "v4.0_20.*"), New String() {})
        If folders.Length = 0 Then
            System.IO.File.AppendAllText(System.IO.Path.Combine(outputRoot, "run.log"), Stamp() & " interop late-bound fallback " & typeName & "." & method & vbCrLf)
            Return fallback()
        End If
        Array.Sort(folders, Function(left As String, right As String) New Version(System.IO.Path.GetFileName(left).Split("_"c)(1)).CompareTo(New Version(System.IO.Path.GetFileName(right).Split("_"c)(1))))
        Dim assemblyPath As String = System.IO.Path.Combine(folders(folders.Length - 1), "Autodesk.Inventor.Interop.dll")
        System.IO.File.AppendAllText(System.IO.Path.Combine(outputRoot, "run.log"), Stamp() & " interop typed " & typeName & "." & method & vbCrLf)
        interop = System.Reflection.Assembly.LoadFrom(assemblyPath)
    Else
    For Each loaded As System.Reflection.Assembly In AppDomain.CurrentDomain.GetAssemblies()
        If loaded.GetName().Name = "Autodesk.Inventor.Interop" Then interop = loaded
    Next
    If interop Is Nothing Then
        Dim bin As String = System.IO.Path.GetDirectoryName(System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName)
        interop = System.Reflection.Assembly.LoadFrom(System.IO.Path.Combine(bin, "Public Assemblies", "Autodesk.Inventor.Interop.dll"))
    End If
    End If
    Dim kind As Type = interop.GetType("Inventor." & typeName)
    Dim raw As Object() = New Object(args.Length - 1) {}
    For i As Integer = 0 To args.Length - 1
        raw(i) = ComProxy.Unwrap(args(i))
    Next
    Try
        If fallback IsNot Nothing Then
            Dim member As System.Reflection.MethodInfo = kind.GetMethod(method)
            Dim parameters As System.Reflection.ParameterInfo() = member.GetParameters()
            For i As Integer = 0 To raw.Length - 1
                If parameters(i).ParameterType.IsEnum Then
                    raw(i) = [Enum].ToObject(interop.GetType(parameters(i).ParameterType.FullName), raw(i))
                End If
            Next
            Return ComProxy.Wrap(member.Invoke(ComProxy.Unwrap(target), raw))
        End If
        Return ComProxy.Wrap(kind.InvokeMember(method, If(readProperty, System.Reflection.BindingFlags.GetProperty, System.Reflection.BindingFlags.InvokeMethod), Nothing, ComProxy.Unwrap(target), raw))
    Catch ex As System.Reflection.TargetInvocationException
        Throw ex.InnerException
    End Try
End Function

Function LegacyRectPattern(features As Object, o As Object) As Object
    ' Inventor 2016-2021 has no pattern CreateDefinition: RectangularPatternFeatures.Add only. Counts go as Integer
    ' (a Double count is refused), spacing in centimeters. The forms run from the typed interop call to late-bound ones.
    Dim d1 As Object = o("dir1")
    Dim d2 As Object = Nothing
    If o.ContainsKey("dir2") Then
        d2 = o("dir2")
    End If
    Dim failures As String = ""
    For form As Integer = 1 To 6
        Try
            Dim count1 As Object = CInt(d1("count"))
            Dim gap1 As Object = CDbl(d1("spacing"))/10
            Dim count2 As Object = Nothing
            Dim gap2 As Object = Nothing
            If d2 IsNot Nothing Then
                count2 = CInt(d2("count"))
                gap2 = CDbl(d2("spacing"))/10
            End If
            If form = 2 OrElse form = 5 Then
                count1 = CStr(CInt(d1("count")))
                gap1 = CStr(CDbl(d1("spacing"))) & " mm"
                If d2 IsNot Nothing Then
                    count2 = CStr(CInt(d2("count")))
                    gap2 = CStr(CDbl(d2("spacing"))) & " mm"
                End If
            End If
            Dim natural1 As Boolean = Not CBool(G(d1, "flip", False))
            If form <= 2 Then
                ' Through the interop type (a vtable call), not IDispatch: the late-bound Add is refused on 2016.
                If d2 Is Nothing Then
                    Return InteropCall("RectangularPatternFeatures", cd.Features.RectangularPatternFeatures, "Add", New Object() {features, Axis(CStr(d1("axis"))), natural1, count1, gap1})
                End If
                Return InteropCall("RectangularPatternFeatures", cd.Features.RectangularPatternFeatures, "Add", New Object() {features, Axis(CStr(d1("axis"))), natural1, count1, gap1, 33537, Type.Missing, Axis(CStr(d2("axis"))), Not CBool(G(d2, "flip", False)), count2, gap2})
            End If
            Dim patterns As Object = ComProxy.Wrap(cd.Features.RectangularPatternFeatures)
            Dim args As Object() = {features, Axis(CStr(d1("axis"))), natural1, count1, gap1}
            If d2 IsNot Nothing Then
                If form >= 4 Then
                    args = New Object() {features, Axis(CStr(d1("axis"))), natural1, count1, gap1, 33537, System.Reflection.Missing.Value, Axis(CStr(d2("axis"))), Not CBool(G(d2, "flip", False)), count2, gap2, 33537, System.Reflection.Missing.Value, 47361, 33793}
                Else
                    args = New Object() {features, Axis(CStr(d1("axis"))), natural1, count1, gap1, 33537, System.Reflection.Missing.Value, Axis(CStr(d2("axis"))), Not CBool(G(d2, "flip", False)), count2, gap2}
                End If
            End If
            Return CType(patterns, ComProxy).InvokeNamed("Add", args)
        Catch ex As Exception
            failures &= " [form " & form & ": " & ex.Message & "]"
        End Try
    Next
    Throw New Exception("rectangular pattern refused in every form:" & failures)
End Function

Function LegacyCircPattern(features As Object, o As Object) As Object
    ' Inventor 2016-2021: CircularPatternFeatures.Add (no CreateDefinition before 2017): typed interop call first, then
    ' late-bound through InvokeNamed. Integer count, angle as a string with unit or as radians.
    Dim failures As String = ""
    For form As Integer = 1 To 5
        Try
            Dim count As Object = CInt(o("count"))
            Dim angle As Object = CStr(G(o, "angle", 360)) & " deg"
            If form = 2 OrElse form = 5 Then
                count = CStr(CInt(o("count")))
            End If
            If form = 3 Then
                angle = CDbl(G(o, "angle", 360)) * Math.PI / 180
            End If
            If form <= 3 Then
                Return InteropCall("CircularPatternFeatures", cd.Features.CircularPatternFeatures, "Add", New Object() {features, Axis(CStr(o("axis"))), True, count, angle, True})
            End If
            Dim patterns As Object = ComProxy.Wrap(cd.Features.CircularPatternFeatures)
            Dim args As Object() = {features, Axis(CStr(o("axis"))), True, count, angle, True}
            Return CType(patterns, ComProxy).InvokeNamed("Add", args)
        Catch ex As Exception
            failures &= " [form " & form & ": " & ex.Message & "]"
        End Try
    Next
    Throw New Exception("circular pattern refused in every form:" & failures)
End Function

Function LegacyGeometryProxy(occurrence As Object, native As Object) As Object
    ' Inventor 2016: the proxy comes back through a ByRef Object. A bare Nothing reaches Inventor as an untyped
    ' variant and fails with DISP_E_TYPEMISMATCH; hand it a null IDispatch first.
    Dim failures As String = ""
    For form As Integer = 1 To 2
        Try
            Dim holder As Object = Nothing
            If form = 1 Then
                holder = New System.Runtime.InteropServices.DispatchWrapper(Nothing)
            End If
            Dim proxyArgs As Object() = {native, holder}
            CType(occurrence, ComProxy).InvokeNamed("CreateGeometryProxy", proxyArgs)
            If proxyArgs(1) IsNot Nothing AndAlso Not TypeOf proxyArgs(1) Is System.Runtime.InteropServices.DispatchWrapper Then
                Return proxyArgs(1)
            End If
            failures &= " [form " & form & ": no proxy returned]"
        Catch ex As Exception
            failures &= " [form " & form & ": " & ex.Message & "]"
        End Try
    Next
    Throw New Exception("occurrence geometry proxy refused in every form:" & failures)
End Function

Function LegacyConstraint(constraint As Object, a As Object, b As Object, offset As Double) As Object
    ' Inventor 2016-2021 assembly constraints: the offset as a number (centimeters), then as an expression string.
    Dim failures As String = ""
    For form As Integer = 1 To 2
        Try
            Dim distance As Object = offset
            If form = 2 Then
                distance = CStr(offset*10) & " mm"
            End If
            Select Case CStr(constraint("type"))
                Case "mate"
                    Return cd.Constraints.AddMateConstraint(a, b, distance)
                Case "flush"
                    Return cd.Constraints.AddFlushConstraint(a, b, distance)
                Case "insert"
                    Return cd.Constraints.AddInsertConstraint(a, b, CBool(G(constraint, "axes_opposed", True)), distance)
                Case "angle"
                    Return cd.Constraints.AddAngleConstraint(a, b, CStr(constraint("angle")) & " deg")
                Case "tangent"
                    Return cd.Constraints.AddTangentConstraint(a, b, CStr(G(constraint, "solution", "outside")) = "inside", distance)
                Case Else
                    Throw New NotSupportedException("assembly constraint " & CStr(constraint("type")))
            End Select
        Catch ex As NotSupportedException
            Throw
        Catch ex As Exception
            failures &= " [form " & form & ": " & ex.Message & "]"
        End Try
    Next
    Throw New Exception("assembly constraint refused in every form:" & failures)
End Function

Function Relief(value As String) As Integer
    Select Case value
        Case "round"
            Return 28417
        Case "square"
            Return 28418
        Case "tear"
            Return 28419
        Case Else
            Throw New NotSupportedException("sheetmetal corner relief " & value)
    End Select
End Function

' A document-owned copy of a library appearance whose diffuse color is the named plain color.
Function AppearanceAsset(color As String) As Object
    Dim title As String = "Fixture " & color
    Dim existing As Object = cd.Document.AppearanceAssets
    For i As Integer = 1 To CInt(existing.Count)
        If CStr(existing.Item(i).DisplayName) = title Then Return existing.Item(i)
    Next
    Dim rgb As Integer() = New Integer() {255, 0, 0}
    Select Case color
        Case "green"
            rgb = New Integer() {0, 160, 0}
        Case "blue"
            rgb = New Integer() {0, 0, 255}
        Case "yellow"
            rgb = New Integer() {255, 220, 0}
        Case "orange"
            rgb = New Integer() {255, 128, 0}
        Case "white"
            rgb = New Integer() {255, 255, 255}
        Case "black"
            rgb = New Integer() {0, 0, 0}
        Case "grey", "gray"
            rgb = New Integer() {128, 128, 128}
    End Select
    Dim libraries As Object = app.AssetLibraries
    For i As Integer = 1 To CInt(libraries.Count)
        Dim assets As Object = libraries.Item(i).AppearanceAssets
        For j As Integer = 1 To CInt(assets.Count)
            Dim candidate As Object = assets.Item(j)
            Try
                candidate.Item("generic_diffuse")
            Catch
                Continue For
            End Try
            Dim copy As Object = candidate.CopyTo(cd.Document, True)
            copy.DisplayName = title
            copy.Item("generic_diffuse").Value = app.TransientObjects.CreateColor(rgb(0), rgb(1), rgb(2))
            Return copy
        Next
    Next
    Throw New NotSupportedException("appearance: no library appearance with a generic_diffuse color was found")
End Function

Function BuildAppearance(parameters As Object) As Object
    Dim asset As Object = AppearanceAsset(CStr(parameters("color")))
    Dim target As Object = parameters("target")
    If TypeOf target Is String Then
        cd.Document.ActiveAppearance = asset
    ElseIf target.ContainsKey("face") Then
        SelectGeometry(target).Appearance = asset
    Else
        Reference(target("component")).Appearance = asset
    End If
    Return asset
End Function

Function EdgeEnds(edge As Object) As Object()
    Return New Object() {edge.StartVertex.Point, edge.StopVertex.Point}
End Function

' Width and extent direction of a contour flange spanning a whole straight edge that starts on the sketch plane.
Function EdgeWidth(selector As Object, ByRef direction As Integer) As Double
    Dim edge As Object = SelectGeometry(selector)
    Dim ends As Object() = EdgeEnds(edge)
    Dim length As Double = CDbl(ends(0).DistanceTo(ends(1)))*10
    Dim normal As Object = sk.PlanarEntityGeometry.Normal
    Dim origin As Object = sk.PlanarEntityGeometry.RootPoint
    Dim sides(1) As Double
    For i As Integer = 0 To 1
        sides(i) = ((ends(i).X - origin.X)*normal.X + (ends(i).Y - origin.Y)*normal.Y + (ends(i).Z - origin.Z)*normal.Z)*10
    Next
    If Math.Min(Math.Abs(sides(0)), Math.Abs(sides(1))) > 0.0001 OrElse length < 0.0001 Then
        Throw New NotSupportedException("sheetmetal contour_flange by edge extent: a contour flange attached to an edge needs a straight edge that touches the sketch plane")
    End If
    Dim far As Double = If(Math.Abs(sides(0)) < Math.Abs(sides(1)), sides(1), sides(0))
    direction = If(far > 0, 20993, 20994)
    Return length
End Function

' Height datum, bend relief options, bend transition and width extents of an edge flange.
Sub FlangeOverrides(definition As Object, parameters As Object)
    If CStr(G(parameters, "height_datum", "default")) <> "default" Then
        ' kPositiveExtentDirection, HeightDatumTypeEnum.kHeightDatumInner
        definition.SetDistanceHeightExtent(CDbl(parameters("height"))/10, 20993, 75522)
    End If
    Dim shape As String = CStr(G(parameters, "bend_relief", "default"))
    If shape <> "default" OrElse CStr(G(parameters, "bend_relief_width", "default")) <> "default" OrElse parameters.ContainsKey("bend_relief_depth") OrElse parameters.ContainsKey("bend_transition") Then
        Dim options As Object = definition.BendOptions
        If parameters.ContainsKey("bend_relief") Then
            options.BendReliefShape = If(shape = "round", 27906, If(shape = "straight", 27905, If(shape = "tear", 27908, 27907)))
        End If
        If parameters.ContainsKey("bend_relief_depth") Then
            options.BendReliefDepth = CDbl(parameters("bend_relief_depth"))/10
        End If
        If CStr(G(parameters, "bend_relief_width", "default")) <> "default" Then
            Try
                options.BendReliefWidth = CDbl(parameters("bend_relief_width"))/10
            Catch
                ' Inventor 2016 refuses a width the default depth (half a thickness) cannot hold with E_INVALIDARG: deepen the relief to one thickness.
                If parameters.ContainsKey("bend_relief_depth") Then Throw
                options.BendReliefDepth = If(smThickness > 0, smThickness, 1.0)/10
                options.BendReliefWidth = CDbl(parameters("bend_relief_width"))/10
            End Try
        End If
        If parameters.ContainsKey("bend_transition") Then
            ' "arc unless default then straight line": try the arc transition, fall back to a straight line.
            Try
                options.BendTransition = 28164
            Catch
                options.BendTransition = 28163
            End Try
        End If
        definition.BendOptions = options
    End If
    Dim widthKind As String = CStr(G(parameters, "width_type", ""))
    If widthKind = "width" OrElse widthKind = "offset" Then
        If CInt(app.SoftwareVersion.Major) < 29 Then
            Throw New NotSupportedException("flange width extents need Inventor 2025+ (FlangeEdgeSet was added in 2025)")
        End If
        Dim edges As New List(Of Object)()
        For Each selector As Object In parameters("edges")
            edges.Add(SelectGeometry(selector))
        Next
        Dim edgeSet As Object = definition.AddFlangeEdgeSet(Collection(edges, "Edge"))
        If widthKind = "width" Then
            Dim corner As Object = SelectGeometry(New Dictionary(Of String, Object) From {{"vertex", parameters("from_corner")}})
            edgeSet.SetWidthOffsetWidthExtent(CDbl(parameters("width"))/10, CDbl(parameters("offset"))/10, corner, True)
        Else
            edgeSet.SetOffsetdWidthExtent(edges(0).StartVertex, CDbl(parameters("offset1"))/10, edges(0).StopVertex, CDbl(parameters("offset2"))/10)
        End If
    End If
End Sub

' Hem on a free flange edge; the fold side is checked on the finished body and flipped once if wrong.
' The hem names the flange's free edge by a point on it. Inventor measures a flange's height from the far face of the base
' (the booklet's point is one thickness higher), so when nothing sits on that point the edge one thickness lower is the free edge.
Function SelectFreeEdge(selector As Object) As Object
    Try
        Return SelectGeometry(selector)
    Catch ex As Exception
        If Not ex.Message.StartsWith("Geometric selector matched 0 ") Then Throw
        Dim query As Object = selector("edge")
        Dim through As Object = query("through")
        Dim thickness As Double = If(smThickness > 0, smThickness, 1.0)
        Dim found As Object = Nothing
        Dim count As Integer = 0
        For axis As Integer = 0 To 2
            If query.ContainsKey("dir") AndAlso axis = "XYZ".IndexOf(CStr(query("dir"))) Then Continue For
            For Each delta As Double In New Double() {-thickness, thickness}
                Dim moved As New List(Of Object)()
                For k As Integer = 0 To 2
                    moved.Add(CDbl(through(k)) + If(k = axis, delta, 0))
                Next
                Dim shifted As New Dictionary(Of String, Object)()
                For Each pair As KeyValuePair(Of String, Object) In query
                    shifted(pair.Key) = pair.Value
                Next
                shifted("through") = moved
                Dim retry As New Dictionary(Of String, Object)()
                retry("edge") = shifted
                Try
                    found = SelectGeometry(retry)
                    count += 1
                Catch
                End Try
            Next
        Next
        If count <> 1 Then Throw
        Return found
    End Try
End Function

Function BuildHem(parameters As Object) As Object
    Dim edge As Object = SelectFreeEdge(parameters("edge"))
    Dim direction As String = CStr(parameters("direction"))
    Dim axis As Integer = "XYZ".IndexOf(direction.Substring(direction.Length-1))
    Dim sign As Integer = If(direction.StartsWith("-"), -1, 1)
    Dim coordinate As Double = CDbl(parameters("edge")("edge")("through")(axis))
    Dim thickness As Double = If(smThickness > 0, smThickness, 1.0)
    Dim kind As String = CStr(parameters("hem_type"))
    Dim gap As Double = If(CStr(G(parameters, "gap", "default")) = "default", thickness, CDbl(parameters("gap")))
    Dim length As Double = If(CStr(G(parameters, "length", "default")) = "default", 4*thickness, CDbl(parameters("length")))
    Dim failure As Exception = Nothing
    For Each flip As Boolean In New Boolean() {False, True}
        Dim definition As Object = cd.Features.HemFeatures.CreateHemDefinition(Collection(New Object() {edge}, "Edge"))
        If kind = "single" Then
            definition.SetSingleHemType(gap/10, length/10)
        ElseIf kind = "double" Then
            definition.SetDoubleHemType(gap/10, length/10)
        ElseIf kind = "teardrop" Then
            definition.SetTeardropHemType(thickness/10, Math.PI*270/180)
        Else
            definition.SetRolledHemType(thickness/10, Math.PI)
        End If
        definition.IsOnEdgeSide = ((sign > 0) <> flip)
        Dim feature As Object = Nothing
        Try
            feature = cd.Features.HemFeatures.Add(definition)
        Catch ex As Exception
            failure = ex
            Continue For
        End Try
        Dim box As Object = cd.SurfaceBodies.Item(1).RangeBox
        Dim top As Double = If(axis = 0, CDbl(box.MaxPoint.X), If(axis = 1, CDbl(box.MaxPoint.Y), CDbl(box.MaxPoint.Z)))*10
        If (top > coordinate + 0.05) = (sign > 0) Then
            refs("hem") = feature
            Return feature
        End If
        feature.Delete()
        failure = New NotSupportedException("hem folded to the wrong side instead of " & direction)
    Next
    Throw failure
End Function

Function BuildSheetMetal(o As Object) As Object
    Dim parameters As Object = o("app")
    Dim action As String = CStr(o("action"))
    If action = "bend" Then
        Dim edges As New List(Of Object)()
        For Each selector As Object In parameters("edges")
            edges.Add(SelectGeometry(selector))
        Next
        Dim definition As Object = cd.Features.BendFeatures.CreateBendDefinition(Collection(edges, "Edge"))
        Return cd.Features.BendFeatures.Add(definition)
    End If
    If action = "unfold" OrElse action = "refold" Then
        If cd.Bends.Count <> 1 OrElse Not refs.ContainsKey("flange") Then
            Throw New NotSupportedException("sheetmetal flange_bend requires exactly one bend in the part")
        End If
        If action = "unfold" Then
            refs("stationary_selector") = parameters("stationary_face")
        End If
        If Not refs.ContainsKey("stationary_selector") Then
            Throw New NotSupportedException("sheetmetal refold needs a preceding unfold stationary face")
        End If
        Dim face As Object
        If action = "unfold" Then
            face = SelectGeometry(refs("stationary_selector"))
            refs("stationary_face") = face
        Else
            face = refs("stationary_face")
        End If
        Dim bends As Object = Collection(New Object() {cd.Bends.Item(1)})
        If action = "unfold" Then
            Return cd.Features.UnfoldFeatures.Add(face, bends)
        End If
        Return cd.Features.RefoldFeatures.Add(face, bends)
    End If
    If action = "cut" Then
        Dim definition As Object = cd.Features.CutFeatures.CreateCutDefinition(Profile(G(parameters, "profile", "last")))
        definition.SetThroughAllExtent(20994)
        Return cd.Features.CutFeatures.Add(definition)
    End If
    If action = "corner_round" Then
        Dim edges As New List(Of Object)()
        For Each corner As Object In parameters("corners")
            edges.Add(SelectGeometry(New Dictionary(Of String, Object) From {{"edge", New Dictionary(Of String, Object) From {{"through", corner}, {"dir", "Z"}}}}))
        Next
        Dim definition As Object = cd.Features.CornerRoundFeatures.CreateCornerRoundDefinition(Collection(edges, "Edge"), CDbl(parameters("r"))/10)
        Return cd.Features.CornerRoundFeatures.Add(definition)
    End If
    If action = "base_flange" OrElse action = "face" OrElse action = "contour_flange" Then
        If action <> "face" AndAlso parameters.ContainsKey("thickness") Then
            Try
            Dim style As Object = cd.ActiveSheetMetalStyle.Copy("FixtureRule")
            Try
                style.Thickness = CStr(parameters("thickness")) & " mm"
            Catch When Legacy()
                ' Some 2016 documents refuse this; cd.Thickness below sets the thickness for the part anyway.
            End Try
            style.BendRadius = CStr(G(parameters, "bend_radius", 1)) & " mm"
            style.CornerReliefShape = Relief(CStr(G(parameters, "corner_relief", "round")))
            style.CornerReliefSize = CStr(G(parameters, "corner_relief_size", 4)) & " mm"
            style.GapSize = CStr(G(parameters, "corner_gap", 0.5)) & " mm"
            style.UnfoldMethod = cd.UnfoldMethods.AddLinearUnfoldMethod("FixtureUnfold", CStr(G(parameters, "k_factor", 0.44)))
            style.Activate()
            Catch When Legacy() AndAlso action = "contour_flange"
                ' This 2016 document refuses edits to the copied style; the contour flange definition carries its own bend radius.
            End Try
        End If
        If parameters.ContainsKey("thickness") Then
            cd.UseSheetMetalStyleThickness = False
            cd.Thickness.Expression = CStr(parameters("thickness")) & " mm"
            smThickness = CDbl(parameters("thickness"))
        End If
        If action = "contour_flange" Then
            Dim contourPath As Object = cd.Features.CreateSpecifiedPath(SketchCurves(sk))
            If CStr(G(parameters, "extent", "distance")) = "edge" Then
                Return ContourOnEdge(contourPath, parameters("edge"), parameters.ContainsKey("thickness_side"))
            End If
            Dim contourDefinition As Object = cd.Features.ContourFlangeFeatures.CreateContourFlangeDefinition(contourPath)
            If Legacy() AndAlso parameters.ContainsKey("bend_radius") Then
                contourDefinition.BendRadius = CDbl(parameters("bend_radius"))/10
            End If
            contourDefinition.SetDistanceExtent(CDbl(parameters("width"))/10, 20993)
            If parameters.ContainsKey("thickness_side") Then
                contourDefinition.ExtentDirection = 20993
            End If
            Return cd.Features.ContourFlangeFeatures.Add(contourDefinition)
        End If
        Dim definition As Object = cd.Features.FaceFeatures.CreateFaceFeatureDefinition(Profile(G(parameters, "profile", "last")))
        Dim desired As String = CStr(G(parameters, "direction", "+Z"))
        Dim normal As Object = sk.PlanarEntityGeometry.Normal
        Dim components As Double() = {normal.X, normal.Y, normal.Z}
        Dim component As Double = components("XYZ".IndexOf(desired.Substring(desired.Length-1)))
        If Math.Abs(component) < 0.999999 Then
            Throw New NotSupportedException("sheetmetal face direction must be normal to its sketch")
        End If
        definition.Direction = If(component * If(desired.StartsWith("-"), -1, 1) > 0, 20993, 20994)
        Return cd.Features.FaceFeatures.Add(definition)
    End If
    If action = "flange" Then
        Dim edges As New List(Of Object)()
        For Each selector As Object In parameters("edges")
            edges.Add(SelectGeometry(selector))
        Next
        Dim definition As Object = cd.Features.FlangeFeatures.CreateFlangeDefinition(Collection(edges, "Edge"), CStr(parameters("angle")) & " deg", CDbl(parameters("height"))/10)
        If CStr(G(parameters, "direction", "+Z")) <> "+Z" Then
            Throw New NotSupportedException("sheetmetal flange direction override: native adapter not implemented")
        End If
        If parameters.ContainsKey("bend_radius") Then
            definition.BendRadius = CDbl(parameters("bend_radius"))/10
        End If
        If parameters.ContainsKey("corner_relief") Then
            Dim corners As Object = definition.CornerOptions
            corners.CornerReliefShape = Relief(CStr(parameters("corner_relief")))
            corners.CornerReliefSize = CDbl(parameters("corner_relief_size"))/10
            definition.CornerOptions = corners
        End If
        If parameters.ContainsKey("corner_gap") Then
            definition.MiterGap = CDbl(parameters("corner_gap"))/10
        End If
        FlangeOverrides(definition, parameters)
        Dim result As Object = cd.Features.FlangeFeatures.Add(definition)
        refs("flange") = result
        Return result
    End If
    If action = "hem" Then
        Return BuildHem(parameters)
    End If
    cd.Unfold()
    cd.FlatPattern.ExitEdit()
    Return cd.FlatPattern
End Function

Function PoseRead(matrix As Object) As Double(,)
    Dim result(3,3) As Double
    For r As Integer = 0 To 3
        For c As Integer = 0 To 3
            result(r,c) = CDbl(matrix.Cell(r+1,c+1))
        Next
    Next
    Return result
End Function

Function PoseMatrix(pose As Double(,)) As Object
    Dim result As Object = tg.CreateMatrix()
    For r As Integer = 0 To 3
        For c As Integer = 0 To 3
            result.Cell(r+1,c+1) = pose(r,c)
        Next
    Next
    Return result
End Function

Function PoseProduct(a As Double(,), b As Double(,)) As Double(,)
    Dim result(3,3) As Double
    For r As Integer = 0 To 3
        For c As Integer = 0 To 3
            For k As Integer = 0 To 3
                result(r,c) += a(r,k)*b(k,c)
            Next
        Next
    Next
    Return result
End Function

Function PoseSame(a As Double(,), b As Double(,), Optional rotationOnly As Boolean = False) As Boolean
    For r As Integer = 0 To 2
        For c As Integer = 0 To If(rotationOnly, 2, 3)
            If Math.Abs(a(r,c)-b(r,c)) > If(c=3, 0.0005, 0.00001) Then Return False
        Next
    Next
    Return True
End Function

Function TurnPose(axisName As String, degrees As Double, Optional centre As Object = Nothing) As Double(,)
    Dim index As Integer = "XYZ".IndexOf(axisName)
    Dim matrix As Object = tg.CreateMatrix()
    Dim point As Object = If(centre Is Nothing, tg.CreatePoint(0,0,0), P3(centre))
    matrix.SetToRotation(degrees*Math.PI/180, tg.CreateVector(If(index=0,1,0), If(index=1,1,0), If(index=2,1,0)), point)
    Return PoseRead(matrix)
End Function

Function AssemblyMirror(value As Object, axisIndex As Integer, Optional key As String = "") As Object
    If TypeOf value Is Dictionary(Of String, Object) Then
        Dim result As New Dictionary(Of String, Object)()
        For Each entry As KeyValuePair(Of String, Object) In CType(value, Dictionary(Of String, Object))
            result(entry.Key) = AssemblyMirror(entry.Value, axisIndex, entry.Key)
        Next
        Return result
    End If
    If TypeOf value Is Object() Then
        Dim input As Object() = CType(value, Object())
        Dim result(input.Length-1) As Object
        Dim pointKeys As String() = {"c", "p", "p1", "p2", "a", "b", "through", "contains", "at", "pick", "tangent", "ends"}
        Dim isPoint As Boolean = input.Length = 3 AndAlso Array.IndexOf(pointKeys, key) >= 0
        For Each item As Object In input
            If Not (TypeOf item Is Integer OrElse TypeOf item Is Double OrElse TypeOf item Is Decimal) Then isPoint = False
        Next
        For index As Integer = 0 To input.Length-1
            result(index) = If(isPoint AndAlso index=axisIndex, -CDbl(If(isPoint, input(index), 0)), AssemblyMirror(input(index), axisIndex, key))
        Next
        Return result
    End If
    If TypeOf value Is String AndAlso key="normal" Then
        Dim normal As String = CStr(value)
        If normal.Length=2 AndAlso normal.EndsWith("XYZ".Substring(axisIndex,1)) AndAlso (normal.StartsWith("+") OrElse normal.StartsWith("-")) Then
            Return If(normal.StartsWith("+"), "-", "+") & normal.Substring(1)
        End If
    End If
    Return value
End Function

Function JointFace(occurrence As Object, axisName As String, at As Object, Optional extreme As Double = Double.NaN) As Object
    Dim index As Integer = "XYZ".IndexOf(axisName)
    Dim found As Object = Nothing
    Dim best As Double = Double.MaxValue
    For bodyIndex As Integer = 1 To occurrence.SurfaceBodies.Count
        Dim body As Object = occurrence.SurfaceBodies.Item(bodyIndex)
        For faceIndex As Integer = 1 To body.Faces.Count
            Dim face As Object = body.Faces.Item(faceIndex)
            Dim normal As Object = Nothing
            Dim root As Object = Nothing
            Try
                normal = face.Geometry.Normal
                root = face.Geometry.RootPoint
            Catch ex As Exception
                Continue For
            End Try
            Dim n As Double() = {normal.X,normal.Y,normal.Z}
            Dim p As Double() = {root.X,root.Y,root.Z}
            If Math.Abs(Math.Abs(n(index))-1)>0.000001 Then Continue For
            Dim distance As Double = Math.Abs(p(index)*10-CDbl(at(index)))
            If Not Double.IsNaN(extreme) Then distance = Math.Abs(p(index)*10-extreme)
            If Double.IsNaN(extreme) AndAlso distance>0.001 Then Continue For
            If distance<best Then
                found=face
                best=distance
            End If
        Next
    Next
    If found Is Nothing Then Throw New Exception("no planar joint face normal to " & axisName)
    Return found
End Function

Function JointNormal(face As Object) As Double()
    Dim n As Object = face.Geometry.Normal
    Dim sign As Integer = If(CBool(face.IsParamReversed), -1, 1)
    Return New Double() {sign*n.X, sign*n.Y, sign*n.Z}
End Function

Function JointScalar(value As Object) As Double
    Try
        Return CDbl(value.Value)
    Catch ex As Exception
        Return CDbl(value)
    End Try
End Function

Function JointAttempt(m As Object, movingFace As Object, fixedFace As Object, direction As Integer, flipOrigin As Boolean, flipAlign As Boolean, offset As Double()) As Object
    Dim kinds As String() = {"rigid","revolute","slider","cylindrical","planar","ball"}
    Dim kind As String = CStr(m("kind"))
    Dim point As Object = P3(m("at"))
    Dim definition As Object = cd.Joints.CreateAssemblyJointDefinition(102401+Array.IndexOf(kinds,kind), cd.CreateGeometryIntent(movingFace,point), cd.CreateGeometryIntent(fixedFace,point))
    If flipOrigin Then definition.FlipOriginDirection=True
    If flipAlign Then definition.FlipAlignmentDirection=True
    If offset IsNot Nothing Then definition.SetOriginTwoAsOffset(offset(0),offset(1))
    Dim limits As Object = G(m,"limits",New Dictionary(Of String,Object)())
    Dim pose As Object = G(m,"pose",New Dictionary(Of String,Object)())
    Dim checks As New Dictionary(Of String,Double)()
    If kind="revolute" OrElse kind="cylindrical" Then
        If limits.ContainsKey("rotation_deg") Then
            Dim lo As Double = Math.Min(direction*CDbl(limits("rotation_deg")(0)),direction*CDbl(limits("rotation_deg")(1)))
            Dim hi As Double = Math.Max(direction*CDbl(limits("rotation_deg")(0)),direction*CDbl(limits("rotation_deg")(1)))
            definition.HasAngularPositionLimits=True
            definition.AngularPositionStartLimit=lo.ToString(System.Globalization.CultureInfo.InvariantCulture) & " deg"
            definition.AngularPositionEndLimit=hi.ToString(System.Globalization.CultureInfo.InvariantCulture) & " deg"
            checks("angular start")=lo*Math.PI/180
            checks("angular end")=hi*Math.PI/180
        End If
        Dim angle As Double = direction*CDbl(G(pose,"angle_deg",0))
        definition.AngularPosition=angle.ToString(System.Globalization.CultureInfo.InvariantCulture) & " deg"
        checks("angle")=angle*Math.PI/180
    End If
    If kind="slider" OrElse kind="cylindrical" Then
        If limits.ContainsKey("travel_mm") Then
            Dim lo As Double = Math.Min(direction*CDbl(limits("travel_mm")(0)),direction*CDbl(limits("travel_mm")(1)))
            Dim hi As Double = Math.Max(direction*CDbl(limits("travel_mm")(0)),direction*CDbl(limits("travel_mm")(1)))
            definition.HasLinearPositionStartLimit=True
            definition.HasLinearPositionEndLimit=True
            definition.LinearPositionStartLimit=lo.ToString(System.Globalization.CultureInfo.InvariantCulture) & " mm"
            definition.LinearPositionEndLimit=hi.ToString(System.Globalization.CultureInfo.InvariantCulture) & " mm"
            checks("linear start")=lo/10
            checks("linear end")=hi/10
        End If
        Dim travel As Double = direction*CDbl(G(pose,"travel_mm",0))
        definition.LinearPosition=travel.ToString(System.Globalization.CultureInfo.InvariantCulture) & " mm"
        checks("travel")=travel/10
    End If
    Dim joint As Object = cd.Joints.Add(definition)
    For Each check As KeyValuePair(Of String,Double) In checks
        Dim value As Object = Nothing
        Select Case check.Key
            Case "angular start"
                value=joint.Definition.AngularPositionStartLimit
            Case "angular end"
                value=joint.Definition.AngularPositionEndLimit
            Case "angle"
                value=joint.Definition.AngularPosition
            Case "linear start"
                value=joint.Definition.LinearPositionStartLimit
            Case "linear end"
                value=joint.Definition.LinearPositionEndLimit
            Case "travel"
                value=joint.Definition.LinearPosition
        End Select
        If Math.Abs(JointScalar(value)-check.Value)>0.000001 Then Throw New Exception("joint " & check.Key & " did not retain the recipe value")
    Next
    AssemblySolve()
    Return joint
End Function

Sub AssemblySolve()
    Try
        cd.Document.Update()
    Catch ex As Exception
    End Try
    cd.Document.Update2(False)
End Sub

Sub JointDiscard(joint As Object, moving As Object, home As Double(,))
    joint.Delete()
    moving.SetTransformWithoutConstraints(PoseMatrix(home))
    AssemblySolve()
End Sub

Function OffsetAxes(base As Double(,), probed As Double(,)) As Double(,)
    Dim axes(1,2) As Double
    Dim found As Boolean() = {False,False}
    For index As Integer = 0 To 2
        Dim moved As Double = probed(index,3)-base(index,3)
        Dim slot As Integer = -1
        If Math.Abs(Math.Abs(moved)-1)<0.02 Then slot=0
        If Math.Abs(Math.Abs(moved)-2)<0.02 Then slot=1
        If slot>=0 Then
            axes(slot,index)=If(moved>0,1,-1)
            found(slot)=True
        ElseIf Math.Abs(moved)>0.02 Then
            Throw New Exception("joint origin offset axes could not be measured")
        End If
    Next
    If Not found(0) OrElse Not found(1) Then Throw New Exception("joint origin offset axes could not be measured")
    Return axes
End Function

Sub JointHealth(joint As Object)
    If Not CBool(cd.Document.Update2(False)) Then Throw New Exception("assembly update reported a joint conflict")
    If CBool(joint.Suppressed) Then Throw New Exception("joint is suppressed after setting its pose")
    Dim exists As Boolean = False
    For index As Integer = 1 To cd.Joints.Count
        If CStr(cd.Joints.Item(index).Name)=CStr(joint.Name) Then exists=True
    Next
    If Not exists Then Throw New Exception("joint disappeared after setting its pose")
    Dim healthy As Integer = -1
    For Each loaded As System.Reflection.Assembly In AppDomain.CurrentDomain.GetAssemblies()
        Dim enumType As Type = loaded.GetType("Inventor.HealthStatusEnum",False)
        If enumType IsNot Nothing Then healthy=CInt([Enum].Parse(enumType,"kUpToDateHealth"))
    Next
    If healthy<0 Then
        assemblyNotes.Add("joint and constraint health NOT checked: kUpToDateHealth could not be read from Inventor's type library")
        Return
    End If
    For index As Integer = 1 To cd.Joints.Count
        If CInt(cd.Joints.Item(index).HealthStatus)<>healthy Then Throw New Exception("joint is not up to date")
    Next
    For index As Integer = 1 To cd.Constraints.Count
        Dim constraint As Object = cd.Constraints.Item(index)
        If Not CBool(constraint.Suppressed) AndAlso CInt(constraint.HealthStatus)<>healthy Then Throw New Exception("constraint is not up to date")
    Next
End Sub

Function BuildMotion(m As Object) As Object
    Dim kind As String = CStr(m("kind"))
    Dim axisName As String = CStr(m("axis"))
    Dim axisIndex As Integer = "XYZ".IndexOf(axisName)
    Dim moving As Object = Reference(m("moving"))
    Dim fixed As Object = Reference(m("fixed"))
    Dim home As Double(,) = CType(assemblyPoses(CStr(m("moving"))),Double(,))
    Dim want As Double(,) = CType(home.Clone(),Double(,))
    Dim pose As Object = G(m,"pose",New Dictionary(Of String,Object)())
    If kind="revolute" OrElse kind="cylindrical" Then want=PoseProduct(TurnPose(axisName,CDbl(G(pose,"angle_deg",0)),m("at")),home)
    If kind="slider" OrElse kind="cylindrical" Then want(axisIndex,3)+=CDbl(G(pose,"travel_mm",0))/10
    If kind="planar" Then
        want=PoseProduct(TurnPose("Z",CDbl(G(pose,"angle_deg",0))),home)
        For index As Integer = 0 To 2
            want(index,3)=home(index,3)
        Next
        want(0,3)+=CDbl(G(pose,"u_mm",0))/10
        want(1,3)+=CDbl(G(pose,"v_mm",0))/10
    End If
    If kind="ball" AndAlso pose.Count>0 Then want=PoseProduct(TurnPose(CStr(pose("tilt_axis")),CDbl(pose("tilt_deg")),m("at")),home)
    Dim faceAxis As String = If(kind="slider",If(axisName="Z","X","Z"),axisName)
    Dim movingFace As Object = JointFace(moving,faceAxis,m("at"))
    Dim fixedFace As Object = JointFace(fixed,faceAxis,m("at"))
    Dim nm As Double() = JointNormal(movingFace)
    Dim nf As Double() = JointNormal(fixedFace)
    Dim opposed As Boolean = nm(0)*nf(0)+nm(1)*nf(1)+nm(2)*nf(2)<0
    Dim direction As Integer = If(kind="slider" OrElse nf(axisIndex)>=0,1,-1)
    If (kind="planar" OrElse kind="ball") AndAlso m.ContainsKey("limits") Then assemblyNotes.Add(kind & " limits not stored: Inventor 2016 refuses the joint's limit and position properties")
    If kind="slider" Then
        Dim trial As Object = JointAttempt(m,movingFace,fixedFace,direction,opposed,False,Nothing)
        Dim base As Double(,) = PoseRead(moving.Transformation)
        JointDiscard(trial,moving,home)
        trial=JointAttempt(m,movingFace,fixedFace,direction,opposed,False,New Double() {1,2})
        Dim axes As Double(,) = OffsetAxes(base,PoseRead(moving.Transformation))
        JointDiscard(trial,moving,home)
        If Math.Abs(Math.Abs(axes(0,axisIndex))-1)>0.000001 Then Throw New Exception("slider travel axis differs from the recipe")
        direction=If(axes(0,axisIndex)>0,1,-1)
    End If
    Dim joint As Object = Nothing
    Dim got As Double(,) = Nothing
    Dim flipOrigin As Boolean = False
    Dim flipAlign As Boolean = False
    For attempt As Integer = 0 To If(kind="planar" OrElse kind="ball",0,3)
        flipOrigin=If(attempt<2,opposed,Not opposed)
        flipAlign=(attempt Mod 2)=1
        If kind="planar" OrElse kind="ball" Then flipOrigin=False
        joint=JointAttempt(m,movingFace,fixedFace,direction,flipOrigin,flipAlign,Nothing)
        got=PoseRead(moving.Transformation)
        If PoseSame(got,want,True) OrElse attempt=3 OrElse kind="planar" OrElse kind="ball" Then Exit For
        JointDiscard(joint,moving,home)
    Next
    If kind<>"planar" AndAlso kind<>"ball" AndAlso PoseSame(got,want,True) AndAlso Not PoseSame(got,want) Then
        Dim base As Double(,) = got
        JointDiscard(joint,moving,home)
        Dim trial As Object = JointAttempt(m,movingFace,fixedFace,direction,flipOrigin,flipAlign,New Double() {1,2})
        Dim axes As Double(,) = OffsetAxes(base,PoseRead(moving.Transformation))
        JointDiscard(trial,moving,home)
        Dim offset As Double() = {0,0}
        For row As Integer = 0 To 1
            For index As Integer = 0 To 2
                offset(row)+=(want(index,3)-base(index,3))*axes(row,index)
            Next
        Next
        joint=JointAttempt(m,movingFace,fixedFace,direction,flipOrigin,flipAlign,offset)
        got=PoseRead(moving.Transformation)
    End If
    If Not PoseSame(got,want) Then
        If kind="planar" OrElse kind="ball" Then
            moving.SetTransformWithoutConstraints(PoseMatrix(want))
            JointHealth(joint)
            assemblyNotes.Add(kind & " pose set with SetTransformWithoutConstraints; pose and joint health checked, solver reachability NOT proven")
        ElseIf kind="rigid" AndAlso Not PoseSame(home,PoseRead(tg.CreateMatrix()),True) Then
            joint.Delete()
            moving.SetTransformWithoutConstraints(PoseMatrix(want))
            AssemblySolve()
            cd.Constraints.AddMateConstraint(JointFace(moving,axisName,m("at")),JointFace(fixed,axisName,m("at")),0.0)
            For Each side As String In New String() {"X","Y"}
                Dim extreme As Double = JointExtreme(fixed,side)
                cd.Constraints.AddFlushConstraint(JointFace(moving,side,m("at"),extreme),JointFace(fixed,side,m("at"),extreme),0.0)
            Next
            AssemblySolve()
            assemblyNotes.Add("rigid joint un-turned the part; held by one Mate and two Flush constraints")
        Else
            Throw New Exception("joint solved to a pose different from the recipe")
        End If
    End If
    If Not PoseSame(PoseRead(moving.Transformation),want) Then Throw New Exception("moving occurrence did not hold the recipe pose")
    assemblyPoses(CStr(m("moving")))=want
    Return joint
End Function

Function JointExtreme(occurrence As Object, axisName As String) As Double
    Dim index As Integer = "XYZ".IndexOf(axisName)
    Dim top As Double = Double.MinValue
    For bi As Integer = 1 To occurrence.SurfaceBodies.Count
        Dim body As Object = occurrence.SurfaceBodies.Item(bi)
        For fi As Integer = 1 To body.Faces.Count
            Dim face As Object = body.Faces.Item(fi)
            Try
                Dim normal As Object = face.Geometry.Normal
                Dim root As Object = face.Geometry.RootPoint
                Dim ns As Double() = {normal.X,normal.Y,normal.Z}
                Dim ps As Double() = {root.X,root.Y,root.Z}
                If Math.Abs(Math.Abs(ns(index))-1)<0.000001 Then top=Math.Max(top,ps(index)*10)
            Catch ex As Exception
            End Try
        Next
    Next
    If top=Double.MinValue Then Throw New Exception("no planar face for rigid constraints")
    Return top
End Function

Function BuildNestedAssemblyFile(name As String, operations As Object, kind As Integer, Optional factorySpec As Object = Nothing) As Object
    Dim target As String = System.IO.Path.Combine(outputRoot, name & If(kind = 12291, ".iam", ".ipt"))
    assemblyFiles.Add(name & If(kind = 12291, ".iam", ".ipt"))
    If assemblyWritten.Contains(target) AndAlso System.IO.File.Exists(target) Then Return target
    ' Every run writes into a new folder, and the rule deletes only through RemoveFile: refuse rather than delete.
    If System.IO.File.Exists(target) Then Throw New Exception("nested assembly file already exists in this run folder: " & System.IO.Path.GetFileName(target))
    If factorySpec IsNot Nothing AndAlso Directory.Exists(System.IO.Path.Combine(outputRoot, name)) Then
        Throw New Exception("iPart factory folder already exists in this run folder: " & name)
    End If
    ' Each nested document owns its references and sketch state; always restore the parent's state.
    Dim parentPoses = assemblyPoses
    Dim parentParts = assemblyParts
    Dim parentSubs = assemblySubs
    Dim parentCd As Object = cd
    Dim parentRefs = refs
    Dim parentPlanes = planes
    Dim parentLast As Object = last
    Dim parentProfile As Object = lastProfile
    Dim parentSketch As Object = sk
    Dim parentIndex As Integer = opIndex
    Dim parentJoints = joints
    Dim parentProjected = projected
    Dim parentSurfaceNames = surfaceNames
    Dim parentSplitSketchNames = splitSketchNames
    Dim parentOpenPaths = openPathSketches
    Dim parentThickness As Double = smThickness
    Dim child As Object = AddTemplateDocument(kind, New List(Of String)())
    Try
        assemblyPoses = New Dictionary(Of String,Object)()
        assemblyParts = New Dictionary(Of String,String)()
        assemblySubs = New Dictionary(Of String,String)()
        cd = child.ComponentDefinition
        refs = New Dictionary(Of String, Object)()
        planes = New Dictionary(Of String, Object)()
        joints = New List(Of Object)()
        projected = New List(Of Object)()
        last = Nothing
        lastProfile = Nothing
        sk = Nothing
        opIndex = 0
        smThickness = 0
        surfaceNames = New List(Of String)()
            splitSketchNames = New List(Of String)()
        openPathSketches = New List(Of Integer)()
        If kind = 12291 Then ActivateMasterLod(child, CInt(app.SoftwareVersion.Major))
        For Each inner As Object In operations
            Preflight(inner)
            BuildOp(inner)
        Next
        If factorySpec IsNot Nothing Then
            Dim extent As Object = cd.Features.ExtrudeFeatures.Item(1).Definition.Extent
            Dim distance As Object = InteropCall("DistanceExtent", extent, "Distance", New Object() {}, True)
            distance.Name = CStr(factorySpec("parameter"))
            Dim factory As Object = cd.CreateFactory()
            Dim sheet As Object = factory.ExcelWorkSheet
            Dim book As Object = sheet.Parent
            Try
                sheet.Cells(1, 1).Value = "Member<defaultRow>1</defaultRow><filename></filename>"
                sheet.Cells(1, 2).Value = "Part Number [Project]"
                sheet.Cells(1, 3).Value = CStr(factorySpec("parameter"))
                Dim row As Integer = 1
                For Each member As Object In factorySpec("members")
                    Dim filename As String = name & "-" & row.ToString("00")
                    sheet.Cells(row + 1, 1).Value = filename
                    sheet.Cells(row + 1, 2).Value = filename
                    sheet.Cells(row + 1, 3).Value = CDbl(member("value")).ToString(System.Globalization.CultureInfo.InvariantCulture) & " mm"
                    row += 1
                Next
                book.Save()
                book.Close(True)
            Catch ex As Exception
                Try
                    book.Close(False)
                Catch closeError As Exception
                End Try
                Throw
            End Try
            If CInt(factory.TableRows.Count) <> CType(factorySpec("members"), System.Collections.ICollection).Count OrElse CInt(factory.TableColumns.Count) <> 3 Then
                Throw New Exception("iPart table dimensions differ from the recipe")
            End If
        End If
        If Not child.Update2(False) Then Throw New Exception("Inventor document update failed")
        BlankProperties(child)
        If kind = 12291 Then ActivateMasterLod(child, CInt(app.SoftwareVersion.Major))
        child.SaveAs(target, False)
        assemblyWritten.Add(target)
        Return target
    Finally
        Try
            child.Close(True)
        Finally
            assemblyPoses = parentPoses
            assemblyParts = parentParts
            assemblySubs = parentSubs
            cd = parentCd
            refs = parentRefs
            planes = parentPlanes
            last = parentLast
            lastProfile = parentProfile
            sk = parentSketch
            opIndex = parentIndex
            joints = parentJoints
            projected = parentProjected
            smThickness = parentThickness
            surfaceNames = parentSurfaceNames
            splitSketchNames = parentSplitSketchNames
            openPathSketches = parentOpenPaths
        End Try
    End Try
End Function

Function BuildAssembly(o As Object) As Object
    If o.ContainsKey("motion") Then Return BuildMotion(o("motion"))
    If o.ContainsKey("suppress_constraint") Then
        Dim constraint As Object = Reference(o("suppress_constraint"))
        constraint.Suppressed=True
        If Not CBool(constraint.Suppressed) Then Throw New Exception("constraint did not retain its suppressed state")
        Return constraint
    End If
    If o.ContainsKey("flexible") Then
        Dim spec As Object = o("flexible")
        Dim occurrence As Object = Reference(spec("component"))
        occurrence.Flexible=CBool(spec("on"))
        If CBool(occurrence.Flexible)<>CBool(spec("on")) Then Throw New Exception("subassembly did not retain its flexible state")
        Return occurrence
    End If
    If o.ContainsKey("move_child") Then
        Dim spec As Object = o("move_child")
        Dim occurrence As Object = Reference(spec("component"))
        If Not CBool(occurrence.Flexible) Then Throw New Exception("subassembly must be flexible before moving a child")
        Dim layout As Object = assemblyLayouts(assemblySubs(CStr(spec("component"))))
        Dim want As Double(,) = CType(CType(layout(CStr(spec("child"))),Double(,)).Clone(),Double(,))
        For index As Integer = 0 To 2
            want(index,3)+=CDbl(spec("by")(index))/10
        Next
        For index As Integer = 1 To occurrence.SubOccurrences.Count
            Dim child As Object = occurrence.SubOccurrences.Item(index)
            If CStr(child.Name).Split(":"c)(0)=CStr(spec("child")) Then
                child.SetTransformWithoutConstraints(PoseMatrix(want))
                AssemblySolve()
                Dim got As Double(,) = PoseRead(child.Transformation)
                Dim top As Double(,) = PoseProduct(CType(assemblyPoses(CStr(spec("component"))),Double(,)),want)
                If Not PoseSame(got,want) AndAlso Not PoseSame(got,top) Then Throw New Exception("flexible child did not retain the recipe pose")
                Return child
            End If
        Next
        Throw New Exception("child occurrence unavailable in flexible subassembly")
    End If
    If o.ContainsKey("edit_source") Then
        Dim spec As Object = o("edit_source")
        Dim occurrence As Object = Reference(spec("component"))
        Dim source As Object = occurrence.Definition.Document
        Dim sourceCd As Object = InteropCall("PartDocument", source, "ComponentDefinition", New Object() {}, True)
        Dim extent As Object = sourceCd.Features.ExtrudeFeatures.Item(1).Definition.Extent
        Dim distance As Object = InteropCall("DistanceExtent", extent, "Distance", New Object() {}, True)
        distance.Expression=CDbl(spec("height")).ToString(System.Globalization.CultureInfo.InvariantCulture) & " mm"
        source.Update()
        BlankProperties(source)
        source.Save()
        AssemblySolve()
        Dim home As Double(,) = CType(assemblyPoses(CStr(spec("component"))),Double(,))
        If Math.Abs(CDbl(occurrence.RangeBox.MaxPoint.Z)*10-home(2,3)*10-CDbl(spec("height")))>0.01 Then Throw New Exception("source edit did not produce the recipe height")
        Return source
    End If
    If o.ContainsKey("mirror") Then
        Dim spec As Object = o("mirror")
        Dim sourceName As String = assemblyParts(CStr(spec("component")))
        Dim planeNames As String() = {"YZ","XZ","XY"}
        For Each design As Object In allDesigns
            If CStr(design("id"))=sourceName Then
                BuildNestedAssemblyFile(CStr(spec("part_name")),AssemblyMirror(design("ops"),Array.IndexOf(planeNames,CStr(spec("plane")("base")))),12290)
                Return BuildAssembly(New Dictionary(Of String,Object) From {{"place",New Dictionary(Of String,Object) From {{"part",spec("part_name")},{"name",spec("name")},{"at",spec("at")},{"grounded",False}}}})
            End If
        Next
        Throw New NotSupportedException("assembly mirror: source recipe unavailable")
    End If
    If o.ContainsKey("subassembly") Then
        Dim subSpec As Object = o("subassembly")
        Dim layout As New Dictionary(Of String,Object)()
        For Each inner As Object In subSpec("ops")
            If inner.ContainsKey("place") Then
                Dim placed As Object = inner("place")
                Dim matrix As Object = tg.CreateMatrix()
                If placed.ContainsKey("turn") Then
                    For Each turn As Object In placed("turn")
                        matrix = PoseMatrix(TurnPose(CStr(turn(0)),CDbl(turn(1))))
                    Next
                End If
                matrix.SetTranslation(tg.CreateVector(CDbl(placed("at")(0))/10,CDbl(placed("at")(1))/10,CDbl(placed("at")(2))/10),False)
                layout(CStr(placed("name")))=PoseRead(matrix)
            End If
        Next
        assemblyLayouts(CStr(subSpec("name")))=layout
        Return BuildNestedAssemblyFile(CStr(subSpec("name")), subSpec("ops"), 12291)
    End If
    If o.ContainsKey("ipart") Then
        Dim spec As Object = o("ipart")
        Dim rows As New Dictionary(Of String, Object)()
        Dim position As Integer = 1
        For Each member As Object In spec("members")
            rows(CStr(member("name"))) = position
            position += 1
        Next
        ipartRows(CStr(spec("name"))) = rows
        For Each design As Object In allDesigns
            If CStr(design("id")) = CStr(spec("from")) Then
                Return BuildNestedAssemblyFile(CStr(spec("name")), design("ops"), 12290, spec)
            End If
        Next
        Throw New NotSupportedException("assembly ipart: source recipe unavailable")
    End If
    If o.ContainsKey("place") Then
        Dim p As Object = o("place")
        Dim matrix As Object = tg.CreateMatrix()
        If p.ContainsKey("turn") Then
            For Each turn As Object In p("turn")
                Dim axisIndex As Integer = "XYZ".IndexOf(CStr(turn(0)))
                matrix.SetToRotation(CDbl(turn(1))*Math.PI/180, tg.CreateVector(If(axisIndex=0,1,0), If(axisIndex=1,1,0), If(axisIndex=2,1,0)), tg.CreatePoint(0,0,0))
            Next
        End If
        Dim at As Object = p("at")
        matrix.SetTranslation(tg.CreateVector(CDbl(at(0))/10, CDbl(at(1))/10, CDbl(at(2))/10), False)
        Dim occurrence As Object
        If p.ContainsKey("ipart") Then
            Dim factoryName As String = CStr(p("ipart"))
            If Not ipartRows.ContainsKey(factoryName) OrElse Not ipartRows(factoryName).ContainsKey(CStr(p("member"))) Then
                Throw New NotSupportedException("assembly place: iPart member unavailable")
            End If
            occurrence = cd.Occurrences.AddiPartMember(System.IO.Path.Combine(outputRoot, factoryName & ".ipt"), matrix, ipartRows(factoryName)(CStr(p("member"))))
        Else
            Dim target As String = System.IO.Path.Combine(outputRoot, CStr(If(p.ContainsKey("sub"), G(p,"sub",""), G(p,"part",""))) & If(p.ContainsKey("sub"), ".iam", ".ipt"))
            If Not System.IO.File.Exists(target) Then Throw New NotSupportedException("assembly dependency unavailable: " & System.IO.Path.GetFileName(target))
            If p.ContainsKey("copy_as") Then
                Dim privateTarget As String = System.IO.Path.Combine(outputRoot, CStr(p("copy_as")) & ".ipt")
                If Not assemblyWritten.Contains(privateTarget) Then
                    System.IO.File.Copy(target, privateTarget, True)
                    assemblyWritten.Add(privateTarget)
                End If
                assemblyFiles.Add(CStr(p("copy_as")) & ".ipt")
                target = privateTarget
            End If
            occurrence = cd.Occurrences.Add(target, matrix)
        End If
        If p.ContainsKey("ipart") Then
            Dim memberFolder As String = System.IO.Path.Combine(outputRoot, CStr(p("ipart")))
            If Not Directory.Exists(memberFolder) Then Throw New Exception("AddiPartMember wrote no member folder")
            Dim memberFiles As String() = Directory.GetFiles(memberFolder, "*.ipt")
            If memberFiles.Length=0 Then Throw New Exception("AddiPartMember wrote no member files")
            For Each memberFile As String In memberFiles
                Dim relative As String = CStr(p("ipart")) & "/" & System.IO.Path.GetFileName(memberFile)
                If Not assemblyFiles.Contains(relative) Then assemblyFiles.Add(relative)
            Next
        End If
        occurrence.Grounded = CBool(G(p, "grounded", False))
        Try
            occurrence.Name = CStr(p("name"))
        Catch ex As Exception
            assemblyNotes.Add("occurrence " & CStr(p("name")) & " keeps Inventor's own name")
        End Try
        refs(CStr(p("name"))) = occurrence
        assemblyPoses(CStr(p("name")))=PoseRead(matrix)
        assemblyParts(CStr(p("name")))=CStr(G(p,"part",G(p,"sub",G(p,"ipart",""))))
        If p.ContainsKey("sub") Then assemblySubs(CStr(p("name")))=CStr(p("sub"))
        If Not PoseSame(PoseRead(occurrence.Transformation),PoseRead(matrix)) Then Throw New Exception("placement differs from the recipe pose")
        Return occurrence
    End If
    If o.ContainsKey("insert") Then
        Dim insert As Object = o("insert")
        If insert.ContainsKey("file") Then
            Throw New NotSupportedException("assembly external files: supply a generated recipe reference for privacy")
        End If
        Dim target As String = System.IO.Path.Combine(outputRoot, CStr(insert("recipe")) & ".ipt")
        If Not System.IO.File.Exists(target) Then
            Throw New NotSupportedException("assembly dependency unavailable: " & CStr(insert("recipe")))
        End If
        Dim matrix As Object = tg.CreateMatrix()
        Dim at As Object = G(insert, "at", New Double() {0,0,0})
        If TypeOf at Is String Then
            at = If(CStr(at) = "off_to_side_default", New Double() {70,0,0}, New Double() {0,0,0})
        End If
        matrix.SetTranslation(tg.CreateVector(CDbl(at(0))/10, CDbl(at(1))/10, CDbl(at(2))/10), False)
        Dim occurrence As Object = cd.Occurrences.Add(target, matrix)
        occurrence.Grounded = CBool(G(insert, "grounded", False))
        refs(CStr(G(insert, "name", insert("recipe")))) = occurrence
        refs(CStr(insert("recipe"))) = occurrence
        Return occurrence
    End If
    If o.ContainsKey("constraint") Then
        Dim constraint As Object = o("constraint")
        Dim a As Object = SelectGeometry(constraint("a"))
        Dim b As Object = SelectGeometry(constraint("b"))
        Dim offset As Double = CDbl(G(constraint, "offset", 0))/10
        If Legacy() Then
            Return LegacyConstraint(constraint, a, b, offset)
        End If
        Select Case CStr(constraint("type"))
            Case "mate"
                Return cd.Constraints.AddMateConstraint(a, b, offset)
            Case "flush"
                Return cd.Constraints.AddFlushConstraint(a, b, offset)
            Case "insert"
                Return cd.Constraints.AddInsertConstraint(a, b, CBool(G(constraint, "axes_opposed", True)), offset)
            Case "angle"
                Return cd.Constraints.AddAngleConstraint(a, b, CStr(constraint("angle")) & " deg")
            Case "tangent"
                Return cd.Constraints.AddTangentConstraint(a, b, CStr(G(constraint, "solution", "outside")) = "inside", offset)
            Case Else
                Throw New NotSupportedException("assembly constraint " & CStr(constraint("type")))
        End Select
    End If
    If o.ContainsKey("pattern") Then
        Dim pattern As Object = o("pattern")
        If pattern.ContainsKey("circular") Then
            Dim spec As Object = pattern("circular")
            Dim parent As Object = Reference(pattern("component"))
            Dim stepAngle As Double = CDbl(spec("total_deg"))/CInt(spec("count"))
            Dim made As Object = cd.OccurrencePatterns.AddCircularPattern(Collection(New Object() {parent}),Axis(CStr(spec("axis"))),True,stepAngle.ToString(System.Globalization.CultureInfo.InvariantCulture) & " deg",CStr(spec("count")))
            Dim found As New List(Of Double(,))() From {PoseRead(parent.Transformation)}
            For elementIndex As Integer = 1 To made.OccurrencePatternElements.Count
                Dim element As Object = made.OccurrencePatternElements.Item(elementIndex)
                For occurrenceIndex As Integer = 1 To element.Occurrences.Count
                    Dim pose As Double(,) = PoseRead(element.Occurrences.Item(occurrenceIndex).Transformation)
                    Dim duplicate As Boolean = False
                    For Each earlier As Double(,) In found
                        If PoseSame(earlier,pose) Then duplicate=True
                    Next
                    If Not duplicate Then found.Add(pose)
                Next
            Next
            If found.Count<>CInt(spec("count")) Then Throw New Exception("circular pattern occurrence count differs from the recipe")
            Dim home As Double(,) = CType(assemblyPoses(CStr(pattern("component"))),Double(,))
            For index As Integer = 0 To CInt(spec("count"))-1
                Dim wanted As Double(,) = PoseProduct(TurnPose(CStr(spec("axis")),stepAngle*index),home)
                Dim matches As Boolean = False
                For Each pose As Double(,) In found
                    If PoseSame(pose,wanted) Then matches=True
                Next
                If Not matches Then Throw New Exception("circular pattern pose differs from the recipe")
            Next
            Return made
        End If
        Dim d1 As Object = pattern("dir1")
        If pattern.ContainsKey("dir2") Then
            Dim d2 As Object = pattern("dir2")
            Return cd.OccurrencePatterns.AddRectangularPattern(Collection(New Object() {Reference(pattern("component"))}), Axis(CStr(d1("axis"))), Not CBool(G(d1, "flip", False)), CDbl(d1("spacing"))/10, d1("count"), Axis(CStr(d2("axis"))), Not CBool(G(d2, "flip", False)), CDbl(d2("spacing"))/10, d2("count"))
        End If
        Return cd.OccurrencePatterns.AddRectangularPattern(Collection(New Object() {Reference(pattern("component"))}), Axis(CStr(d1("axis"))), Not CBool(G(d1, "flip", False)), CDbl(d1("spacing"))/10, d1("count"))
    End If
    If o.ContainsKey("component") Then
        Dim occurrence As Object = Reference(o("component"))
        If o.ContainsKey("grounded") Then
            occurrence.Grounded = o("grounded")
        End If
        If o.ContainsKey("visible") Then
            occurrence.Visible = o("visible")
        End If
        If o.ContainsKey("suppressed") Then
            If CBool(o("suppressed")) Then
                occurrence.Suppress()
            Else
                occurrence.Unsuppress()
            End If
        End If
        Return occurrence
    End If
    Throw New NotSupportedException("assembly action: native adapter not implemented")
End Function

Sub BuildOp(o As Object)
    CheckClock()
    Dim f As Object = cd.Features
    Dim result As Object = Nothing
    Dim operation As Integer = 20481
    Select Case CStr(G(o, "op", "join"))
        Case "new"
            operation = 20485
        Case "cut"
            operation = 20482
        Case "intersect"
            operation = 20483
    End Select
    Dim direction As Integer = 20993
    If CStr(G(o, "direction", "+")) = "-" Then
        direction = 20994
    ElseIf CStr(G(o, "direction", "+")) = "sym" Then
        direction = 20995
    End If
    If CStr(o("type")) = "hole" AndAlso Not o.ContainsKey("direction") Then
        ' Inventor 2016-2021 take the hole direction along the sketch normal of the face; newer versions into the material.
        direction = If(Legacy(), 20993, 20994)
    End If
    Select Case CStr(o("type"))
        Case "app_specific"
            Dim app_specific_parameters As Object = o("params")
            Select Case CStr(o("op"))
                Case "work_plane"
                    result = Plane(New Dictionary(Of String, Object) From {{"base", app_specific_parameters("plane")}, {"offset", app_specific_parameters("offset")}})
                Case "split"
                    ' a named surface: its WorkSurface is the last one in the part
                    Dim splitTool As Object = If(TypeOf app_specific_parameters("tool") Is String AndAlso surfaceNames.Contains(CStr(app_specific_parameters("tool"))), cd.WorkSurfaces.Item(cd.WorkSurfaces.Count), If(TypeOf app_specific_parameters("tool") Is String AndAlso CStr(app_specific_parameters("method")) = "face", Reference(app_specific_parameters("tool")), Plane(app_specific_parameters("tool"))))
                    If CStr(app_specific_parameters("method")) = "face" Then
                        Dim faces As New List(Of Object)()
                        For Each selector As Object In app_specific_parameters("faces")
                            faces.Add(SelectGeometry(selector))
                        Next
                        result = f.SplitFeatures.SplitFaces(splitTool, False, Collection(faces))
                    Else
                        Dim solids As New List(Of Object)()
                        For splitIndex As Integer = 1 To cd.SurfaceBodies.Count
                            If cd.SurfaceBodies.Item(splitIndex).IsSolid Then
                                solids.Add(cd.SurfaceBodies.Item(splitIndex))
                            End If
                        Next
                        If solids.Count <> 1 Then
                            Throw New NotSupportedException("split body selection requires exactly one solid")
                        End If
                        If CStr(app_specific_parameters("method")) = "solid" Then
                            result = f.SplitFeatures.SplitBody(splitTool, solids(0))
                        Else
                            Dim positive As Boolean = CStr(app_specific_parameters("remove")).StartsWith("+")
                            If CStr(G(app_specific_parameters("tool"), "base", "")) = "XZ" Then
                                positive = Not positive
                            End If
                            result = f.SplitFeatures.TrimSolid(splitTool, solids(0), positive)
                            If TrimLeftWrongSide(app_specific_parameters) Then
                                ' The side flag means the other side on this Inventor: redo the trim the other way round.
                                result.Delete()
                                For splitIndex As Integer = 1 To cd.SurfaceBodies.Count
                                    If cd.SurfaceBodies.Item(splitIndex).IsSolid Then
                                        result = f.SplitFeatures.TrimSolid(splitTool, cd.SurfaceBodies.Item(splitIndex), Not positive)
                                        Exit For
                                    End If
                                Next
                            End If
                        End If
                    End If
                    If TypeOf app_specific_parameters("tool") Is String AndAlso surfaceNames.Contains(CStr(app_specific_parameters("tool"))) Then
                        splitTool.Visible = False ' the surface is only the tool: the export keeps just the split solids
                    End If
                Case "appearance"
                    result = BuildAppearance(app_specific_parameters)
                Case "model_state"
                    If CInt(app.SoftwareVersion.Major) < 26 Then
                        Throw New NotSupportedException("needs Inventor 2022+; model states do not exist before 2022")
                    End If
                    Dim primary As Object = cd.ModelStates.Item(1)
                    result = cd.ModelStates.Add(app_specific_parameters("name"))
                    result.Activate()
                    For Each suppressed As Object In app_specific_parameters("suppress")
                        Reference(suppressed).Suppress()
                    Next
                    If CStr(app_specific_parameters("active")) = "master" Then
                        primary.Activate()
                    End If
                Case "view_representation"
                    Dim manager As Object = cd.RepresentationsManager
                    Dim initial As Object = manager.ActiveDesignViewRepresentation
                    result = manager.DesignViewRepresentations.Add(app_specific_parameters("name"))
                    result.Activate()
                    For Each hidden As Object In app_specific_parameters("hide")
                        Reference(hidden).Visible = False
                    Next
                    If CStr(app_specific_parameters("active")) = "Default" Then
                        initial.Activate()
                    End If
                Case "interpolation_spline_sketch"
                    result = cd.Sketches.Add(Plane(G(app_specific_parameters, "plane", "XY")))
                    sk = result
                    Dim fitPoints As New List(Of Object)()
                    For Each fit As Object In app_specific_parameters("points")
                        fitPoints.Add(P2(fit))
                    Next
                    Dim spline As Object = result.SketchSplines.Add(Collection(fitPoints))
                    spline.Closed = CBool(G(app_specific_parameters, "closed", False))
                    If CBool(G(app_specific_parameters, "dims", True)) Then
                        result.GeometricConstraints.AddGround(spline)
                    End If
                    lastProfile = result
                Case "sketch3d"
                    result = cd.Sketches3D.Add()
                    Dim firstLine As Object = Nothing
                    For Each entity3D As Object In app_specific_parameters("entities")
                        Dim line3D As Object = result.SketchLines3D.AddByTwoPoints(P3(entity3D("a")), P3(entity3D("b")))
                        If CBool(G(app_specific_parameters, "dims", True)) Then
                            result.GeometricConstraints3D.AddGround(line3D)
                        End If
                        If firstLine Is Nothing Then
                            firstLine = line3D
                        End If
                    Next
                    refs(CStr(app_specific_parameters("name"))) = result
                    refs(CStr(app_specific_parameters("name")) & ".path") = firstLine
                Case "coil"
                    Dim coilAxis As Object = app_specific_parameters("axis")
                    If TypeOf coilAxis Is String Then
                        coilAxis = Axis(CStr(coilAxis))
                    Else
                        coilAxis = sk.SketchLines.AddByTwoPoints(P2(coilAxis("line")(0)), P2(coilAxis("line")(1)))
                        coilAxis.Construction = True
                    End If
                    Dim coilProfile As Object = Profile("last")
                    Dim reversed As Boolean = CStr(G(app_specific_parameters, "direction", "+")) = "-"
                    Dim clockwise As Boolean = CStr(G(app_specific_parameters, "rotation", "default")) <> "default"
                    Select Case CStr(app_specific_parameters("size_type"))
                        Case "pitch_revolution"
                            result = f.CoilFeatures.AddByPitchAndRevolution(coilProfile, coilAxis, CDbl(app_specific_parameters("pitch"))/10, CDbl(app_specific_parameters("revolutions")), 20481, reversed, clockwise)
                        Case "revolution_height"
                            result = f.CoilFeatures.AddByRevolutionAndHeight(coilProfile, coilAxis, CDbl(app_specific_parameters("revolutions")), CDbl(app_specific_parameters("height"))/10, 20481, reversed, clockwise)
                        Case "pitch_height"
                            result = f.CoilFeatures.AddByPitchAndHeight(coilProfile, coilAxis, CDbl(app_specific_parameters("pitch"))/10, CDbl(app_specific_parameters("height"))/10, 20481, reversed, clockwise)
                        Case "spiral"
                            result = f.CoilFeatures.AddSpiral(coilProfile, coilAxis, CDbl(app_specific_parameters("pitch"))/10, CDbl(app_specific_parameters("revolutions")), 20481, reversed, clockwise)
                    End Select
                Case "parameter"
                    result = cd.Parameters.UserParameters.AddByExpression(app_specific_parameters("name"), CStr(app_specific_parameters("value")) & " " & CStr(G(app_specific_parameters, "units", "mm")), G(app_specific_parameters, "units", "mm"))
                Case "mirror"
                    Dim app_specific_features As New List(Of Object)()
                    If app_specific_parameters.ContainsKey("bodies") Then
                        For bodyIndex As Integer = 1 To cd.SurfaceBodies.Count
                            app_specific_features.Add(cd.SurfaceBodies.Item(bodyIndex))
                        Next
                    Else
                        For Each app_specific_value As Object In app_specific_parameters("features")
                            app_specific_features.Add(Reference(app_specific_value))
                        Next
                    End If
                    result = InteropCall("MirrorFeatures", f.MirrorFeatures, "Add", New Object() {Collection(app_specific_features), Plane(app_specific_parameters("plane")), False, 47361}, False, Function() f.MirrorFeatures.Add(Collection(app_specific_features), Plane(app_specific_parameters("plane")), False, 47361))
                    If app_specific_parameters.ContainsKey("bodies") AndAlso Not CBool(result.MirrorOfBody) Then
                        Throw New Exception("MirrorFeature.MirrorOfBody is False")
                    End If
            End Select
        Case "sheetmetal"
            result = BuildSheetMetal(o)
        Case "assembly"
            result = BuildAssembly(o)
        Case "sketch"
            Dim sketch_plane As Object
            If o.ContainsKey("on_face") Then
                sketch_plane = SelectGeometry(o("on_face"))
            Else
                sketch_plane = Me.Plane(G(o, "plane", "XY"))
            End If
            sk = cd.Sketches.Add(sketch_plane)
            joints = New List(Of Object)()
            projected = New List(Of Object)()
            Dim filletLines As New List(Of Object)()
            If o.ContainsKey("project") Then
                For Each sketch_selector As Object In o("project")
                    NoteProjected(sk.AddByProjectingEntity(SelectGeometry(sketch_selector)))
                Next
            End If
            For Each sketch_entity As Object In o("entities")
                Select Case CStr(sketch_entity("type"))
                    Case "rect_center", "rect_2pt"
                        Dim sketch_a As Double()
                        Dim sketch_b As Double()
                        If CStr(sketch_entity("type")) = "rect_center" Then
                            Dim sketch_c As Double() = Local2(sketch_entity("c"))
                            Dim sketch_w As Double = CDbl(sketch_entity("w"))/2
                            Dim sketch_h As Double = CDbl(sketch_entity("h"))/2
                            sketch_a = New Double() {sketch_c(0)-sketch_w, sketch_c(1)-sketch_h}
                            sketch_b = New Double() {sketch_c(0)+sketch_w, sketch_c(1)+sketch_h}
                        Else
                            sketch_a = Local2(sketch_entity("p1"))
                            sketch_b = Local2(sketch_entity("p2"))
                        End If
                        Dim sketch_lines As Object = sk.SketchLines.AddAsTwoPointRectangle(P2(sketch_a), P2(sketch_b))
                        For sketch_i As Integer = 1 To sketch_lines.Count
                            filletLines.Add(sketch_lines.Item(sketch_i))
                        Next
                        If CBool(G(o, "dims", True)) Then
                            Dim sketch_width As Object = sk.DimensionConstraints.AddTwoPointDistance(sketch_lines.Item(1).StartSketchPoint, sketch_lines.Item(1).EndSketchPoint, 19201, P2(New Double() {sketch_a(0), sketch_a(1)-5}))
                            If o.ContainsKey("width_expression") Then
                                sketch_width.Parameter.Expression = o("width_expression")
                            End If
                            sk.DimensionConstraints.AddTwoPointDistance(sketch_lines.Item(2).StartSketchPoint, sketch_lines.Item(2).EndSketchPoint, 19202, P2(New Double() {sketch_b(0)+5, sketch_a(1)}))
                            sk.GeometricConstraints.AddGround(sketch_lines.Item(1).StartSketchPoint)
                        End If
                    Case "circle"
                        Dim sketch_circle As Object = sk.SketchCircles.AddByCenterRadius(P2(sketch_entity("c")), CDbl(sketch_entity("r"))/10)
                        If CBool(G(o, "dims", True)) Then
                            sk.DimensionConstraints.AddDiameter(sketch_circle, P2(sketch_entity("c")))
                            sk.GeometricConstraints.AddGround(sketch_circle.CenterSketchPoint)
                        End If
                    Case "line"
                        ' 2016-2021 do not join a new line to an existing endpoint at the same place, so the outline stays
                        ' open and cannot become a profile: reuse that SketchPoint (JoinPoint is plain P2 on newer versions).
                        Dim sketch_line As Object = sk.SketchLines.AddByTwoPoints(JoinPoint(sketch_entity("a")), JoinPoint(sketch_entity("b")))
                        RememberPoints(sketch_line.StartSketchPoint, sketch_line.EndSketchPoint, Nothing)
                        filletLines.Add(sketch_line)
                        sketch_line.Construction = CBool(G(sketch_entity, "construction", False))
                        If CBool(G(o, "dims", True)) AndAlso Not (Legacy() AndAlso openPathSketches.Contains(opIndex)) Then
                            Try
                                sk.DimensionConstraints.AddTwoPointDistance(sketch_line.StartSketchPoint, sketch_line.EndSketchPoint, 19203, P2(sketch_entity("a")))
                                If Not o.ContainsKey("project") Then
                                    sk.GeometricConstraints.AddGround(sketch_line.StartSketchPoint)
                                End If
                            Catch ex As Exception When Legacy()
                                ' A joined outline can already be fully constrained; on 2016-2021 a refused dimension is not an error.
                            End Try
                        End If
                        TouchProjected(sketch_line.StartSketchPoint)
                        TouchProjected(sketch_line.EndSketchPoint)
                    Case "arc"
                        Dim sketch_arc As Object
                        If sketch_entity.ContainsKey("through") Then
                            sketch_arc = sk.SketchArcs.AddByThreePoints(JoinPoint(sketch_entity("a")), P2(sketch_entity("through")), JoinPoint(sketch_entity("b")))
                        ElseIf sketch_entity.ContainsKey("a") Then
                            sketch_arc = sk.SketchArcs.AddByCenterStartEndPoint(P2(sketch_entity("c")), JoinPoint(sketch_entity("a")), JoinPoint(sketch_entity("b")), CBool(G(sketch_entity, "counterclockwise", True)))
                        Else
                            Dim sketch_c As Double() = Local2(G(sketch_entity, "c", G(sketch_entity, "centre", Nothing)))
                            Dim sketch_radius As Double = CDbl(sketch_entity("r"))
                            Dim sketch_angleA As Double = CDbl(sketch_entity("start_angle"))*Math.PI/180
                            Dim sketch_angleB As Double = CDbl(sketch_entity("end_angle"))*Math.PI/180
                            sketch_arc = sk.SketchArcs.AddByCenterStartEndPoint(P2(sketch_c), P2(New Double() {sketch_c(0)+sketch_radius*Math.Cos(sketch_angleA), sketch_c(1)+sketch_radius*Math.Sin(sketch_angleA)}), P2(New Double() {sketch_c(0)+sketch_radius*Math.Cos(sketch_angleB), sketch_c(1)+sketch_radius*Math.Sin(sketch_angleB)}), CBool(G(sketch_entity, "counterclockwise", True)))
                        End If
                        RememberPoints(sketch_arc.StartSketchPoint, sketch_arc.EndSketchPoint, Nothing)
                        If CBool(G(o, "dims", True)) Then
                            Try
                                sk.DimensionConstraints.AddRadius(sketch_arc, P2(G(sketch_entity, "a", G(sketch_entity, "c", G(sketch_entity, "centre", Nothing)))))
                                sk.GeometricConstraints.AddGround(sketch_arc.CenterSketchPoint)
                            Catch ex As Exception When Legacy()
                                ' Joined to its neighbors the arc can already be constrained; not an error on 2016-2021.
                            End Try
                        End If
                        TouchProjected(sketch_arc.StartSketchPoint)
                        TouchProjected(sketch_arc.EndSketchPoint)
                    Case "point"
                        sk.SketchPoints.Add(P2(sketch_entity("p")), True)
                End Select
            Next
            For Each corner As Object In G(o, "fillets", New Object() {})
                SketchFillet(corner, filletLines)
            Next
            lastProfile = sk
            result = sk
            If o.ContainsKey("name") Then
                refs(CStr(o("name")) & ".profile") = sk
            End If
        Case "extrude"
            If o.ContainsKey("axis") AndAlso direction <> 20995 Then
                Dim extrude_normal As Object = sk.PlanarEntityGeometry.Normal
                Dim extrude_components As Double() = {extrude_normal.X, extrude_normal.Y, extrude_normal.Z}
                If extrude_components("XYZ".IndexOf(CStr(o("axis")))) < 0 Then
                    direction = If(direction = 20993, 20994, 20993)
                End If
            End If
            For extrude_try As Integer = 1 To 2
            Try
            Dim extrude_surface As Boolean = CBool(G(o, "surface", False))
            ' 20484 = kSurfaceOperation: the open path of the last sketch becomes a surface profile
            Dim extrude_definition As Object = f.ExtrudeFeatures.CreateExtrudeDefinition(If(extrude_surface, lastProfile.Profiles.AddForSurface(), Profile(G(o, "profile", "last"))), If(extrude_surface, 20484, operation))
            If CStr(G(o, "extent", "distance")) = "through_all" Then
                extrude_definition.SetThroughAllExtent(direction)
            ElseIf CStr(G(o, "extent", "distance")) = "to_face" Then
                Dim target As Object
                If o.ContainsKey("to_face") Then
                    target = SelectGeometry(o("to_face"))
                Else
                    target = Plane(o("to_plane"))
                End If
                extrude_definition.SetToExtent(target, False)
            ElseIf CStr(G(o, "extent", "distance")) = "between" Then
                extrude_definition.SetFromToExtent(Plane(o("from_plane")), False, Plane(o("to_plane")), False)
            ElseIf CStr(G(o, "direction", "+")) = "two_sides" Then
                extrude_definition.SetDistanceExtent(CDbl(o("distance"))/10, 20993)
                extrude_definition.SetDistanceExtentTwo(CDbl(o("distance2"))/10)
            Else
                extrude_definition.SetDistanceExtent(G(o, "distance_expression", CDbl(o("distance"))/10), direction)
            End If
            If o.ContainsKey("taper") Then
                extrude_definition.TaperAngle = CStr(o("taper")) & " deg"
            End If
            If o.ContainsKey("body_scope") Then
                Dim affected As Object = app.TransientObjects.CreateObjectCollection()
                For Each scopedBody As Object In cd.SurfaceBodies
                    If CStr(o("body_scope")) = "all" OrElse scopedBody.RangeBox.MinPoint.X > 0 Then affected.Add(scopedBody)
                Next
                If affected.Count <> If(CStr(o("body_scope")) = "all", 2, 1) Then Throw New Exception("Cut scope matched an unexpected number of bodies")
                Try
                    extrude_definition.SetAffectedBodies(affected)
                Catch affectedErr As System.Runtime.InteropServices.COMException When affectedErr.ErrorCode = &H80020006
                    ' Inventor 2016 has no SetAffectedBodies (DISP_E_UNKNOWNNAME); its definition takes the property.
                    extrude_definition.AffectedBodies = affected
                End Try
            End If
            result = f.ExtrudeFeatures.Add(extrude_definition)
            Exit For
            Catch When Legacy() AndAlso extrude_try = 1 AndAlso sk IsNot Nothing AndAlso sk.DimensionConstraints.Count > 0
                ' 2016-2021 refuse to extrude a polyline outline that has a dimension on every line (E_FAIL): take the
                ' dimensions off and extrude it again.
                Do While sk.DimensionConstraints.Count > 0
                    sk.DimensionConstraints.Item(1).Delete()
                Loop
            End Try
            Next
        Case "revolve"
            Dim revolveAngle As Double = CDbl(G(o, "angle", 360))
            If CStr(G(o, "direction", "+")) = "two_sides" Then
                If revolveAngle <> CDbl(o("angle2")) Then Throw New NotSupportedException("Inventor 2016 API has no two-direction angle setter (RevolveFeature.ExtentTwo is read-only)")
                direction = 20995
                revolveAngle *= 2
            End If
            result = InteropCall("RevolveFeatures", f.RevolveFeatures, "AddByAngle", New Object() {Profile(G(o, "profile", "last")), Axis(CStr(G(o, "axis", "Z"))), CStr(revolveAngle) & " deg", direction, operation}, False, Function() f.RevolveFeatures.AddByAngle(Profile(G(o, "profile", "last")), Axis(CStr(G(o, "axis", "Z"))), CStr(revolveAngle) & " deg", direction, operation))
        Case "hole"
            Dim hole_face As Object = SelectGeometry(G(o, "face", G(o, "on_face", Nothing)))
            Dim hole_holeSketch As Object = cd.Sketches.Add(hole_face)
            Dim hole_points As New List(Of Object)()
            Dim hole_locations As Object() = If(TypeOf o("at")(0) Is Object(), o("at"), New Object() {o("at")})
            For Each hole_at As Object In hole_locations
                hole_points.Add(hole_holeSketch.SketchPoints.Add(hole_holeSketch.ModelToSketchSpace(P3(hole_at)), True))
            Next
            Dim hole_placement As Object = f.HoleFeatures.CreateSketchPlacementDefinition(Collection(hole_points))
            Dim hole_diameter As Double = CDbl(o("dia"))/10
            Dim hole_subtype As String = CStr(G(o, "hole_type", G(o, "kind", "simple")))
            ' Inventor 2016 takes the hole direction against the sketch normal on some faces: a hole that removed nothing is
            ' deleted and made again the other way round.
            For hole_attempt As Integer = 1 To 2
            Dim hole_before As Double = BodiesVolume()
            If hole_attempt = 2 Then
                result.Delete()
                direction = If(direction = 20993, 20994, 20993)
                hole_face = SelectGeometry(G(o, "face", G(o, "on_face", Nothing)))   ' the deleted hole invalidated the old face
                hole_holeSketch = cd.Sketches.Add(hole_face)
                hole_points.Clear()
                For Each hole_at As Object In hole_locations
                    hole_points.Add(hole_holeSketch.SketchPoints.Add(hole_holeSketch.ModelToSketchSpace(P3(hole_at)), True))
                Next
                hole_placement = f.HoleFeatures.CreateSketchPlacementDefinition(Collection(hole_points))
            End If
            If CBool(G(o, "through_all", False)) Then
                Select Case hole_subtype
                    Case "simple"
                        result = f.HoleFeatures.AddDrilledByThroughAllExtent(hole_placement, hole_diameter, direction)
                    Case "counterbore"
                        result = f.HoleFeatures.AddCBoreByThroughAllExtent(hole_placement, hole_diameter, direction, CDbl(o("cb_dia"))/10, CDbl(o("cb_depth"))/10)
                    Case "countersink"
                        result = f.HoleFeatures.AddCSinkByThroughAllExtent(hole_placement, hole_diameter, direction, CDbl(o("cs_dia"))/10, CStr(o("cs_angle")) & " deg")
                End Select
            Else
                Dim hole_depth As Double = CDbl(o("depth"))/10
                Dim hole_flat As Boolean = CStr(G(o, "tip", "angle")) = "flat"
                Dim hole_tipAngle As String = CStr(G(o, "tip_angle", 118)) & " deg"
                Select Case hole_subtype
                    Case "simple"
                        result = f.HoleFeatures.AddDrilledByDistanceExtent(hole_placement, hole_diameter, hole_depth, direction, hole_flat, hole_tipAngle)
                    Case "counterbore"
                        result = f.HoleFeatures.AddCBoreByDistanceExtent(hole_placement, hole_diameter, hole_depth, direction, CDbl(o("cb_dia"))/10, CDbl(o("cb_depth"))/10, hole_flat, hole_tipAngle)
                    Case "countersink"
                        result = f.HoleFeatures.AddCSinkByDistanceExtent(hole_placement, hole_diameter, hole_depth, direction, CDbl(o("cs_dia"))/10, CStr(o("cs_angle")) & " deg", hole_flat, hole_tipAngle)
                End Select
            End If
            If Not Legacy() OrElse Math.Abs(BodiesVolume() - hole_before) > 0.000001 Then
                Exit For
            End If
            Next
        Case "fillet"
            Dim fillet_edges As New List(Of Object)()
            For Each fillet_selector As Object In o("edges")
                fillet_edges.Add(SelectGeometry(fillet_selector))
            Next
            result = f.FilletFeatures.AddSimple(Collection(fillet_edges, "Edge"), CDbl(o("r"))/10)
        Case "fillet_variable"
            Dim fillet_variable_edge As Object = SelectGeometry(o("edge"))
            If fillet_variable_edge.StartVertex Is Nothing OrElse fillet_variable_edge.StopVertex Is Nothing Then
                Throw New NotSupportedException("variable fillet requires an open edge with endpoints")
            End If
            Dim fillet_variable_first As Object = o("r_start")
            Dim fillet_variable_final As Object = o("r_end")
            If fillet_variable_edge.StartVertex.Point.DistanceTo(P3(fillet_variable_first("at"))) > 0.00001 Then
                Dim fillet_variable_swap As Object = fillet_variable_first
                fillet_variable_first = fillet_variable_final
                fillet_variable_final = fillet_variable_swap
            End If
            If fillet_variable_edge.StartVertex.Point.DistanceTo(P3(fillet_variable_first("at"))) > 0.00001 OrElse fillet_variable_edge.StopVertex.Point.DistanceTo(P3(fillet_variable_final("at"))) > 0.00001 Then
                Throw New NotSupportedException("variable fillet radius locations must be the selected edge endpoints")
            End If
            Dim fillet_variable_definition As Object = f.FilletFeatures.CreateFilletDefinition()
            fillet_variable_definition.AddVariableRadiusEdgeSet(Collection(New Object() {fillet_variable_edge}, "Edge"), CDbl(fillet_variable_first("r"))/10, CDbl(fillet_variable_final("r"))/10)
            result = f.FilletFeatures.Add(fillet_variable_definition)
        Case "chamfer"
            Dim chamfer_edge As Object = SelectGeometry(o("edge"))
            Dim chamfer_edges As Object = Collection(New Object() {chamfer_edge}, "Edge")
            Dim chamfer_mode As String = CStr(G(o, "mode", "distance"))
            If chamfer_mode = "distance" Then
                result = f.ChamferFeatures.AddUsingDistance(chamfer_edges, CDbl(o("d1"))/10)
            Else
                Dim chamfer_face As Object = chamfer_edge.Faces.Item(1)
                If o.ContainsKey("ref_face") Then
                    chamfer_face = SelectGeometry(o("ref_face"))
                End If
                If CBool(G(o, "flip", False)) Then
                    If chamfer_edge.Faces.Count <> 2 Then
                        Throw New Exception("Chamfer flip requires exactly two adjacent faces")
                    End If
                    chamfer_face = If(chamfer_edge.Faces.Item(1) Is chamfer_face, chamfer_edge.Faces.Item(2), chamfer_edge.Faces.Item(1))
                End If
                If chamfer_mode = "two_distances" Then
                    result = f.ChamferFeatures.AddUsingTwoDistances(chamfer_edges, chamfer_face, CDbl(o("d1"))/10, CDbl(o("d2"))/10)
                ElseIf chamfer_mode = "distance_angle" Then
                    result = f.ChamferFeatures.AddUsingDistanceAndAngle(chamfer_edges, chamfer_face, CDbl(o("d1"))/10, CStr(o("angle")) & " deg")
                Else
                    Throw New NotSupportedException("chamfer mode " & chamfer_mode)
                End If
            End If
        Case "pattern_rect"
            Dim pattern_rect_d As Object = o("dir1")
            Dim pattern_rect_features As Object = Collection(New Object() {Reference(G(o, "feature", "last"))})
            If Legacy() Then
                result = LegacyRectPattern(pattern_rect_features, o)
            Else
                Dim pattern_rect_definition As Object = f.RectangularPatternFeatures.CreateDefinition(pattern_rect_features, Axis(CStr(pattern_rect_d("axis"))), Not CBool(G(pattern_rect_d, "flip", False)), pattern_rect_d("count"), CDbl(pattern_rect_d("spacing"))/10)
                If o.ContainsKey("dir2") Then
                    Dim pattern_rect_d2 As Object = o("dir2")
                    pattern_rect_definition.YDirectionEntity = Axis(CStr(pattern_rect_d2("axis")))
                    pattern_rect_definition.NaturalYDirection = Not CBool(G(pattern_rect_d2, "flip", False))
                    pattern_rect_definition.YCount = pattern_rect_d2("count")
                    pattern_rect_definition.YSpacing = CDbl(pattern_rect_d2("spacing"))/10
                End If
                result = f.RectangularPatternFeatures.AddByDefinition(pattern_rect_definition)
            End If
            If o.ContainsKey("suppressed_occurrences") Then
                For Each elementIndex As Object In o("suppressed_occurrences")
                    result.PatternElements.Item(CInt(elementIndex)).Suppressed = True
                Next
            End If
        Case "pattern_circ"
            If Legacy() Then
                result = LegacyCircPattern(Collection(New Object() {Reference(G(o, "feature", "last"))}), o)
            Else
                Dim pattern_circ_definition As Object = f.CircularPatternFeatures.CreateDefinition(Collection(New Object() {Reference(G(o, "feature", "last"))}), Axis(CStr(o("axis"))), True, o("count"), CStr(G(o, "angle", 360)) & " deg", True)
                result = f.CircularPatternFeatures.AddByDefinition(pattern_circ_definition)
            End If
        Case "shell"
            Dim shell_faces As New List(Of Object)()
            For Each shell_selector As Object In o("remove_faces")
                shell_faces.Add(SelectGeometry(shell_selector))
            Next
            Dim shell_shellDirection As Integer = 41217
            If CStr(G(o, "direction", "inside")) = "outside" Then
                shell_shellDirection = 41218
            ElseIf CStr(G(o, "direction", "inside")) = "both" Then
                shell_shellDirection = 41219
            End If
            Dim shell_removed As Object = Collection(shell_faces, "Face")
            System.IO.File.AppendAllText(System.IO.Path.Combine(outputRoot, "run.log"), Stamp() & " step " & CStr(opIndex + 1) & " shell CreateShellDefinition" & vbCrLf)
            Dim shell_definition As Object = InteropCall("ShellFeatures", f.ShellFeatures, "CreateShellDefinition", New Object() {shell_removed, CDbl(o("thickness"))/10, shell_shellDirection}, False, Function() f.ShellFeatures.CreateShellDefinition(shell_removed, CDbl(o("thickness"))/10, shell_shellDirection))
            result = f.ShellFeatures.Add(shell_definition)
        Case "loft"
            Dim loft_profiles As New List(Of Object)()
            For Each loft_value As Object In o("profiles")
                loft_profiles.Add(Profile(loft_value))
            Next
            Dim loft_definition As Object = InteropCall("LoftFeatures", f.LoftFeatures, "CreateLoftDefinition", New Object() {Collection(loft_profiles), operation}, False, Function() f.LoftFeatures.CreateLoftDefinition(Collection(loft_profiles), operation))
            If o.ContainsKey("rail") Then
                Dim railSketch As Object = cd.Sketches3D.Add()
                Dim rail As Object = railSketch.SketchLines3D.AddByTwoPoints(P3(o("rail")(0)), P3(o("rail")(1)))
                loft_definition.LoftRails.Add(rail)
            End If
            result = f.LoftFeatures.Add(loft_definition)
        Case "sweep"
            Dim sweep_definition As Object = InteropCall("SweepFeatures", f.SweepFeatures, "CreateSweepDefinition", New Object() {104449, Profile(o("profile")), f.CreateSpecifiedPath(SketchCurves(Reference(o("path")))), operation}, False, Function() f.SweepFeatures.CreateSweepDefinition(104449, Profile(o("profile")), f.CreateSpecifiedPath(SketchCurves(Reference(o("path")))), operation))
            If o.ContainsKey("twist") Then
                sweep_definition.TwistAngle = CStr(o("twist")) & " deg"
            End If
            result = f.SweepFeatures.Add(sweep_definition)
        Case "thread"
            Dim thread_spec As Object = o("spec")
            If Not TypeOf thread_spec Is Dictionary(Of String, Object) Then
                Throw New NotSupportedException("thread.spec requires family, designation, class and internal")
            End If
            If Not thread_spec.ContainsKey("start_edge") Then
                Throw New NotSupportedException("thread.spec.start_edge geometric selector is required")
            End If
            Dim thread_info As Object = f.ThreadFeatures.CreateStandardThreadInfo(CBool(G(thread_spec, "internal", False)), CBool(G(thread_spec, "right_handed", True)), thread_spec("family"), CStr(thread_spec("designation")).TrimStart("#"c), G(thread_spec, "class", "6g"))
            result = f.ThreadFeatures.Add(SelectGeometry(o("face")), SelectGeometry(thread_spec("start_edge")), thread_info, CBool(G(thread_spec, "reversed", False)), CBool(G(thread_spec, "full_length", True)), If(thread_spec.ContainsKey("length_expression"), G(thread_spec, "length_expression", ""), CType(CDbl(G(thread_spec, "length", 0))/10, Object)), CDbl(G(thread_spec, "offset", 0))/10)
        Case Else
            Throw New NotSupportedException(CStr(o("type")) & ": native adapter not implemented")
    End Select
    If CBool(G(o, "suppressed_in_tree", False)) Then
        result.Suppressed = True
        If Not CBool(result.Suppressed) Then Throw New Exception("Feature suppression read-back failed")
        If Not cd.Document.Update2(False) Then Throw New Exception("Inventor document update failed")
    End If
    last = result
    refs(CStr(o("type"))) = result
    refs(CStr(opIndex)) = result
    opIndex += 1
    If o.ContainsKey("name") Then
        refs(CStr(o("name"))) = result
    End If
End Sub

Sub BlankProperties(doc As Object)
    Dim names As String = "|Author|Company|Manager|Last Saved By|Designer|Engineer|Checked By|Creator|"
    For i As Integer = 1 To doc.PropertySets.Count
        Dim props As Object = doc.PropertySets.Item(i)
        For j As Integer = 1 To props.Count
            Dim prop As Object = props.Item(j)
            If names.Contains("|" & CStr(prop.Name) & "|") Then
                Try
                    prop.Value = If(CStr(prop.Name) = "Author" OrElse CStr(prop.Name) = "Last Saved By", "Fixture Builder", "")
                Catch
                    If CStr(prop.Name) <> "Last Saved By" Then
                        Throw
                    End If
                End Try
            End If
        Next
    Next
End Sub

Sub ExportStep(doc As Object, target As String)
    Dim translator As Object = app.ApplicationAddIns.ItemById("{90AF7F40-0C01-11D5-8E83-0010B541CD80}")
    Dim context As Object = app.TransientObjects.CreateTranslationContext()
    context.Type = 13059
    Dim options As Object = app.TransientObjects.CreateNameValueMap()
    If Not translator.HasSaveCopyAsOptions(doc, context, options) Then
        Throw New Exception("STEP translator has no save options")
    End If
    options.Value("ApplicationProtocolType") = 3
    Dim medium As Object = app.TransientObjects.CreateDataMedium()
    medium.FileName = target
    translator.SaveCopyAs(doc, context, options, medium)
    SanitizeStep(target)
End Sub
Function StepFields(text As String) As List(Of String)
    ' the top-level comma separated fields of a STEP header entity's argument list (quotes and parentheses respected)
    Dim fields As New List(Of String)()
    Dim depth As Integer = 0
    Dim quoted As Boolean = False
    Dim start As Integer = 0
    For index As Integer = 0 To text.Length - 1
        Dim ch As Char = text(index)
        If ch = "'"c Then
            quoted = Not quoted
        ElseIf Not quoted AndAlso ch = "("c Then
            depth += 1
        ElseIf Not quoted AndAlso ch = ")"c Then
            depth -= 1
        ElseIf Not quoted AndAlso depth = 0 AndAlso ch = ","c Then
            fields.Add(text.Substring(start, index - start).Trim())
            start = index + 1
        End If
    Next
    fields.Add(text.Substring(start).Trim())
    Return fields
End Function
Sub SanitizeStep(target As String)
    ' the STEP header's FILE_NAME holds the full output path, the author and the organization: the bare file name, Fixture Builder for both
    ' and no authorization text, so a custom output folder never travels in the file
    Dim latin As System.Text.Encoding = System.Text.Encoding.GetEncoding(28591)
    Dim data As Byte() = System.IO.File.ReadAllBytes(target)
    Dim head As String = latin.GetString(data, 0, Math.Min(data.Length, 131072))
    Dim found As Match = Regex.Match(head, "FILE_NAME\s*\((.*?)\)\s*;", RegexOptions.Singleline)
    If Not found.Success Then
        Return
    End If
    Dim fields As List(Of String) = StepFields(found.Groups(1).Value)
    If fields.Count < 4 Then
        Return
    End If
    fields(0) = "'" & System.IO.Path.GetFileName(target).Replace("'", "") & "'"
    fields(2) = "('Fixture Builder')"
    fields(3) = "('Fixture Builder')"
    If fields.Count >= 7 Then
        fields(6) = "''"
    End If
    Dim entity As String = "FILE_NAME(" & String.Join(",", fields.ToArray()) & ");"
    Dim text As String = latin.GetString(data)
    System.IO.File.WriteAllBytes(target, latin.GetBytes(text.Substring(0, found.Index) & entity & text.Substring(found.Index + found.Length)))
End Sub
'''


# Proven Inventor 2016 dispatch adapter, kept in the emitter source.
_COM_PROXY = r'''

' JSON for the rule's own files (designs, results, progress, template memory). Inventor 2025 and later run iLogic on
' .NET 8, which lacks the old Framework JSON serializer, so the rule carries its own. Objects read as Dictionary(Of String, Object),
' arrays as Object(), whole numbers as Integer or Long, other numbers as Decimal (Double when out of Decimal's range).
Public Class FixtureJson
    Private text As String
    Private pos As Integer

    Public Function DeserializeObject(input As String) As Object
        text = If(input, "")
        pos = 0
        SkipSpace()
        Dim value As Object = ReadValue(0)
        SkipSpace()
        If pos <> text.Length Then Throw New FormatException("JSON: unexpected text at " & pos)
        Return value
    End Function

    Private Sub SkipSpace()
        Do While pos < text.Length AndAlso (text(pos) = " "c OrElse text(pos) = vbTab OrElse text(pos) = vbCr OrElse text(pos) = vbLf)
            pos += 1
        Loop
    End Sub

    Private Function ReadValue(depth As Integer) As Object
        If depth > 200 Then Throw New FormatException("JSON: nested too deeply")
        If pos >= text.Length Then Throw New FormatException("JSON: unexpected end")
        Dim c As Char = text(pos)
        If c = "{"c Then Return ReadObject(depth)
        If c = "["c Then Return ReadArray(depth)
        If c = """"c Then Return ReadString()
        If Word("true") Then Return True
        If Word("false") Then Return False
        If Word("null") Then Return Nothing
        Return ReadNumber()
    End Function

    Private Function Word(w As String) As Boolean
        If String.CompareOrdinal(text, pos, w, 0, w.Length) = 0 Then
            pos += w.Length
            Return True
        End If
        Return False
    End Function

    Private Function ReadObject(depth As Integer) As Dictionary(Of String, Object)
        Dim result As New Dictionary(Of String, Object)()
        pos += 1
        SkipSpace()
        If pos < text.Length AndAlso text(pos) = "}"c Then
            pos += 1
            Return result
        End If
        Do
            SkipSpace()
            If pos >= text.Length OrElse text(pos) <> """"c Then Throw New FormatException("JSON: expected a name at " & pos)
            Dim key As String = ReadString()
            SkipSpace()
            If pos >= text.Length OrElse text(pos) <> ":"c Then Throw New FormatException("JSON: expected ':' at " & pos)
            pos += 1
            SkipSpace()
            result(key) = ReadValue(depth + 1)
            SkipSpace()
            If pos >= text.Length Then Throw New FormatException("JSON: unexpected end")
            If text(pos) = ","c Then
                pos += 1
            ElseIf text(pos) = "}"c Then
                pos += 1
                Return result
            Else
                Throw New FormatException("JSON: expected ',' or '}' at " & pos)
            End If
        Loop
    End Function

    Private Function ReadArray(depth As Integer) As Object()
        Dim items As New List(Of Object)()
        pos += 1
        SkipSpace()
        If pos < text.Length AndAlso text(pos) = "]"c Then
            pos += 1
            Return items.ToArray()
        End If
        Do
            SkipSpace()
            items.Add(ReadValue(depth + 1))
            SkipSpace()
            If pos >= text.Length Then Throw New FormatException("JSON: unexpected end")
            If text(pos) = ","c Then
                pos += 1
            ElseIf text(pos) = "]"c Then
                pos += 1
                Return items.ToArray()
            Else
                Throw New FormatException("JSON: expected ',' or ']' at " & pos)
            End If
        Loop
    End Function

    Private Function ReadString() As String
        Dim sb As New System.Text.StringBuilder()
        pos += 1
        Do While pos < text.Length
            Dim c As Char = text(pos)
            pos += 1
            If c = """"c Then Return sb.ToString()
            If c <> "\"c Then
                sb.Append(c)
                Continue Do
            End If
            If pos >= text.Length Then Exit Do
            Dim e As Char = text(pos)
            pos += 1
            Select Case e
                Case """"c, "\"c, "/"c : sb.Append(e)
                Case "b"c : sb.Append(ChrW(8))
                Case "f"c : sb.Append(ChrW(12))
                Case "n"c : sb.Append(vbLf)
                Case "r"c : sb.Append(vbCr)
                Case "t"c : sb.Append(vbTab)
                Case "u"c
                    If pos + 4 > text.Length Then Exit Do
                    sb.Append(ChrW(Convert.ToInt32(text.Substring(pos, 4), 16)))
                    pos += 4
                Case Else
                    Throw New FormatException("JSON: bad escape at " & pos)
            End Select
        Loop
        Throw New FormatException("JSON: unterminated string")
    End Function

    Private Function ReadNumber() As Object
        Dim start As Integer = pos
        Do While pos < text.Length AndAlso "+-0123456789.eE".IndexOf(text(pos)) >= 0
            pos += 1
        Loop
        Dim s As String = text.Substring(start, pos - start)
        If s.Length = 0 Then Throw New FormatException("JSON: unexpected character at " & start)
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        Dim i As Integer, l As Long, d As Decimal, f As Double
        If Integer.TryParse(s, System.Globalization.NumberStyles.AllowLeadingSign, inv, i) Then Return i
        If Long.TryParse(s, System.Globalization.NumberStyles.AllowLeadingSign, inv, l) Then Return l
        If Decimal.TryParse(s, System.Globalization.NumberStyles.Float, inv, d) Then Return d
        If Double.TryParse(s, System.Globalization.NumberStyles.Float, inv, f) Then Return f
        Throw New FormatException("JSON: bad number '" & s & "'")
    End Function

    Public Function Serialize(value As Object) As String
        Dim sb As New System.Text.StringBuilder()
        Write(sb, value, 0)
        Return sb.ToString()
    End Function

    Private Sub Write(sb As System.Text.StringBuilder, value As Object, depth As Integer)
        If depth > 200 Then Throw New InvalidOperationException("JSON: nested too deeply")
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        If value Is Nothing OrElse TypeOf value Is DBNull Then
            sb.Append("null")
        ElseIf TypeOf value Is String OrElse TypeOf value Is Char Then
            WriteString(sb, CStr(value))
        ElseIf TypeOf value Is Boolean Then
            sb.Append(If(CBool(value), "true", "false"))
        ElseIf TypeOf value Is Double OrElse TypeOf value Is Single Then
            Dim f As Double = CDbl(value)
            If Double.IsNaN(f) OrElse Double.IsInfinity(f) Then
                sb.Append("null")
            Else
                sb.Append(f.ToString("R", inv))
            End If
        ElseIf TypeOf value Is Decimal OrElse TypeOf value Is Integer OrElse TypeOf value Is Long OrElse TypeOf value Is Short OrElse TypeOf value Is Byte _
            OrElse TypeOf value Is UInteger OrElse TypeOf value Is ULong OrElse TypeOf value Is UShort OrElse TypeOf value Is SByte Then
            sb.Append(CType(value, IFormattable).ToString(Nothing, inv))
        ElseIf TypeOf value Is System.Collections.IDictionary Then
            sb.Append("{")
            Dim first As Boolean = True
            For Each pair As System.Collections.DictionaryEntry In CType(value, System.Collections.IDictionary)
                If Not first Then sb.Append(",")
                first = False
                WriteString(sb, Convert.ToString(pair.Key, inv))
                sb.Append(":")
                Write(sb, pair.Value, depth + 1)
            Next
            sb.Append("}")
        ElseIf TypeOf value Is System.Collections.IEnumerable Then
            sb.Append("[")
            Dim first As Boolean = True
            For Each item As Object In CType(value, System.Collections.IEnumerable)
                If Not first Then sb.Append(",")
                first = False
                Write(sb, item, depth + 1)
            Next
            sb.Append("]")
        Else
            WriteString(sb, Convert.ToString(value, inv))
        End If
    End Sub

    Private Sub WriteString(sb As System.Text.StringBuilder, s As String)
        sb.Append(""""c)
        For Each c As Char In s
            Select Case c
                Case """"c : sb.Append("\""")
                Case "\"c : sb.Append("\\")
                Case vbLf(0) : sb.Append("\n")
                Case vbCr(0) : sb.Append("\r")
                Case vbTab(0) : sb.Append("\t")
                Case Else
                    If AscW(c) < 32 Then
                        sb.Append("\u").Append(AscW(c).ToString("x4"))
                    Else
                        sb.Append(c)
                    End If
            End Select
        Next
        sb.Append(""""c)
    End Sub
End Class

' --- Inventor 2016 COM proxy (fixtures lead, 11-20) ---
' Inventor 2016's IDispatch refuses some calls the way VB's late binder makes them (DISP_E_MEMBERNOTFOUND on
' AddTwoPointDistance / AddGround); the same calls work through Type.InvokeMember. ComProxy is a DLR object that
' VB 10's late binder honors: it forwards each member access through InvokeMember, wraps returned COM objects
' (one proxy per COM object, so Is still compares identity) and unwraps arguments.
<System.Reflection.DefaultMember("Item")>
Public Class ComProxy
    Inherits System.Dynamic.DynamicObject
    Implements System.Collections.IEnumerable
    Public ReadOnly Target As Object
    Private Shared ReadOnly Cache As New System.Runtime.CompilerServices.ConditionalWeakTable(Of Object, ComProxy)()
    Private Sub New(ByVal target As Object)
        Me.Target = target
    End Sub
    Public Shared Function Wrap(ByVal value As Object) As Object
        If value Is Nothing OrElse TypeOf value Is ComProxy OrElse Not System.Runtime.InteropServices.Marshal.IsComObject(value) Then Return value
        Return Cache.GetValue(value, Function(v) New ComProxy(v))
    End Function
    Public Shared Function Unwrap(ByVal value As Object) As Object
        Dim p As ComProxy = TryCast(value, ComProxy)
        If p IsNot Nothing Then Return p.Target
        Dim arr As Object() = TryCast(value, Object())
        If arr IsNot Nothing Then
            Dim copy(arr.Length - 1) As Object
            For i As Integer = 0 To arr.Length - 1 : copy(i) = Unwrap(arr(i)) : Next
            Return copy
        End If
        Return value
    End Function
    Private Shared Function Args(ByVal values As Object()) As Object()
        Dim copy(values.Length - 1) As Object
        For i As Integer = 0 To values.Length - 1 : copy(i) = Unwrap(values(i)) : Next
        Return copy
    End Function
    Private Function CallMember(ByVal name As String, ByVal flags As System.Reflection.BindingFlags, ByVal values As Object()) As Object
        ' Output arguments (e.g. Evaluator.GetNormalAtPoint(coordinates, normals)) must go ByRef: pass Nothing and
        ' arrays by reference and copy what Inventor wrote back into the caller's argument array.
        Dim raw As Object() = Args(values)
        Dim modifiers As System.Reflection.ParameterModifier() = Nothing
        If raw.Length > 0 Then
            Dim m As New System.Reflection.ParameterModifier(raw.Length)
            Dim any As Boolean = False
            For i As Integer = 0 To raw.Length - 1
                If raw(i) Is Nothing OrElse TypeOf raw(i) Is Array OrElse TypeOf raw(i) Is System.Runtime.InteropServices.DispatchWrapper Then m(i) = True : any = True
            Next
            If any Then modifiers = New System.Reflection.ParameterModifier() {m}
        End If
        Dim result As Object = Target.GetType().InvokeMember(name, flags, Nothing, Target, raw, modifiers, Nothing, Nothing)
        If modifiers IsNot Nothing Then
            For i As Integer = 0 To raw.Length - 1
                If modifiers(0)(i) Then values(i) = Wrap(raw(i))
            Next
        End If
        Return Wrap(result)
    End Function
    Private Function CallEither(ByVal name As String, ByVal first As System.Reflection.BindingFlags, ByVal second As System.Reflection.BindingFlags, ByVal values As Object()) As Object
        ' Try the natural dispatch form, then the other one, then both: Inventor 2016 accepts different forms per member.
        Dim attempts As System.Reflection.BindingFlags() = {first, second, first Or second}
        Dim lastError As Exception = Nothing
        For Each flags As System.Reflection.BindingFlags In attempts
            Try
                Return CallMember(name, flags, values)
            Catch ex As System.Reflection.TargetInvocationException
                Dim com As System.Runtime.InteropServices.COMException = TryCast(ex.InnerException, System.Runtime.InteropServices.COMException)
                ' A real error from Inventor (not "member not found" / "bad parameter count") is the answer.
                If com Is Nothing OrElse (com.ErrorCode <> &H80020003 AndAlso com.ErrorCode <> &H8002000E) Then Throw ex.InnerException
                lastError = ex.InnerException
            Catch ex As System.Runtime.InteropServices.COMException
                If ex.ErrorCode <> &H80020003 AndAlso ex.ErrorCode <> &H8002000E Then Throw
                lastError = ex
            Catch ex As System.Reflection.TargetParameterCountException
                lastError = ex
            Catch ex As System.MissingMethodException
                lastError = ex
            Catch ex As System.MissingMemberException
                lastError = ex
            End Try
        Next
        Throw lastError
    End Function
    Public Overrides Function TryInvokeMember(ByVal binder As System.Dynamic.InvokeMemberBinder, ByVal values As Object(), ByRef result As Object) As Boolean
        result = CallEither(binder.Name, System.Reflection.BindingFlags.InvokeMethod, System.Reflection.BindingFlags.GetProperty, values)
        Return True
    End Function
    Public Overrides Function TryGetMember(ByVal binder As System.Dynamic.GetMemberBinder, ByRef result As Object) As Boolean
        ' VB's binder reads obj.Method before invoking it with arguments; a member that needs arguments
        ' comes back as a bound method that the following call invokes.
        If binder.Name = "AddForSolid" Then
            result = New BoundMethod(Me, binder.Name)
            Return True
        End If
        Try
            result = CallEither(binder.Name, System.Reflection.BindingFlags.GetProperty, System.Reflection.BindingFlags.InvokeMethod, New Object() {})
        Catch ex As System.Reflection.TargetParameterCountException
            result = New BoundMethod(Me, binder.Name)
        Catch ex As System.Runtime.InteropServices.COMException When ex.ErrorCode = &H8002000E OrElse ex.ErrorCode = &H80020003
            result = New BoundMethod(Me, binder.Name)
        End Try
        Return True
    End Function
    Friend Sub SetNamed(ByVal name As String, ByVal values As Object())
        Try
            Target.GetType().InvokeMember(name, System.Reflection.BindingFlags.SetProperty, Nothing, Target, Args(values))
        Catch ex As System.Reflection.TargetInvocationException
            ' VB copies ByRef arguments back, e.g. GetTemplateFile(t) after Documents.Add(..., GetTemplateFile(t), ...)
            ' or CreatePath(x) after CreateSweepDefinition(..., CreatePath(x), ...). A member with no setter
            ' (DISP_E_MEMBERNOTFOUND on the put) is a method or read-only: that copy-back is never a real write.
            Dim com As System.Runtime.InteropServices.COMException = TryCast(ex.InnerException, System.Runtime.InteropServices.COMException)
            If com IsNot Nothing AndAlso com.ErrorCode = &H80020003 Then Return
            ' Otherwise, a copy-back of the value the member already returns is a no-op too.
            Dim keys(values.Length - 2) As Object
            Array.Copy(values, keys, values.Length - 1)
            Dim current As Object = Nothing
            Try
                current = Unwrap(InvokeNamed(name, keys))
            Catch
                Throw ex.InnerException
            End Try
            Dim wanted As Object = Unwrap(values(values.Length - 1))
            If current Is wanted OrElse (current IsNot Nothing AndAlso wanted IsNot Nothing AndAlso Not System.Runtime.InteropServices.Marshal.IsComObject(current) AndAlso current.Equals(wanted)) Then Return
            Throw ex.InnerException
        End Try
    End Sub
    Friend Function InvokeNamed(ByVal name As String, ByVal values As Object()) As Object
        Return CallEither(name, System.Reflection.BindingFlags.InvokeMethod, System.Reflection.BindingFlags.GetProperty, values)
    End Function
    Public Overrides Function TrySetMember(ByVal binder As System.Dynamic.SetMemberBinder, ByVal value As Object) As Boolean
        Dim raw As Object = Unwrap(value)
        Try
            Target.GetType().InvokeMember(binder.Name, System.Reflection.BindingFlags.SetProperty, Nothing, Target, New Object() {raw})
        Catch ex As System.Reflection.TargetInvocationException
            ' VB's late binder copies ByRef arguments back into the properties they were read from
            ' (obj.Call(x.ReadOnlyProp) writes x.ReadOnlyProp afterwards). Writing back the same value is a no-op.
            If SameAsCurrent(binder.Name, raw) Then Return True
            Throw ex.InnerException
        Catch ex As System.Runtime.InteropServices.COMException
            If SameAsCurrent(binder.Name, raw) Then Return True
            Throw
        End Try
        Return True
    End Function
    Private Function SameAsCurrent(ByVal name As String, ByVal raw As Object) As Boolean
        Try
            Dim current As Object = Target.GetType().InvokeMember(name, System.Reflection.BindingFlags.GetProperty, Nothing, Target, New Object() {})
            If current Is raw Then Return True
            If current IsNot Nothing AndAlso raw IsNot Nothing AndAlso Not System.Runtime.InteropServices.Marshal.IsComObject(current) Then Return current.Equals(raw)
        Catch
        End Try
        Return False
    End Function
    ' VB indexes a proxied collection (occurrences(1)) through a default member found by reflection.
    Default Public Property Item(ByVal index As Object) As Object
        Get
            Return CallEither("Item", System.Reflection.BindingFlags.GetProperty, System.Reflection.BindingFlags.InvokeMethod, New Object() {index})
        End Get
        Set(ByVal value As Object)
            SetNamed("Item", New Object() {index, value})
        End Set
    End Property
    Public Overrides Function TryGetIndex(ByVal binder As System.Dynamic.GetIndexBinder, ByVal indexes As Object(), ByRef result As Object) As Boolean
        result = CallEither("Item", System.Reflection.BindingFlags.GetProperty, System.Reflection.BindingFlags.InvokeMethod, indexes)
        Return True
    End Function
    Public Overrides Function TryInvoke(ByVal binder As System.Dynamic.InvokeBinder, ByVal values As Object(), ByRef result As Object) As Boolean
        result = CallEither("Item", System.Reflection.BindingFlags.GetProperty, System.Reflection.BindingFlags.InvokeMethod, values)
        Return True
    End Function
    Public Overrides Function TryConvert(ByVal binder As System.Dynamic.ConvertBinder, ByRef result As Object) As Boolean
        If binder.Type.IsInstanceOfType(Target) Then result = Target : Return True
        Return MyBase.TryConvert(binder, result)
    End Function
    Public Function GetEnumerator() As System.Collections.IEnumerator Implements System.Collections.IEnumerable.GetEnumerator
        Dim items As New System.Collections.Generic.List(Of Object)()
        For Each item As Object In CType(Target, System.Collections.IEnumerable)
            items.Add(Wrap(item))
        Next
        Return items.GetEnumerator()
    End Function
    Public Overrides Function ToString() As String
        Return Target.ToString()
    End Function
End Class

<System.Reflection.DefaultMember("Item")>
Public Class BoundMethod
    Inherits System.Dynamic.DynamicObject
    Private ReadOnly Owner As ComProxy
    Private ReadOnly Name As String
    Friend Sub New(ByVal owner As ComProxy, ByVal name As String)
        Me.Owner = owner : Me.Name = name
    End Sub
    ' VB applies a default member to obj.Method(args) by reflection: Item performs the call, and
    ' obj.Prop(key) = value (a parameterized COM property such as NameValueMap.Value) sets it.
    Default Public Property Item(ByVal a As Object) As Object
        Get
            Return Owner.InvokeNamed(Name, New Object() {a})
        End Get
        Set(ByVal value As Object)
            Owner.SetNamed(Name, New Object() {a, value})
        End Set
    End Property
    Default Public Property Item(ByVal a As Object, ByVal b As Object) As Object
        Get
            Return Owner.InvokeNamed(Name, New Object() {a, b})
        End Get
        Set(ByVal value As Object)
            Owner.SetNamed(Name, New Object() {a, b, value})
        End Set
    End Property
    Default Public ReadOnly Property Item(ByVal a As Object, ByVal b As Object, ByVal c As Object, ByVal ParamArray rest As Object()) As Object
        Get
            Dim values As New System.Collections.Generic.List(Of Object)({a, b, c})
            values.AddRange(rest)
            Return Owner.InvokeNamed(Name, values.ToArray())
        End Get
    End Property
    Public Overrides Function TryInvoke(ByVal binder As System.Dynamic.InvokeBinder, ByVal values As Object(), ByRef result As Object) As Boolean
        result = Owner.InvokeNamed(Name, values)
        Return True
    End Function
    Public Overrides Function TryGetIndex(ByVal binder As System.Dynamic.GetIndexBinder, ByVal indexes As Object(), ByRef result As Object) As Boolean
        result = Owner.InvokeNamed(Name, indexes)
        Return True
    End Function
End Class
'''
