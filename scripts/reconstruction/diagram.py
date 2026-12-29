"""Agent-authored Diagram Graph validation, routing and evidence-preserving repair."""
import copy
import hashlib
import itertools
import json
import math
import re
from pathlib import Path

from scene import bbox, number, vector
from stencils import NATIVE

SIDES = {"top": 1, "left": 2, "bottom": 3, "right": 4}
SHAPE_SITES = {
    "parallelogram": {"top": 2, "left": 3, "bottom": 5, "right": 6},
    "cylinder": {"top": 2, "left": 3, "bottom": 4, "right": 5},
    "merge_node": {"top": 1, "left": 3, "bottom": 5, "right": 7},
}
EDITABLE_NODE_KINDS = {
    "box",
    "round_rect",
    "pill",
    "diamond",
    "parallelogram",
    "cylinder",
    "predefined_process",
    "document",
    "multi_document",
    "hexagon",
    "merge_node",
    "note",
    "chevron",
    "pentagon",
    "left_bracket",
    "right_bracket",
    "junction",
    "component",
    "block_arrow",
    "ribbon",
    "ellipse",
    "freeform",
}
CONNECTABLE_NODE_KINDS = {
    "box",
    "round_rect",
    "pill",
    "diamond",
    "parallelogram",
    "cylinder",
    "predefined_process",
    "document",
    "multi_document",
    "hexagon",
    "merge_node",
    "note",
    "junction",
}
EDITABLE_NODE_KINDS.update(NATIVE)
CONNECTABLE_NODE_KINDS.update(NATIVE)
SHAPE_SITES.update({k: v["connection_sites"] for k, v in NATIVE.items()})
ARROWS = {"none": 1, "triangle": 2, "open": 3, "stealth": 4, "diamond": 5, "oval": 6}
ARROW_SIZES = {"sm": 1, "med": 2, "lg": 3}
DASHES = {"solid": 1, "round_dot": 3, "dash": 4, "dash_dot": 5, "long_dash": 7}


def digest(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True).encode()).hexdigest()


def port(node, name):
    definition = node.get("ports", {}).get(name, {"side": name})
    side = definition["side"]
    fraction = definition.get("fraction", .5)
    number(fraction, "port fraction")
    if side not in SIDES or not 0 <= fraction <= 1:
        raise ValueError("Invalid port side or fraction")
    x, y, w, h = node["box"]
    kind = node.get("kind", "box")
    points = {"top": [x+w*fraction, y], "left": [x, y+h*fraction],
              "bottom": [x+w*fraction, y+h], "right": [x+w, y+h*fraction]}
    # Exact PowerPoint COM midpoint site coordinates for slanted / wavy shapes
    if fraction == .5:
        if kind in NATIVE and side in NATIVE[kind]["port_offsets"]:
            u, v = NATIVE[kind]["port_offsets"][side]
            points[side] = [x + w*u, y + h*v]
        elif kind == "parallelogram":
            if side == "left":
                points["left"] = [x + w * 0.10, y + h * 0.5]
            elif side == "right":
                points["right"] = [x + w * 0.90, y + h * 0.5]
        elif kind == "document" and side == "bottom":
            points["bottom"] = [x + w * 0.5, y + h * 0.9344]
        elif kind == "multi_document":
            if side == "top":
                points["top"] = [x + w * 0.5686, y]
            elif side == "bottom":
                points["bottom"] = [x + w * 0.4307, y + h * 0.9625]
    angle = math.radians(node.get('rotation', 0))
    px,py = points[side][0]-x-w/2, points[side][1]-y-h/2
    points[side] = [x+w/2+px*math.cos(angle)-py*math.sin(angle), y+h/2+px*math.sin(angle)+py*math.cos(angle)]
    site = SHAPE_SITES.get(kind, SIDES)[side]
    return dict(point=points[side], side=side, site=site, fraction=fraction)


def edge_points(edge, nodes):
    start = port(nodes[edge["source"]["node"]], edge["source"]["port"])
    end = port(nodes[edge["target"]["node"]], edge["target"]["port"])
    a, b = start["point"], end["point"]
    route = edge.get("route", {})
    if edge['kind'] == 'curve':
        controls = route.get('controls', [])
        if len(controls) != 2 or route.get('waypoints') or route.get('orthogonal'):
            raise ValueError('A cubic edge needs two controls and no polyline waypoints')
        for point in controls:
            vector(point, 2, 'cubic edge control')
        return [a, b]
    waypoints = copy.deepcopy(route.get("waypoints", []))
    for point in waypoints:
        vector(point, 2, "waypoint")
    if edge["kind"] == "connector":
        if a == b:
            raise ValueError('Degenerate native connector endpoints')
        if waypoints:
            raise ValueError("Native connector uses Office routing, use polyline for explicit bends")
        if start["fraction"] != .5 or end["fraction"] != .5:
            raise ValueError("Native rectangle connector sites require midpoint ports")
        return [a, b]
    if not route.get("orthogonal", False):
        points = [a] + waypoints + [b]
    else:
        horizontal_start = start["side"] in {"left", "right"}
        horizontal_end = end["side"] in {"left", "right"}
        if waypoints:
            entry = [waypoints[0][0], a[1]] if horizontal_start else [a[0], waypoints[0][1]]
            exit_point = [waypoints[-1][0], b[1]] if horizontal_end else [b[0], waypoints[-1][1]]
            points = [a, entry] + waypoints + [exit_point, b]
        elif horizontal_start and horizontal_end:
            if abs(a[1] - b[1]) < 1e-4:
                points = [a, [b[0], a[1]]]
            else:
                middle = (a[0]+b[0])/2
                points = [a, [middle, a[1]], [middle, b[1]], b]
        elif not horizontal_start and not horizontal_end:
            if abs(a[0] - b[0]) < 1e-4:
                points = [a, [a[0], b[1]]]
            else:
                middle = (a[1]+b[1])/2
                points = [a, [a[0], middle], [b[0], middle], b]
        else:
            points = [a, [b[0], a[1]] if horizontal_start else [a[0], b[1]], b]
    clean = [points[0]]
    for point in points[1:]:
        if point != clean[-1]:
            clean.append(point)
    if len(clean) < 2:
        raise ValueError("Degenerate edge")
    if route.get("orthogonal"):
        for a, b in zip(clean, clean[1:]):
            if a[0] != b[0] and a[1] != b[1]:
                raise ValueError("Orthogonal waypoints contain a diagonal segment")
    return clean


def intersection(a, b, c, d):
    """Include endpoint touches. Collinear overlaps are reported separately."""
    rx, ry = b[0]-a[0], b[1]-a[1]
    sx, sy = d[0]-c[0], d[1]-c[1]
    cross = rx*sy-ry*sx
    if abs(cross) < 1e-9:
        return None
    t = ((c[0]-a[0])*sy-(c[1]-a[1])*sx)/cross
    u = ((c[0]-a[0])*ry-(c[1]-a[1])*rx)/cross
    if -1e-8 <= t <= 1+1e-8 and -1e-8 <= u <= 1+1e-8:
        return [round(a[0]+t*rx, 5), round(a[1]+t*ry, 5)]
    return None


def collinear_overlap(a, b, c, d):
    rx,ry = b[0]-a[0],b[1]-a[1]
    if abs(rx*(d[1]-c[1])-ry*(d[0]-c[0])) > 1e-6 or abs(rx*(c[1]-a[1])-ry*(c[0]-a[0])) > 1e-6:
        return False
    axis = 0 if abs(rx) >= abs(ry) else 1
    low = max(min(a[axis],b[axis]),min(c[axis],d[axis]))
    high = min(max(a[axis],b[axis]),max(c[axis],d[axis]))
    return high-low > 1e-6


def style_for(edge, scene):
    style = dict(color="243746", width=1.5, dash="solid", begin="none", end="triangle")
    style.update(scene.get("edge_styles", {}).get(edge.get("style_key"), {}))
    style.update(edge.get("style", {}))
    number(style["width"], "line width", positive=True)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", style["color"]):
        raise ValueError("Expected six-digit line color")
    if style["begin"] not in ARROWS or style["end"] not in ARROWS or style["dash"] not in DASHES:
        raise ValueError("Unknown native endpoint or dash style")
    for size_key in ("begin_width", "begin_length", "end_width", "end_length"):
        if size_key in style and style[size_key] not in ARROW_SIZES:
            raise ValueError(f"Unknown arrowhead size '{style[size_key]}' for {size_key}")
    if "transparency" in style:
        number(style["transparency"], "line transparency")
        if not 0.0 <= style["transparency"] <= 1.0:
            raise ValueError("Line transparency must be in [0, 1]")
    return style


def validate(scene):
    if scene.get("schema_version") != "routegraph.diagram.v1":
        raise ValueError("Unsupported Diagram Graph schema")
    vector(scene["canvas"], 2, "canvas")
    if min(scene["canvas"]) <= 0:
        raise ValueError("Nonpositive canvas")
    objects = sum((scene.get(key, []) for key in ("panels", "nodes", "texts", "edges", "groups")), [])
    ids = [obj["id"] for obj in objects]
    if any(not isinstance(i, str) or not i or "/" in i or "\\" in i for i in ids) or len(ids) != len(set(ids)):
        raise ValueError("All graph objects need globally unique stable IDs without slashes")
    panels = {p["id"] for p in scene.get("panels", [])}
    nodes = {n["id"]: n for n in scene["nodes"]}
    references = {r["id"]: r for r in scene.get("references", [])}
    warnings = []
    for obj in objects:
        number(obj.get("z_order", 0), "z_order")
        if obj.get("panel") and obj["panel"] not in panels:
            raise ValueError("Unknown panel")
        if "box" in obj:
            bbox(obj["box"], obj["id"])
            x, y, w, h = obj["box"]
            if x < 0 or y < 0 or x+w > scene["canvas"][0] or y+h > scene["canvas"][1]:
                warnings.append(f"{obj['id']}: outside canvas")
        src = obj.get("source_region")
        if src:
            if src["reference"] not in references:
                raise ValueError("Unknown source region reference")
            bbox(src["pixels"], "source region")
        if "text" in obj:
            if not isinstance(obj["text"], str):
                raise ValueError("Text must preserve a complete string block")
            number(obj.get("font_size", 14), "font_size", positive=True)
    for node in nodes.values():
        bbox(node["box"], node["id"])
        number(node.get('rotation', 0), 'node rotation')
        if node.get("kind", "box") not in EDITABLE_NODE_KINDS:
            raise ValueError("Unknown editable node kind")
        if "corner_radius" in node:
            number(node["corner_radius"], "corner_radius")
            if not 0.0 <= float(node["corner_radius"]) <= 0.5:
                raise ValueError("corner_radius must be in [0, 0.5]")
        if "chevron_depth" in node:
            number(node["chevron_depth"], "chevron_depth", positive=True)
            if float(node["chevron_depth"]) > 0.5:
                raise ValueError("chevron_depth must be in (0, 0.5]")
        if "fill_transparency" in node:
            number(node["fill_transparency"], "fill_transparency")
            if not 0.0 <= float(node["fill_transparency"]) <= 1.0:
                raise ValueError("fill_transparency must be in [0, 1]")
        if "stroke_width" in node:
            number(node["stroke_width"], "stroke_width", positive=True)
        if "stroke_dash" in node and node["stroke_dash"] not in DASHES:
            raise ValueError("Unknown node stroke_dash style")
        if node.get('kind') == 'freeform':
            path = node.get('path', [])
            if len(path) < 2 or path[0].get('command') != 'move':
                raise ValueError('Freeform needs an initial move and drawable segments')
            for index, command in enumerate(path):
                kind = command.get('command')
                if kind not in {'move', 'line', 'cubic'} or (index and kind == 'move'):
                    raise ValueError('Freeform supports a single contour of line and cubic segments')
                vector(command['point'], 2, 'path point')
                if kind == 'cubic':
                    vector(command['control1'], 2, 'first cubic control')
                    vector(command['control2'], 2, 'second cubic control')
        for name in node.get("ports", {}):
            port(node, name)
    members = set()
    movable = {o['id'] for key in ('nodes', 'texts', 'panels') for o in scene.get(key, [])}
    for group in scene.get("groups", []):
        if not group.get("members") or any(i not in movable for i in group["members"]):
            raise ValueError("Groups need existing nodes, text blocks or panels")
        if members.intersection(group["members"]):
            raise ValueError("Node belongs to multiple groups")
        members.update(group["members"])
    edges = {e["id"]: e for e in scene["edges"]}
    paths = {}
    for edge in edges.values():
        if edge["kind"] not in {"connector", "polyline", "curve"}:
            raise ValueError("Edge kind must be connector, polyline or curve")
        if edge.get("connector_type", "straight") not in {"straight", "elbow"}:
            raise ValueError("Unknown connector type")
        for endpoint in ("source", "target"):
            if edge[endpoint]["node"] not in nodes:
                raise ValueError("Unknown edge endpoint")
        if edge["kind"] == "connector":
            if any(nodes[edge[end]["node"]].get("kind", "box") not in CONNECTABLE_NODE_KINDS for end in ("source", "target")):
                raise ValueError("Native midpoint sites supported on connectable semantic shapes or junctions only")
        paths[edge["id"]] = edge_points(edge, nodes)
        style_for(edge, scene)
        cross_panel = nodes[edge["source"]["node"]].get("panel") != nodes[edge["target"]["node"]].get("panel")
        if cross_panel and edge.get("cross_panel") is not True:
            raise ValueError("Cross-panel edge must be declared")
    for record in scene.get("crossings", []):
        vector(record["point"], 2, "crossing point")
        if len(record["edges"]) != 2 or len(set(record["edges"])) != 2 or any(e not in edges for e in record["edges"]):
            raise ValueError("Crossing needs two distinct existing edges")
        if not isinstance(record.get("connected"), bool):
            raise ValueError("Crossing must declare connectivity")
        if record["connected"]:
            pass_through = record.get("pass_through")
            if pass_through is not None:
                if pass_through not in record["edges"]:
                    raise ValueError("Pass-through edge must be one of the crossing edges")
            else:
                junction = record.get("junction")
                if junction not in nodes or nodes[junction].get("kind") != "junction":
                    raise ValueError("Connected crossing needs an explicit junction node")
                for eid in record["edges"]:
                    if junction not in {edges[eid]["source"]["node"], edges[eid]["target"]["node"]}:
                        raise ValueError("Split connected paths into edges meeting at the junction")
                x,y,w,h = nodes[junction]['box']
                if math.dist(record['point'], [x+w/2,y+h/2]) > max(w,h):
                    raise ValueError('Connected crossing is away from its declared junction')
    # Detect unnecessarily split straight arrows (degree-2 collinear junction with end=none -> end!=none)
    for nid, node in nodes.items():
        if node.get("kind") != "junction":
            continue
        inc = [e for e in edges.values() if e["target"]["node"] == nid]
        out = [e for e in edges.values() if e["source"]["node"] == nid]
        if len(inc) == 1 and len(out) == 1:
            e_in, e_out = inc[0], out[0]
            if e_in["kind"] != "curve" and e_out["kind"] != "curve":
                p_in = paths[e_in["id"]]
                p_out = paths[e_out["id"]]
                if len(p_in) == 2 and len(p_out) == 2:
                    same_v = abs(p_in[0][0] - p_in[1][0]) < 0.5 and abs(p_out[0][0] - p_out[1][0]) < 0.5 and abs(p_in[1][0] - p_out[0][0]) < 0.5
                    same_h = abs(p_in[0][1] - p_in[1][1]) < 0.5 and abs(p_out[0][1] - p_out[1][1]) < 0.5 and abs(p_in[1][1] - p_out[0][1]) < 0.5
                    s_in = style_for(e_in, scene)
                    s_out = style_for(e_out, scene)
                    if (same_v or same_h) and s_in["end"] == "none" and s_out["end"] != "none":
                        warnings.append(f"Split straight arrow at degree-2 junction {nid} ({e_in['id']} + {e_out['id']}): use one unbroken native connector")
    for e1, e2 in itertools.combinations(edges.values(), 2):
        if any(e['kind'] == 'curve' or e.get('connector_type') == 'elbow' for e in (e1,e2)):
            continue
        shared = {e1[k]["node"] for k in ("source", "target")} & {e2[k]["node"] for k in ("source", "target")}
        for a, b in zip(paths[e1["id"]], paths[e1["id"]][1:]):
            for c, d in zip(paths[e2["id"]], paths[e2["id"]][1:]):
                if collinear_overlap(a,b,c,d):
                    warnings.append(f"Overlapping routes {e1['id']}/{e2['id']}")
                point = intersection(a, b, c, d)
                if point is None:
                    continue
                if any(math.dist(point, port(nodes[n], side)["point"]) < 1e-4 for n in shared for side in SIDES):
                    continue
                declared = [r for r in scene.get("crossings", []) if set(r["edges"]) == {e1["id"], e2["id"]} and math.dist(point, r["point"]) < .25]
                if not declared:
                    warnings.append(f"Unreviewed crossing {e1['id']}/{e2['id']} at {point}")
    for issue in scene.get("uncertainties", []):
        if not issue.get("source_region") or not issue.get("question"):
            raise ValueError("Uncertainty needs a source region and question")
    inventory = scene.get("expected_inventory", {})
    for key in ("nodes", "edges", "texts"):
        if key in inventory and set(inventory[key]) != {o["id"] for o in scene.get(key, [])}:
            raise ValueError(f"Reference inventory differs from graph {key}")
    drawn = set()
    steps = set()
    for step in scene.get('construction_steps', []):
        if not step.get('id') or step['id'] in steps or any(d not in steps for d in step.get('depends_on', [])):
            raise ValueError('Construction steps need unique IDs and earlier dependencies')
        if not step.get('reason') or not step.get('operation') or any(t not in ids for t in step['targets']):
            raise ValueError('Construction step needs existing targets, an operation and selection reason')
        steps.add(step['id'])
        drawn.update(step['targets'])
    for relation in scene.get('occlusion', []):
        by_id = {o['id']: o for o in objects}
        if relation['front'] not in by_id or relation['back'] not in by_id:
            raise ValueError('Unknown occlusion object')
        if by_id[relation['front']].get('z_order', 0) <= by_id[relation['back']].get('z_order', 0):
            raise ValueError('Occlusion contradicts layer order')
    for edge in edges.values():
        if edge['kind'] == 'curve' or edge.get('connector_type') == 'elbow':
            continue
        for obj in scene.get('texts', []):
            x,y,w,h = obj['box']
            for a,b in zip(paths[edge['id']], paths[edge['id']][1:]):
                corners = [[x,y],[x+w,y],[x+w,y+h],[x,y+h],[x,y]]
                if any(intersection(a,b,c,d) is not None for c,d in zip(corners,corners[1:])) or (x<a[0]<x+w and y<a[1]<y+h):
                    warnings.append(f"{edge['id']}: route intersects text {obj['id']}")
                    break
    return list(dict.fromkeys(warnings))


def compile_diagram(scene, scene_path, style, template_id=None, template_overrides=None, visual_style_id=None):
    from scene import compile_scene
    raw_scene = scene
    resolved_template = None
    active_template = template_id or scene.get("template")
    active_vstyle = visual_style_id or scene.get("visual_style")
    if active_template:
        from templates import apply_template_to_scene
        scene, resolved_template = apply_template_to_scene(
            scene,
            active_template,
            overrides=template_overrides,
            visual_style_id=active_vstyle,
        )
    warnings = validate(scene)
    for reference in scene.get('references', []):
        if reference.get('path') and reference.get('sha256'):
            path = (Path(scene_path).parent/reference['path']).resolve()
            if not path.is_file() or hashlib.sha256(path.read_bytes()).hexdigest() != reference['sha256']:
                raise ValueError('Reference image is missing or its checksum changed')
    nodes = {n["id"]: n for n in scene["nodes"]}
    graph = copy.deepcopy(scene)
    graph["edges"] = []
    for edge in scene["edges"]:
        item = copy.deepcopy(edge)
        item["points"] = edge_points(edge, nodes)
        item["style"] = style_for(edge, scene)
        item["source_site"] = port(nodes[edge["source"]["node"]], edge["source"]["port"])["site"]
        item["target_site"] = port(nodes[edge["target"]["node"]], edge["target"]["port"])["site"]
        graph["edges"].append(item)
    groups, labels, annotations = [], [], []
    instrument_ids = set()
    for instrument in scene.get("instruments", []):
        if not instrument.get('id') or instrument['id'] in instrument_ids or any(c in instrument['id'] for c in '/\\'):
            raise ValueError('Instrument instances need unique IDs without slashes')
        instrument_ids.add(instrument['id'])
        embedded = instrument["scene"]
        if embedded.get('schema_version') != 'routegraph.instrument.v1':
            raise ValueError('Embedded instruments use the Instrument Scene schema')
        if embedded["canvas"] != scene["canvas"]:
            raise ValueError("Embedded Instrument Scene must use the shared canvas")
        plan = compile_scene(embedded, scene_path, instrument.get("style", style))
        prefix = instrument["id"]+"."
        for key, target in (("groups", groups), ("labels", labels), ("annotations", annotations)):
            for item in plan[key]:
                item["id"] = prefix+item["id"]
                target.append(item)
    compiled = {g["id"]: g for g in groups}
    for node in nodes.values():
        if node.get("kind") == "component":
            group = compiled.get(node["component_id"])
            if group is None or max(abs(a-b) for a, b in zip(node["box"], group["expected_bounds"])) > .1:
                raise ValueError("Component node must match an embedded Instrument Scene component")
    plan = dict(schema_version="routegraph.render-plan.v1", canvas=scene["canvas"],
                font=scene.get("font", "Arial"), style_id="diagram", groups=groups,
                labels=labels, annotations=annotations, diagram=graph, warnings=warnings,
                source_scene_sha256=digest(raw_scene),
                preflight=dict(nodes=len(nodes), texts=len(scene.get('texts', [])), edges=len(graph['edges']),
                               junctions={n:dict(incoming=[e['id'] for e in scene['edges'] if e['target']['node']==n], outgoing=[e['id'] for e in scene['edges'] if e['source']['node']==n]) for n in nodes if nodes[n].get('kind')=='junction'},
                               unresolved=scene.get('uncertainties', []), review_required=warnings))
    if scene.get("font_east_asian"):
        plan["font_east_asian"] = scene["font_east_asian"]
    if scene.get("canvas_background"):
        plan["canvas_background"] = scene["canvas_background"]
    if resolved_template is not None:
        plan["template_id"] = resolved_template["id"]
        plan["template_resolved"] = resolved_template
        if resolved_template.get("visual_style_id"):
            plan["visual_style_id"] = resolved_template["visual_style_id"]
    return plan


def apply_patch(scene, patch):
    if patch.get("source_scene_sha256") != digest(scene):
        raise ValueError("Patch is stale or belongs to another scene")
    result = copy.deepcopy(scene)
    allowed = {"nodes": {"box", "kind", "corner_radius", "chevron_depth", "fill_transparency", "text", "rich_text", "ports", "fill", "stroke", "stroke_width", "stroke_dash", "gradient", "z_order", "rotation", "path", "closed"},
               "texts": {"box", "text", "rich_text", "font_size", "color", "z_order"},
               "edges": {"source", "target", "route", "style", "style_key", "kind", "connector_type", "cross_panel", "z_order"},
               "panels": {"box", "kind", "corner_radius", "fill", "fill_transparency", "stroke", "stroke_width", "stroke_dash", "z_order"}}
    for change in patch["changes"]:
        if not change.get("reason"):
            raise ValueError("Repair needs an evidence-based reason")
        collection = change.get("collection", "nodes")
        if collection == 'instruments':
            from scene import apply_patch as patch_instrument
            instrument = next((i for i in result.get('instruments', []) if i['id'] == change['id']), None)
            if instrument is None:
                raise ValueError('Unknown instrument instance')
            instrument['scene'] = patch_instrument(instrument['scene'], change['patch'])
            for node in result['nodes']:
                if node.get('kind') == 'component' and node['component_id'].startswith(instrument['id']+'.'):
                    cid = node['component_id'][len(instrument['id'])+1:]
                    component = next(c for c in instrument['scene']['components'] if c['component_id'] == cid)
                    node['box'] = list(component['bounding_box'])
            continue
        if change.get('action') == 'add':
            if collection not in allowed or any(o['id'] == change['id'] for key in ('panels','nodes','texts','edges','groups') for o in result.get(key, [])):
                raise ValueError('New object needs a unique stable ID and supported collection')
            obj = copy.deepcopy(change['set'])
            if 'id' in obj:
                raise ValueError('Specify the added stable ID only once')
            obj['id'] = change['id']
            result.setdefault(collection, []).append(obj)
            if collection in result.get('expected_inventory', {}):
                result['expected_inventory'][collection].append(change['id'])
            continue
        if collection == "groups":
            group = next((g for g in result.get("groups", []) if g["id"] == change["id"]), None)
            if group is None or set(change) - {"collection", "id", "translate", "reason"}:
                raise ValueError("Group patch supports translation")
            vector(change["translate"], 2, "group translation")
            for key in ('nodes', 'texts', 'panels'):
                for obj in result.get(key, []):
                    if obj["id"] in group["members"]:
                        obj["box"][:2] = [a+b for a, b in zip(obj["box"][:2], change["translate"])]
            for edge in result['edges']:
                if all(edge[end]['node'] in group['members'] for end in ('source', 'target')):
                    route = edge.setdefault('route', {})
                    for key in ('waypoints', 'controls'):
                        if key in route:
                            route[key] = [[a+b for a,b in zip(p,change['translate'])] for p in route[key]]
            continue
        if collection not in allowed or not set(change["set"]).issubset(allowed[collection]):
            raise ValueError("Unknown collection or forbidden patch field")
        obj = next((o for o in result.get(collection, []) if o["id"] == change["id"]), None)
        if obj is None:
            raise ValueError("Unknown stable ID")
        obj.update(copy.deepcopy(change["set"]))
    validate(result)
    result.setdefault("repair_history", []).append(copy.deepcopy(patch))
    return result
