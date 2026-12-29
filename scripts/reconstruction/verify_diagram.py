"""Diagram checks against actual OOXML and independently measured COM receipts."""
import hashlib
import math
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

from diagram import ARROWS, ARROW_SIZES, DASHES, digest, validate
from layout_extensions import SPECIAL_SHAPE_SAFE_AREA
from stencils import NATIVE
from verify import NS, EMU, inspect_pptx, native_bounds

OOXML_ARROWS = {"none": "none", "triangle": "triangle", "open": "arrow", "stealth": "stealth", "diamond": "diamond", "oval": "oval"}
DECORATIVE_NODE_PREFIXES = (
    "ZonePanel_",
    "ZoneHeader_",
    "ZoneBand_",
    "Accent_",
    "Badge_",
    "HeaderBand_",
    "Icon_",
    "Divider_",
    "Bracket_",
    "Leg",
    "Chevron_",
    "StageHdr_",
    "LaneBand_",
)
DECORATIVE_NODE_INFIXES = ("__accent", "__badge", "__header", "__hdrband", "__icon")


def _is_decorative_or_container(node):
    nid = str(node.get("id", ""))
    kind = str(node.get("kind", "box"))
    role = str(node.get("role", ""))
    if kind in {"junction", "freeform", "component", "left_bracket", "right_bracket"}:
        return True
    if role in {"container", "ornament", "icon", "badge", "divider"}:
        return True
    if node.get("icon_owner") or node.get("decorative"):
        return True
    if nid.startswith(DECORATIVE_NODE_PREFIXES):
        return True
    if any(tok in nid for tok in DECORATIVE_NODE_INFIXES):
        return True
    return False


def _icon_owner_id(node):
    if node.get("icon_owner"):
        return str(node["icon_owner"])
    nid = str(node.get("id", ""))
    if "__icon" in nid:
        return nid.split("__icon", 1)[0]
    return None


def _box_overlap(a, b):
    ox = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    oy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if ox <= 0.0 or oy <= 0.0:
        return 0.0, 0.0, 0.0
    return ox, oy, ox * oy


def classify_scene_diagnostics(scene):
    """Classify geometric/semantic checks into ERROR, WARNING, INFO tiers.

    Distinguishes legitimate containment/icon/ornament/container-header crossings (INFO)
    from illegal semantic node overlaps (ERROR) or undersized special shapes (WARNING).
    """
    errors, warnings, infos, records = [], [], [], []

    def _add(severity, code, target, message):
        records.append({"severity": severity, "code": code, "target": target, "message": message})
        if severity == "ERROR":
            errors.append(message)
        elif severity == "WARNING":
            warnings.append(message)
        else:
            infos.append(message)

    nodes = scene.get("nodes", [])
    content_nodes = [n for n in nodes if not _is_decorative_or_container(n)]
    text_content_nodes = [n for n in content_nodes if str(n.get("text", "")).strip()]
    node_by_id = {n["id"]: n for n in nodes}

    # 1. Illegal semantic text-node vs text-node overlaps -> ERROR
    for i, na in enumerate(text_content_nodes):
        for nb in text_content_nodes[i + 1 :]:
            ox, oy, area = _box_overlap(na["box"], nb["box"])
            if area > 4.0 and min(ox, oy) > 1.5:
                _add(
                    "ERROR",
                    "illegal_node_overlap",
                    f"{na['id']},{nb['id']}",
                    f"Illegal node overlap between {na['id']} and {nb['id']} ({ox:.1f}x{oy:.1f} pt)",
                )

    # 2. Legitimate container enclosures (panels or container nodes) -> INFO
    containers = [p for p in scene.get("panels", []) if "box" in p] + [
        n for n in nodes if str(n.get("id", "")).startswith("ZonePanel_") or n.get("role") == "container"
    ]
    for cont in containers:
        cid = str(cont.get("id", ""))
        enclosed = [
            c["id"]
            for c in content_nodes
            if _box_overlap(cont["box"], c["box"])[2] > 0.5 * (c["box"][2] * c["box"][3])
        ]
        if enclosed:
            _add(
                "INFO",
                "legitimate_container_enclosure",
                cid,
                f"Container {cid} legitimately encloses {len(enclosed)} semantic node(s)",
            )

    # 3. Legitimate embedded vector icons (grouped or anchored inside reserved padding) -> INFO / WARNING
    checked_owners = set()
    for ic in nodes:
        owner_id = _icon_owner_id(ic)
        if not owner_id:
            continue
        owner = node_by_id.get(owner_id)
        if not owner:
            continue
        ox, oy, area = _box_overlap(ic["box"], owner["box"])
        if area > 0.0:
            pad = owner.get("padding", [11.34, 7.09, 11.34, 7.09])
            ow = owner["box"][2]
            ic_right = ic["box"][0] + ic["box"][2] - owner["box"][0]
            ic_left = ic["box"][0] - owner["box"][0]
            if ic_right <= float(pad[0]) + 4.0 or (ow - ic_left) <= float(pad[2]) + 4.0:
                if owner_id not in checked_owners:
                    checked_owners.add(owner_id)
                    _add(
                        "INFO",
                        "legitimate_embedded_icon",
                        ic["id"],
                        f"Icon on {owner['id']} fits cleanly inside reserved padding",
                    )
            else:
                _add(
                    "WARNING",
                    "icon_text_proximity",
                    ic["id"],
                    f"Icon {ic['id']} extends beyond reserved padding of {owner['id']}",
                )

    # 4. Special-shape safe-area check on text-bearing semantic nodes -> WARNING if below min_w / min_h
    for n in text_content_nodes:
        kind = str(n.get("kind", "box"))
        spec = SPECIAL_SHAPE_SAFE_AREA.get(kind)
        if spec:
            min_w, min_h = spec[6], spec[7]
            bw, bh = float(n["box"][2]), float(n["box"][3])
            if bw < min_w - 0.5 or bh < min_h - 0.5:
                _add(
                    "WARNING",
                    "special_shape_undersized",
                    n["id"],
                    f"{n['id']} ({kind}) box {bw:.1f}x{bh:.1f} pt is below safe-area minimum {min_w:.0f}x{min_h:.0f} pt",
                )

    return {"errors": errors, "warnings": warnings, "infos": infos, "diagnostics": records}


def suggest_safe_geometry_patch(scene, receipt=None, max_expand_pt=24.0):
    """Build a deterministic, geometry-only routegraph.diagram-patch.v1 fix for safe issues.

    Strictly forbidden from modifying text, formulas, edges, connectivity, or user-locked boxes.
    Only expands overflowing text boxes or undersized special shapes (centered) or extends canvas
    margin when minor clipping occurs.
    """
    locked = set(scene.get("meta", {}).get("user_locked_boxes", []))
    nodes_by_id = {n["id"]: n for n in scene.get("nodes", [])}
    ops = []
    changes = []
    expanded_ids = set()

    # 1. Text overflow reported by PowerPoint COM receipt
    if receipt:
        for t in receipt.get("diagram", {}).get("texts", []):
            if not t.get("overflow"):
                continue
            tid = str(t.get("id", ""))
            nid = tid.split("/", 1)[1] if tid.startswith("node/") else tid
            node = nodes_by_id.get(nid)
            if not node or nid in locked:
                continue
            x, y, w, h = [float(v) for v in node["box"]]
            dw = min(max_expand_pt, max(8.0, w * 0.10))
            dh = min(max_expand_pt, max(6.0, h * 0.14))
            new_box = [round(x - dw / 2.0, 3), round(y - dh / 2.0, 3), round(w + dw, 3), round(h + dh, 3)]
            ops.append({
                "collection": "nodes",
                "id": nid,
                "set": {"box": new_box},
                "reason": f"Safe geometry-only expansion for PowerPoint-measured text overflow on {nid}",
            })
            changes.append({"target": nid, "reason": "text_overflow_expand", "old_box": node["box"], "new_box": new_box})
            expanded_ids.add(nid)

    # 2. Undersized special semantic shapes
    for node in scene.get("nodes", []):
        nid = node["id"]
        if nid in expanded_ids or nid in locked or _is_decorative_or_container(node):
            continue
        kind = str(node.get("kind", "box"))
        spec = SPECIAL_SHAPE_SAFE_AREA.get(kind)
        if not spec:
            continue
        min_w, min_h = spec[6], spec[7]
        x, y, w, h = [float(v) for v in node["box"]]
        if w < min_w - 0.5 or h < min_h - 0.5:
            nw = max(w, min_w)
            nh = max(h, min_h)
            dw = min(max_expand_pt, nw - w)
            dh = min(max_expand_pt, nh - h)
            new_box = [round(x - dw / 2.0, 3), round(y - dh / 2.0, 3), round(w + dw, 3), round(h + dh, 3)]
            ops.append({
                "collection": "nodes",
                "id": nid,
                "set": {"box": new_box},
                "reason": f"Safe geometry-only expansion to meet {kind} text safe-area minimum on {nid}",
            })
            changes.append({"target": nid, "reason": "special_shape_min_size", "old_box": node["box"], "new_box": new_box})

    patch = {
        "schema_version": "routegraph.diagram-patch.v1",
        "source_scene_sha256": digest(scene),
        "changes": ops,
    }
    return {"patch": patch, "changes": changes, "safe": True}


def connector_endpoints(shape):
    transform=shape.find('p:spPr/a:xfrm',NS)
    off,ext=transform.find('a:off',NS),transform.find('a:ext',NS)
    x,y,w,h=[int(value)/EMU for value in (off.get('x'),off.get('y'),ext.get('cx'),ext.get('cy'))]
    angle=math.radians(int(transform.get('rot','0'))/60000)
    points=[]
    for px,py in ((0,0),(w,h)):
        if transform.get('flipH')=='1':px=w-px
        if transform.get('flipV')=='1':py=h-py
        dx,dy=px-w/2,py-h/2
        points.append([x+w/2+dx*math.cos(angle)-dy*math.sin(angle),y+h/2+dx*math.sin(angle)+dy*math.cos(angle)])
    return points


def path_points(shape, allow_cubic=False):
    path = shape.find("p:spPr/a:custGeom/a:pathLst/a:path", NS)
    if path is None:
        return None
    transform = shape.find("p:spPr/a:xfrm", NS)
    off, ext = transform.find("a:off", NS), transform.find("a:ext", NS)
    x, y = int(off.get("x")), int(off.get("y"))
    w, h = int(ext.get("cx")), int(ext.get("cy"))
    pw, ph = int(path.get("w")), int(path.get("h"))
    result = []
    for command in path:
        kind = command.tag.rsplit("}", 1)[-1]
        if kind not in ({"moveTo", "lnTo", "cubicBezTo"} if allow_cubic else {"moveTo", "lnTo"}):
            raise ValueError("Polyline contains closed or curved segments")
        for point in command.findall("a:pt", NS):
            px = int(point.get("x"))*w/max(pw, 1)
            py = int(point.get("y"))*h/max(ph, 1)
            if transform.get("flipH") == "1":
                px = w-px
            if transform.get("flipV") == "1":
                py = h-py
            result.append([(x+px)/EMU, (y+py)/EMU])
    return result


def verify(scene, plan, receipt, pptx):
    native = inspect_pptx(pptx)
    errors = []
    warnings = validate(scene)
    if plan["source_scene_sha256"] != digest(scene):
        errors.append("Render plan belongs to another scene revision")
    if receipt["sha256"] != hashlib.sha256(Path(pptx).read_bytes()).hexdigest():
        errors.append("Render receipt does not match PPTX")
    if native["counts"]["slides"] != 1 or any(native["counts"][k] for k in ("pictures", "graphic_frames", "media_files")):
        errors.append("Expected one native-only diagram slide")
    with zipfile.ZipFile(pptx) as package:
        root = ET.fromstring(package.read("ppt/slides/slide1.xml"))
    shapes = {}
    shape_bounds = {}
    xml_ids = {}

    def _register_tree(container, transform=None):
        for shape in container:
            tag = shape.tag.rsplit("}", 1)[-1]
            if tag not in {"sp", "grpSp", "cxnSp", "pic", "graphicFrame"}:
                continue
            props = shape.find(".//p:cNvPr", NS)
            if props is None:
                continue
            name = props.get("name")
            if tag == "grpSp" and name and name.startswith("group/"):
                # Traverse native icon+node group so inner node/icon shapes are verified with slide coordinates
                grp_xfrm = shape.find("p:grpSpPr/a:xfrm", NS)
                sub_tx = None
                if grp_xfrm is not None:
                    off, ext = grp_xfrm.find("a:off", NS), grp_xfrm.find("a:ext", NS)
                    ch_off, ch_ext = grp_xfrm.find("a:chOff", NS), grp_xfrm.find("a:chExt", NS)
                    if all(e is not None for e in (off, ext, ch_off, ch_ext)):
                        sub_tx = (
                            int(off.get("x")), int(off.get("y")), max(int(ext.get("cx")), 1), max(int(ext.get("cy")), 1),
                            int(ch_off.get("x")), int(ch_off.get("y")), max(int(ch_ext.get("cx")), 1), max(int(ch_ext.get("cy")), 1),
                        )
                _register_tree(shape, transform=sub_tx)
                continue
            if name in shapes:
                errors.append(f"Duplicate native object {name}")
            shapes[name] = shape
            xml_ids[props.get("id")] = name
            if transform is not None and tag == "sp":
                xfrm = shape.find("p:spPr/a:xfrm", NS)
                if xfrm is not None:
                    off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
                    if off is not None and ext is not None:
                        ox, oy, ecx, ecy, cx0, cy0, ccx, ccy = transform
                        sx = (ox + (int(off.get("x")) - cx0) * ecx / ccx) / EMU
                        sy = (oy + (int(off.get("y")) - cy0) * ecy / ccy) / EMU
                        sw = (int(ext.get("cx")) * ecx / ccx) / EMU
                        sh = (int(ext.get("cy")) * ecy / ccy) / EMU
                        shape_bounds[name] = [sx, sy, sw, sh]

    _register_tree(root.find("p:cSld/p:spTree", NS))
    graph = plan["diagram"]
    expected = {"panel/"+p["id"] for p in graph.get("panels", [])}
    expected.update("text/"+t["id"] for t in graph.get("texts", []))
    expected.update("edge/"+e["id"] for e in graph["edges"])
    expected.update("node/"+n["id"] for n in graph["nodes"] if n.get("kind") != "component")
    expected.update("component/"+g["id"] for g in plan["groups"])
    for label in plan["labels"]:
        expected.update({"label/"+label["id"], "leader/"+label["id"]})
        expected.update(f"leader/{label['id']}/{i}" for i, _ in enumerate(label.get("additional_targets", []), 1))
    expected.update("annotation/"+a["id"] for a in plan["annotations"])
    if set(shapes) != expected:
        errors.append(f"Object inventory differs, missing {sorted(expected-set(shapes))}, extra {sorted(set(shapes)-expected)}")
    for item in graph["nodes"]+graph.get("texts", []):
        name = ("text/" if item in graph.get("texts", []) else "node/")+item["id"]
        if item.get("kind") == "component":
            name = "component/"+item["component_id"]
        shape = shapes.get(name)
        if shape is None:
            continue
        if item.get("kind") in NATIVE:
            geom = shape.find("p:spPr/a:prstGeom", NS)
            if geom is None or geom.get("prst") != NATIVE[item["kind"]]["ooxml_preset"]:
                errors.append(f"{name}: wrong native stencil geometry")
        actual_b = shape_bounds.get(name, native_bounds(shape))
        if max(abs(a-b) for a, b in zip(actual_b, item["box"])) > 1.5 and not item.get("rotation"):
            errors.append(f"{name}: bounds differ from plan")
        if "text" in item:
            text = "\n".join("".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in shape.findall("p:txBody/a:p", NS))
            if text.replace("\r", "") != item["text"].replace("\r", ""):
                errors.append(f"{name}: text differs from reference transcription")
        if "stroke_width" in item and item.get("stroke"):
            n_ln = shape.find("p:spPr/a:ln", NS)
            if n_ln is None or n_ln.get("w") is None or abs(int(n_ln.get("w")) / EMU - float(item["stroke_width"])) > 0.05:
                errors.append(f"{name}: node border width differs from plan")
    checked = []
    for edge in graph["edges"]:
        shape = shapes.get("edge/"+edge["id"])
        if shape is None:
            continue
        line = shape.find("p:spPr/a:ln", NS)
        if line is None:
            errors.append(f"{edge['id']}: native line properties missing")
            continue
        style = edge["style"]
        for tag, key, w_key, l_key in (("headEnd", "begin", "begin_width", "begin_length"), ("tailEnd", "end", "end_width", "end_length")):
            prop = line.find("a:"+tag, NS)
            actual = prop.get("type", "none") if prop is not None else "none"
            if actual != OOXML_ARROWS[style[key]]:
                errors.append(f"{edge['id']}: wrong native {key} arrow")
            if style[key] != "none":
                if w_key in style and (prop is None or prop.get("w", "med") != style[w_key]):
                    errors.append(f"{edge['id']}: wrong native {key} arrow width")
                if l_key in style and (prop is None or prop.get("len", "med") != style[l_key]):
                    errors.append(f"{edge['id']}: wrong native {key} arrow length")
        if abs(int(line.get("w", "0"))/EMU-style["width"]) > .05:
            errors.append(f"{edge['id']}: line width differs")
        color = line.find("a:solidFill/a:srgbClr", NS)
        if color is None or color.get("val").upper() != style["color"].upper():
            errors.append(f"{edge['id']}: line color differs")
        dash = line.find("a:prstDash", NS)
        if style["dash"] != "solid" and (dash is None or dash.get("val") == "solid"):
            errors.append(f"{edge['id']}: dashed path lost dash style")
        if edge["kind"] == "connector":
            if not shape.tag.endswith("}cxnSp"):
                errors.append(f"{edge['id']}: expected native connector")
            for tag, endpoint, site in (("stCxn", "source", "source_site"), ("endCxn", "target", "target_site")):
                connection = shape.find("p:nvCxnSpPr/p:cNvCxnSpPr/a:"+tag, NS)
                if connection is None or xml_ids.get(connection.get("id")) != "node/"+edge[endpoint]["node"] or int(connection.get("idx", "-1")) != edge[site]-1:
                    errors.append(f"{edge['id']}: wrong {endpoint} binding or connection site")
            # Office gives a collinear elbow a 1 pt minimum transform extent.
            if any(math.dist(a,b)>1 for a,b in zip(connector_endpoints(shape),edge['points'])):
                errors.append(f"{edge['id']}: native connector endpoints differ from the ports")
        elif edge['kind'] == 'curve':
            commands = shape.findall('p:spPr/a:custGeom/a:pathLst/a:path/*', NS)
            if [c.tag.rsplit('}',1)[-1] for c in commands] != ['moveTo','cubicBezTo']:
                errors.append(f"{edge['id']}: expected one continuous native cubic")
            else:
                expected_points = [edge['points'][0]]+edge['route']['controls']+[edge['points'][-1]]
                if any(math.dist(a,b)>.1 for a,b in zip(path_points(shape,True),expected_points)):
                    errors.append(f"{edge['id']}: cubic controls differ from the route")
        else:
            try:
                points = path_points(shape)
                if points is None or len(points) != len(edge["points"]) or any(math.dist(a, b) > .1 for a, b in zip(points, edge["points"])):
                    errors.append(f"{edge['id']}: continuous line path differs from route")
            except ValueError as error:
                errors.append(f"{edge['id']}: {error}")
        checked.append(edge["id"])
    for text in receipt.get("diagram", {}).get("texts", []):
        if text["overflow"]:
            errors.append(f"{text['id']}: PowerPoint measured text overflow")
    measured = {e["id"]: e for e in receipt.get("diagram", {}).get("edges", [])}
    if set(measured) != {e["id"] for e in graph["edges"]}:
        errors.append("COM edge inventory differs")
    for edge in graph["edges"]:
        entry = measured.get(edge["id"])
        if not entry:
            continue
        if entry["begin"] != ARROWS[edge["style"]["begin"]] or entry["end"] != ARROWS[edge["style"]["end"]] or entry["dash"] != DASHES[edge["style"]["dash"]]:
            errors.append(f"{edge['id']}: COM endpoint or dash differs")
        if "weight" in entry and abs(float(entry["weight"]) - float(edge["style"]["width"])) > 0.05:
            errors.append(f"{edge['id']}: COM Line.Weight {entry['weight']} != plan {edge['style']['width']}")
        for ck, sk in (("begin_width", "begin_width"), ("begin_length", "begin_length"), ("end_width", "end_width"), ("end_length", "end_length")):
            if sk in edge["style"] and ck in entry and entry[ck] != ARROW_SIZES[edge["style"][sk]]:
                errors.append(f"{edge['id']}: COM {ck} differs")
        if edge["kind"] == "polyline" and (entry["nodes"] != len(edge["points"]) or any(math.dist(a, b) > .1 for a, b in zip(entry["points"], edge["points"]))):
            errors.append(f"{edge['id']}: COM nodes differ from plan")
    template_report = None
    if plan.get("template_id"):
        from templates import verify_template_compliance
        template_report = verify_template_compliance(scene, plan, receipt, root, shapes)
        errors.extend(template_report["errors"])
        warnings.extend(template_report["warnings"])
    # Reclassify legitimate container-header banner entries (ZoneTitle_*) from WARNING to INFO
    filtered_warnings = []
    infos = []
    diagnostics = []
    for w in warnings:
        if "route intersects text ZoneTitle_" in w:
            infos.append(w)
            diagnostics.append({"severity": "INFO", "code": "legitimate_container_header_entry", "target": w.split(":", 1)[0], "message": w})
        else:
            filtered_warnings.append(w)
            diagnostics.append({"severity": "WARNING", "code": "validation_warning", "target": w.split(":", 1)[0], "message": w})
    for e in errors:
        diagnostics.append({"severity": "ERROR", "code": "verification_error", "target": e.split(":", 1)[0], "message": e})
    scene_diag = classify_scene_diagnostics(scene)
    errors.extend(scene_diag["errors"])
    filtered_warnings.extend(scene_diag["warnings"])
    infos.extend(scene_diag["infos"])
    diagnostics.extend(scene_diag["diagnostics"])
    repair_suggestion = suggest_safe_geometry_patch(scene, receipt=receipt)
    result = dict(status="fail" if errors else "pass", errors=errors, warnings=filtered_warnings,
                  infos=infos, diagnostics=diagnostics,
                  counts=native["counts"], checked_edges=checked,
                  dimensions={"structure": "Graph inventory, text, connections and geometry checked against Agent-authored input",
                              "editability": "Native OOXML and COM properties checked",
                              "reference_fidelity": "Agent visual review required"})
    if repair_suggestion["changes"]:
        result["suggested_geometry_repair"] = repair_suggestion
    if template_report is not None:
        result["template_acceptance"] = template_report
    return result
