"""Reusable native PowerPoint components and editable grid-based route examples."""
from __future__ import annotations

import argparse
import copy
import json
import math
from pathlib import Path

ASSETS = Path(__file__).resolve().parents[2] / "assets"
PATTERNS = ASSETS / "stencils" / "patterns"
SHAPES = json.loads((ASSETS / "design_library/shape_library.json").read_text(encoding="utf-8-sig"))["items"]
NATIVE = {s["parameters"]["shape_kind"]: s for s in SHAPES if "ooxml_preset" in s}


def catalog():
    """Index reusable components separately from page-level style presets."""
    records = {}
    for shape in SHAPES:
        p = shape["parameters"]
        if p.get("card_style") != "plain" or p["shape_kind"] == "chevron" or shape["id"] == "shape-dashed-outline":
            continue
        kind = "pill" if shape["id"] == "shape-pill-endpoints" else p["shape_kind"]
        records[kind] = dict(name=shape["name_zh"], keywords=[shape["name"], *shape["recommended_semantics"]],
                             node={"kind": kind, "card_style": "plain"})
    records["round_rect"]["node"]["corner_radius"] = .14
    recipes = json.loads((ASSETS / "stencils/science.json").read_text(encoding="utf-8-sig"))
    for recipe in recipes:
        key = recipe["id"]
        if key in records:
            raise ValueError(f"Duplicate stencil {key}")
        records[key] = recipe
    return records


def expand_stencils(spec):
    spec = copy.deepcopy(spec)
    lib = catalog()

    def expand(node):
        if "stencil" not in node:
            return
        key = node["stencil"]
        if key not in lib:
            raise ValueError(f"Unknown stencil {key!r}. Run stencils.py --list.")
        defaults = lib[key]["node"]
        if node.get("kind", defaults["kind"]) != defaults["kind"]:
            raise ValueError(f"Conflicting kind and stencil on {node['id']}")
        for k, v in defaults.items():
            node.setdefault(k, copy.deepcopy(v))

    for section in ("tiers", "lanes", "columns", "stages"):
        for row in spec.get(section, []):
            if "node" in row:
                expand(row["node"])
            for container in [row, *row.get("columns", [])]:
                for node in container.get("nodes", []):
                    expand(node)
    return spec


def grid_boxes(spec, compiled, measure):
    """Keep grid alignments while growing the canvas for longer labels."""
    options = spec.get("grid", {})
    cols, rows = options["columns"], options["rows"]
    if any(type(v) is not int or v < 1 for v in (cols, rows)):
        raise ValueError("Grid dimensions must be positive integers")
    gap_x, gap_y = options.get("gap", [72, 54])
    left, top, right, bottom = options.get("margins", [40, 68, 40, 36])
    cell_w, cell_h = options.get("cell", [176, 72])
    if any(not math.isfinite(v) or v < 0 for v in (gap_x,gap_y,left,top,right,bottom,cell_w,cell_h)):
        raise ValueError("Grid dimensions must be finite and nonnegative")
    if spec.get("show_title"):
        top = max(56, top)
    used, sizes = {}, {}
    if not compiled or len(compiled) != sum(len(t["nodes"]) for t in spec["tiers"]):
        raise ValueError("Grid requires nonempty rows with unique node IDs")
    for key, (_, _, _, node) in compiled.items():
        pos = tuple(node["cell"])
        x, y = pos
        if type(x) is not int or type(y) is not int or not (0 <= x < cols and 0 <= y < rows) or pos in used:
            raise ValueError(f"Invalid or occupied grid cell {pos} on {key}")
        used[pos] = key
        w, h = measure(key)
        sizes[key] = max(w, node.get("width", 0)), max(h, node.get("height", 0))
        cell_w, cell_h = max(cell_w, sizes[key][0]), max(cell_h, sizes[key][1])
    boxes = {}
    for (x, y), key in used.items():
        w, h = sizes[key]
        w = max(w, min(cell_w, options.get("min_width", 144)))
        h = max(h, min(cell_h, options.get("min_height", 54)))
        boxes[key] = [left + x*(cell_w+gap_x) + (cell_w-w)/2,
                      top + y*(cell_h+gap_y) + (cell_h-h)/2, w, h]
    return boxes, left+right+cols*cell_w+(cols-1)*gap_x, top+bottom+rows*cell_h+(rows-1)*gap_y


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    actions = parser.add_mutually_exclusive_group()
    actions.add_argument("--list", action="store_true")
    actions.add_argument("--search", metavar="TEXT")
    actions.add_argument("--pattern", metavar="ID")
    actions.add_argument("--node", metavar="ID")
    parser.add_argument("--out", type=Path, help="Write a new JSON file without overwriting")
    args = parser.parse_args()
    lib = catalog()
    patterns = {f.name.split(".")[0]: f for f in sorted(PATTERNS.glob("*.spec.json"))}
    if args.pattern:
        if args.pattern not in patterns:
            parser.error("Unknown pattern. See --list")
        data = json.loads(patterns[args.pattern].read_text(encoding="utf-8"))
    elif args.node:
        if args.node not in lib:
            parser.error("Unknown component. See --list")
        data = {"id": "N1", "stencil": args.node, "text": lib[args.node]["name"]}
    else:
        q = (args.search or "").casefold()
        data = {"components": {k: r["name"] for k, r in lib.items() if q in
                               " ".join([k, r["name"], *r["keywords"]]).casefold()}, "patterns": {}}
        for k, path in patterns.items():
            title = json.loads(path.read_text(encoding="utf-8"))["title"]
            if q in (k + " " + title).casefold():
                data["patterns"][k] = title
    output = json.dumps(data, ensure_ascii=False, indent=2)
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        with args.out.open("x", encoding="utf-8") as f:
            f.write(output + "\n")
    else:
        print(output)


if __name__ == "__main__":
    main()
