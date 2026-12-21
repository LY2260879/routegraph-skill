"""Unified Design Tokens & 12 Independent Design Resource Libraries resolver.

Architecture:
  - Single Source of Truth for verified v1.2.0 base tokens (`design_tokens.json`).
  - 12 logically independent resource libraries (`color`, `shape`, `arrow`, `connector`,
    `typography`, `container`, `layout`, `spacing`, `symbol`, `marker`, `annotation`, `canvas`).
  - Composable Visual Style Presets (`style_presets.json`) assembled strictly by referencing
    resource IDs across those libraries.
  - Strict separation of concerns: swapping ONLY one resource (e.g., color, shape, arrow,
    container, typography, spacing, marker, annotation, canvas) modifies ONLY the config
    keys owned by that resource, leaving all other properties untouched.

Standard-library only.
"""
from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
from typing import Any

DESIGN_LIB_DIR = Path(__file__).resolve().parents[2] / "assets" / "design_library"

RESOURCE_LIBRARY_KEYS = (
    "color",
    "shape",
    "arrow",
    "connector",
    "typography",
    "container",
    "layout",
    "spacing",
    "symbol",
    "marker",
    "annotation",
    "canvas",
)


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    out = copy.deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def load_design_tokens(lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else DESIGN_LIB_DIR
    path = root / "design_tokens.json"
    if not path.is_file():
        raise FileNotFoundError(f"Design tokens not found: {path}")
    data = _read_json(path)
    if data.get("schema_version") != "routegraph.design-tokens.v1":
        raise ValueError("Unsupported design_tokens schema_version")
    return data


def _resolve_token_ref(val: Any, tokens: dict[str, Any]) -> Any:
    if isinstance(val, str) and val.startswith("$tokens."):
        cur: Any = tokens
        for part in val[len("$tokens.") :].split("."):
            if not isinstance(cur, dict) or part not in cur:
                raise ValueError(f"Unresolved design token reference: {val}")
            cur = cur[part]
        return copy.deepcopy(cur)
    if isinstance(val, dict):
        return {k: _resolve_token_ref(v, tokens) for k, v in val.items()}
    if isinstance(val, list):
        return [_resolve_token_ref(v, tokens) for v in val]
    return copy.deepcopy(val)


def load_library_registry(lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else DESIGN_LIB_DIR
    reg_path = root / "registry.json"
    if not reg_path.is_file():
        raise FileNotFoundError(f"Design library registry not found: {reg_path}")
    reg = _read_json(reg_path)
    if reg.get("schema_version") != "routegraph.design-library-registry.v1":
        raise ValueError("Unsupported design library registry schema_version")
    return reg


def load_resource_library(library_id: str, lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else DESIGN_LIB_DIR
    reg = load_library_registry(root)
    entry = next((lib for lib in reg.get("libraries", []) if lib.get("id") == library_id), None)
    if entry is None:
        avail = [lib.get("id") for lib in reg.get("libraries", [])]
        raise ValueError(f"Unknown design resource library '{library_id}'. Available: {avail}")
    data = _read_json(root / entry["file"])
    tokens = load_design_tokens(root)["tokens"]
    data["items"] = [_resolve_token_ref(it, tokens) for it in data.get("items", [])]
    return data


def list_resources(library_id: str, lib_dir: Path | None = None) -> list[dict[str, Any]]:
    return list(load_resource_library(library_id, lib_dir=lib_dir).get("items", []))


def get_resource(library_id: str, resource_id: str, lib_dir: Path | None = None) -> dict[str, Any]:
    items = list_resources(library_id, lib_dir=lib_dir)
    item = next((it for it in items if it.get("id") == resource_id), None)
    if item is None:
        avail = [it.get("id") for it in items]
        raise ValueError(f"Unknown {library_id} resource '{resource_id}'. Available: {avail}")
    return item


def load_style_presets(lib_dir: Path | None = None) -> list[dict[str, Any]]:
    root = Path(lib_dir) if lib_dir else DESIGN_LIB_DIR
    reg = load_library_registry(root)
    data = _read_json(root / reg["style_presets_path"])
    if data.get("schema_version") != "routegraph.style-presets.v1":
        raise ValueError("Unsupported style_presets schema_version")
    return list(data.get("presets", []))


def get_style_preset(preset_id: str, lib_dir: Path | None = None) -> dict[str, Any]:
    presets = load_style_presets(lib_dir=lib_dir)
    item = next((p for p in presets if p.get("id") == preset_id), None)
    if item is None:
        avail = [p.get("id") for p in presets]
        raise ValueError(f"Unknown style preset '{preset_id}'. Available: {avail}")
    return item


def resource_to_config_patch(
    library_id: str,
    resource_id: str,
    lib_dir: Path | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Convert a single independent resource into (config_patch, acceptance_patch).

    Strictly touches ONLY the config domain owned by `library_id`.
    """
    item = get_resource(library_id, resource_id, lib_dir=lib_dir)
    p = item.get("parameters", {})
    cfg: dict[str, Any] = {}
    acc: dict[str, Any] = {}

    if library_id == "color":
        cfg["canvas"] = {"background": p["canvas_background"]}
        cfg["typography"] = {
            "text_color": p["text_color"],
            "muted_color": p["muted_color"],
            "accent_text_color": p["accent_text_color"],
        }
        role_styles: dict[str, dict[str, Any]] = {}
        for role, fill_val in p.get("role_fills", {}).items():
            role_styles.setdefault(role, {})["fill"] = fill_val
        for role, stroke_val in p.get("role_strokes", {}).items():
            role_styles.setdefault(role, {})["stroke"] = stroke_val
        cfg["node"] = {
            "fill": p["node_fill"],
            "stroke": p["node_stroke"],
            "highlight_fill": p["highlight_fill"],
            "highlight_stroke": p["highlight_stroke"],
            "accent_color": p["accent_color"],
            "header_band_fill": p["header_band_fill"],
            "header_band_text_color": p["header_band_text_color"],
            "highlight_header_fill": p["highlight_header_fill"],
            "highlight_header_text_color": p["highlight_header_text_color"],
            "role_styles": role_styles,
        }
        cfg["container"] = {
            "fill": p["container_fill"],
            "stroke": p["container_stroke"],
            "header_fill": p["container_header_fill"],
            "header_text_color": p["container_header_text_color"],
        }
        cfg["badge"] = {
            "fill": p["badge_fill"],
            "text_color": p["badge_text_color"],
        }
        cfg["edge"] = {
            "solid": {"color": p["edge_solid_color"]},
            "dashed": {"color": p["edge_dashed_color"]},
            "bus": {"color": p["edge_bus_color"]},
            "feedback": {"color": p["edge_feedback_color"]},
            "divider": {"color": p["divider_color"]},
        }

    elif library_id == "shape":
        node_patch: dict[str, Any] = {
            "shape_kind": p["shape_kind"],
            "corner_radius": p.get("corner_radius", 0.0),
            "stroke_width": p["stroke_width"],
            "highlight_stroke_width": p["highlight_stroke_width"],
            "emphasis_mode": p.get("emphasis_mode", "title_bold"),
            "card_style": p.get("card_style", "plain"),
            "accent_bar_width": p.get("accent_bar_width", 0.0),
        }
        if "stroke" in p:
            node_patch["stroke"] = p["stroke"]
        if "stroke_dash" in p:
            node_patch["stroke_dash"] = p["stroke_dash"]
        if "chevron_depth" in p:
            node_patch["chevron_depth"] = p["chevron_depth"]
        if p.get("role_shapes"):
            node_patch["role_styles"] = copy.deepcopy(p["role_shapes"])
        cfg["node"] = node_patch
        acc["require_sharp_rect_nodes"] = bool(p.get("require_sharp_rect_nodes", False))

    elif library_id == "arrow":
        w = p["width"]
        tr = p.get("transparency", 0.0)
        edge_patch: dict[str, Any] = {"shadow": p.get("shadow", False)}
        for key in ("solid", "dashed", "feedback", "bus"):
            if key in p:
                ep = copy.deepcopy(p[key])
                ep["width"] = w
                ep["transparency"] = tr
                edge_patch[key] = ep
        cfg["edge"] = edge_patch

    elif library_id == "connector":
        cfg["edge"] = {"routing": p.get("routing", "orthogonal")}
        layout_patch: dict[str, Any] = {}
        for k in ("bus_ratio", "outer_channel_gap", "outer_channel_spacing", "use_stage_block_arrow"):
            if k in p:
                layout_patch[k] = p[k]
        if layout_patch:
            cfg["layout"] = layout_patch
        if p.get("forbid_split_straight_arrows"):
            acc["forbid_split_straight_arrows"] = True

    elif library_id == "typography":
        typo_patch: dict[str, Any] = {
            "east_asian_font": p["east_asian_font"],
            "east_asian_font_aliases": p["east_asian_font_aliases"],
            "latin_font": p["latin_font"],
            "bold": p["bold"],
            "italic": p["italic"],
            "align": p["align"],
            "vertical_align": p["vertical_align"],
            "paragraph_space_before": p["paragraph_space_before"],
            "dash_convention": copy.deepcopy(p["dash_convention"]),
            "font_sizes": copy.deepcopy(p["font_sizes"]),
        }
        cfg["typography"] = typo_patch

    elif library_id == "container":
        cfg["container"] = copy.deepcopy(p)

    elif library_id == "spacing":
        cfg["node"] = {
            "padding_cm": copy.deepcopy(p["padding_cm"]),
            "padding": copy.deepcopy(p["padding_pt"]),
        }
        cfg["layout"] = {
            "node_gap": p["node_gap"],
            "tier_gap": p["tier_gap"],
            "column_gap": p["column_gap"],
            "column_row_gap": p["column_row_gap"],
            "outer_channel_gap": p["outer_channel_gap"],
            "outer_channel_spacing": p["outer_channel_spacing"],
        }
        sz = p.get("sizing", {})
        if sz:
            cfg["sizing"] = {
                "mode": sz["mode"],
                "measure_backend": sz["measure_backend"],
                "min_width": sz["min_width_pt"],
                "max_width": sz["max_width_pt"],
                "min_height": sz["min_height_pt"],
                "row_coordination": sz["row_coordination"],
                "column_coordination": sz["column_coordination"],
                "asymmetry_ratio_threshold": sz["asymmetry_ratio_threshold"],
                "row_height_coordination": sz["row_height_coordination"],
                "compact_canvas": sz["compact_canvas"],
                "canvas_padding_x": sz["canvas_padding_x_pt"],
                "canvas_padding_y": sz["canvas_padding_y_pt"],
                "safety_margin_pt": sz["safety_margin_pt"],
            }

    elif library_id == "marker":
        cfg["badge"] = copy.deepcopy(p)

    elif library_id == "annotation":
        if "divider" in p:
            cfg.setdefault("edge", {})["divider"] = copy.deepcopy(p["divider"])
        if "legend" in p:
            cfg["legend"] = copy.deepcopy(p["legend"])
        layout_patch = {}
        for k in ("edge_label_offset", "edge_label_height"):
            if k in p:
                layout_patch[k] = p[k]
        if layout_patch:
            cfg["layout"] = layout_patch

    elif library_id == "canvas":
        cfg["canvas"] = {"width": p["width"], "height": p["height"]}
        cfg["sizing"] = {
            "compact_canvas": p.get("compact_canvas", True),
            "canvas_padding_x": p.get("canvas_padding_x", 36.0),
            "canvas_padding_y": p.get("canvas_padding_y", 26.0),
        }

    elif library_id in {"layout", "symbol"}:
        # Layout is resolved by template_id; symbol provides macros/glyphs on demand.
        pass

    return cfg, acc


def compose_design_resources(
    preset_id: str | None = None,
    resources: dict[str, str] | None = None,
    lib_dir: Path | None = None,
) -> dict[str, Any]:
    """Compose an optional style preset + individual resource overrides into a unified patch.

    `resources` maps library_id -> resource_id (e.g., {"color": "color-academic-blue", "arrow": "arrow-open-15pt"}).
    Individual resources override the corresponding slot in `preset_id`, or apply standalone when `preset_id` is None.
    """
    active_resources: dict[str, str] = {}
    preset_meta: dict[str, Any] | None = None
    if preset_id:
        preset = get_style_preset(preset_id, lib_dir=lib_dir)
        active_resources.update(preset.get("resources", {}))
        preset_meta = {
            "id": preset["id"],
            "name": preset["name"],
            "name_zh": preset.get("name_zh", preset["name"]),
            "category": preset.get("category", "monochrome"),
        }
    for lib_id, res_id in (resources or {}).items():
        if res_id:
            if lib_id not in RESOURCE_LIBRARY_KEYS:
                raise ValueError(f"Unknown design resource library '{lib_id}'")
            active_resources[lib_id] = res_id

    merged_cfg: dict[str, Any] = {}
    merged_acc: dict[str, Any] = {}
    # Deterministic merge order: spacing/typography/container/shape/color/arrow/connector/marker/annotation/canvas
    # Canvas runs after spacing so explicit fixed-canvas presets (16:9, A4, portrait) override compact_canvas=true cleanly.
    order = ("spacing", "typography", "container", "shape", "color", "arrow", "connector", "marker", "annotation", "canvas")
    for lib_id in order:
        res_id = active_resources.get(lib_id)
        if not res_id:
            continue
        cfg_patch, acc_patch = resource_to_config_patch(lib_id, res_id, lib_dir=lib_dir)
        merged_cfg = _deep_merge(merged_cfg, cfg_patch)
        merged_acc = _deep_merge(merged_acc, acc_patch)

    return {
        "preset": preset_meta,
        "active_resources": active_resources,
        "config_patch": merged_cfg,
        "acceptance_patch": merged_acc,
    }


def validate_all_libraries(lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else DESIGN_LIB_DIR
    tokens = load_design_tokens(root)
    reg = load_library_registry(root)
    summary: dict[str, Any] = {
        "tokens_version": tokens["version"],
        "libraries": {},
        "presets": [],
    }
    for lib in reg["libraries"]:
        data = load_resource_library(lib["id"], lib_dir=root)
        items = data.get("items", [])
        ids = [it["id"] for it in items]
        if len(ids) != len(set(ids)):
            raise ValueError(f"Duplicate resource IDs in library '{lib['id']}'")
        for it in items:
            if lib["id"] not in {"layout", "symbol"}:
                resource_to_config_patch(lib["id"], it["id"], lib_dir=root)
        summary["libraries"][lib["id"]] = {"count": len(items), "ids": ids}
    for preset in load_style_presets(lib_dir=root):
        composed = compose_design_resources(preset_id=preset["id"], lib_dir=root)
        summary["presets"].append({"id": preset["id"], "resources": composed["active_resources"]})
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect and validate the 12 RouteGraph design resource libraries.")
    parser.add_argument("--list-libraries", action="store_true", help="List all 12 resource libraries")
    parser.add_argument("--list", type=str, metavar="LIBRARY", help="List items in a specific library")
    parser.add_argument("--list-presets", action="store_true", help="List composable visual style presets")
    parser.add_argument("--tokens", action="store_true", help="Print unified Base Design Tokens")
    parser.add_argument("--validate-all", action="store_true", help="Validate tokens, all 12 libraries, and all style presets")
    args = parser.parse_args()

    if args.tokens:
        print(json.dumps(load_design_tokens(), ensure_ascii=False, indent=2))
        return
    if args.list_libraries:
        print(json.dumps(load_library_registry()["libraries"], ensure_ascii=False, indent=2))
        return
    if args.list:
        print(json.dumps(list_resources(args.list), ensure_ascii=False, indent=2))
        return
    if args.list_presets:
        print(json.dumps(load_style_presets(), ensure_ascii=False, indent=2))
        return
    if args.validate_all:
        print(json.dumps(validate_all_libraries(), ensure_ascii=False, indent=2))
        return
    parser.print_help()


if __name__ == "__main__":
    main()
