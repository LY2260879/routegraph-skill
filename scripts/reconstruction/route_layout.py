"""General parametric technical-roadmap layout & orthogonal routing compiler.

Compiles a high-level semantic Route Spec JSON (routegraph.route-spec.v1) + template ID + optional overrides
into a standard editable RouteGraph Diagram Graph Scene JSON (routegraph.diagram.v1).

Supports Content-Driven Minimum Sufficient Bounding Box sizing (via PowerPoint COM native measurement
with calibrated typographic fallback) as well as legacy canvas-fill mode for backward compatibility.
Contains zero hardcoded domain content. Standard-library only.
"""
from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
from typing import Any

from layout_extensions import (
    attach_node_icon,
    attach_node_ornaments,
    attach_stage_badges,
    build_zone_containers,
    compile_horizontal_chevron_layout,
    compile_ipo_layout,
    compile_swimlane_layout,
    effective_node_appearance,
    format_badge_label,
    normalize_icon_spec,
    special_shape_adjust_size,
    special_shape_extra_padding,
)
from templates import (
    SEMANTIC_NODE_KINDS,
    deep_merge,
    parse_cli_overrides,
    parse_rich_text,
    resolve_template,
)
from text_metrics import measure_items


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _write_json(path: Path, data: dict[str, Any], overwrite: bool = False) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    mode = "w" if overwrite else "x"
    with path.open(mode, encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2, allow_nan=False)


def _has_dotted(mapping: dict[str, Any], dotted_key: str) -> bool:
    cur: Any = mapping
    for part in dotted_key.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return False
        cur = cur[part]
    return True


def _node_role_defaults(role: str, cfg: dict[str, Any]) -> tuple[float, float]:
    node_cfg = cfg["node"]
    fs = cfg["typography"]["font_sizes"]
    if role == "tier1":
        return float(node_cfg.get("tier1_height", 46)), float(fs.get("tier1", 18))
    if role == "hub":
        return float(node_cfg.get("hub_height", 48)), float(fs.get("hub", 18))
    if role == "output":
        return float(node_cfg.get("output_height", 46)), float(fs.get("output", 16))
    return float(node_cfg.get("default_height", 54)), float(fs.get("node_title", 16))


def _build_node_text(
    node_spec: dict[str, Any],
    default_font_size: float,
    cfg: dict[str, Any],
) -> tuple[str, list[dict[str, Any]], float]:
    typo = cfg["typography"]
    node_cfg = cfg["node"]
    title_fs = float(node_spec.get("font_size", default_font_size))
    sub_fs = float(node_spec.get("subtitle_font_size", typo["font_sizes"]["node_subtitle"]))
    text_color = str(node_spec.get("color", typo["text_color"]))
    muted_color = str(typo["muted_color"])
    base_bold = bool(node_spec.get("bold", typo["bold"]))
    is_highlight = bool(node_spec.get("highlight", False))
    emphasis_mode = str(node_cfg.get("emphasis_mode", "title_bold"))
    bold_emphasis = emphasis_mode in {"title_bold", "accent_left_bar", "header_band", "tinted_accent"}
    title_bold = True if (is_highlight and bold_emphasis and "bold" not in node_spec) else base_bold
    accent_txt = str(typo.get("accent_text_color", text_color))
    title_color = accent_txt if (is_highlight and bold_emphasis and "color" not in node_spec) else text_color
    align = int(node_spec.get("align", typo["align"]))
    space_before = float(node_spec.get("space_before", typo.get("paragraph_space_before", 3.0)))
    latin_font = str(node_spec.get("font_latin", typo["latin_font"]))
    ea_font = str(node_spec.get("font_east_asian", typo["east_asian_font"]))
    auto_norm = bool(typo.get("dash_convention", {}).get("auto_normalize_ranges", False))

    if "paragraphs" in node_spec:
        paras = copy.deepcopy(node_spec["paragraphs"])
        if paras and is_highlight and bold_emphasis:
            first = paras[0]
            if isinstance(first, str):
                paras[0] = {"text": first, "bold": True, "font_size": title_fs, "color": title_color}
            elif isinstance(first, dict):
                if "bold" not in first:
                    first["bold"] = True
                if "color" not in first:
                    first["color"] = title_color
        spec_val: Any = paras
    elif "subtitle" in node_spec:
        spec_val = [
            {"text": node_spec.get("text", ""), "font_size": title_fs, "color": title_color, "bold": title_bold},
            {
                "text": node_spec["subtitle"],
                "font_size": sub_fs,
                "muted": bool(node_spec.get("subtitle_muted", False)),
                "color": node_spec.get("subtitle_color", muted_color if node_spec.get("subtitle_muted", False) else text_color),
            },
        ]
    else:
        raw_str = str(node_spec.get("text", ""))
        if is_highlight and bold_emphasis and "\n" in raw_str:
            lines = raw_str.split("\n")
            spec_val = [{"text": lines[0], "font_size": title_fs, "color": title_color, "bold": True}] + [
                {"text": ln, "font_size": sub_fs, "color": text_color, "bold": base_bold} for ln in lines[1:]
            ]
        else:
            spec_val = raw_str

    plain, rich = parse_rich_text(
        spec_val,
        font_size=title_fs,
        subtitle_font_size=sub_fs,
        color=title_color if (isinstance(spec_val, str) and is_highlight and bold_emphasis) else text_color,
        muted_color=muted_color,
        bold=title_bold if isinstance(spec_val, str) else base_bold,
        align=align,
        space_before=space_before,
        latin_font=latin_font,
        east_asian_font=ea_font,
        auto_normalize_ranges=auto_norm,
    )
    return plain, rich, title_fs


def _make_box_node(
    node_spec: dict[str, Any],
    box: list[float],
    plain: str,
    rich: list[dict[str, Any]],
    title_fs: float,
    cfg: dict[str, Any],
    z_order: int = 10,
    role: str = "default",
) -> tuple[dict[str, Any], dict[str, Any]]:
    node_cfg = cfg["node"]
    typo = cfg["typography"]
    app = effective_node_appearance(node_spec, role, cfg)
    padding = list(node_spec.get("padding", node_cfg.get("padding", [11.34, 7.09, 11.34, 7.09])))
    if app["has_accent_bar"] and app["accent_bar_width"] > 0.0:
        padding[0] = round(float(padding[0]) + float(app["accent_bar_width"]) + 3.0, 3)
    sh_pl, sh_pt, sh_pr, sh_pb = special_shape_extra_padding(app["kind"])
    padding = [
        round(float(padding[0]) + sh_pl, 3),
        round(float(padding[1]) + sh_pt, 3),
        round(float(padding[2]) + sh_pr, 3),
        round(float(padding[3]) + sh_pb, 3),
    ]
    icon_spec = normalize_icon_spec(node_spec.get("icon"))
    if icon_spec:
        if icon_spec["placement"] == "inside-left":
            padding[0] = round(padding[0] + icon_spec["size_pt"] + 10.0, 3)
        elif icon_spec["placement"] == "inside-right":
            padding[2] = round(padding[2] + icon_spec["size_pt"] + 10.0, 3)
    is_highlight = bool(node_spec.get("highlight", False))
    default_sw = float(node_cfg.get("highlight_stroke_width", node_cfg["stroke_width"]) if is_highlight else node_cfg["stroke_width"])
    explicit_sw = "stroke_width" in node_spec
    node: dict[str, Any] = {
        "id": node_spec["id"],
        "kind": app["kind"],
        "box": [round(float(v), 3) for v in box],
        "shadow": bool(node_spec.get("shadow", node_cfg.get("shadow", False))),
        "padding": padding,
        "vertical_align": str(node_spec.get("vertical_align", typo.get("vertical_align", "middle"))),
        "text": plain,
        "rich_text": copy.deepcopy(rich),
        "font_size": title_fs,
        "color": str(node_spec.get("color", typo["text_color"])),
        "bold": bool(node_spec.get("bold", typo["bold"])),
        "align": int(node_spec.get("align", typo["align"])),
        "font_latin": str(node_spec.get("font_latin", typo["latin_font"])),
        "font_east_asian": str(node_spec.get("font_east_asian", typo["east_asian_font"])),
        "z_order": int(node_spec.get("z_order", z_order)),
    }
    if "stencil" in node_spec:
        node["stencil"] = node_spec["stencil"]
    if app["fill"] is not None:
        node["fill"] = str(app["fill"])
    if app["stroke"] is not None:
        node["stroke"] = str(app["stroke"])
        node["stroke_width"] = float(node_spec["stroke_width"]) if explicit_sw else default_sw
        node["stroke_dash"] = str(node_spec.get("stroke_dash", node_cfg.get("stroke_dash", "solid")))
    if app["kind"] == "round_rect":
        node["corner_radius"] = round(float(app["corner_radius"]), 4)
    if explicit_sw:
        node["explicit_stroke_width"] = True
    if is_highlight:
        node["highlight"] = True
    return node, app


def _make_junction(jid: str, cx: float, cy: float, size: float, fill: str | None) -> dict[str, Any]:
    j: dict[str, Any] = {
        "id": jid,
        "kind": "junction",
        "box": [round(cx - size / 2.0, 3), round(cy - size / 2.0, 3), round(size, 3), round(size, 3)],
        "shadow": False,
        "z_order": 5,
    }
    if fill is not None:
        j["fill"] = fill
    return j


def _make_text_item(
    tid: str,
    text_spec: str,
    box: list[float],
    font_size: float,
    cfg: dict[str, Any],
    *,
    align: int = 2,
    color: str | None = None,
    bold: bool | None = None,
    z_order: int = 15,
) -> dict[str, Any]:
    typo = cfg["typography"]
    txt_color = str(color or typo["text_color"])
    txt_bold = bool(typo["bold"] if bold is None else bold)
    auto_norm = bool(typo.get("dash_convention", {}).get("auto_normalize_ranges", False))
    plain, rich = parse_rich_text(
        text_spec,
        font_size=font_size,
        color=txt_color,
        muted_color=str(typo["muted_color"]),
        bold=txt_bold,
        align=align,
        space_before=0.0,
        latin_font=str(typo["latin_font"]),
        east_asian_font=str(typo["east_asian_font"]),
        auto_normalize_ranges=auto_norm,
    )
    return {
        "id": tid,
        "text": plain,
        "rich_text": rich,
        "box": [round(float(v), 3) for v in box],
        "font_size": float(font_size),
        "color": txt_color,
        "bold": txt_bold,
        "align": int(align),
        "vertical_align": "middle",
        "padding": [0, 0, 0, 0],
        "font_latin": str(typo["latin_font"]),
        "font_east_asian": str(typo["east_asian_font"]),
        "z_order": int(z_order),
    }


def _center(box: list[float]) -> tuple[float, float]:
    return (box[0] + box[2] / 2.0, box[1] + box[3] / 2.0)


def compile_route_spec(
    spec: dict[str, Any],
    template_id: str | None = None,
    overrides: dict[str, Any] | None = None,
    lib_dir: Path | None = None,
    measure_backend: str | None = None,
    visual_style_id: str | None = None,
    design_resources: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Compile a routegraph.route-spec.v1 specification into a routegraph.diagram.v1 scene."""
    if spec.get("schema_version") != "routegraph.route-spec.v1":
        raise ValueError("Expected schema_version 'routegraph.route-spec.v1'")

    from stencils import expand_stencils
    spec = expand_stencils(spec)
    tpl_id = template_id or spec.get("template") or "academic-monochrome"
    eff_vstyle = visual_style_id or spec.get("visual_style")
    eff_resources = deep_merge(spec.get("design_resources", {}), design_resources or {})
    merged_overrides = deep_merge(spec.get("overrides", {}), overrides or {})
    resolved = resolve_template(
        tpl_id,
        overrides=merged_overrides,
        lib_dir=lib_dir,
        visual_style_id=eff_vstyle,
        design_resources=eff_resources or None,
    )
    cfg = resolved["config"]
    layout_mode = str(spec.get("layout_mode", resolved.get("layout_mode", "vertical_flow")))
    layout = cfg["layout"]
    typo = cfg["typography"]
    node_cfg = cfg["node"]
    edge_cfg = cfg["edge"]
    sizing = cfg.get("sizing", {})
    cont_cfg = cfg.get("container", {})
    badge_cfg = cfg.get("badge", {})

    sizing_mode = str(sizing.get("mode", "content_driven"))
    effective_backend = measure_backend or str(sizing.get("measure_backend", "auto"))
    min_box_w = float(sizing.get("min_width", 110.0))
    max_box_w = float(sizing.get("max_width", 460.0))
    min_box_h = float(sizing.get("min_height", 34.0))
    row_coord = str(sizing.get("row_coordination", "uniform_max"))
    col_coord = str(sizing.get("column_coordination", "auto"))
    asym_ratio = float(sizing.get("asymmetry_ratio_threshold", 1.35))
    row_h_coord = str(sizing.get("row_height_coordination", "auto"))
    compact_canvas = bool(sizing.get("compact_canvas", True))
    canvas_pad_x = float(sizing.get("canvas_padding_x", 36.0))
    canvas_pad_y = float(sizing.get("canvas_padding_y", 26.0))
    safety_margin = float(sizing.get("safety_margin_pt", 4.0))
    explicit_canvas_w = _has_dotted(resolved["applied_overrides"], "canvas.width")
    explicit_canvas_h = _has_dotted(resolved["applied_overrides"], "canvas.height")

    tiers = spec.get("tiers", [])
    has_specialized = (
        (layout_mode == "horizontal_chevron" and bool(spec.get("stages")))
        or (layout_mode == "swimlane" and bool(spec.get("lanes")))
        or (layout_mode == "ipo_three_column" and bool(spec.get("columns")))
    )
    if not tiers and not has_specialized:
        raise ValueError("Route spec must define at least one tier (or stages/lanes/columns for specialized layout)")

    # ------------------------------------------------------------------
    # Pass 1: Compile rich text for every node and ancillary label, then batch-measure
    # ------------------------------------------------------------------
    compiled_nodes: dict[str, tuple[str, list[dict[str, Any]], float, dict[str, Any]]] = {}
    node_roles: dict[str, str] = {}
    measure_queue: list[dict[str, Any]] = []
    auto_norm = bool(typo.get("dash_convention", {}).get("auto_normalize_ranges", False))

    def enqueue_text(mid: str, plain: str, rich: list[dict[str, Any]], fs: float) -> None:
        measure_queue.append(
            {
                "id": mid,
                "text": plain,
                "rich_text": rich,
                "font_size": fs,
                "font_latin": typo["latin_font"],
                "font_east_asian": typo["east_asian_font"],
            }
        )

    if layout_mode == "horizontal_chevron" and spec.get("stages"):
        chev_fs = float(typo["font_sizes"].get("column_header", 15.5))
        _, default_fs = _node_role_defaults("default", cfg)
        for st in spec["stages"]:
            sp, sr = parse_rich_text(str(st["title"]), font_size=chev_fs, color=typo["text_color"], bold=True, latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
            enqueue_text(f"stage:{st['id']}", sp, sr, chev_fs)
            for nspec in st.get("nodes", []):
                n_role = str(nspec.get("role", "default"))
                plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                node_roles[nspec["id"]] = n_role
                enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
    elif layout_mode == "swimlane" and spec.get("lanes"):
        _, default_fs = _node_role_defaults("default", cfg)
        for lane in spec["lanes"]:
            for nspec in lane.get("nodes", []):
                n_role = str(nspec.get("role", "default"))
                plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                node_roles[nspec["id"]] = n_role
                enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
    elif layout_mode == "ipo_three_column" and spec.get("columns"):
        z_fs = float(typo["font_sizes"].get("zone_header", 14.0))
        _, default_fs = _node_role_defaults("default", cfg)
        for c_idx, col in enumerate(spec["columns"]):
            if col.get("title"):
                cp, cr = parse_rich_text(str(col["title"]), font_size=z_fs, color=typo["text_color"], bold=True, latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
                enqueue_text(f"ipocol:{col['id']}", cp, cr, z_fs)
            for nspec in col.get("nodes", []):
                n_role = str(nspec.get("role", "tier1" if c_idx == 0 else ("output" if c_idx == len(spec["columns"]) - 1 else "default")))
                plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                node_roles[nspec["id"]] = n_role
                enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
    else:
        for t_idx, tier in enumerate(tiers):
            ttype = tier.get("type", "row")
            role = tier.get("role", "tier1" if t_idx == 0 else ("output" if t_idx == len(tiers) - 1 and ttype == "row" else "default"))
            _, default_fs = _node_role_defaults(role, cfg)
            if ttype == "row":
                for nspec in tier.get("nodes", []):
                    n_role = str(nspec.get("role", role))
                    plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                    compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                    node_roles[nspec["id"]] = n_role
                    enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
            elif ttype == "hub":
                nspec = tier["node"]
                n_role = str(nspec.get("role", "hub"))
                plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                node_roles[nspec["id"]] = n_role
                enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
            elif ttype == "columns":
                for col in tier.get("columns", []):
                    for nspec in col.get("nodes", []):
                        n_role = str(nspec.get("role", role))
                        plain, rich, tfs = _build_node_text(nspec, default_fs, cfg)
                        compiled_nodes[nspec["id"]] = (plain, rich, tfs, nspec)
                        node_roles[nspec["id"]] = n_role
                        enqueue_text(f"node:{nspec['id']}", plain, rich, tfs)
                    if col.get("header"):
                        hfs = float(col.get("header_font_size", typo["font_sizes"].get("column_header", 17)))
                        hp, hr = parse_rich_text(str(col["header"]), font_size=hfs, color=typo["text_color"], latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
                        enqueue_text(f"colhdr:{col['id']}", hp, hr, hfs)
                    if col.get("footer"):
                        ffs = float(col.get("footer_font_size", typo["font_sizes"].get("column_footer", 14)))
                        fp, fr = parse_rich_text(str(col["footer"]), font_size=ffs, color=typo["text_color"], latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
                        enqueue_text(f"colftr:{col['id']}", fp, fr, ffs)
            else:
                raise ValueError(f"Unsupported tier type '{ttype}'")

    for z_idx, zone in enumerate(spec.get("zones", [])):
        if zone.get("title"):
            zid = str(zone.get("id", f"zone-{z_idx}"))
            zfs = float(typo["font_sizes"].get("zone_header", 14))
            zp, zr = parse_rich_text(str(zone["title"]), font_size=zfs, color=typo["text_color"], bold=True, latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
            enqueue_text(f"zone:{zid}", zp, zr, zfs)

    if spec.get("show_title") and spec.get("title"):
        t_fs = float(spec.get("title_font_size", typo["font_sizes"].get("title", 20)))
        tp, tr = parse_rich_text(str(spec["title"]), font_size=t_fs, color=typo["text_color"], bold=bool(spec.get("title_bold", False)), latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
        enqueue_text("diagram:title", tp, tr, t_fs)

    edge_label_fs = float(typo["font_sizes"].get("edge_label", 14))
    periph_label_fs = float(typo["font_sizes"].get("peripheral_label", 15))
    for conn in spec.get("connections", []):
        if conn.get("label"):
            is_p = conn.get("type") == "peripheral"
            lfs = float(conn.get("label_font_size", periph_label_fs if is_p else edge_label_fs))
            lp, lr = parse_rich_text(str(conn["label"]), font_size=lfs, color=typo["text_color"], latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
            enqueue_text(f"conn:{conn['id']}", lp, lr, lfs)

    leg_cfg = deep_merge(cfg["legend"], spec.get("legend", {}))
    if leg_cfg.get("enabled", True) and leg_cfg.get("items"):
        leg_fs = float(leg_cfg.get("font_size", typo["font_sizes"].get("legend", 15)))
        for idx_l, it in enumerate(leg_cfg["items"]):
            lp, lr = parse_rich_text(str(it["label"]), font_size=leg_fs, color=typo["text_color"], align=1, latin_font=typo["latin_font"], east_asian_font=typo["east_asian_font"], auto_normalize_ranges=auto_norm)
            enqueue_text(f"leg:{idx_l}", lp, lr, leg_fs)

    metrics = measure_items(measure_queue, backend=effective_backend)

    def node_needed_size(nid: str) -> tuple[float, float]:
        _, rich, _, nspec = compiled_nodes[nid]
        role = node_roles.get(nid, "default")
        app = effective_node_appearance(nspec, role, cfg)
        pad = list(nspec.get("padding", node_cfg.get("padding", [11.34, 7.09, 11.34, 7.09])))
        extra_l = (app["accent_bar_width"] + 3.0) if (app["has_accent_bar"] and app["accent_bar_width"] > 0.0) else 0.0
        sh_pl, sh_pt, sh_pr, sh_pb = special_shape_extra_padding(app["kind"])
        icon_spec = normalize_icon_spec(nspec.get("icon"))
        icon_l = (icon_spec["size_pt"] + 10.0) if (icon_spec and icon_spec["placement"] == "inside-left") else 0.0
        icon_r = (icon_spec["size_pt"] + 10.0) if (icon_spec and icon_spec["placement"] == "inside-right") else 0.0
        extra_h = 9.0 if (app["has_header_band"] and len(rich) >= 2 and app["kind"] in {"box", "round_rect"}) else 0.0
        m = metrics[f"node:{nid}"]
        eff_min_w = 24.0 if app["kind"] == "merge_node" else min_box_w
        eff_min_h = 24.0 if app["kind"] == "merge_node" else min_box_h
        nw = max(eff_min_w, float(m["text_width_pt"]) + float(pad[0]) + extra_l + sh_pl + icon_l + float(pad[2]) + sh_pr + icon_r + safety_margin)
        nh = max(eff_min_h, float(m["text_height_pt"]) + float(pad[1]) + sh_pt + float(pad[3]) + sh_pb + 2.0 + extra_h)
        nw, nh = special_shape_adjust_size(app["kind"], nw, nh)
        return round(nw, 3), round(nh, 3)

    # Identify node -> (tier_idx, col_idx) for lateral edge label gap computation
    node_col_loc: dict[str, tuple[int, int]] = {}
    for t_idx, tier in enumerate(tiers):
        if tier.get("type") == "columns":
            for c_idx, col in enumerate(tier.get("columns", [])):
                for nspec in col.get("nodes", []):
                    node_col_loc[nspec["id"]] = (t_idx, c_idx)

    # Detect lateral labeled edges between adjacent columns so column_gap stays wide enough
    min_col_gap_by_tier: dict[int, float] = {}
    for conn in spec.get("connections", []):
        if conn.get("type", "direct") == "direct" and conn.get("label"):
            s_loc = node_col_loc.get(conn.get("source", ""))
            t_loc = node_col_loc.get(conn.get("target", ""))
            if s_loc and t_loc and s_loc[0] == t_loc[0] and s_loc[1] != t_loc[1]:
                lw = float(metrics[f"conn:{conn['id']}"]["text_width_pt"])
                min_col_gap_by_tier[s_loc[0]] = max(min_col_gap_by_tier.get(s_loc[0], 0.0), lw + 26.0)

    # Detect peripheral/feedback channel lanes & legend horizontal clearance
    left_periph = [
        c for c in spec.get("connections", [])
        if c.get("type") in {"peripheral", "feedback"}
        and str(c.get("side", "right" if c.get("type") == "feedback" else "left")) == "left"
    ]
    right_periph = [
        c for c in spec.get("connections", [])
        if c.get("type") in {"peripheral", "feedback"}
        and str(c.get("side", "right" if c.get("type") == "feedback" else "left")) == "right"
    ]
    outer_gap = float(layout["outer_channel_gap"])
    outer_spacing = float(layout["outer_channel_spacing"])

    leg_enabled = bool(leg_cfg.get("enabled", True) and leg_cfg.get("items"))
    leg_pos = str(leg_cfg.get("position", "top-left"))
    leg_total_w = 0.0
    if leg_enabled:
        sample_len = float(leg_cfg.get("sample_length", 30))
        label_gap = float(leg_cfg.get("label_gap", 7))
        max_leg_lbl = max(float(metrics[f"leg:{i}"]["text_width_pt"]) + 8.0 for i in range(len(leg_cfg["items"])))
        leg_total_w = sample_len + label_gap + max_leg_lbl

    # Check if any columns tier defines headers or footers
    has_title = bool(spec.get("show_title") and spec.get("title"))
    title_h = (float(metrics["diagram:title"]["text_height_pt"]) + 8.0) if has_title else 0.0
    use_zones_early = bool(spec.get("zones")) or layout_mode == "modular_zoned" or bool(cont_cfg.get("enabled", False))
    first_tier_zoned = bool(spec.get("zones")) or (
        use_zones_early and bool(tiers) and (
            bool(tiers[0].get("zone_title"))
            or (layout_mode == "modular_zoned" and tiers[0].get("type", "row") == "row" and len(tiers[0].get("nodes", [])) >= 2)
        )
    )
    z_pad_top_early = float(cont_cfg.get("padding", [14.0, 34.0, 14.0, 14.0])[1])
    title_gap = (max(48.0, z_pad_top_early + 16.0) if first_tier_zoned else 14.0) if has_title else 0.0

    # Map node -> explicit zone index so stacked multi-zone layouts reserve clean inter-zone vertical gaps
    node_zone_idx: dict[str, int] = {}
    for zi, z in enumerate(spec.get("zones", [])):
        for nid in z.get("nodes", []):
            node_zone_idx[nid] = zi
    tier_zone_idx: dict[int, int | None] = {}
    for ti, tier in enumerate(tiers):
        t_nids: list[str] = []
        if tier.get("type", "row") == "row":
            t_nids = [n["id"] for n in tier.get("nodes", [])]
        elif tier.get("type") == "hub":
            t_nids = [tier["node"]["id"]]
        elif tier.get("type") == "columns":
            t_nids = [n["id"] for c in tier.get("columns", []) for n in c.get("nodes", [])]
        zset = {node_zone_idx[nid] for nid in t_nids if nid in node_zone_idx}
        tier_zone_idx[ti] = next(iter(zset)) if len(zset) == 1 else None

    # Determine column header placement per columns tier
    col_header_info: dict[int, dict[str, Any]] = {}
    for t_idx, tier in enumerate(tiers):
        if tier.get("type") == "columns":
            cols = tier.get("columns", [])
            has_hdr = any(c.get("header") for c in cols)
            has_ftr = any(c.get("footer") for c in cols)
            hdr_h = max((float(metrics[f"colhdr:{c['id']}"]["text_height_pt"]) + 6.0 for c in cols if c.get("header")), default=0.0)
            ftr_h = max((float(metrics[f"colftr:{c['id']}"]["text_height_pt"]) + 6.0 for c in cols if c.get("footer")), default=0.0)
            # If preceded by a hub tier (shared input) that splits into this columns tier, place headers above the shared input cleanly
            default_pos = "above_shared_input" if (t_idx == 1 and tiers[0].get("type") == "hub") else "above_columns"
            pos = str(tier.get("header_position", default_pos))
            col_header_info[t_idx] = {"has_hdr": has_hdr, "has_ftr": has_ftr, "hdr_h": hdr_h, "ftr_h": ftr_h, "pos": pos}

    # ------------------------------------------------------------------
    # Pass 2: Compute box dimensions & coordinates (content_driven vs legacy canvas_fill)
    # ------------------------------------------------------------------
    nodes: list[dict[str, Any]] = []
    node_map: dict[str, dict[str, Any]] = {}
    panels: list[dict[str, Any]] = []
    texts: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    groups: list[dict[str, Any]] = []
    crossings: list[dict[str, Any]] = []
    layout_warnings: list[str] = []
    badge_targets: list[tuple[dict[str, Any], str]] = []
    tier_column_rects: dict[int, list[tuple[str, float, float, float, float]]] = {}  # tier_idx -> [(col_id, cx, cw, top_y, bot_y)]

    default_tier_gap = float(layout["tier_gap"])
    default_col_row_gap = float(layout["column_row_gap"])
    use_zones = bool(spec.get("zones")) or layout_mode == "modular_zoned" or bool(cont_cfg.get("enabled", False))
    if badge_cfg.get("enabled", False):
        default_col_row_gap = max(default_col_row_gap, 24.0)
        default_tier_gap = max(default_tier_gap, 34.0)

    def _make_node_for_ext(nspec: dict[str, Any], box: list[float], plain: str, rich: list[dict[str, Any]], tfs: float, role: str) -> tuple[dict[str, Any], dict[str, Any]]:
        return _make_box_node(nspec, box, plain, rich, tfs, cfg, role=role)

    if layout_mode == "stencil_grid":
        from stencils import grid_boxes
        boxes, canvas_w, canvas_h = grid_boxes(spec, compiled_nodes, node_needed_size)
        for nid, box in boxes.items():
            plain, rich, tfs, nspec = compiled_nodes[nid]
            node, app = _make_box_node(nspec, box, plain, rich, tfs, cfg, role=node_roles[nid])
            nodes.append(node)
            node_map[nid] = node
            attach_node_ornaments(node, app, cfg, panels, nodes, groups)
            attach_node_icon(node, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
        if has_title:
            texts.append(_make_text_item("grid-title", spec["title"], [24, 8, canvas_w-48, 40], 20, cfg, align=2))
    elif layout_mode == "horizontal_chevron" and spec.get("stages"):
        ext = compile_horizontal_chevron_layout(spec, cfg, metrics, compiled_nodes, node_needed_size, _make_node_for_ext, _make_text_item)
        canvas_w, canvas_h = ext["canvas_w"], ext["canvas_h"]
        nodes, node_map, panels, texts, edges, groups = ext["nodes"], ext["node_map"], ext["panels"], ext["texts"], ext["edges"], ext["groups"]
    elif layout_mode == "swimlane" and spec.get("lanes"):
        ext = compile_swimlane_layout(spec, cfg, metrics, compiled_nodes, node_needed_size, _make_node_for_ext, _make_text_item)
        canvas_w, canvas_h = ext["canvas_w"], ext["canvas_h"]
        nodes, node_map, panels, texts, edges, groups = ext["nodes"], ext["node_map"], ext["panels"], ext["texts"], ext["edges"], ext["groups"]
    elif layout_mode == "ipo_three_column" and spec.get("columns"):
        ext = compile_ipo_layout(spec, cfg, metrics, compiled_nodes, node_needed_size, _make_node_for_ext, _make_text_item)
        canvas_w, canvas_h = ext["canvas_w"], ext["canvas_h"]
        nodes, node_map, panels, texts, edges, groups = ext["nodes"], ext["node_map"], ext["panels"], ext["texts"], ext["edges"], ext["groups"]
    elif sizing_mode == "content_driven":
        # Compute every tier's exact natural width and height from measured text + padding
        tier_plans: list[dict[str, Any]] = []
        for t_idx, tier in enumerate(tiers):
            ttype = tier.get("type", "row")
            gap_before = 0.0 if t_idx == 0 else float(tier.get("gap_before", default_tier_gap))
            if t_idx > 0 and spec.get("zones") and tier_zone_idx.get(t_idx) != tier_zone_idx.get(t_idx - 1):
                z_pad = cont_cfg.get("padding", [14.0, 34.0, 14.0, 14.0])
                gap_before = max(gap_before, float(z_pad[1]) + float(z_pad[3]) + 22.0)
            elif t_idx > 0 and use_zones and not spec.get("zones") and ttype == "row" and (tier.get("zone_title") or (layout_mode == "modular_zoned" and len(tier.get("nodes", [])) >= 2)):
                z_pad = cont_cfg.get("padding", [14.0, 34.0, 14.0, 14.0])
                gap_before = max(gap_before, float(z_pad[1]) + 22.0)
            if ttype == "columns" and col_header_info[t_idx]["has_hdr"] and col_header_info[t_idx]["pos"] == "above_columns":
                gap_before = max(gap_before, col_header_info[t_idx]["hdr_h"] + 16.0)

            if ttype == "row":
                row_nodes = tier.get("nodes", [])
                if not row_nodes:
                    raise ValueError(f"Tier '{tier.get('id', t_idx)}' has no nodes")
                gap = float(tier.get("gap", layout["node_gap"]))
                needed = [node_needed_size(n["id"]) for n in row_nodes]
                need_ws = [w for w, _ in needed]
                need_hs = [h for _, h in needed]
                if "width" in tier:
                    node_ws = [float(n.get("width", tier["width"])) for n in row_nodes]
                elif row_coord == "uniform_max":
                    normal_ws = [w for w in need_ws if w <= max_box_w]
                    uni_w = max(normal_ws) if normal_ws else max(need_ws)
                    node_ws = [float(n["width"]) if "width" in n else max(uni_w, nw) for n, nw in zip(row_nodes, need_ws)]
                else:
                    node_ws = [float(n["width"]) if "width" in n else nw for n, nw in zip(row_nodes, need_ws)]
                if "height" in tier:
                    row_h = float(tier["height"])
                else:
                    row_h = max(float(n["height"]) if "height" in n else nh for n, nh in zip(row_nodes, need_hs))
                node_hs = [float(n["height"]) if "height" in n else row_h for n in row_nodes]
                total_w = sum(node_ws) + gap * (len(row_nodes) - 1)
                tier_plans.append({"type": "row", "gap_before": gap_before, "gap": gap, "node_ws": node_ws, "node_hs": node_hs, "total_w": total_w, "height": max(node_hs)})

            elif ttype == "hub":
                nspec = tier["node"]
                nw, nh = node_needed_size(nspec["id"])
                hub_w = float(tier["width"]) if "width" in tier else (float(nspec["width"]) if "width" in nspec else nw)
                hub_h = float(tier["height"]) if "height" in tier else (float(nspec["height"]) if "height" in nspec else nh)
                tier_plans.append({"type": "hub", "gap_before": gap_before, "width": hub_w, "height": hub_h, "total_w": hub_w})

            elif ttype == "columns":
                cols = tier.get("columns", [])
                if not cols:
                    raise ValueError(f"Columns tier '{tier.get('id', t_idx)}' has no columns")
                base_col_gap = float(tier.get("column_gap", layout["column_gap"]))
                if use_zones and not spec.get("zones"):
                    base_col_gap = max(base_col_gap, 58.0)
                col_gap = max(base_col_gap, min_col_gap_by_tier.get(t_idx, 0.0))
                row_gap = float(tier.get("row_gap", default_col_row_gap))
                if badge_cfg.get("enabled", False):
                    row_gap = max(row_gap, 24.0)

                col_raw_ws: list[float] = []
                col_node_hs: list[list[float]] = []
                for col in cols:
                    c_nodes = col.get("nodes", [])
                    c_ws = []
                    c_hs = []
                    for nspec in c_nodes:
                        nw, nh = node_needed_size(nspec["id"])
                        c_ws.append(float(nspec["width"]) if "width" in nspec else nw)
                        c_hs.append(float(nspec["height"]) if "height" in nspec else nh)
                    if "width" in col:
                        cw = float(col["width"])
                    else:
                        cw = max(c_ws) if c_ws else min_box_w
                        # When a column divider is present, keep column width sufficient for its header/footer so text never collides with the divider.
                        if tier.get("divider"):
                            if col.get("header"):
                                cw = max(cw, min(max_box_w, float(metrics[f"colhdr:{col['id']}"]["text_width_pt"]) + 12.0))
                            if col.get("footer"):
                                cw = max(cw, min(max_box_w, float(metrics[f"colftr:{col['id']}"]["text_width_pt"]) + 12.0))
                    col_raw_ws.append(cw)
                    col_node_hs.append(c_hs)

                # Column width coordination: symmetric vs independent vs auto
                all_explicit = all("width" in c for c in cols)
                if all_explicit:
                    col_ws = list(col_raw_ws)
                elif col_coord == "symmetric":
                    normal_cws = [w for w in col_raw_ws if w <= max_box_w]
                    shared_w = max(normal_cws) if normal_cws else max(col_raw_ws)
                    col_ws = [float(c["width"]) if "width" in c else max(shared_w, rw) for c, rw in zip(cols, col_raw_ws)]
                elif col_coord == "independent":
                    col_ws = list(col_raw_ws)
                else:  # auto
                    min_cw = max(min(col_raw_ws), 1.0)
                    max_cw = max(col_raw_ws)
                    if len(cols) == 2 and (max_cw / min_cw) <= asym_ratio:
                        shared_w = max_cw
                        col_ws = [float(c["width"]) if "width" in c else shared_w for c in cols]
                    else:
                        col_ws = list(col_raw_ws)

                # Ensure gutter between adjacent columns clears any header/footer overhang when a divider is present
                if tier.get("divider") and len(cols) >= 2:
                    for c_idx in range(len(cols) - 1):
                        over_l = 0.0
                        over_r = 0.0
                        for key, pref in (("header", "colhdr"), ("footer", "colftr")):
                            if cols[c_idx].get(key):
                                tw = float(metrics[f"{pref}:{cols[c_idx]['id']}"]["text_width_pt"]) + 8.0
                                over_l = max(over_l, max(0.0, (tw - col_ws[c_idx]) / 2.0))
                            if cols[c_idx + 1].get(key):
                                tw = float(metrics[f"{pref}:{cols[c_idx + 1]['id']}"]["text_width_pt"]) + 8.0
                                over_r = max(over_r, max(0.0, (tw - col_ws[c_idx + 1]) / 2.0))
                        needed_gap = 2.0 * max(over_l, over_r) + 20.0
                        if needed_gap > col_gap:
                            col_gap = needed_gap

                # Row-by-row horizontal height alignment when columns have equal row counts
                counts = [len(c.get("nodes", [])) for c in cols]
                same_count = len(set(counts)) == 1 and counts[0] > 0
                align_rows = (row_h_coord == "align_rows" and same_count) or (
                    row_h_coord == "auto" and same_count and all(str(c.get("vertical_align", "top")) == "top" for c in cols)
                )
                if align_rows:
                    for r_i in range(counts[0]):
                        max_rh = max(col_node_hs[c_i][r_i] for c_i in range(len(cols)))
                        for c_i in range(len(cols)):
                            col_node_hs[c_i][r_i] = max_rh

                col_total_hs = [
                    (sum(hs) + row_gap * max(len(hs) - 1, 0)) if hs else 0.0
                    for hs in col_node_hs
                ]
                tier_h = max(col_total_hs) if col_total_hs else min_box_h
                total_w = sum(col_ws) + col_gap * (len(cols) - 1)
                tier_plans.append({
                    "type": "columns",
                    "gap_before": gap_before,
                    "col_gap": col_gap,
                    "row_gap": row_gap,
                    "col_ws": col_ws,
                    "col_node_hs": col_node_hs,
                    "total_w": total_w,
                    "height": tier_h,
                })

        # Compute compact overall content bounding box & margins
        content_w = max(tp["total_w"] for tp in tier_plans)
        if has_title:
            content_w = max(content_w, float(metrics["diagram:title"]["text_width_pt"]) + 16.0)
        # Ensure columns footers fit within content_w
        for t_idx, info in col_header_info.items():
            if info["has_ftr"]:
                cols = tiers[t_idx]["columns"]
                tp = tier_plans[t_idx]
                for c_idx, col in enumerate(cols):
                    if col.get("footer"):
                        fw = float(metrics[f"colftr:{col['id']}"]["text_width_pt"]) + 8.0
                        if fw > tp["col_ws"][c_idx]:
                            # Footer slightly wider than box: keep box compact, ensure canvas margin covers overhang
                            overhang = (fw - tp["col_ws"][c_idx]) / 2.0
                            canvas_pad_x = max(canvas_pad_x, overhang + 16.0)

        # Horizontal margins needed for peripheral channels & legend
        need_left = canvas_pad_x
        need_right = canvas_pad_x
        if left_periph:
            need_left = max(need_left, outer_gap + max(len(left_periph) - 1, 0) * outer_spacing + 20.0)
        if right_periph:
            need_right = max(need_right, outer_gap + max(len(right_periph) - 1, 0) * outer_spacing + 20.0)
        if leg_enabled:
            if leg_pos == "top-left" or leg_pos == "bottom-left":
                need_left = max(need_left, leg_total_w + 26.0)
            elif leg_pos == "top-right" or leg_pos == "bottom-right":
                need_right = max(need_right, leg_total_w + 26.0)

        # Check top & bottom extra height for title, above_shared_input column headers, and column footers
        top_hdr_extra = 0.0
        for t_idx, info in col_header_info.items():
            if info["has_hdr"] and info["pos"] == "above_shared_input":
                top_hdr_extra = max(top_hdr_extra, info["hdr_h"] + 10.0)
        bottom_ftr_extra = 0.0
        for t_idx, info in col_header_info.items():
            if info["has_ftr"]:
                bottom_ftr_extra = max(bottom_ftr_extra, info["ftr_h"] + 16.0)

        total_tiers_h = sum(tp["height"] + tp["gap_before"] for tp in tier_plans)
        need_top = canvas_pad_y + title_h + title_gap + top_hdr_extra
        need_bottom = canvas_pad_y + bottom_ftr_extra

        compact_w = need_left + content_w + need_right
        compact_h = need_top + total_tiers_h + need_bottom

        if compact_canvas and not explicit_canvas_w:
            canvas_w = round(compact_w, 1)
            content_left = need_left
        else:
            canvas_w = float(cfg["canvas"]["width"])
            if canvas_w < compact_w:
                canvas_w = round(compact_w, 1)
            extra_x = canvas_w - (need_left + content_w + need_right)
            content_left = need_left + extra_x / 2.0

        if compact_canvas and not explicit_canvas_h:
            canvas_h = round(compact_h, 1)
            y_start = need_top
        else:
            canvas_h = float(cfg["canvas"]["height"])
            if canvas_h < compact_h:
                canvas_h = round(compact_h, 1)
            extra_y = canvas_h - compact_h
            y_start = need_top + extra_y / 2.0

        diagram_cx = content_left + content_w / 2.0

        # Place title if enabled
        if has_title:
            t_fs = float(spec.get("title_font_size", typo["font_sizes"].get("title", 20)))
            title_y = y_start - top_hdr_extra - title_gap - title_h
            texts.append(
                _make_text_item(
                    "Title_Main",
                    str(spec["title"]),
                    [content_left, title_y, content_w, title_h],
                    t_fs,
                    cfg,
                    align=2,
                    bold=bool(spec.get("title_bold", False)),
                    z_order=20,
                )
            )

        # Place all tiers centered around diagram_cx
        y_cursor = y_start
        auto_zones: list[dict[str, Any]] = []
        wrap_columns_as_zones = bool(use_zones and not spec.get("zones"))
        step_counter = 0
        badge_fmt = str(badge_cfg.get("format", "numeric_02"))
        for t_idx, (tier, tp) in enumerate(zip(tiers, tier_plans)):
            y_cursor += tp["gap_before"]
            ttype = tp["type"]

            if ttype == "row":
                row_nodes = tier["nodes"]
                x_cur = diagram_cx - tp["total_w"] / 2.0
                for nspec, nw, nh in zip(row_nodes, tp["node_ws"], tp["node_hs"]):
                    plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                    ny = y_cursor + (tp["height"] - nh) / 2.0
                    node, app = _make_box_node(nspec, [x_cur, ny, nw, nh], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "default"))
                    nodes.append(node)
                    node_map[node["id"]] = node
                    attach_node_ornaments(node, app, cfg, panels, nodes, groups)
                    attach_node_icon(node, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
                    if nspec.get("badge"):
                        badge_targets.append((node, str(nspec["badge"])))
                    x_cur += nw + tp["gap"]
                if use_zones and not spec.get("zones") and (tier.get("zone_title") or (layout_mode == "modular_zoned" and len(row_nodes) >= 2)):
                    auto_zones.append({
                        "id": f"tier-{t_idx}",
                        "title": str(tier.get("zone_title", "数据输入" if t_idx == 0 else ("研究产出" if t_idx == len(tiers) - 1 else f"阶段 {t_idx + 1}"))),
                        "nodes": [n["id"] for n in row_nodes],
                    })

            elif ttype == "hub":
                nspec = tier["node"]
                plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                hx = diagram_cx - tp["width"] / 2.0
                node, app = _make_box_node(nspec, [hx, y_cursor, tp["width"], tp["height"]], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "hub"))
                nodes.append(node)
                node_map[node["id"]] = node
                attach_node_ornaments(node, app, cfg, panels, nodes, groups)
                attach_node_icon(node, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
                if nspec.get("badge"):
                    badge_targets.append((node, str(nspec["badge"])))
                elif badge_cfg.get("enabled", False) and not any(t.get("type") == "columns" for t in tiers):
                    step_counter += 1
                    badge_targets.append((node, format_badge_label(step_counter, badge_fmt)))

            elif ttype == "columns":
                cols = tier["columns"]
                x_cur = diagram_cx - tp["total_w"] / 2.0
                col_rects: list[tuple[str, float, float, float, float]] = []
                for c_idx, (col, cw, c_hs) in enumerate(zip(cols, tp["col_ws"], tp["col_node_hs"])):
                    c_nodes = col.get("nodes", [])
                    row_gap = tp["row_gap"]
                    col_total_h = sum(c_hs) + row_gap * max(len(c_nodes) - 1, 0)
                    col_align = str(col.get("vertical_align", "top"))
                    if col_align == "center":
                        cy = y_cursor + (tp["height"] - col_total_h) / 2.0
                        eff_gap = row_gap
                    elif col_align == "stretch" and len(c_nodes) > 1:
                        cy = y_cursor
                        eff_gap = (tp["height"] - sum(c_hs)) / (len(c_nodes) - 1)
                    else:
                        cy = y_cursor
                        eff_gap = row_gap

                    c_top = cy
                    for r_i, (nspec, nh) in enumerate(zip(c_nodes, c_hs)):
                        plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                        node, app = _make_box_node(nspec, [x_cur, cy, cw, nh], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "default"))
                        nodes.append(node)
                        node_map[node["id"]] = node
                        attach_node_ornaments(node, app, cfg, panels, nodes, groups)
                        attach_node_icon(node, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
                        if nspec.get("badge"):
                            badge_targets.append((node, str(nspec["badge"])))
                        elif badge_cfg.get("enabled", False):
                            badge_targets.append((node, format_badge_label(r_i + 1, badge_fmt)))
                        cy += nh + eff_gap
                    c_bot = cy - eff_gap if c_nodes else y_cursor
                    col_rects.append((col["id"], x_cur, cw, c_top, c_bot))

                    # Place column header & footer (when wrapping columns in Visio containers with header, container carries the title)
                    info = col_header_info[t_idx]
                    col_has_zone_hdr = wrap_columns_as_zones and bool(col.get("header"))
                    if col.get("header") and not col_has_zone_hdr:
                        hfs = float(col.get("header_font_size", typo["font_sizes"].get("column_header", 17)))
                        hw = max(cw, float(metrics[f"colhdr:{col['id']}"]["text_width_pt"]) + 8.0)
                        hx = x_cur + cw / 2.0 - hw / 2.0
                        hy = (y_start - info["hdr_h"] - 8.0) if info["pos"] == "above_shared_input" else (y_cursor - info["hdr_h"] - 8.0)
                        texts.append(_make_text_item(f"ColHeader_{col['id']}", str(col["header"]), [hx, hy, hw, info["hdr_h"]], hfs, cfg, align=2, z_order=20))
                    if col.get("footer"):
                        ffs = float(col.get("footer_font_size", typo["font_sizes"].get("column_footer", 14)))
                        fw = max(cw, float(metrics[f"colftr:{col['id']}"]["text_width_pt"]) + 8.0)
                        fx = x_cur + cw / 2.0 - fw / 2.0
                        fy = y_cursor + tp["height"] + (24.0 if wrap_columns_as_zones else 14.0)
                        texts.append(_make_text_item(f"ColFooter_{col['id']}", str(col["footer"]), [fx, fy, fw, info["ftr_h"]], ffs, cfg, align=2, z_order=20))

                    if wrap_columns_as_zones and c_nodes:
                        auto_zones.append({
                            "id": f"col-{col['id']}",
                            "title": str(col.get("header", col.get("zone_title", ""))),
                            "nodes": [n["id"] for n in c_nodes],
                            "padding": [12.0, 34.0 if col.get("header") else 14.0, 12.0, 12.0],
                        })

                    x_cur += cw + tp["col_gap"]
                tier_column_rects[t_idx] = col_rects

                # Place vertical dashed dividers between adjacent columns if requested
                if tier.get("divider"):
                    div_top = y_cursor
                    div_bot = y_cursor + tp["height"] + (col_header_info[t_idx]["ftr_h"] + (26.0 if wrap_columns_as_zones else 16.0) if col_header_info[t_idx]["has_ftr"] else 0.0)
                    for d_idx in range(len(col_rects) - 1):
                        _, lx, lw, _, _ = col_rects[d_idx]
                        _, rx, _, _, _ = col_rects[d_idx + 1]
                        mid_x = (lx + lw + rx) / 2.0
                        j_top = f"div-{t_idx}-{d_idx}-top"
                        j_bot = f"div-{t_idx}-{d_idx}-bot"
                        nodes.append(_make_junction(j_top, mid_x, div_top, 0.5, None))
                        nodes.append(_make_junction(j_bot, mid_x, div_bot, 0.5, None))
                        edges.append({
                            "id": f"Divider_{t_idx}_{d_idx}",
                            "kind": "connector",
                            "source": {"node": j_top, "port": "bottom"},
                            "target": {"node": j_bot, "port": "top"},
                            "style_key": "divider",
                            "z_order": 2,
                            "meaning": "Column separator divider",
                        })

            y_cursor += tp["height"]

        # Build Visio zone containers (explicit spec['zones'] or auto-synthesized modular zones)
        zones_to_build = list(spec.get("zones", [])) if spec.get("zones") else (auto_zones if use_zones else [])
        if zones_to_build:
            # Ensure vertical spacing accommodates zone headers when wrapping columns under a hub/row
            if wrap_columns_as_zones and any(z.get("title") for z in zones_to_build):
                col_t_indices = [i for i, t in enumerate(tiers) if t.get("type") == "columns"]
                if col_t_indices and col_t_indices[0] > 0:
                    # Push columns tier & everything below down by 16 pt so zone banner clears the bus_split comfortably
                    first_col_nodes = [n["id"] for c in tiers[col_t_indices[0]]["columns"] for n in c.get("nodes", [])]
                    min_col_y = min(node_map[nid]["box"][1] for nid in first_col_nodes)
                    shift_down = 24.0
                    for obj in nodes:
                        if obj["box"][1] >= min_col_y - 1.0:
                            obj["box"][1] = round(obj["box"][1] + shift_down, 3)
                    for obj in panels:
                        if obj["box"][1] >= min_col_y - 1.0:
                            obj["box"][1] = round(obj["box"][1] + shift_down, 3)
                    for obj in texts:
                        if obj["box"][1] >= min_col_y - 1.0:
                            obj["box"][1] = round(obj["box"][1] + shift_down, 3)
                    canvas_h = round(canvas_h + shift_down, 1)
            build_zone_containers(zones_to_build, node_map, cfg, panels, texts, _make_text_item, metrics=metrics)

        if badge_targets:
            attach_stage_badges(badge_targets, cfg, nodes)

    else:
        # ------------------------------------------------------------------
        # Legacy canvas_fill mode (strictly preserved for backward compatibility)
        # ------------------------------------------------------------------
        canvas_w = float(cfg["canvas"]["width"])
        canvas_h = float(cfg["canvas"]["height"])
        margin_l = float(layout["margin_left"])
        margin_r = float(layout["margin_right"])
        margin_t = float(layout["margin_top"])
        margin_b = float(layout["margin_bottom"])
        content_x = margin_l
        content_w = canvas_w - margin_l - margin_r
        if content_w <= 60:
            raise ValueError("Canvas width minus horizontal margins is too narrow")

        tier_heights: list[float] = []
        tier_gaps_before: list[float] = []
        for t_idx, tier in enumerate(tiers):
            ttype = tier.get("type", "row")
            role = tier.get("role", "tier1" if t_idx == 0 else ("output" if t_idx == len(tiers) - 1 and ttype == "row" else "default"))
            default_h, _ = _node_role_defaults(role, cfg)
            gap_before = 0.0 if t_idx == 0 else float(tier.get("gap_before", default_tier_gap))
            tier_gaps_before.append(gap_before)
            if ttype == "row":
                h = float(tier.get("height", default_h))
                for nspec in tier.get("nodes", []):
                    _, nh = node_needed_size(nspec["id"])
                    h = max(h, float(nspec["height"]) if "height" in nspec else nh)
                tier_heights.append(h)
            elif ttype == "hub":
                nspec = tier["node"]
                _, nh = node_needed_size(nspec["id"])
                h = float(tier.get("height", nspec.get("height", max(default_h, nh))))
                tier_heights.append(h)
            elif ttype == "columns":
                row_gap = float(tier.get("row_gap", default_col_row_gap))
                col_hs = []
                for col in tier.get("columns", []):
                    c_nodes = col.get("nodes", [])
                    ch = 0.0
                    for n_idx, nspec in enumerate(c_nodes):
                        _, nh = node_needed_size(nspec["id"])
                        val = float(nspec["height"]) if "height" in nspec else max(default_h, nh)
                        ch += val + (row_gap if n_idx > 0 else 0.0)
                    col_hs.append(ch)
                tier_heights.append(max(col_hs) if col_hs else default_h)

        avail_h = canvas_h - margin_t - margin_b
        total_h = sum(tier_heights)
        total_gaps = sum(tier_gaps_before)
        n_gaps = max(len(tiers) - 1, 0)
        scale_h = 1.0
        if total_h + total_gaps > avail_h + 0.5 and n_gaps > 0:
            min_gap = 24.0
            rem_for_gaps = avail_h - total_h
            if rem_for_gaps >= min_gap * n_gaps:
                ratio = rem_for_gaps / max(total_gaps, 1e-6)
                tier_gaps_before = [0.0 if i == 0 else g * ratio for i, g in enumerate(tier_gaps_before)]
            else:
                tier_gaps_before = [0.0 if i == 0 else min_gap for i in range(len(tiers))]
                scale_h = max(0.70, (avail_h - min_gap * n_gaps) / max(total_h, 1.0))
                tier_heights = [h * scale_h for h in tier_heights]

        y_cursor = margin_t
        for t_idx, tier in enumerate(tiers):
            y_cursor += tier_gaps_before[t_idx]
            ttype = tier.get("type", "row")
            role = tier.get("role", "tier1" if t_idx == 0 else ("output" if t_idx == len(tiers) - 1 and ttype == "row" else "default"))
            default_h, _ = _node_role_defaults(role, cfg)
            th = tier_heights[t_idx]
            if ttype == "row":
                row_nodes = tier.get("nodes", [])
                gap = float(tier.get("gap", layout["node_gap"]))
                weights = [float(n.get("weight", 1.0)) for n in row_nodes]
                usable_w = content_w - gap * (len(row_nodes) - 1)
                total_w_weight = sum(weights)
                x_cur = content_x
                if "width" in tier:
                    fixed_w = float(tier["width"])
                    x_cur = content_x + (content_w - (fixed_w * len(row_nodes) + gap * (len(row_nodes) - 1))) / 2.0
                for nspec, wt in zip(row_nodes, weights):
                    plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                    nw = float(nspec.get("width", tier.get("width", usable_w * (wt / total_w_weight))))
                    nh = float(nspec.get("height", th)) * (scale_h if "height" in nspec else 1.0)
                    ny = y_cursor + (th - nh) / 2.0
                    node, _ = _make_box_node(nspec, [x_cur, ny, nw, nh], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "default"))
                    nodes.append(node)
                    node_map[node["id"]] = node
                    x_cur += nw + gap
            elif ttype == "hub":
                nspec = tier["node"]
                plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                hub_w = min(float(tier.get("width", nspec.get("width", content_w * float(layout.get("hub_width_ratio", 0.6087))))), content_w)
                hx = content_x + (content_w - hub_w) / 2.0
                node, _ = _make_box_node(nspec, [hx, y_cursor, hub_w, th], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "hub"))
                nodes.append(node)
                node_map[node["id"]] = node
            elif ttype == "columns":
                cols = tier.get("columns", [])
                col_gap = float(tier.get("column_gap", layout["column_gap"]))
                row_gap = float(tier.get("row_gap", default_col_row_gap)) * scale_h
                weights = [float(c.get("weight", 1.0)) for c in cols]
                usable_w = content_w - col_gap * (len(cols) - 1)
                total_w_weight = sum(weights)
                x_cur = content_x
                for col, wt in zip(cols, weights):
                    cw = float(col.get("width", usable_w * (wt / total_w_weight)))
                    c_nodes = col.get("nodes", [])
                    node_hs = []
                    for nspec in c_nodes:
                        _, nh = node_needed_size(nspec["id"])
                        node_hs.append((float(nspec["height"]) if "height" in nspec else max(default_h, nh)) * scale_h)
                    col_total_h = sum(node_hs) + row_gap * max(len(c_nodes) - 1, 0)
                    col_align = str(col.get("vertical_align", "top"))
                    if col_align == "center":
                        cy, eff_gap = y_cursor + (th - col_total_h) / 2.0, row_gap
                    elif col_align == "stretch" and len(c_nodes) > 1:
                        cy, eff_gap = y_cursor, (th - sum(node_hs)) / (len(c_nodes) - 1)
                    else:
                        cy, eff_gap = y_cursor, row_gap
                    for nspec, nh in zip(c_nodes, node_hs):
                        plain, rich, tfs, _ = compiled_nodes[nspec["id"]]
                        node, _ = _make_box_node(nspec, [x_cur, cy, cw, nh], plain, rich, tfs, cfg, role=node_roles.get(nspec["id"], "default"))
                        nodes.append(node)
                        node_map[node["id"]] = node
                        cy += nh + eff_gap
                    x_cur += cw + col_gap
            y_cursor += th

    # Compute global bounding box of content boxes (for peripheral channel calculation)
    box_nodes_only = [n for n in nodes if n.get("kind", "box") in SEMANTIC_NODE_KINDS and not n.get("decorative")]
    min_box_x = min(n["box"][0] for n in box_nodes_only)
    max_box_x = max(n["box"][0] + n["box"][2] for n in box_nodes_only)
    if panels:
        min_panel_x = min(p["box"][0] for p in panels)
        max_panel_x = max(p["box"][0] + p["box"][2] for p in panels)
        min_box_x = min(min_box_x, min_panel_x)
        max_box_x = max(max_box_x, max_panel_x)

    # Invisible precision anchor size (0.1 pt << 1.5 pt stroke width -> zero visible dot, zero breakpoint)
    anchor_size = 0.1

    # ------------------------------------------------------------------
    # Pass 3: Compile semantic connections into orthogonal zero-overlap edges
    # ------------------------------------------------------------------
    periph_groups: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for conn in spec.get("connections", []):
        if conn.get("type") in {"peripheral", "feedback"}:
            side = str(conn.get("side", "right" if conn.get("type") == "feedback" else "left"))
            periph_groups.setdefault((conn["source"], side), []).append(conn)
    periph_plan: dict[str, tuple[int, str, float]] = {}
    peripheral_lanes = {"left": 0, "right": 0}
    for (src_id, side), group in periph_groups.items():
        ordered = sorted(group, key=lambda c: _center(node_map[c["target"]]["box"])[1])
        k = len(ordered)
        for idx_p, c in enumerate(ordered):
            lane = int(c.get("lane", peripheral_lanes[side]))
            peripheral_lanes[side] = max(peripheral_lanes[side], lane + 1)
            if k == 1:
                port_name = side
                frac = 0.5
            else:
                frac = round(0.70 - 0.40 * (idx_p / (k - 1)), 4)
                port_name = f"{side}_lane_{lane}"
                node_map[src_id].setdefault("ports", {})[port_name] = {"side": side, "fraction": frac}
            periph_plan[c["id"]] = (lane, port_name, frac)

    bus_ratio = float(layout.get("bus_ratio", 0.5))
    edge_label_offset = float(layout.get("edge_label_offset", 5))
    edge_label_h = float(layout.get("edge_label_height", 22))

    def _edge_obj(
        eid: str,
        src_node: str,
        src_port: str,
        tgt_node: str,
        tgt_port: str,
        *,
        kind: str = "connector",
        connector_type: str = "straight",
        style_key: str = "solid",
        waypoints: list[list[float]] | None = None,
        style_override: dict[str, Any] | None = None,
        meaning: str | None = None,
    ) -> dict[str, Any]:
        e: dict[str, Any] = {
            "id": eid,
            "kind": kind,
            "source": {"node": src_node, "port": src_port},
            "target": {"node": tgt_node, "port": tgt_port},
            "style_key": style_key,
            "z_order": 5,
        }
        if kind == "connector" and connector_type != "straight":
            e["connector_type"] = connector_type
        if kind == "polyline":
            e["route"] = {"orthogonal": True, "waypoints": [[round(p[0], 3), round(p[1], 3)] for p in (waypoints or [])]}
        if style_override:
            e["style"] = copy.deepcopy(style_override)
        if meaning:
            e["meaning"] = meaning
        return e

    for conn in spec.get("connections", []):
        cid = conn["id"]
        ctype = conn.get("type", "direct")
        default_sk = "feedback" if (ctype == "feedback" and "feedback" in edge_cfg) else ("dashed" if ctype in {"peripheral", "feedback"} else "solid")
        style_key = str(conn.get("style_key", default_sk))
        style_ov = conn.get("style")
        meaning = conn.get("meaning")

        if ctype == "direct":
            src_id = conn["source"]
            tgt_id = conn["target"]
            sbox = node_map[src_id]["box"]
            tbox = node_map[tgt_id]["box"]
            scx, scy = _center(sbox)
            tcx, tcy = _center(tbox)
            if "source_port" in conn and "target_port" in conn:
                sp, tp = conn["source_port"], conn["target_port"]
            elif abs(tcy - scy) < max(sbox[3], tbox[3]) * 0.55:
                sp, tp = ("right", "left") if tcx >= scx else ("left", "right")
            else:
                sp, tp = ("bottom", "top") if tcy >= scy else ("top", "bottom")

            aligned_v = sp in {"top", "bottom"} and tp in {"top", "bottom"} and abs(scx - tcx) < 0.5
            aligned_h = sp in {"left", "right"} and tp in {"left", "right"} and abs(scy - tcy) < 0.5
            label_y_ref = (scy + tcy) / 2.0
            if aligned_v or aligned_h or (layout_mode == "stencil_grid" and conn.get("connector_type") == "straight"):
                edges.append(_edge_obj(cid, src_id, sp, tgt_id, tp, kind="connector", connector_type="straight", style_key=style_key, style_override=style_ov, meaning=meaning))
            elif sp in {"left", "right"} and tp in {"left", "right"}:
                ov_top = max(sbox[1], tbox[1])
                ov_bot = min(sbox[1] + sbox[3], tbox[1] + tbox[3])
                if ov_bot - ov_top >= 12.0:
                    shared_y = (ov_top + ov_bot) / 2.0
                    s_frac = (shared_y - sbox[1]) / sbox[3]
                    t_frac = (shared_y - tbox[1]) / tbox[3]
                    sp_name = f"{sp}_align_{cid}"
                    tp_name = f"{tp}_align_{cid}"
                    node_map[src_id].setdefault("ports", {})[sp_name] = {"side": sp, "fraction": s_frac}
                    node_map[tgt_id].setdefault("ports", {})[tp_name] = {"side": tp, "fraction": t_frac}
                    label_y_ref = shared_y
                    edges.append(_edge_obj(cid, src_id, sp_name, tgt_id, tp_name, kind="polyline", style_key=style_key, style_override=style_ov, meaning=meaning))
                else:
                    # Prefer native PowerPoint elbow connector for simple bent box-to-box arrows
                    edges.append(_edge_obj(cid, src_id, sp, tgt_id, tp, kind="connector", connector_type="elbow", style_key=style_key, style_override=style_ov, meaning=meaning))
            else:
                # Prefer native PowerPoint elbow connector for simple L/Z box-to-box arrows
                edges.append(_edge_obj(cid, src_id, sp, tgt_id, tp, kind="connector", connector_type="elbow", style_key=style_key, style_override=style_ov, meaning=meaning))

            if conn.get("label"):
                lfs = float(conn.get("label_font_size", edge_label_fs))
                m_lbl = metrics[f"conn:{cid}"]
                lbl_w = float(m_lbl["text_width_pt"]) + 8.0
                lbl_h = max(edge_label_h, float(m_lbl["text_height_pt"]) + 4.0)
                if sp in {"left", "right"} and tp in {"left", "right"}:
                    x1 = sbox[0] + sbox[2] if sp == "right" else sbox[0]
                    x2 = tbox[0] if tp == "left" else tbox[0] + tbox[2]
                    lw = max(abs(x2 - x1) - 4.0, lbl_w)
                    lx = (x1 + x2) / 2.0 - lw / 2.0
                    ly = label_y_ref - edge_label_offset - lbl_h
                    texts.append(_make_text_item(f"label-{cid}", conn["label"], [lx, ly, lw, lbl_h], lfs, cfg, align=2))
                else:
                    y1 = sbox[1] + sbox[3] if sp == "bottom" else sbox[1]
                    y2 = tbox[1] if tp == "top" else tbox[1] + tbox[3]
                    lx = (scx + tcx) / 2.0 + 8
                    ly = (y1 + y2) / 2.0 - lbl_h / 2.0
                    texts.append(_make_text_item(f"label-{cid}", conn["label"], [lx, ly, lbl_w, lbl_h], lfs, cfg, align=1))

        elif ctype == "bus_merge":
            sources = list(conn["sources"])
            tgt_id = conn["target"]
            if not sources:
                raise ValueError(f"bus_merge '{cid}' requires at least one source")
            tbox = node_map[tgt_id]["box"]
            tx = _center(tbox)[0]
            if len(sources) == 1 and abs(_center(node_map[sources[0]]["box"])[0] - tx) < 1.0:
                edges.append(_edge_obj(cid, sources[0], "bottom", tgt_id, "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                continue
            y_src_max = max(node_map[s]["box"][1] + node_map[s]["box"][3] for s in sources)
            y_tgt = tbox[1]
            bus_y = float(conn.get("bus_y", y_src_max + (y_tgt - y_src_max) * bus_ratio))

            aligned = [s for s in sources if abs(_center(node_map[s]["box"])[0] - tx) < 1.0]
            if aligned:
                # Object integrity rule: keep aligned vertical arrow as ONE unbroken native bound connector
                s_align = aligned[0]
                pass_id = f"{cid}-pass"
                edges.append(_edge_obj(pass_id, s_align, "bottom", tgt_id, "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                others = sorted([s for s in sources if s != s_align], key=lambda s: _center(node_map[s]["box"])[0])
                if len(others) >= 2 and _center(node_map[others[0]]["box"])[0] < tx < _center(node_map[others[-1]]["box"])[0]:
                    # One continuous U-shaped collector bar across both outer sources
                    x_first = _center(node_map[others[0]]["box"])[0]
                    x_last = _center(node_map[others[-1]]["box"])[0]
                    u_id = f"{cid}-collector"
                    edges.append(_edge_obj(u_id, others[0], "bottom", others[-1], "bottom", kind="polyline", style_key="bus", waypoints=[[x_first, bus_y], [x_last, bus_y]]))
                    crossings.append({"edges": [pass_id, u_id], "point": [round(tx, 3), round(bus_y, 3)], "connected": True, "pass_through": pass_id})
                    for m_idx, s_mid in enumerate(others[1:-1]):
                        xm = _center(node_map[s_mid]["box"])[0]
                        jm_id = f"j-{cid}-m{m_idx}"
                        jm = _make_junction(jm_id, xm, bus_y, anchor_size, None)
                        nodes.append(jm); node_map[jm_id] = jm
                        m_eid = f"{cid}-in-m{m_idx}"
                        edges.append(_edge_obj(m_eid, s_mid, "bottom", jm_id, "top", kind="connector", style_key="bus"))
                elif others:
                    # All side sources are on one side of tx
                    jtx_id = f"j-{cid}-tx"
                    jtx = _make_junction(jtx_id, tx, bus_y, anchor_size, None)
                    nodes.append(jtx); node_map[jtx_id] = jtx
                    on_left = _center(node_map[others[0]]["box"])[0] < tx
                    s_out = others[0] if on_left else others[-1]
                    x_out = _center(node_map[s_out]["box"])[0]
                    l_id = f"{cid}-feeder"
                    edges.append(_edge_obj(l_id, s_out, "bottom", jtx_id, "left" if on_left else "right", kind="polyline", style_key="bus", waypoints=[[x_out, bus_y]]))
                    for m_idx, s_mid in enumerate([s for s in others if s != s_out]):
                        xm = _center(node_map[s_mid]["box"])[0]
                        jm_id = f"j-{cid}-m{m_idx}"
                        jm = _make_junction(jm_id, xm, bus_y, anchor_size, None)
                        nodes.append(jm); node_map[jm_id] = jm
                        edges.append(_edge_obj(f"{cid}-in-m{m_idx}", s_mid, "bottom", jm_id, "top", kind="connector", style_key="bus"))
            else:
                ordered = sorted(sources, key=lambda s: _center(node_map[s]["box"])[0])
                jtx_id = f"j-{cid}-tx"
                jtx = _make_junction(jtx_id, tx, bus_y, anchor_size, None)
                nodes.append(jtx); node_map[jtx_id] = jtx
                out_id = f"{cid}-out"
                edges.append(_edge_obj(out_id, jtx_id, "bottom", tgt_id, "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                if len(ordered) >= 2 and _center(node_map[ordered[0]]["box"])[0] < tx < _center(node_map[ordered[-1]]["box"])[0]:
                    x_first = _center(node_map[ordered[0]]["box"])[0]
                    x_last = _center(node_map[ordered[-1]]["box"])[0]
                    u_id = f"{cid}-collector"
                    edges.append(_edge_obj(u_id, ordered[0], "bottom", ordered[-1], "bottom", kind="polyline", style_key="bus", waypoints=[[x_first, bus_y], [x_last, bus_y]]))
                    for m_idx, s_mid in enumerate(ordered[1:-1]):
                        xm = _center(node_map[s_mid]["box"])[0]
                        jm_id = f"j-{cid}-m{m_idx}"
                        jm = _make_junction(jm_id, xm, bus_y, anchor_size, None)
                        nodes.append(jm); node_map[jm_id] = jm
                        edges.append(_edge_obj(f"{cid}-in-m{m_idx}", s_mid, "bottom", jm_id, "top", kind="connector", style_key="bus"))
                else:
                    on_left = _center(node_map[ordered[0]]["box"])[0] < tx
                    s_out = ordered[0] if on_left else ordered[-1]
                    x_out = _center(node_map[s_out]["box"])[0]
                    edges.append(_edge_obj(f"{cid}-feeder", s_out, "bottom", jtx_id, "left" if on_left else "right", kind="polyline", style_key="bus", waypoints=[[x_out, bus_y]]))
                    for m_idx, s_mid in enumerate([s for s in ordered if s != s_out]):
                        xm = _center(node_map[s_mid]["box"])[0]
                        jm_id = f"j-{cid}-m{m_idx}"
                        jm = _make_junction(jm_id, xm, bus_y, anchor_size, None)
                        nodes.append(jm); node_map[jm_id] = jm
                        edges.append(_edge_obj(f"{cid}-in-m{m_idx}", s_mid, "bottom", jm_id, "top", kind="connector", style_key="bus"))

        elif ctype == "bus_split":
            src_id = conn["source"]
            targets = list(conn["targets"])
            if not targets:
                raise ValueError(f"bus_split '{cid}' requires at least one target")
            sbox = node_map[src_id]["box"]
            sx = _center(sbox)[0]
            if len(targets) == 1 and abs(_center(node_map[targets[0]]["box"])[0] - sx) < 1.0:
                edges.append(_edge_obj(cid, src_id, "bottom", targets[0], "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                continue
            y_src = sbox[1] + sbox[3]
            y_tgt_min = min(node_map[t]["box"][1] for t in targets)
            bus_y = float(conn.get("bus_y", y_src + (y_tgt_min - y_src) * bus_ratio))

            aligned = [t for t in targets if abs(_center(node_map[t]["box"])[0] - sx) < 1.0]
            jsx_id = f"j-{cid}-sx"
            jsx = _make_junction(jsx_id, sx, bus_y, anchor_size, None)
            nodes.append(jsx); node_map[jsx_id] = jsx

            if aligned:
                # Object integrity rule: keep aligned center vertical arrow as ONE unbroken native bound connector
                t_align = aligned[0]
                edges.append(_edge_obj(f"{cid}-pass", src_id, "bottom", t_align, "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                rem_targets = [t for t in targets if t != t_align]
            else:
                edges.append(_edge_obj(f"{cid}-stem", src_id, "bottom", jsx_id, "top", kind="connector", style_key="bus"))
                rem_targets = list(targets)

            left_tgts = sorted([t for t in rem_targets if _center(node_map[t]["box"])[0] < sx], key=lambda t: _center(node_map[t]["box"])[0], reverse=True)
            right_tgts = sorted([t for t in rem_targets if _center(node_map[t]["box"])[0] > sx], key=lambda t: _center(node_map[t]["box"])[0])

            out_idx = 0
            for side_name, side_tgts, out_port, in_port in (
                ("L", left_tgts, "left", "right"),
                ("R", right_tgts, "right", "left"),
            ):
                if not side_tgts:
                    continue
                prev_j = jsx_id
                for inner_i, tid in enumerate(side_tgts[:-1]):
                    tx = _center(node_map[tid]["box"])[0]
                    ji_id = f"j-{cid}-{side_name}{inner_i}"
                    ji = _make_junction(ji_id, tx, bus_y, anchor_size, None)
                    nodes.append(ji); node_map[ji_id] = ji
                    edges.append(_edge_obj(f"{cid}-bus-{side_name}{inner_i}", prev_j, out_port, ji_id, in_port, kind="connector", style_key="bus"))
                    edges.append(_edge_obj(f"{cid}-out-{out_idx}", ji_id, "bottom", tid, "top", kind="connector", style_key=style_key, style_override=style_ov, meaning=meaning))
                    out_idx += 1
                    prev_j = ji_id
                t_outer = side_tgts[-1]
                tx_out = _center(node_map[t_outer]["box"])[0]
                edges.append(_edge_obj(f"{cid}-out-{out_idx}", prev_j, out_port, t_outer, "top", kind="polyline", style_key=style_key, waypoints=[[tx_out, bus_y]], style_override=style_ov, meaning=meaning))
                out_idx += 1

        elif ctype in {"peripheral", "feedback"}:
            src_id = conn["source"]
            tgt_id = conn["target"]
            side = str(conn.get("side", "right" if ctype == "feedback" else "left"))
            if side not in {"left", "right"}:
                raise ValueError(f"{ctype} '{cid}': side must be 'left' or 'right'")
            lane, src_port_name, src_frac = periph_plan[cid]

            sbox = node_map[src_id]["box"]
            tbox = node_map[tgt_id]["box"]
            src_y = float(conn.get("source_y", sbox[1] + sbox[3] * src_frac))
            tgt_y = float(conn.get("target_y", _center(tbox)[1]))
            if side == "left":
                channel_x = float(conn.get("channel_x", max(14.0, min_box_x - outer_gap - lane * outer_spacing)))
                src_x = sbox[0]
            else:
                channel_x = float(conn.get("channel_x", min(canvas_w - 14.0, max_box_x + outer_gap + lane * outer_spacing)))
                src_x = sbox[0] + sbox[2]

            edges.append(
                _edge_obj(
                    cid,
                    src_id,
                    src_port_name,
                    tgt_id,
                    side,
                    kind="polyline",
                    style_key=style_key,
                    waypoints=[[channel_x, src_y], [channel_x, tgt_y]],
                    style_override=style_ov,
                    meaning=meaning,
                )
            )
            if conn.get("label"):
                lfs = float(conn.get("label_font_size", periph_label_fs))
                m_lbl = metrics[f"conn:{cid}"]
                lw = float(m_lbl["text_width_pt"]) + 10.0
                lh = max(edge_label_h, float(m_lbl["text_height_pt"]) + 4.0)
                avail_stub = abs(channel_x - src_x) - 10.0
                if ctype == "feedback" or lw > avail_stub:
                    # Place label cleanly alongside the outer vertical return channel so it NEVER overlaps source/target boxes
                    ly = (src_y + tgt_y) / 2.0 - lh / 2.0
                    lx = (channel_x + 8.0) if side == "right" else max(4.0, channel_x - 8.0 - lw)
                    if side == "right" and lx + lw > canvas_w - 8.0:
                        canvas_w = round(lx + lw + 18.0, 1)
                    texts.append(_make_text_item(f"label-{cid}", conn["label"], [lx, ly, lw, lh], lfs, cfg, align=1 if side == "right" else 3))
                else:
                    mid_x = (src_x + channel_x) / 2.0
                    if side == "left":
                        lx = max(channel_x + 6.0, mid_x - lw / 2.0)
                        if lx + lw > src_x - 4.0:
                            lx = max(channel_x + 6.0, src_x - 4.0 - lw)
                    else:
                        lx = min(channel_x - 6.0 - lw, mid_x - lw / 2.0)
                        if lx < src_x + 4.0:
                            lx = min(channel_x - 6.0 - lw, src_x + 4.0)
                    ly = src_y - edge_label_offset - lh
                    texts.append(_make_text_item(f"label-{cid}", conn["label"], [lx, ly, lw, lh], lfs, cfg, align=2))

        elif ctype == "polyline":
            src_id = conn["source"]
            tgt_id = conn["target"]
            sp = str(conn.get("source_port", "bottom"))
            tp = str(conn.get("target_port", "top"))
            waypoints = conn.get("waypoints", [])
            edges.append(_edge_obj(cid, src_id, sp, tgt_id, tp, kind="polyline", style_key=style_key, waypoints=waypoints, style_override=style_ov, meaning=meaning))

        else:
            raise ValueError(f"Unsupported connection type '{ctype}'")

    # ------------------------------------------------------------------
    # Pass 4: Legend (editable native arrows + labels)
    # ------------------------------------------------------------------
    if leg_enabled:
        items = leg_cfg["items"]
        sample_len = float(leg_cfg.get("sample_length", 30))
        label_gap = float(leg_cfg.get("label_gap", 7))
        row_gap = float(leg_cfg.get("row_gap", 24))
        leg_fs = float(leg_cfg.get("font_size", typo["font_sizes"].get("legend", 15)))
        max_lbl_h = max(float(metrics[f"leg:{i}"]["text_height_pt"]) + 4.0 for i in range(len(items)))
        leg_h = max(float(leg_cfg.get("label_height", 22)), max_lbl_h)
        max_lbl_w = max(float(metrics[f"leg:{i}"]["text_width_pt"]) + 8.0 for i in range(len(items)))
        lbl_w = max_lbl_w
        total_leg_w = sample_len + label_gap + lbl_w
        total_leg_h = leg_h + row_gap * (len(items) - 1)

        if leg_pos == "top-left":
            lx = float(leg_cfg.get("x", 14))
            ly = float(leg_cfg.get("y", 42))
        elif leg_pos == "top-right":
            lx = float(leg_cfg.get("x", canvas_w - total_leg_w - 14))
            ly = float(leg_cfg.get("y", 42))
        elif leg_pos == "bottom-left":
            lx = float(leg_cfg.get("x", 14))
            ly = float(leg_cfg.get("y", canvas_h - total_leg_h - 16))
        elif leg_pos == "bottom-right":
            lx = float(leg_cfg.get("x", canvas_w - total_leg_w - 14))
            ly = float(leg_cfg.get("y", canvas_h - total_leg_h - 16))
        else:
            lx = float(leg_cfg.get("x", 14))
            ly = float(leg_cfg.get("y", 42))

        if leg_pos == "top-left" and lx + total_leg_w > min_box_x - 4:
            avail_lbl_w = max(48.0, min_box_x - 6 - lx - sample_len - label_gap)
            if avail_lbl_w < max_lbl_w:
                leg_fs = max(11.0, leg_fs * (avail_lbl_w / max_lbl_w))
                lbl_w = avail_lbl_w

        for i_idx, item in enumerate(items):
            ry = ly + i_idx * row_gap
            ay = ry + leg_h / 2.0
            a_start = f"leg-{i_idx}-s"
            a_end = f"leg-{i_idx}-e"
            nodes.append(_make_junction(a_start, lx, ay, 0.5, None))
            nodes.append(_make_junction(a_end, lx + sample_len, ay, 0.5, None))
            edges.append(_edge_obj(f"leg-{i_idx}-arrow", a_start, "right", a_end, "left", kind="connector", style_key=str(item.get("style_key", "solid"))))
            texts.append(_make_text_item(f"leg-{i_idx}-text", str(item["label"]), [lx + sample_len + label_gap, ry, lbl_w, leg_h], leg_fs, cfg, align=1))

    # Build edge_styles from resolved template
    edge_styles: dict[str, Any] = {}
    for ek in ("solid", "dashed", "bus", "divider", "feedback"):
        if ek in edge_cfg:
            edge_styles[ek] = copy.deepcopy(edge_cfg[ek])
            edge_styles[ek]["shadow"] = edge_cfg.get("shadow", False)

    # Auto-ensure all panels/nodes/texts fit cleanly inside canvas bounds when compact_canvas is enabled
    if panels and compact_canvas:
        all_boxes = [o["box"] for o in nodes + panels + texts if "box" in o]
        if all_boxes:
            min_x = min(b[0] for b in all_boxes)
            min_y = min(b[1] for b in all_boxes)
            shift_x = max(0.0, 14.0 - min_x)
            shift_y = max(0.0, 14.0 - min_y)
            if shift_x > 0.0 or shift_y > 0.0:
                for col_list in (nodes, panels, texts):
                    for o in col_list:
                        if "box" in o:
                            o["box"][0] = round(o["box"][0] + shift_x, 3)
                            o["box"][1] = round(o["box"][1] + shift_y, 3)
                for e in edges:
                    if e.get("route", {}).get("waypoints"):
                        e["route"]["waypoints"] = [[round(p[0] + shift_x, 3), round(p[1] + shift_y, 3)] for p in e["route"]["waypoints"]]
                for c in crossings:
                    c["point"] = [round(c["point"][0] + shift_x, 3), round(c["point"][1] + shift_y, 3)]
            max_x = max(b[0] + b[2] for b in [o["box"] for o in nodes + panels + texts if "box" in o])
            max_y = max(b[1] + b[3] for b in [o["box"] for o in nodes + panels + texts if "box" in o])
            if not explicit_canvas_w:
                canvas_w = round(max(canvas_w, max_x + 18.0), 1)
            if not explicit_canvas_h:
                canvas_h = round(max(canvas_h, max_y + 18.0), 1)

    measure_backends = sorted({m.get("backend", "unknown") for m in metrics.values()})
    scene: dict[str, Any] = {
        "schema_version": "routegraph.diagram.v1",
        "template": resolved["id"],
        "template_overrides": resolved["applied_overrides"],
        "canvas": [round(canvas_w, 3), round(canvas_h, 3)],
        "canvas_background": cfg["canvas"]["background"],
        "font": typo["latin_font"],
        "font_east_asian": typo["east_asian_font"],
        "edge_styles": edge_styles,
        "panels": panels,
        "nodes": nodes,
        "texts": texts,
        "edges": edges,
        "groups": groups,
        "crossings": crossings,
        "references": [],
        "uncertainties": [],
        "metadata": {
            "title": spec.get("title", ""),
            "generated_by": "route_layout.py",
            "template": resolved["id"],
            "template_version": resolved["version"],
            "layout_mode": layout_mode,
            "sizing_mode": sizing_mode,
            "text_measure_backend": measure_backends[0] if len(measure_backends) == 1 else measure_backends,
        },
    }
    if resolved.get("visual_style_id"):
        scene["visual_style"] = resolved["visual_style_id"]
        scene["metadata"]["visual_style"] = resolved["visual_style_id"]
    if resolved.get("design_resources"):
        scene["design_resources"] = resolved["design_resources"]
        scene["metadata"]["design_resources"] = resolved["design_resources"]
    scene["expected_inventory"] = {
        "nodes": [n["id"] for n in nodes],
        "edges": [e["id"] for e in edges],
        "texts": [t["id"] for t in texts],
    }
    if layout_warnings:
        scene["layout_warnings"] = layout_warnings
    return scene


def main() -> None:
    parser = argparse.ArgumentParser(description="Compile a parametric RouteGraph route-spec into a diagram.v1 scene (and optionally a render plan).")
    parser.add_argument("spec", type=Path, help="Input routegraph.route-spec.v1 JSON file")
    parser.add_argument("--template", type=str, default=None, help="Layout template ID (overrides spec.template)")
    parser.add_argument("--visual-style", type=str, default=None, help="Composable visual style preset ID")
    parser.add_argument("--color", type=str, default=None, help="Independent Color Library resource ID")
    parser.add_argument("--shape", type=str, default=None, help="Independent Shape Library resource ID")
    parser.add_argument("--arrow", type=str, default=None, help="Independent Arrow Library resource ID")
    parser.add_argument("--connector", type=str, default=None, help="Independent Connector Library resource ID")
    parser.add_argument("--typography", type=str, default=None, help="Independent Typography Library resource ID")
    parser.add_argument("--container", type=str, default=None, help="Independent Container Library resource ID")
    parser.add_argument("--spacing", type=str, default=None, help="Independent Spacing Library resource ID")
    parser.add_argument("--marker", type=str, default=None, help="Independent Marker Library resource ID")
    parser.add_argument("--annotation", type=str, default=None, help="Independent Annotation Library resource ID")
    parser.add_argument("--canvas", type=str, default=None, help="Independent Canvas Library resource ID")
    parser.add_argument("--overrides", type=Path, default=None, help="JSON file of template parameter overrides")
    parser.add_argument("--override", action="append", default=[], help="Inline override key.path=value")
    parser.add_argument("--measure-backend", choices=["auto", "com", "heuristic"], default=None, help="Text measurement backend")
    parser.add_argument("--out", type=Path, required=True, help="Output routegraph.diagram.v1 scene JSON path")
    parser.add_argument("--plan", type=Path, default=None, help="Optional compiled render-plan output JSON path")
    parser.add_argument("--overwrite", action="store_true", help="Allow overwriting existing output scene/plan files")
    args = parser.parse_args()

    spec = _read_json(args.spec)
    file_ov = _read_json(args.overrides) if args.overrides else {}
    cli_ov = parse_cli_overrides(args.override)
    combined_ov = deep_merge(file_ov, cli_ov)
    res_map = {
        k: v
        for k, v in (
            ("color", args.color),
            ("shape", args.shape),
            ("arrow", args.arrow),
            ("connector", args.connector),
            ("typography", args.typography),
            ("container", args.container),
            ("spacing", args.spacing),
            ("marker", args.marker),
            ("annotation", args.annotation),
            ("canvas", args.canvas),
        )
        if v
    }

    scene = compile_route_spec(
        spec,
        template_id=args.template,
        overrides=combined_ov,
        measure_backend=args.measure_backend,
        visual_style_id=args.visual_style,
        design_resources=res_map or None,
    )
    _write_json(args.out, scene, overwrite=args.overwrite)

    if args.plan:
        from diagram import compile_diagram
        plan = compile_diagram(scene, args.out, style={})
        _write_json(args.plan, plan, overwrite=args.overwrite)


if __name__ == "__main__":
    main()
