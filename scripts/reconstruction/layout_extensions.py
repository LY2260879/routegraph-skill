"""Modular layout extensions for RouteGraph v2.0.

Provides:
  - Node visual styling & native vector ornaments (left accent bar, Visio header band, stage badges)
  - Visio background zone containers (explicit `zones` or auto-zoned `modular_zoned`)
  - Dedicated layout builders: `horizontal_chevron`, `swimlane`, `ipo_three_column`

All shapes remain 100% native editable PowerPoint vector objects. Nodes stay at slide level
so PowerPoint native bound connectors (`BeginConnect`/`EndConnect`) auto-follow on drag.
Standard-library only.
"""
from __future__ import annotations

import copy
from typing import Any

from templates import parse_rich_text

# Text safe-area compensation per special native shape:
# (w_mult, h_mult, extra_pad_l, extra_pad_t, extra_pad_r, extra_pad_b, min_w, min_h)
SPECIAL_SHAPE_SAFE_AREA: dict[str, tuple[float, float, float, float, float, float, float, float]] = {
    "parallelogram": (1.14, 1.04, 14.0, 0.0, 14.0, 0.0, 124.0, 38.0),
    "cylinder": (1.04, 1.18, 4.0, 15.0, 4.0, 4.0, 118.0, 52.0),
    "diamond": (1.42, 1.48, 0.0, 0.0, 0.0, 0.0, 130.0, 56.0),
    "predefined_process": (1.08, 1.02, 14.0, 0.0, 14.0, 0.0, 128.0, 38.0),
    "document": (1.03, 1.16, 2.0, 0.0, 2.0, 10.0, 116.0, 46.0),
    "multi_document": (1.10, 1.22, 6.0, 6.0, 10.0, 12.0, 126.0, 52.0),
    "hexagon": (1.14, 1.04, 14.0, 0.0, 14.0, 0.0, 126.0, 40.0),
    "pill": (1.04, 1.02, 10.0, 0.0, 10.0, 0.0, 118.0, 36.0),
    "note": (1.04, 1.04, 4.0, 2.0, 10.0, 2.0, 116.0, 38.0),
    "merge_node": (1.00, 1.00, 0.0, 0.0, 0.0, 0.0, 34.0, 34.0),
}

from stencils import NATIVE
for _kind, _entry in NATIVE.items():
    _area = _entry["text_safe_area"]
    SPECIAL_SHAPE_SAFE_AREA[_kind] = (1 / _area["width_ratio"], 1 / _area["height_ratio"],
                                      *_area["extra_padding_pt"], *_entry["min_size_pt"])

SUPPORTED_VECTOR_ICONS = {
    "icon-vector-data",
    "icon-vector-doc",
    "icon-vector-model",
    "icon-vector-trend",
    "icon-vector-pie",
    "icon-vector-target",
    "icon-vector-loop",
    "icon-vector-station",
}


def normalize_icon_spec(raw: Any) -> dict[str, Any] | None:
    if not raw:
        return None
    if isinstance(raw, str):
        icon_id = raw
        cfg_d: dict[str, Any] = {}
    elif isinstance(raw, dict) and raw.get("id"):
        icon_id = str(raw["id"])
        cfg_d = raw
    else:
        return None
    if icon_id not in SUPPORTED_VECTOR_ICONS:
        raise ValueError(f"Unknown scientific vector icon '{icon_id}'. Supported: {sorted(SUPPORTED_VECTOR_ICONS)}")
    placement = str(cfg_d.get("placement", "inside-left"))
    if placement not in {"inside-left", "inside-right", "outside-left", "outside-top"}:
        raise ValueError(f"Unsupported icon placement '{placement}'")
    return {
        "id": icon_id,
        "placement": placement,
        "size_pt": float(cfg_d.get("size_pt", 16.0)),
        "color": cfg_d.get("color"),
        "stroke_width": float(cfg_d.get("stroke_width", 1.15)),
        "native_group": bool(cfg_d.get("native_group", True)),
    }


def special_shape_extra_padding(kind: str) -> tuple[float, float, float, float]:
    spec = SPECIAL_SHAPE_SAFE_AREA.get(kind)
    if not spec:
        return (0.0, 0.0, 0.0, 0.0)
    return (spec[2], spec[3], spec[4], spec[5])


def special_shape_adjust_size(kind: str, base_w: float, base_h: float) -> tuple[float, float]:
    spec = SPECIAL_SHAPE_SAFE_AREA.get(kind)
    if not spec:
        return base_w, base_h
    w_mult, h_mult, _, _, _, _, min_w, min_h = spec
    if kind == "merge_node":
        side = max(min_w, base_w, base_h)
        return round(side, 3), round(side, 3)
    return round(max(min_w, base_w * w_mult), 3), round(max(min_h, base_h * h_mult), 3)


def attach_node_icon(
    node: dict[str, Any],
    icon_spec: dict[str, Any] | None,
    cfg: dict[str, Any],
    extra_nodes: list[dict[str, Any]],
    extra_edges: list[dict[str, Any]],
    groups: list[dict[str, Any]],
) -> None:
    """Render a pure native PowerPoint vector scientific icon attached to a node.

    When `native_group=True` (default), groups the node + icon primitives into a native
    PowerPoint `<p:grpSp>` so dragging the node in PowerPoint moves the icon together
    while preserving 100% bound native connector auto-follow (verified in live PowerPoint COM).
    """
    if not icon_spec:
        return
    nid = node["id"]
    x, y, w, h = node["box"]
    sz = float(icon_spec["size_pt"])
    sw = float(icon_spec["stroke_width"])
    stroke_c = str(icon_spec.get("color") or node.get("stroke") or cfg["node"].get("accent_color", "1E293B"))
    fill_soft = str(cfg["node"].get("highlight_fill") or "F3F4F6")
    if fill_soft.upper() == "FFFFFF":
        fill_soft = "F1F5F9"
    placement = icon_spec["placement"]

    if placement == "inside-left":
        ix = x + 10.0 + (float(cfg["node"].get("accent_bar_width", 0.0)) if node.get("highlight") else 0.0)
        iy = y + (h - sz) / 2.0
    elif placement == "inside-right":
        ix = x + w - sz - 10.0
        iy = y + (h - sz) / 2.0
    elif placement == "outside-left":
        ix = x - sz - 8.0
        iy = y + (h - sz) / 2.0
    else:  # outside-top
        ix = x + (w - sz) / 2.0
        iy = y - sz - 6.0

    created_ids: list[str] = []
    icon_id = icon_spec["id"]

    def _add_part(suffix: str, kind: str, box: list[float], fill: str | None, stroke: str | None, z: int = 13, cr: float | None = None) -> str:
        pid = f"{nid}__icon_{suffix}"
        obj: dict[str, Any] = {
            "id": pid,
            "kind": kind,
            "decorative": True,
            "icon_owner": nid,
            "box": [round(float(v), 3) for v in box],
            "shadow": False,
            "z_order": z,
        }
        if cr is not None and kind == "round_rect":
            obj["corner_radius"] = cr
        if fill is not None:
            obj["fill"] = fill
        if stroke is not None:
            obj["stroke"] = stroke
            obj["stroke_width"] = sw
            obj["stroke_dash"] = "solid"
        extra_nodes.append(obj)
        created_ids.append(pid)
        return pid

    if icon_id == "icon-vector-data":
        _add_part("cyl", "cylinder", [ix, iy, sz, sz], fill_soft, stroke_c, z=13)
    elif icon_id == "icon-vector-doc":
        _add_part("pg", "document", [ix + sz * 0.08, iy, sz * 0.84, sz], "FFFFFF", stroke_c, z=13)
        _add_part("l1", "box", [ix + sz * 0.24, iy + sz * 0.30, sz * 0.52, max(1.2, sz * 0.08)], stroke_c, None, z=14)
        _add_part("l2", "box", [ix + sz * 0.24, iy + sz * 0.52, sz * 0.42, max(1.2, sz * 0.08)], stroke_c, None, z=14)
    elif icon_id == "icon-vector-model":
        _add_part("out", "round_rect", [ix, iy, sz, sz], fill_soft, stroke_c, z=13, cr=0.18)
        _add_part("in", "diamond", [ix + sz * 0.24, iy + sz * 0.24, sz * 0.52, sz * 0.52], stroke_c, stroke_c, z=14)
    elif icon_id == "icon-vector-target":
        _add_part("r1", "ellipse", [ix, iy, sz, sz], "FFFFFF", stroke_c, z=13)
        _add_part("r2", "ellipse", [ix + sz * 0.22, iy + sz * 0.22, sz * 0.56, sz * 0.56], fill_soft, stroke_c, z=14)
        _add_part("r3", "ellipse", [ix + sz * 0.40, iy + sz * 0.40, sz * 0.20, sz * 0.20], stroke_c, None, z=15)
    elif icon_id == "icon-vector-pie":
        _add_part("c", "ellipse", [ix, iy, sz, sz], fill_soft, stroke_c, z=13)
        _add_part("h", "box", [ix + sz * 0.04, iy + sz * 0.47, sz * 0.92, max(1.1, sz * 0.07)], stroke_c, None, z=14)
        _add_part("v", "box", [ix + sz * 0.47, iy + sz * 0.04, max(1.1, sz * 0.07), sz * 0.46], stroke_c, None, z=14)
    elif icon_id == "icon-vector-trend":
        _add_part("bg", "round_rect", [ix, iy, sz, sz], "FFFFFF", stroke_c, z=13, cr=0.10)
        _add_part("b1", "box", [ix + sz * 0.18, iy + sz * 0.58, sz * 0.16, sz * 0.26], stroke_c, None, z=14)
        _add_part("b2", "box", [ix + sz * 0.42, iy + sz * 0.40, sz * 0.16, sz * 0.44], stroke_c, None, z=14)
        _add_part("b3", "box", [ix + sz * 0.66, iy + sz * 0.22, sz * 0.16, sz * 0.62], stroke_c, None, z=14)
    elif icon_id == "icon-vector-loop":
        _add_part("ring", "ellipse", [ix + sz * 0.06, iy + sz * 0.06, sz * 0.88, sz * 0.88], "FFFFFF", stroke_c, z=13)
        _add_part("dot1", "ellipse", [ix + sz * 0.38, iy - sz * 0.04, sz * 0.24, sz * 0.24], stroke_c, None, z=14)
        _add_part("dot2", "ellipse", [ix + sz * 0.38, iy + sz * 0.80, sz * 0.24, sz * 0.24], stroke_c, None, z=14)
    elif icon_id == "icon-vector-station":
        _add_part("base", "hexagon", [ix + sz * 0.12, iy + sz * 0.46, sz * 0.76, sz * 0.50], fill_soft, stroke_c, z=13)
        _add_part("mast", "box", [ix + sz * 0.46, iy + sz * 0.14, max(1.3, sz * 0.09), sz * 0.36], stroke_c, None, z=14)
        _add_part("tip", "ellipse", [ix + sz * 0.36, iy, sz * 0.28, sz * 0.28], stroke_c, None, z=15)

    if created_ids:
        existing = next((g for g in groups if nid in g.get("members", [])), None)
        if existing is not None:
            existing["members"].extend(created_ids)
            if icon_spec.get("native_group") and not any(m.startswith(("bg-", "hdr-")) for m in existing["members"]):
                existing["native_group"] = True
        else:
            groups.append({
                "id": f"grp-{nid}",
                "members": [nid] + created_ids,
                "native_group": bool(icon_spec.get("native_group", True)),
            })


def effective_node_appearance(
    nspec: dict[str, Any],
    role: str,
    cfg: dict[str, Any],
) -> dict[str, Any]:
    """Compute effective shape kind, corner radius, fill, stroke, and ornaments for a node."""
    node_cfg = cfg["node"]
    typo = cfg["typography"]
    is_highlight = bool(nspec.get("highlight", False))
    role_styles = node_cfg.get("role_styles", {})
    rstyle = role_styles.get(role, {}) if isinstance(role_styles, dict) else {}

    # Shape kind
    if "kind" in nspec:
        kind = str(nspec["kind"])
    elif role == "decision":
        kind = "diamond"
    elif "shape_kind" in rstyle:
        kind = str(rstyle["shape_kind"])
    else:
        kind = str(node_cfg.get("shape_kind", node_cfg.get("kind", "box")))

    corner_radius = float(
        nspec.get(
            "corner_radius",
            rstyle.get("corner_radius", node_cfg.get("corner_radius", 0.0)),
        )
    )

    card_style = str(nspec.get("card_style", node_cfg.get("card_style", "plain")))
    emphasis_mode = str(node_cfg.get("emphasis_mode", "title_bold"))

    # Fill & stroke
    if "fill" in nspec:
        fill = nspec["fill"]
    elif is_highlight and node_cfg.get("highlight_fill") is not None:
        fill = node_cfg["highlight_fill"]
    elif "fill" in rstyle:
        fill = rstyle["fill"]
    else:
        fill = node_cfg.get("fill", "FFFFFF")

    if "stroke" in nspec:
        stroke = nspec["stroke"]
    elif card_style == "borderless":
        stroke = None
    elif is_highlight and node_cfg.get("highlight_stroke") is not None:
        stroke = node_cfg["highlight_stroke"]
    elif "stroke" in rstyle:
        stroke = rstyle["stroke"]
    else:
        stroke = node_cfg.get("stroke", "000000")

    accent_color = str(nspec.get("accent_color", node_cfg.get("accent_color", stroke or "000000")))
    accent_bar_w = float(node_cfg.get("accent_bar_width", 0.0))

    has_accent_bar = False
    if kind in {"box", "round_rect"} and accent_bar_w > 0.0:
        if card_style == "accent_left":
            has_accent_bar = True
        elif is_highlight and emphasis_mode == "accent_left_bar":
            has_accent_bar = True

    # Header band applies to multi-line cards when card_style=="header_band" or highlighted header_band
    has_header_band = False
    if kind in {"box", "round_rect"}:
        if card_style == "header_band":
            has_header_band = True
        elif is_highlight and emphasis_mode == "header_band":
            has_header_band = True

    header_fill = str(
        node_cfg.get("highlight_header_fill", accent_color)
        if is_highlight
        else node_cfg.get("header_band_fill", "E9ECEF")
    )
    header_text_color = str(
        node_cfg.get("highlight_header_text_color", "FFFFFF")
        if is_highlight
        else node_cfg.get("header_band_text_color", typo["text_color"])
    )

    return {
        "kind": kind,
        "corner_radius": corner_radius,
        "fill": fill,
        "stroke": stroke,
        "card_style": card_style,
        "emphasis_mode": emphasis_mode,
        "accent_color": accent_color,
        "accent_bar_width": accent_bar_w if has_accent_bar else 0.0,
        "has_accent_bar": has_accent_bar,
        "has_header_band": has_header_band,
        "header_fill": header_fill,
        "header_text_color": header_text_color,
        "is_highlight": is_highlight,
    }


def attach_node_ornaments(
    node: dict[str, Any],
    app: dict[str, Any],
    cfg: dict[str, Any],
    panels: list[dict[str, Any]],
    extra_nodes: list[dict[str, Any]],
    groups: list[dict[str, Any]],
) -> None:
    """Attach native PowerPoint accent bars or Visio header bands cleanly without breaking connector binding."""
    nid = node["id"]
    x, y, w, h = node["box"]
    kind = node.get("kind", "box")
    members = [nid]

    if app["has_header_band"] and len(node.get("rich_text", [])) >= 2 and kind in {"box", "round_rect"}:
        # True 2-zone Visio card: background fill + top header strip at z_order 7-8 under transparent-fill main box (z_order 10)
        p0_fs = float(node["rich_text"][0].get("font_size", node.get("font_size", 16)))
        hdr_h = min(h * 0.48, max(22.0, p0_fs * 1.42 + 7.0))
        bg_id = f"bg-{nid}"
        hdr_id = f"hdr-{nid}"
        bg_panel: dict[str, Any] = {
            "id": bg_id,
            "kind": kind,
            "box": [round(x, 3), round(y, 3), round(w, 3), round(h, 3)],
            "fill": app["fill"] or "FFFFFF",
            "shadow": False,
            "z_order": 7,
        }
        if kind == "round_rect":
            bg_panel["corner_radius"] = app["corner_radius"]
        hdr_panel: dict[str, Any] = {
            "id": hdr_id,
            "kind": "box",
            "box": [round(x + 1.0, 3), round(y + 1.0, 3), round(max(4.0, w - 2.0), 3), round(hdr_h, 3)],
            "fill": app["header_fill"],
            "shadow": False,
            "z_order": 8,
        }
        panels.append(bg_panel)
        panels.append(hdr_panel)
        node["fill"] = None
        node["vertical_align"] = "top"
        pad = list(node.get("padding", [11.34, 7.09, 11.34, 7.09]))
        pad[1] = 4.0
        node["padding"] = pad
        # Recolor first paragraph for header band contrast and separate body cleanly below band
        p0 = node["rich_text"][0]
        p0["color"] = app["header_text_color"]
        p0["bold"] = True
        for r in p0.get("runs", []):
            r["color"] = app["header_text_color"]
            r["bold"] = True
        if len(node["rich_text"]) >= 2:
            node["rich_text"][1]["space_before"] = max(float(node["rich_text"][1].get("space_before", 3.0)), 8.5)
        members.extend([bg_id, hdr_id])

    elif app["has_accent_bar"] and app["accent_bar_width"] > 0.0 and kind in {"box", "round_rect"}:
        bw = float(app["accent_bar_width"])
        inset_y = 3.0 if kind == "round_rect" else 1.0
        bar_id = f"{nid}__accent"
        extra_nodes.append(
            {
                "id": bar_id,
                "kind": "box",
                "decorative": True,
                "box": [round(x + 1.5, 3), round(y + inset_y, 3), round(bw, 3), round(max(6.0, h - 2.0 * inset_y), 3)],
                "fill": app["accent_color"],
                "shadow": False,
                "z_order": 12,
            }
        )
        members.append(bar_id)

    if len(members) > 1:
        groups.append({"id": f"grp-{nid}", "members": members})


def format_badge_label(index_1based: int, fmt: str) -> str:
    if fmt == "stage_short":
        return f"S{index_1based}"
    if fmt == "numeric_plain":
        return str(index_1based)
    if fmt == "alpha_upper":
        idx = max(0, (index_1based - 1) % 26)
        return chr(ord("A") + idx)
    return f"{index_1based:02d}"


def attach_stage_badges(
    badge_targets: list[tuple[dict[str, Any], str]],
    cfg: dict[str, Any],
    extra_nodes: list[dict[str, Any]],
) -> None:
    """Attach native PowerPoint marker badges at the top-left corner of step nodes."""
    badge_cfg = cfg.get("badge", {})
    if not badge_cfg.get("enabled", False):
        return
    typo = cfg["typography"]
    b_kind = str(badge_cfg.get("shape_kind", "pill"))
    b_fill = str(badge_cfg.get("fill", cfg["node"].get("accent_color", "1F2937")))
    b_txt = str(badge_cfg.get("text_color", "FFFFFF"))
    b_w = float(badge_cfg.get("width_pt", 22.0))
    b_h = float(badge_cfg.get("height_pt", 16.0))
    b_fs = float(badge_cfg.get("font_size", typo["font_sizes"].get("stage_badge", 10.5)))

    for node, label_text in badge_targets:
        nx, ny, nw, _ = node["box"]
        w_use = max(b_w, len(label_text) * b_fs * 0.65 + 8.0)
        bx = nx + 6.0
        by = ny - b_h * 0.55
        plain, rich = parse_rich_text(
            label_text,
            font_size=b_fs,
            color=b_txt,
            muted_color=b_txt,
            bold=True,
            align=2,
            space_before=0.0,
            latin_font=typo["latin_font"],
            east_asian_font=typo["east_asian_font"],
            auto_normalize_ranges=False,
        )
        b_node: dict[str, Any] = {
            "id": f"{node['id']}__badge",
            "kind": b_kind,
            "decorative": True,
            "box": [round(bx, 3), round(by, 3), round(w_use, 3), round(b_h, 3)],
            "fill": b_fill,
            "shadow": False,
            "padding": [1, 0, 1, 0],
            "vertical_align": "middle",
            "text": plain,
            "rich_text": rich,
            "font_size": b_fs,
            "color": b_txt,
            "bold": True,
            "align": 2,
            "font_latin": typo["latin_font"],
            "font_east_asian": typo["east_asian_font"],
            "z_order": 14,
        }
        if b_kind == "round_rect":
            b_node["corner_radius"] = float(badge_cfg.get("corner_radius", 0.25))
        extra_nodes.append(b_node)


def build_zone_containers(
    zones: list[dict[str, Any]],
    node_map: dict[str, dict[str, Any]],
    cfg: dict[str, Any],
    panels: list[dict[str, Any]],
    texts: list[dict[str, Any]],
    make_text_fn: Any,
    metrics: dict[str, Any] | None = None,
) -> list[list[float]]:
    """Build Visio-style background zone containers around node groups. Returns list of container boxes."""
    cont_cfg = cfg.get("container", {})
    typo = cfg["typography"]
    shape_kind = str(cont_cfg.get("shape_kind", "round_rect"))
    corner_radius = float(cont_cfg.get("corner_radius", 0.04))
    fill = cont_cfg.get("fill", "F8F9FA")
    stroke_enabled = bool(cont_cfg.get("stroke_enabled", True))
    stroke = cont_cfg.get("stroke", "CBD5E1") if stroke_enabled else None
    stroke_w = float(cont_cfg.get("stroke_width", 0.9))
    stroke_dash = str(cont_cfg.get("stroke_dash", "dash"))
    header_style = str(cont_cfg.get("header_style", "pill_tag"))
    header_fill = str(cont_cfg.get("header_fill", "E2E8F0"))
    header_txt_color = str(cont_cfg.get("header_text_color", typo["text_color"]))
    header_h = float(cont_cfg.get("header_height", 24.0))
    pad = list(cont_cfg.get("padding", [14.0, 28.0, 14.0, 14.0]))
    z_fs = float(typo["font_sizes"].get("zone_header", 13.5))

    created_boxes: list[list[float]] = []
    for z_idx, zone in enumerate(zones):
        member_ids = [nid for nid in zone.get("nodes", []) if nid in node_map]
        if not member_ids:
            continue
        boxes = [node_map[nid]["box"] for nid in member_ids]
        zpad = list(zone.get("padding", pad))
        has_title = bool(zone.get("title"))
        top_pad = float(zpad[1]) if has_title else min(float(zpad[1]), 14.0)
        x0 = min(b[0] for b in boxes) - float(zpad[0])
        y0 = min(b[1] for b in boxes) - top_pad
        x1 = max(b[0] + b[2] for b in boxes) + float(zpad[2])
        y1 = max(b[1] + b[3] for b in boxes) + float(zpad[3])
        cw = x1 - x0
        ch = y1 - y0
        zid = str(zone.get("id", f"zone-{z_idx}"))
        z_order_base = int(zone.get("z_order", 1))

        p_body: dict[str, Any] = {
            "id": f"zone-{zid}",
            "kind": shape_kind,
            "box": [round(x0, 3), round(y0, 3), round(cw, 3), round(ch, 3)],
            "fill": zone.get("fill", fill),
            "shadow": False,
            "z_order": z_order_base,
        }
        if shape_kind == "round_rect":
            p_body["corner_radius"] = corner_radius
        if zone.get("stroke", stroke):
            p_body["stroke"] = zone.get("stroke", stroke)
            p_body["stroke_width"] = float(zone.get("stroke_width", stroke_w))
            p_body["stroke_dash"] = str(zone.get("stroke_dash", stroke_dash))
        panels.append(p_body)
        created_boxes.append(p_body["box"])

        if has_title:
            title_str = str(zone["title"])
            hstyle = str(zone.get("header_style", header_style))
            z_hfill = str(zone.get("header_fill", header_fill))
            z_htxt = str(zone.get("header_text_color", header_txt_color))
            if hstyle == "top_banner":
                bh = float(zone.get("header_height", header_h))
                panels.append(
                    {
                        "id": f"zonehdr-{zid}",
                        "kind": "box",
                        "box": [round(x0 + 0.5, 3), round(y0 + 0.5, 3), round(cw - 1.0, 3), round(bh, 3)],
                        "fill": z_hfill,
                        "shadow": False,
                        "z_order": z_order_base + 1,
                    }
                )
                texts.append(
                    make_text_fn(
                        f"ZoneTitle_{zid}",
                        title_str,
                        [x0 + 8.0, y0 + 1.0, cw - 16.0, bh - 2.0],
                        z_fs,
                        cfg,
                        align=int(zone.get("header_align", 2)),
                        color=z_htxt,
                        bold=True,
                        z_order=z_order_base + 2,
                    )
                )
            elif hstyle == "pill_tag":
                est_w = max(92.0, min(cw - 16.0, len(title_str) * (z_fs - 0.5) * 0.96 + 22.0))
                if metrics and f"zone:{zid}" in metrics:
                    est_w = min(cw - 16.0, float(metrics[f"zone:{zid}"]["text_width_pt"]) + 20.0)
                bh = 20.0
                panels.append(
                    {
                        "id": f"zonehdr-{zid}",
                        "kind": "round_rect",
                        "corner_radius": 0.25,
                        "box": [round(x0 + 8.0, 3), round(y0 + 4.0, 3), round(est_w, 3), round(bh, 3)],
                        "fill": z_hfill,
                        "shadow": False,
                        "z_order": z_order_base + 1,
                    }
                )
                texts.append(
                    make_text_fn(
                        f"ZoneTitle_{zid}",
                        title_str,
                        [x0 + 10.0, y0 + 4.0, est_w - 4.0, bh],
                        z_fs - 1.5,
                        cfg,
                        align=2,
                        color=z_htxt,
                        bold=True,
                        z_order=z_order_base + 2,
                    )
                )
            else:
                texts.append(
                    make_text_fn(
                        f"ZoneTitle_{zid}",
                        title_str,
                        [x0 + 10.0, y0 + 4.0, cw - 20.0, 20.0],
                        z_fs,
                        cfg,
                        align=1,
                        color=str(typo.get("accent_text_color", typo["text_color"])),
                        bold=True,
                        z_order=z_order_base + 2,
                    )
                )

    return created_boxes


def compile_horizontal_chevron_layout(
    spec: dict[str, Any],
    cfg: dict[str, Any],
    metrics: dict[str, Any],
    compiled_nodes: dict[str, Any],
    node_needed_size_fn: Any,
    make_box_node_fn: Any,
    make_text_fn: Any,
) -> dict[str, Any]:
    """Layout engine for `horizontal_chevron`: top Pentagon+Chevron bar + stacked per-stage detail cards."""
    stages = spec.get("stages", [])
    if not stages:
        raise ValueError("horizontal-chevron layout requires spec['stages']")
    layout = cfg["layout"]
    typo = cfg["typography"]
    node_cfg = cfg["node"]
    sizing = cfg.get("sizing", {})
    pad_x = float(sizing.get("canvas_padding_x", 36.0))
    pad_y = float(sizing.get("canvas_padding_y", 26.0))
    stage_gap = float(spec.get("stage_gap", layout.get("column_gap", 22.0)))
    card_gap = float(spec.get("card_gap", layout.get("column_row_gap", 16.0)))
    chevron_h = float(spec.get("chevron_height", 44.0))
    chevron_gap = 16.0
    zone_pad = [10.0, 12.0, 10.0, 12.0]

    has_title = bool(spec.get("show_title") and spec.get("title"))
    title_h = (float(metrics["diagram:title"]["text_height_pt"]) + 8.0) if has_title else 0.0
    title_gap = 14.0 if has_title else 0.0

    stage_ws: list[float] = []
    stage_card_hs: list[list[float]] = []
    for st in stages:
        sid = st["id"]
        hdr_w = float(metrics[f"stage:{sid}"]["text_width_pt"]) + 42.0
        c_ws, c_hs = [], []
        for nspec in st.get("nodes", []):
            nw, nh = node_needed_size_fn(nspec["id"])
            c_ws.append(float(nspec["width"]) if "width" in nspec else nw)
            c_hs.append(float(nspec["height"]) if "height" in nspec else nh)
        sw = max([hdr_w] + c_ws + [140.0])
        stage_ws.append(float(st.get("width", sw)))
        stage_card_hs.append(c_hs)

    # Harmonize stage widths if nearly uniform
    if len(stage_ws) >= 2 and max(stage_ws) / max(min(stage_ws), 1.0) <= 1.30:
        uni = max(stage_ws)
        stage_ws = [float(st.get("width", uni)) for st in stages]

    stage_stack_hs = [
        sum(hs) + card_gap * max(len(hs) - 1, 0) if hs else 0.0
        for hs in stage_card_hs
    ]
    max_stack_h = max(stage_stack_hs) if stage_stack_hs else 0.0
    total_w = sum(stage_ws) + stage_gap * (len(stages) - 1)
    if has_title:
        total_w = max(total_w, float(metrics["diagram:title"]["text_width_pt"]) + 16.0)

    canvas_w = round(total_w + 2.0 * pad_x, 1)
    y_top = pad_y + title_h + title_gap
    body_h = chevron_h + (chevron_gap + max_stack_h + zone_pad[1] + zone_pad[3] if max_stack_h > 0 else 0.0)
    canvas_h = round(y_top + body_h + pad_y, 1)

    nodes: list[dict[str, Any]] = []
    node_map: dict[str, dict[str, Any]] = {}
    panels: list[dict[str, Any]] = []
    texts: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    groups: list[dict[str, Any]] = []
    badge_targets: list[tuple[dict[str, Any], str]] = []

    if has_title:
        t_fs = float(spec.get("title_font_size", typo["font_sizes"].get("title", 20)))
        texts.append(
            make_text_fn("Title_Main", str(spec["title"]), [pad_x, pad_y, total_w, title_h], t_fs, cfg, align=2, bold=True, z_order=20)
        )

    cont_cfg = cfg.get("container", {})
    accent_fill = str(cont_cfg.get("header_fill", node_cfg.get("accent_color", "2D3748")))
    accent_txt = str(cont_cfg.get("header_text_color", "FFFFFF"))
    chev_fs = float(typo["font_sizes"].get("column_header", 15.5))

    x_cur = pad_x + (total_w - (sum(stage_ws) + stage_gap * (len(stages) - 1))) / 2.0
    for s_idx, (st, sw, c_hs) in enumerate(zip(stages, stage_ws, stage_card_hs)):
        sid = st["id"]
        ckind = "pentagon" if s_idx == 0 else "chevron"
        plain, rich = parse_rich_text(
            str(st["title"]),
            font_size=chev_fs,
            color=str(st.get("text_color", accent_txt)),
            muted_color=str(st.get("text_color", accent_txt)),
            bold=True,
            align=2,
            space_before=0.0,
            latin_font=typo["latin_font"],
            east_asian_font=typo["east_asian_font"],
            auto_normalize_ranges=bool(typo.get("dash_convention", {}).get("auto_normalize_ranges", False)),
        )
        chev_node: dict[str, Any] = {
            "id": f"stage_{sid}",
            "kind": ckind,
            "chevron_depth": 0.20,
            "box": [round(x_cur, 3), round(y_top, 3), round(sw, 3), round(chevron_h, 3)],
            "fill": str(st.get("fill", accent_fill)),
            "stroke": str(st.get("stroke", accent_fill)),
            "stroke_width": float(node_cfg.get("stroke_width", 1.5)),
            "stroke_dash": "solid",
            "shadow": False,
            "padding": [14, 4, 16, 4],
            "vertical_align": "middle",
            "text": plain,
            "rich_text": rich,
            "font_size": chev_fs,
            "color": str(st.get("text_color", accent_txt)),
            "bold": True,
            "align": 2,
            "font_latin": typo["latin_font"],
            "font_east_asian": typo["east_asian_font"],
            "z_order": 10,
        }
        nodes.append(chev_node)
        node_map[chev_node["id"]] = chev_node

        st_nodes = st.get("nodes", [])
        if st_nodes:
            zy = y_top + chevron_h + chevron_gap
            zh = max_stack_h + zone_pad[1] + zone_pad[3]
            if cont_cfg.get("enabled", True):
                p_zone: dict[str, Any] = {
                    "id": f"stagezone-{sid}",
                    "kind": str(cont_cfg.get("shape_kind", "round_rect")),
                    "box": [round(x_cur, 3), round(zy, 3), round(sw, 3), round(zh, 3)],
                    "fill": cont_cfg.get("fill", "F8F9FA"),
                    "shadow": False,
                    "z_order": 1,
                }
                if p_zone["kind"] == "round_rect":
                    p_zone["corner_radius"] = float(cont_cfg.get("corner_radius", 0.04))
                if cont_cfg.get("stroke_enabled", True) and cont_cfg.get("stroke"):
                    p_zone["stroke"] = cont_cfg["stroke"]
                    p_zone["stroke_width"] = float(cont_cfg.get("stroke_width", 0.9))
                    p_zone["stroke_dash"] = str(cont_cfg.get("stroke_dash", "dash"))
                panels.append(p_zone)

            cy = zy + zone_pad[1]
            inner_w = sw - zone_pad[0] - zone_pad[2]
            prev_nid = None
            for n_idx, (nspec, nh) in enumerate(zip(st_nodes, c_hs)):
                n_plain, n_rich, n_fs, _ = compiled_nodes[nspec["id"]]
                n_role = str(nspec.get("role", "default"))
                node_obj, app = make_box_node_fn(nspec, [x_cur + zone_pad[0], cy, inner_w, nh], n_plain, n_rich, n_fs, n_role)
                nodes.append(node_obj)
                node_map[node_obj["id"]] = node_obj
                attach_node_ornaments(node_obj, app, cfg, panels, nodes, groups)
                attach_node_icon(node_obj, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
                if prev_nid and spec.get("auto_chain_stage_nodes", True):
                    edges.append(
                        {
                            "id": f"e-{prev_nid}-{node_obj['id']}",
                            "kind": "connector",
                            "source": {"node": prev_nid, "port": "bottom"},
                            "target": {"node": node_obj["id"], "port": "top"},
                            "style_key": "solid",
                            "z_order": 5,
                        }
                    )
                prev_nid = node_obj["id"]
                cy += nh + card_gap
        x_cur += sw + stage_gap

    return {
        "canvas_w": canvas_w,
        "canvas_h": canvas_h,
        "nodes": nodes,
        "node_map": node_map,
        "panels": panels,
        "texts": texts,
        "edges": edges,
        "groups": groups,
        "badge_targets": badge_targets,
    }


def compile_swimlane_layout(
    spec: dict[str, Any],
    cfg: dict[str, Any],
    metrics: dict[str, Any],
    compiled_nodes: dict[str, Any],
    node_needed_size_fn: Any,
    make_box_node_fn: Any,
    make_text_fn: Any,
) -> dict[str, Any]:
    """Layout engine for `swimlane`: horizontal labeled swimlanes with column-aligned steps."""
    lanes = spec.get("lanes", [])
    if not lanes:
        raise ValueError("research-swimlane layout requires spec['lanes']")
    layout = cfg["layout"]
    typo = cfg["typography"]
    cont_cfg = cfg.get("container", {})
    sizing = cfg.get("sizing", {})
    pad_x = float(sizing.get("canvas_padding_x", 36.0))
    pad_y = float(sizing.get("canvas_padding_y", 26.0))
    hdr_w = float(spec.get("lane_header_width", cont_cfg.get("header_width", 118.0)))
    col_gap = float(spec.get("col_gap", layout.get("node_gap", 36.0)))
    lane_gap = float(spec.get("lane_gap", 12.0))
    lane_pad_x = 18.0
    lane_pad_y = 14.0

    has_title = bool(spec.get("show_title") and spec.get("title"))
    title_h = (float(metrics["diagram:title"]["text_height_pt"]) + 8.0) if has_title else 0.0
    title_gap = 14.0 if has_title else 0.0

    # Determine column grid across all lanes
    max_col = 0
    col_ws_map: dict[int, float] = {}
    lane_hs: list[float] = []
    node_dims: dict[str, tuple[float, float]] = {}

    for lane in lanes:
        lh = 64.0
        for idx_n, nspec in enumerate(lane.get("nodes", [])):
            col_i = int(nspec.get("col", idx_n))
            max_col = max(max_col, col_i)
            nw, nh = node_needed_size_fn(nspec["id"])
            nw = float(nspec["width"]) if "width" in nspec else nw
            nh = float(nspec["height"]) if "height" in nspec else nh
            node_dims[nspec["id"]] = (nw, nh)
            col_ws_map[col_i] = max(col_ws_map.get(col_i, 120.0), nw)
            lh = max(lh, nh + 2.0 * lane_pad_y)
        lane_hs.append(float(lane.get("height", lh)))

    n_cols = max_col + 1
    col_ws = [col_ws_map.get(c, 130.0) for c in range(n_cols)]
    body_w = 2.0 * lane_pad_x + sum(col_ws) + col_gap * max(n_cols - 1, 0)
    total_w = hdr_w + body_w
    if has_title:
        total_w = max(total_w, float(metrics["diagram:title"]["text_width_pt"]) + 16.0)
        body_w = total_w - hdr_w

    total_h = sum(lane_hs) + lane_gap * max(len(lanes) - 1, 0)
    y_top = pad_y + title_h + title_gap
    canvas_w = round(total_w + 2.0 * pad_x, 1)
    canvas_h = round(y_top + total_h + pad_y, 1)

    nodes: list[dict[str, Any]] = []
    node_map: dict[str, dict[str, Any]] = {}
    panels: list[dict[str, Any]] = []
    texts: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    groups: list[dict[str, Any]] = []

    if has_title:
        t_fs = float(spec.get("title_font_size", typo["font_sizes"].get("title", 20)))
        texts.append(make_text_fn("Title_Main", str(spec["title"]), [pad_x, pad_y, total_w, title_h], t_fs, cfg, align=2, bold=True, z_order=20))

    col_xs: list[float] = []
    xc = pad_x + hdr_w + lane_pad_x
    for cw in col_ws:
        col_xs.append(xc)
        xc += cw + col_gap

    lane_fill_even = str(cont_cfg.get("fill", "F8F9FA"))
    lane_fill_odd = "FFFFFF"
    lane_stroke = str(cont_cfg.get("stroke", "CBD5E1"))
    hdr_fill = str(cont_cfg.get("header_fill", "2D3748"))
    hdr_txt = str(cont_cfg.get("header_text_color", "FFFFFF"))
    z_fs = float(typo["font_sizes"].get("zone_header", 14.0))

    yc = y_top
    for l_idx, (lane, lh) in enumerate(zip(lanes, lane_hs)):
        lid = lane["id"]
        panels.append(
            {
                "id": f"lane-body-{lid}",
                "kind": "box",
                "box": [round(pad_x + hdr_w, 3), round(yc, 3), round(body_w, 3), round(lh, 3)],
                "fill": str(lane.get("fill", lane_fill_even if l_idx % 2 == 0 else lane_fill_odd)),
                "stroke": lane_stroke,
                "stroke_width": 0.9,
                "stroke_dash": "solid",
                "shadow": False,
                "z_order": 1,
            }
        )
        panels.append(
            {
                "id": f"lane-hdr-{lid}",
                "kind": "box",
                "box": [round(pad_x, 3), round(yc, 3), round(hdr_w, 3), round(lh, 3)],
                "fill": str(lane.get("header_fill", hdr_fill)),
                "stroke": lane_stroke,
                "stroke_width": 0.9,
                "stroke_dash": "solid",
                "shadow": False,
                "z_order": 2,
            }
        )
        texts.append(
            make_text_fn(
                f"LaneTitle_{lid}",
                str(lane["title"]),
                [pad_x + 6.0, yc + 4.0, hdr_w - 12.0, lh - 8.0],
                z_fs,
                cfg,
                align=2,
                color=str(lane.get("header_text_color", hdr_txt)),
                bold=True,
                z_order=3,
            )
        )
        for idx_n, nspec in enumerate(lane.get("nodes", [])):
            col_i = int(nspec.get("col", idx_n))
            nw, nh = node_dims[nspec["id"]]
            cw = col_ws[col_i]
            nx = col_xs[col_i] + (cw - nw) / 2.0
            ny = yc + (lh - nh) / 2.0
            n_plain, n_rich, n_fs, _ = compiled_nodes[nspec["id"]]
            n_role = str(nspec.get("role", "default"))
            node_obj, app = make_box_node_fn(nspec, [nx, ny, nw, nh], n_plain, n_rich, n_fs, n_role)
            nodes.append(node_obj)
            node_map[node_obj["id"]] = node_obj
            attach_node_ornaments(node_obj, app, cfg, panels, nodes, groups)
            attach_node_icon(node_obj, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
        yc += lh + lane_gap

    return {
        "canvas_w": canvas_w,
        "canvas_h": canvas_h,
        "nodes": nodes,
        "node_map": node_map,
        "panels": panels,
        "texts": texts,
        "edges": edges,
        "groups": groups,
        "badge_targets": [],
    }


def compile_ipo_layout(
    spec: dict[str, Any],
    cfg: dict[str, Any],
    metrics: dict[str, Any],
    compiled_nodes: dict[str, Any],
    node_needed_size_fn: Any,
    make_box_node_fn: Any,
    make_text_fn: Any,
) -> dict[str, Any]:
    """Layout engine for `ipo_three_column`: 3 horizontal Visio zone columns linked by native block arrows."""
    cols = spec.get("columns", [])
    if not cols:
        raise ValueError("input-process-output layout requires spec['columns']")
    layout = cfg["layout"]
    typo = cfg["typography"]
    node_cfg = cfg["node"]
    cont_cfg = cfg.get("container", {})
    sizing = cfg.get("sizing", {})
    pad_x = float(sizing.get("canvas_padding_x", 36.0))
    pad_y = float(sizing.get("canvas_padding_y", 26.0))
    col_gap = float(spec.get("column_gap", layout.get("column_gap", 54.0)))
    row_gap = float(spec.get("row_gap", layout.get("column_row_gap", 18.0)))
    z_pad = [14.0, 36.0, 14.0, 14.0]

    has_title = bool(spec.get("show_title") and spec.get("title"))
    title_h = (float(metrics["diagram:title"]["text_height_pt"]) + 8.0) if has_title else 0.0
    title_gap = 14.0 if has_title else 0.0

    col_ws: list[float] = []
    col_node_hs: list[list[float]] = []
    for col in cols:
        c_ws, c_hs = [], []
        for nspec in col.get("nodes", []):
            nw, nh = node_needed_size_fn(nspec["id"])
            c_ws.append(float(nspec["width"]) if "width" in nspec else nw)
            c_hs.append(float(nspec["height"]) if "height" in nspec else nh)
        hdr_w = float(metrics[f"ipocol:{col['id']}"]["text_width_pt"]) + 28.0 if col.get("title") else 120.0
        inner_w = max(c_ws + [hdr_w - z_pad[0] - z_pad[2], 140.0])
        col_ws.append(float(col.get("width", inner_w + z_pad[0] + z_pad[2])))
        col_node_hs.append(c_hs)

    col_stack_hs = [sum(hs) + row_gap * max(len(hs) - 1, 0) if hs else 40.0 for hs in col_node_hs]
    zone_h = max(col_stack_hs) + z_pad[1] + z_pad[3]
    total_w = sum(col_ws) + col_gap * max(len(cols) - 1, 0)
    if has_title:
        total_w = max(total_w, float(metrics["diagram:title"]["text_width_pt"]) + 16.0)

    y_top = pad_y + title_h + title_gap
    canvas_w = round(total_w + 2.0 * pad_x, 1)
    canvas_h = round(y_top + zone_h + pad_y, 1)

    nodes: list[dict[str, Any]] = []
    node_map: dict[str, dict[str, Any]] = {}
    panels: list[dict[str, Any]] = []
    texts: list[dict[str, Any]] = []
    edges: list[dict[str, Any]] = []
    groups: list[dict[str, Any]] = []
    badge_targets: list[tuple[dict[str, Any], str]] = []

    if has_title:
        t_fs = float(spec.get("title_font_size", typo["font_sizes"].get("title", 20)))
        texts.append(make_text_fn("Title_Main", str(spec["title"]), [pad_x, pad_y, total_w, title_h], t_fs, cfg, align=2, bold=True, z_order=20))

    zone_boxes: list[list[float]] = []
    x_cur = pad_x + (total_w - (sum(col_ws) + col_gap * max(len(cols) - 1, 0))) / 2.0
    for c_idx, (col, cw, c_hs) in enumerate(zip(cols, col_ws, col_node_hs)):
        cid = col["id"]
        zbox = [round(x_cur, 3), round(y_top, 3), round(cw, 3), round(zone_h, 3)]
        zone_boxes.append(zbox)
        p_body: dict[str, Any] = {
            "id": f"ipo-{cid}",
            "kind": str(cont_cfg.get("shape_kind", "round_rect")),
            "box": zbox,
            "fill": str(col.get("fill", cont_cfg.get("fill", "F6F9FC"))),
            "shadow": False,
            "z_order": 1,
        }
        if p_body["kind"] == "round_rect":
            p_body["corner_radius"] = float(cont_cfg.get("corner_radius", 0.04))
        if cont_cfg.get("stroke_enabled", True) and cont_cfg.get("stroke"):
            p_body["stroke"] = str(col.get("stroke", cont_cfg["stroke"]))
            p_body["stroke_width"] = float(cont_cfg.get("stroke_width", 0.9))
            p_body["stroke_dash"] = str(cont_cfg.get("stroke_dash", "dash"))
        panels.append(p_body)

        if col.get("title"):
            bh = 26.0
            panels.append(
                {
                    "id": f"ipohdr-{cid}",
                    "kind": "box",
                    "box": [round(x_cur + 0.5, 3), round(y_top + 0.5, 3), round(cw - 1.0, 3), bh],
                    "fill": str(col.get("header_fill", cont_cfg.get("header_fill", "2B4C7E"))),
                    "shadow": False,
                    "z_order": 2,
                }
            )
            texts.append(
                make_text_fn(
                    f"IpoTitle_{cid}",
                    str(col["title"]),
                    [x_cur + 8.0, y_top + 1.0, cw - 16.0, bh - 2.0],
                    float(typo["font_sizes"].get("zone_header", 14.0)),
                    cfg,
                    align=2,
                    color=str(col.get("header_text_color", cont_cfg.get("header_text_color", "FFFFFF"))),
                    bold=True,
                    z_order=3,
                )
            )

        inner_w = cw - z_pad[0] - z_pad[2]
        stack_h = sum(c_hs) + row_gap * max(len(c_hs) - 1, 0)
        cy = y_top + z_pad[1] + max(0.0, (zone_h - z_pad[1] - z_pad[3] - stack_h) / 2.0)
        prev_nid = None
        for n_idx, (nspec, nh) in enumerate(zip(col.get("nodes", []), c_hs)):
            n_plain, n_rich, n_fs, _ = compiled_nodes[nspec["id"]]
            default_role = "tier1" if c_idx == 0 else ("output" if c_idx == len(cols) - 1 else "default")
            n_role = str(nspec.get("role", default_role))
            node_obj, app = make_box_node_fn(nspec, [x_cur + z_pad[0], cy, inner_w, nh], n_plain, n_rich, n_fs, n_role)
            nodes.append(node_obj)
            node_map[node_obj["id"]] = node_obj
            attach_node_ornaments(node_obj, app, cfg, panels, nodes, groups)
            attach_node_icon(node_obj, normalize_icon_spec(nspec.get("icon")), cfg, nodes, edges, groups)
            if col.get("auto_chain", False) and prev_nid:
                edges.append(
                    {
                        "id": f"e-{prev_nid}-{node_obj['id']}",
                        "kind": "connector",
                        "source": {"node": prev_nid, "port": "bottom"},
                        "target": {"node": node_obj["id"], "port": "top"},
                        "style_key": "solid",
                        "z_order": 5,
                    }
                )
            prev_nid = node_obj["id"]
            cy += nh + row_gap

        x_cur += cw + col_gap

    # Macro native block_arrow transitions between consecutive IPO columns
    if spec.get("show_macro_arrows", True):
        arr_color = str(node_cfg.get("accent_color", cfg["edge"]["solid"]["color"]))
        for i in range(len(zone_boxes) - 1):
            lb = zone_boxes[i]
            rb = zone_boxes[i + 1]
            gx0 = lb[0] + lb[2]
            gx1 = rb[0]
            aw = min(28.0, max(16.0, (gx1 - gx0) - 14.0))
            ah = 24.0
            ax = (gx0 + gx1) / 2.0 - aw / 2.0
            ay = y_top + z_pad[1] + (zone_h - z_pad[1] - z_pad[3]) / 2.0 - ah / 2.0
            nodes.append(
                {
                    "id": f"macro-arrow-{i}",
                    "kind": "block_arrow",
                    "decorative": True,
                    "box": [round(ax, 3), round(ay, 3), round(aw, 3), round(ah, 3)],
                    "fill": arr_color,
                    "shadow": False,
                    "z_order": 6,
                }
            )

    return {
        "canvas_w": canvas_w,
        "canvas_h": canvas_h,
        "nodes": nodes,
        "node_map": node_map,
        "panels": panels,
        "texts": texts,
        "edges": edges,
        "groups": groups,
        "badge_targets": badge_targets,
    }
