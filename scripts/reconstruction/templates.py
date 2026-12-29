"""Template library registry, override resolution, scientific rich-text parsing, and OOXML compliance checks.

Standard-library only so CI and COM-independent unit tests run without third-party dependencies.
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import re
from pathlib import Path
from typing import Any

TEMPLATE_LIB_DIR = Path(__file__).resolve().parents[2] / "assets" / "template_library"

ARROW_STYLES = {"none", "triangle", "open", "stealth", "diamond", "oval"}
ARROW_SIZE_NAMES = {"sm", "med", "lg"}
DASH_STYLES = {"solid", "round_dot", "dash", "dash_dot", "long_dash"}
EMPHASIS_MODES = {"title_bold", "accent_left_bar", "header_band", "tinted_accent", "none"}
SHAPE_KINDS = {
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
}
from stencils import NATIVE
SHAPE_KINDS.update(NATIVE)
SEMANTIC_NODE_KINDS = SHAPE_KINDS
SIZING_MODES = {"content_driven", "canvas_fill"}
ROW_COORD_MODES = {"uniform_max", "per_node"}
COL_COORD_MODES = {"auto", "symmetric", "independent"}
ROW_HEIGHT_MODES = {"auto", "align_rows", "independent"}
HEX6_RE = re.compile(r"^[0-9a-fA-F]{6}$")
EMU = 12700
CM_TO_PT = 72.0 / 2.54
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}

ASCII_HYPHEN = "\u002d"
MATH_MINUS = "\u2212"
EN_DASH = "\u2013"
EM_DASH = "\u2014"

# Safe context patterns for range/compound hyphen normalization (never touches math minus U+2212).
_RANGE_OR_COMPOUND_DASH_RE = re.compile(
    r"(?<=[0-9A-Za-z%℃°\u4e00-\u9fff])[\u2013\u2014](?=[0-9A-Za-z\u4e00-\u9fff])"
)


def normalize_dash_characters(
    text: str,
    *,
    enforce_ascii_hyphen: bool = True,
) -> str:
    """Normalize en-dash (U+2013) and em-dash (U+2014) in ranges/compounds to ASCII hyphen (U+002D).

    Strictly preserves Unicode mathematical minus (U+2212) and never alters mathematical operators
    or markup delimiters.
    """
    if not enforce_ascii_hyphen or not text:
        return text
    return _RANGE_OR_COMPOUND_DASH_RE.sub(ASCII_HYPHEN, text)


def audit_text_dashes(
    text: str,
    *,
    forbid_en_em_dash: bool = True,
) -> dict[str, Any]:
    """Inspect exact Unicode codepoints for ASCII hyphen (U+002D), math minus (U+2212), and forbidden dashes."""
    ascii_hits: list[dict[str, Any]] = []
    math_minus_hits: list[dict[str, Any]] = []
    violations: list[dict[str, Any]] = []
    for idx, ch in enumerate(text):
        snippet = text[max(0, idx - 8) : min(len(text), idx + 9)]
        if ch == ASCII_HYPHEN:
            ascii_hits.append({"index": idx, "unicode": "U+002D", "context": snippet})
        elif ch == MATH_MINUS:
            math_minus_hits.append({"index": idx, "unicode": "U+2212", "context": snippet})
        elif forbid_en_em_dash and ch in {EN_DASH, EM_DASH}:
            code = f"U+{ord(ch):04X}"
            violations.append({"index": idx, "char": ch, "unicode": code, "context": snippet})
    return {
        "ascii_hyphens": ascii_hits,
        "math_minuses": math_minus_hits,
        "violations": violations,
    }


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def load_registry(lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else TEMPLATE_LIB_DIR
    reg_path = root / "registry.json"
    if not reg_path.is_file():
        raise FileNotFoundError(f"Template registry not found: {reg_path}")
    reg = _read_json(reg_path)
    if reg.get("schema_version") != "routegraph.template-registry.v1":
        raise ValueError("Unsupported template registry schema_version")
    return reg


def list_templates(lib_dir: Path | None = None) -> list[dict[str, Any]]:
    return list(load_registry(lib_dir).get("templates", []))


def load_template(template_id: str, lib_dir: Path | None = None) -> dict[str, Any]:
    root = Path(lib_dir) if lib_dir else TEMPLATE_LIB_DIR
    reg = load_registry(root)
    entry = next((t for t in reg.get("templates", []) if t.get("id") == template_id), None)
    if entry is None:
        available = [t.get("id") for t in reg.get("templates", [])]
        raise ValueError(f"Unknown template '{template_id}'. Available: {available}")
    if entry.get("status") != "implemented":
        raise ValueError(f"Template '{template_id}' is not implemented (status={entry.get('status')})")
    defn_path = (root / entry["definition_path"]).resolve()
    if not defn_path.is_file():
        raise FileNotFoundError(f"Template definition missing: {defn_path}")
    tpl = _read_json(defn_path)
    if tpl.get("schema_version") != "routegraph.template.v1" or tpl.get("id") != template_id:
        raise ValueError(f"Invalid template definition for '{template_id}'")
    tpl["_dir"] = str(defn_path.parent)
    return tpl


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(base)
    for key, val in override.items():
        if isinstance(val, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], val)
        else:
            result[key] = copy.deepcopy(val)
    return result


def parse_override_value(raw: str) -> Any:
    text = raw.strip()
    if text.lower() in {"true", "false", "null"}:
        return json.loads(text.lower())
    if text.startswith(("[", "{", '"')):
        return json.loads(text)
    try:
        if "." in text or "e" in text.lower():
            num = float(text)
            if math.isfinite(num):
                return num
        else:
            return int(text)
    except ValueError:
        pass
    return text


def set_dotted(target: dict[str, Any], dotted_key: str, value: Any) -> None:
    parts = [p for p in dotted_key.split(".") if p]
    if not parts:
        raise ValueError("Empty override key")
    cur = target
    for part in parts[:-1]:
        if part not in cur or not isinstance(cur[part], dict):
            cur[part] = {}
        cur = cur[part]
    cur[parts[-1]] = value


def parse_cli_overrides(items: list[str] | None) -> dict[str, Any]:
    merged: dict[str, Any] = {}
    for item in items or []:
        if "=" not in item:
            raise ValueError(f"Invalid override '{item}', expected key.path=value")
        key, raw = item.split("=", 1)
        set_dotted(merged, key.strip(), parse_override_value(raw))
    return merged


def _validate_positive(val: Any, label: str) -> None:
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(val) or val <= 0:
        raise ValueError(f"{label}: expected positive finite number, got {val!r}")


def _validate_nonneg(val: Any, label: str) -> None:
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(val) or val < 0:
        raise ValueError(f"{label}: expected non-negative finite number, got {val!r}")


def _validate_hex(val: Any, label: str) -> None:
    if not isinstance(val, str) or not HEX6_RE.fullmatch(val):
        raise ValueError(f"{label}: expected 6-digit hex color, got {val!r}")


def _has_dotted(mapping: dict[str, Any], dotted_key: str) -> bool:
    cur: Any = mapping
    for part in dotted_key.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return False
        cur = cur[part]
    return True


def validate_resolved_config(cfg: dict[str, Any]) -> None:
    canvas = cfg["canvas"]
    _validate_positive(canvas["width"], "canvas.width")
    _validate_positive(canvas["height"], "canvas.height")
    _validate_hex(canvas["background"], "canvas.background")

    typo = cfg["typography"]
    _validate_hex(typo["text_color"], "typography.text_color")
    _validate_hex(typo["muted_color"], "typography.muted_color")
    for k, sz in typo["font_sizes"].items():
        _validate_positive(sz, f"typography.font_sizes.{k}")

    node = cfg["node"]
    if node.get("fill") is not None:
        _validate_hex(node["fill"], "node.fill")
    if node.get("stroke") is not None:
        _validate_hex(node["stroke"], "node.stroke")
    _validate_positive(node["stroke_width"], "node.stroke_width")
    if "highlight_stroke_width" in node:
        _validate_positive(node["highlight_stroke_width"], "node.highlight_stroke_width")
    if "shape_kind" in node and node["shape_kind"] not in SHAPE_KINDS:
        raise ValueError(f"node.shape_kind: must be one of {sorted(SHAPE_KINDS)}")
    if "corner_radius" in node:
        _validate_nonneg(node["corner_radius"], "node.corner_radius")
        if float(node["corner_radius"]) > 0.5:
            raise ValueError("node.corner_radius: must be <= 0.5")
    if node.get("emphasis_mode", "title_bold") not in EMPHASIS_MODES:
        raise ValueError(f"node.emphasis_mode: must be one of {sorted(EMPHASIS_MODES)}")
    if node.get("stroke_dash", "solid") not in DASH_STYLES:
        raise ValueError(f"node.stroke_dash: unsupported dash style {node.get('stroke_dash')!r}")
    for opt_hex in ("highlight_fill", "highlight_stroke", "accent_color", "header_band_fill", "header_band_text_color", "highlight_header_fill", "highlight_header_text_color"):
        if node.get(opt_hex) is not None:
            _validate_hex(node[opt_hex], f"node.{opt_hex}")
    if "padding" in node:
        if not isinstance(node["padding"], list) or len(node["padding"]) != 4:
            raise ValueError("node.padding: expected [left, top, right, bottom] in pt")
        for p_idx, pv in enumerate(node["padding"]):
            _validate_nonneg(pv, f"node.padding[{p_idx}]")
    if "padding_cm" in node:
        if not isinstance(node["padding_cm"], list) or len(node["padding_cm"]) != 4:
            raise ValueError("node.padding_cm: expected [left, top, right, bottom] in cm")
        for p_idx, pv in enumerate(node["padding_cm"]):
            _validate_nonneg(pv, f"node.padding_cm[{p_idx}]")

    edge_keys = [k for k in ("solid", "dashed", "bus", "divider", "feedback") if k in cfg["edge"]]
    for edge_key in edge_keys:
        ecfg = cfg["edge"][edge_key]
        _validate_hex(ecfg["color"], f"edge.{edge_key}.color")
        _validate_positive(ecfg["width"], f"edge.{edge_key}.width")
        if ecfg["dash"] not in DASH_STYLES:
            raise ValueError(f"edge.{edge_key}.dash: unknown dash {ecfg['dash']!r}")
        tr = ecfg.get("transparency", 0.0)
        if isinstance(tr, bool) or not isinstance(tr, (int, float)) or not 0.0 <= tr <= 1.0:
            raise ValueError(f"edge.{edge_key}.transparency: must be in [0, 1]")
        for end_k in ("begin", "end"):
            if ecfg[end_k] not in ARROW_STYLES:
                raise ValueError(f"edge.{edge_key}.{end_k}: unknown arrow style {ecfg[end_k]!r}")
        for sz_k in ("begin_width", "begin_length", "end_width", "end_length"):
            if ecfg.get(sz_k, "med") not in ARROW_SIZE_NAMES:
                raise ValueError(f"edge.{edge_key}.{sz_k}: must be sm, med, or lg")

    sizing = cfg.get("sizing")
    if sizing is not None:
        if sizing.get("mode", "content_driven") not in SIZING_MODES:
            raise ValueError(f"sizing.mode: must be one of {sorted(SIZING_MODES)}")
        if sizing.get("row_coordination", "uniform_max") not in ROW_COORD_MODES:
            raise ValueError(f"sizing.row_coordination: must be one of {sorted(ROW_COORD_MODES)}")
        if sizing.get("column_coordination", "auto") not in COL_COORD_MODES:
            raise ValueError(f"sizing.column_coordination: must be one of {sorted(COL_COORD_MODES)}")
        if sizing.get("row_height_coordination", "auto") not in ROW_HEIGHT_MODES:
            raise ValueError(f"sizing.row_height_coordination: must be one of {sorted(ROW_HEIGHT_MODES)}")
        _validate_positive(sizing.get("min_width", 110.0), "sizing.min_width")
        _validate_positive(sizing.get("max_width", 460.0), "sizing.max_width")
        if sizing.get("min_width", 110.0) > sizing.get("max_width", 460.0):
            raise ValueError("sizing.min_width cannot exceed sizing.max_width")
        _validate_positive(sizing.get("min_height", 34.0), "sizing.min_height")
        _validate_nonneg(sizing.get("canvas_padding_x", 36.0), "sizing.canvas_padding_x")
        _validate_nonneg(sizing.get("canvas_padding_y", 26.0), "sizing.canvas_padding_y")
        _validate_nonneg(sizing.get("safety_margin_pt", 4.0), "sizing.safety_margin_pt")

    layout = cfg["layout"]
    for k in ("margin_left", "margin_right", "margin_top", "margin_bottom", "node_gap", "tier_gap", "column_gap", "column_row_gap", "outer_channel_gap", "outer_channel_spacing"):
        _validate_nonneg(layout[k], f"layout.{k}")


def resolve_template(
    template_id: str,
    overrides: dict[str, Any] | None = None,
    lib_dir: Path | None = None,
    visual_style_id: str | None = None,
    style_dir: Path | None = None,
    design_resources: dict[str, str] | None = None,
) -> dict[str, Any]:
    tpl = load_template(template_id, lib_dir=lib_dir)
    ov = copy.deepcopy(overrides) if overrides else {}
    # Expand any dotted keys if caller supplied flat dotted dict
    expanded: dict[str, Any] = {}
    for k, v in ov.items():
        if "." in k:
            set_dotted(expanded, k, v)
        else:
            if isinstance(v, dict) and isinstance(expanded.get(k), dict):
                expanded[k] = deep_merge(expanded[k], v)
            else:
                expanded[k] = v

    base_cfg = copy.deepcopy(tpl["defaults"])
    criteria = copy.deepcopy(tpl.get("acceptance_criteria", {}))
    effective_vstyle = visual_style_id or tpl.get("default_visual_style")
    clean_resources = {k: v for k, v in (design_resources or {}).items() if v}
    vstyle_meta: dict[str, Any] | None = None
    active_resources: dict[str, str] = {}
    if effective_vstyle or clean_resources:
        from design_library import compose_design_resources
        composed = compose_design_resources(
            preset_id=effective_vstyle,
            resources=clean_resources,
            lib_dir=style_dir,
        )
        base_cfg = deep_merge(base_cfg, composed["config_patch"])
        criteria = deep_merge(criteria, composed["acceptance_patch"])
        vstyle_meta = composed["preset"]
        active_resources = composed["active_resources"]

    resolved_cfg = deep_merge(base_cfg, expanded)
    # If caller explicitly overrides node.shape_kind away from box, relax sharp_rect requirement
    if _has_dotted(expanded, "node.shape_kind") and resolved_cfg["node"].get("shape_kind", "box") != "box":
        criteria["require_sharp_rect_nodes"] = False
    # Keep node.padding (pt) and node.padding_cm synchronized when user overrides either unit.
    if _has_dotted(expanded, "node.padding_cm") and not _has_dotted(expanded, "node.padding"):
        resolved_cfg["node"]["padding"] = [round(float(v) * CM_TO_PT, 3) for v in resolved_cfg["node"]["padding_cm"]]
    elif _has_dotted(expanded, "node.padding") and not _has_dotted(expanded, "node.padding_cm"):
        resolved_cfg["node"]["padding_cm"] = [round(float(v) / CM_TO_PT, 4) for v in resolved_cfg["node"]["padding"]]
    # Keep highlight_stroke_width synchronized with stroke_width unless explicitly overridden.
    if _has_dotted(expanded, "node.stroke_width") and not _has_dotted(expanded, "node.highlight_stroke_width"):
        resolved_cfg["node"]["highlight_stroke_width"] = resolved_cfg["node"]["stroke_width"]
    # Keep bus connector defaults synchronized with solid connectors unless bus was explicitly overridden.
    if _has_dotted(expanded, "edge.solid.width") and not _has_dotted(expanded, "edge.bus.width"):
        resolved_cfg["edge"]["bus"]["width"] = resolved_cfg["edge"]["solid"]["width"]
    if _has_dotted(expanded, "edge.solid.color") and not _has_dotted(expanded, "edge.bus.color"):
        resolved_cfg["edge"]["bus"]["color"] = resolved_cfg["edge"]["solid"]["color"]
    if _has_dotted(expanded, "edge.solid.transparency") and not _has_dotted(expanded, "edge.bus.transparency"):
        resolved_cfg["edge"]["bus"]["transparency"] = resolved_cfg["edge"]["solid"]["transparency"]
    # Ensure optional edge.feedback inherits missing defaults from edge.dashed when only color was patched
    if "feedback" in resolved_cfg.get("edge", {}) and "dashed" in resolved_cfg.get("edge", {}):
        resolved_cfg["edge"]["feedback"] = deep_merge(resolved_cfg["edge"]["dashed"], resolved_cfg["edge"]["feedback"])
    validate_resolved_config(resolved_cfg)
    result = {
        "id": tpl["id"],
        "name": tpl["name"],
        "name_zh": tpl.get("name_zh", tpl["name"]),
        "version": tpl["version"],
        "layout_mode": tpl.get("layout_mode", "vertical_flow"),
        "config": resolved_cfg,
        "acceptance_criteria": criteria,
        "applied_overrides": expanded,
    }
    if vstyle_meta is not None:
        result["visual_style_id"] = vstyle_meta["id"]
        result["visual_style"] = vstyle_meta
    if active_resources:
        result["design_resources"] = active_resources
    return result


def _parse_inline_runs(
    line: str,
    base_font_size: float,
    base_color: str,
    base_bold: bool,
    base_italic: bool,
    latin_font: str,
    east_asian_font: str,
) -> tuple[str, list[dict[str, Any]]]:
    """Parse lightweight scientific markup into native PowerPoint runs.

    Supported syntax:
      - _{...} subscript (e.g., PM_{2.5}, O_{*x*}, SO_{4}^{2-})
      - ^{...} superscript (e.g., 10^{-3}, NO_{3}^{-})
      - **...** bold
      - *...* italic
      - backslash escapes \\_ \\^ \\*
    """
    runs: list[dict[str, Any]] = []
    plain_parts: list[str] = []

    def push(text: str, sub: bool = False, sup: bool = False, bold: bool | None = None, italic: bool | None = None) -> None:
        if not text:
            return
        b = base_bold if bold is None else bold
        it = base_italic if italic is None else italic
        plain_parts.append(text)
        if (
            runs
            and runs[-1]["subscript"] == sub
            and runs[-1]["superscript"] == sup
            and runs[-1]["bold"] == b
            and runs[-1]["italic"] == it
            and runs[-1]["font_size"] == base_font_size
            and runs[-1]["color"] == base_color
        ):
            runs[-1]["text"] += text
            return
        runs.append(
            {
                "text": text,
                "subscript": sub,
                "superscript": sup,
                "bold": b,
                "italic": it,
                "font_size": base_font_size,
                "color": base_color,
                "latin_font": latin_font,
                "east_asian_font": east_asian_font,
            }
        )

    def parse_segment(seg: str, sub: bool = False, sup: bool = False, bold: bool | None = None, italic: bool | None = None) -> None:
        i = 0
        n = len(seg)
        buf: list[str] = []

        def flush() -> None:
            if buf:
                push("".join(buf), sub=sub, sup=sup, bold=bold, italic=italic)
                buf.clear()

        while i < n:
            ch = seg[i]
            if ch == "\\" and i + 1 < n and seg[i + 1] in {"_", "^", "*", "\\"}:
                buf.append(seg[i + 1])
                i += 2
                continue
            if ch in {"_", "^"} and i + 1 < n and seg[i + 1] == "{":
                end = seg.find("}", i + 2)
                if end != -1:
                    flush()
                    inner = seg[i + 2 : end]
                    parse_segment(inner, sub=(ch == "_"), sup=(ch == "^"), bold=bold, italic=italic)
                    i = end + 1
                    continue
            if ch == "*" and i + 1 < n and seg[i + 1] == "*":
                end = seg.find("**", i + 2)
                if end != -1:
                    flush()
                    parse_segment(seg[i + 2 : end], sub=sub, sup=sup, bold=True, italic=italic)
                    i = end + 2
                    continue
            if ch == "*":
                end = seg.find("*", i + 1)
                if end != -1 and end > i + 1:
                    flush()
                    parse_segment(seg[i + 1 : end], sub=sub, sup=sup, bold=bold, italic=True)
                    i = end + 1
                    continue
            buf.append(ch)
            i += 1
        flush()

    parse_segment(line)
    if not runs:
        runs.append(
            {
                "text": "",
                "subscript": False,
                "superscript": False,
                "bold": base_bold,
                "italic": base_italic,
                "font_size": base_font_size,
                "color": base_color,
                "latin_font": latin_font,
                "east_asian_font": east_asian_font,
            }
        )
    return "".join(plain_parts), runs


def parse_rich_text(
    spec: str | list[dict[str, Any]],
    *,
    font_size: float = 20,
    subtitle_font_size: float | None = None,
    color: str = "000000",
    muted_color: str = "000000",
    bold: bool = False,
    italic: bool = False,
    align: int = 2,
    space_before: float = 3.0,
    latin_font: str = "Times New Roman",
    east_asian_font: str = "黑体",
    auto_normalize_ranges: bool = False,
) -> tuple[str, list[dict[str, Any]]]:
    """Compile plain/marked-up text or structured paragraph list into (plain_text, rich_text)."""
    paragraphs_in: list[dict[str, Any]] = []
    if isinstance(spec, str):
        raw_lines = spec.replace("\r\n", "\n").replace("\r", "\n").split("\n")
        for idx, line in enumerate(raw_lines):
            norm_line = normalize_dash_characters(line, enforce_ascii_hyphen=auto_normalize_ranges)
            p_size = font_size if idx == 0 else (subtitle_font_size if subtitle_font_size is not None else font_size)
            paragraphs_in.append({"text": norm_line, "font_size": p_size, "color": color, "bold": bold, "italic": italic, "align": align, "space_before": 0.0 if idx == 0 else space_before})
    elif isinstance(spec, list):
        for idx, item in enumerate(spec):
            if isinstance(item, str):
                item = {"text": item}
            is_muted = bool(item.get("muted", False))
            p_color = item.get("color", muted_color if is_muted else color)
            default_sz = font_size if idx == 0 else (subtitle_font_size if subtitle_font_size is not None else font_size)
            p_size = item.get("font_size", default_sz)
            raw_text = str(item.get("text", ""))
            norm_text = normalize_dash_characters(raw_text, enforce_ascii_hyphen=auto_normalize_ranges)
            paragraphs_in.append(
                {
                    "text": norm_text,
                    "runs": item.get("runs"),
                    "font_size": p_size,
                    "color": p_color,
                    "bold": bool(item.get("bold", bold)),
                    "italic": bool(item.get("italic", italic)),
                    "align": int(item.get("align", align)),
                    "space_before": float(item.get("space_before", 0.0 if idx == 0 else space_before)),
                }
            )
    else:
        raise ValueError("Rich text specification must be a string or list of paragraph objects")

    plain_lines: list[str] = []
    rich_paragraphs: list[dict[str, Any]] = []
    for p in paragraphs_in:
        if p.get("runs"):
            runs = []
            p_plain = []
            for r in p["runs"]:
                txt = str(r.get("text", ""))
                p_plain.append(txt)
                runs.append(
                    {
                        "text": txt,
                        "subscript": bool(r.get("subscript", False)),
                        "superscript": bool(r.get("superscript", False)),
                        "bold": bool(r.get("bold", p["bold"])),
                        "italic": bool(r.get("italic", p["italic"])),
                        "font_size": float(r.get("font_size", p["font_size"])),
                        "color": str(r.get("color", p["color"])),
                        "latin_font": str(r.get("latin_font", latin_font)),
                        "east_asian_font": str(r.get("east_asian_font", east_asian_font)),
                    }
                )
            plain_line = "".join(p_plain)
        else:
            plain_line, runs = _parse_inline_runs(
                str(p["text"]),
                base_font_size=float(p["font_size"]),
                base_color=str(p["color"]),
                base_bold=bool(p["bold"]),
                base_italic=bool(p["italic"]),
                latin_font=latin_font,
                east_asian_font=east_asian_font,
            )
        plain_lines.append(plain_line)
        rich_paragraphs.append(
            {
                "align": p["align"],
                "space_before": p["space_before"],
                "font_size": float(p["font_size"]),
                "color": str(p["color"]),
                "bold": bool(p["bold"]),
                "italic": bool(p["italic"]),
                "runs": runs,
            }
        )
    return "\n".join(plain_lines), rich_paragraphs


def estimate_line_width_pt(line: str, font_size: float) -> float:
    """Conservative width estimate in PowerPoint points for mixed CJK + Latin text."""
    width = 0.0
    for ch in line:
        code = ord(ch)
        if ch.isspace():
            width += 0.30 * font_size
        elif code >= 0x2E80:
            width += 1.02 * font_size
        elif ch.isupper():
            width += 0.68 * font_size
        else:
            width += 0.54 * font_size
    return width


def apply_template_to_scene(
    scene: dict[str, Any],
    template_id: str,
    overrides: dict[str, Any] | None = None,
    lib_dir: Path | None = None,
    visual_style_id: str | None = None,
    style_dir: Path | None = None,
    design_resources: dict[str, str] | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Apply a resolved template + optional visual style / independent resources onto a routegraph.diagram.v1 scene."""
    combined_overrides = deep_merge(scene.get("template_overrides", {}), overrides or {})
    effective_vstyle = visual_style_id or scene.get("visual_style")
    effective_resources = deep_merge(scene.get("design_resources", {}), design_resources or {})
    resolved = resolve_template(
        template_id,
        overrides=combined_overrides,
        lib_dir=lib_dir,
        visual_style_id=effective_vstyle,
        style_dir=style_dir,
        design_resources=effective_resources or None,
    )
    cfg = resolved["config"]
    typo = cfg["typography"]
    node_cfg = cfg["node"]
    edge_cfg = cfg["edge"]

    out = copy.deepcopy(scene)
    out["template"] = resolved["id"]
    if resolved.get("visual_style_id"):
        out["visual_style"] = resolved["visual_style_id"]
    if resolved.get("design_resources"):
        out["design_resources"] = resolved["design_resources"]
    if resolved["applied_overrides"]:
        out["template_overrides"] = resolved["applied_overrides"]
    out.setdefault("canvas_background", cfg["canvas"]["background"])
    out["font"] = typo["latin_font"]
    out["font_east_asian"] = typo["east_asian_font"]

    # Populate default edge_styles while preserving any explicit scene edge_styles
    base_edge_styles: dict[str, Any] = {}
    for ek in ("solid", "dashed", "bus", "divider", "feedback"):
        if ek in edge_cfg:
            base_edge_styles[ek] = copy.deepcopy(edge_cfg[ek])
            base_edge_styles[ek]["shadow"] = edge_cfg.get("shadow", False)

    auto_norm = bool(typo.get("dash_convention", {}).get("auto_normalize_ranges", False))

    existing_edge_styles = out.get("edge_styles", {})
    for k, v in existing_edge_styles.items():
        if k in base_edge_styles and isinstance(v, dict):
            base_edge_styles[k] = deep_merge(base_edge_styles[k], v)
        else:
            base_edge_styles[k] = copy.deepcopy(v)
    out["edge_styles"] = base_edge_styles

    # Apply defaults to nodes
    for node in out.get("nodes", []):
        kind = node.get("kind", "box")
        if kind in SEMANTIC_NODE_KINDS and not node.get("decorative"):
            if "fill" not in node and node_cfg.get("fill") is not None:
                node["fill"] = node_cfg["fill"]
            if "stroke" not in node and node_cfg.get("stroke") is not None:
                node["stroke"] = node_cfg["stroke"]
            if node.get("stroke") is not None:
                node.setdefault("stroke_width", node_cfg["stroke_width"])
                node.setdefault("stroke_dash", node_cfg.get("stroke_dash", "solid"))
            node.setdefault("shadow", node_cfg.get("shadow", False))
            node.setdefault("padding", copy.deepcopy(node_cfg.get("padding", [4, 2, 4, 2])))
            node.setdefault("vertical_align", typo.get("vertical_align", "middle"))
            if kind == "round_rect" and "corner_radius" not in node and node_cfg.get("corner_radius") is not None:
                node["corner_radius"] = node_cfg["corner_radius"]
            if "text" in node or "rich_text" in node:
                node.setdefault("font_size", typo["font_sizes"]["node_title"])
                node.setdefault("color", typo["text_color"])
                node.setdefault("bold", typo["bold"])
                node.setdefault("align", typo["align"])
                node.setdefault("font_latin", typo["latin_font"])
                node.setdefault("font_east_asian", typo["east_asian_font"])
                if "rich_text" not in node and isinstance(node.get("text"), str):
                    plain, rich = parse_rich_text(
                        node["text"],
                        font_size=float(node["font_size"]),
                        subtitle_font_size=float(typo["font_sizes"]["node_subtitle"]),
                        color=str(node["color"]),
                        muted_color=str(typo["muted_color"]),
                        bold=bool(node["bold"]),
                        align=int(node["align"]),
                        space_before=float(typo.get("paragraph_space_before", 3.0)),
                        latin_font=str(node["font_latin"]),
                        east_asian_font=str(node["font_east_asian"]),
                        auto_normalize_ranges=auto_norm,
                    )
                    node["text"] = plain
                    node["rich_text"] = rich
        elif kind == "junction":
            node.setdefault("shadow", False)

    # Apply defaults to standalone text blocks
    for txt in out.get("texts", []):
        txt.setdefault("font_size", typo["font_sizes"]["edge_label"])
        txt.setdefault("color", typo["text_color"])
        txt.setdefault("bold", typo["bold"])
        txt.setdefault("align", typo["align"])
        txt.setdefault("vertical_align", typo.get("vertical_align", "middle"))
        txt.setdefault("padding", [0, 0, 0, 0])
        txt.setdefault("font_latin", typo["latin_font"])
        txt.setdefault("font_east_asian", typo["east_asian_font"])
        if "rich_text" not in txt and isinstance(txt.get("text"), str):
            plain, rich = parse_rich_text(
                txt["text"],
                font_size=float(txt["font_size"]),
                color=str(txt["color"]),
                muted_color=str(typo["muted_color"]),
                bold=bool(txt["bold"]),
                align=int(txt["align"]),
                space_before=0.0,
                latin_font=str(txt["font_latin"]),
                east_asian_font=str(txt["font_east_asian"]),
                auto_normalize_ranges=auto_norm,
            )
            txt["text"] = plain
            txt["rich_text"] = rich

    # Assign default style_key="solid" to edges that omit both style_key and explicit dash/style
    for edge in out.get("edges", []):
        if "style_key" not in edge:
            dash = edge.get("style", {}).get("dash")
            if dash and dash != "solid":
                edge["style_key"] = "dashed"
            else:
                edge["style_key"] = "solid"

    return out, resolved


def _boxes_overlap(a: list[float], b: list[float], tol: float = 0.5) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return (ax + aw - tol > bx) and (bx + bw - tol > ax) and (ay + ah - tol > by) and (by + bh - tol > ay)


def verify_template_compliance(
    scene: dict[str, Any],
    plan: dict[str, Any],
    receipt: dict[str, Any],
    root: Any,
    shapes: dict[str, Any],
) -> dict[str, Any]:
    """Verify rendered PPTX OOXML + COM receipt against template-specific acceptance criteria."""
    template_id = plan.get("template_id")
    resolved = plan.get("template_resolved")
    if not template_id or not resolved:
        return {"template_id": None, "status": "skipped", "errors": [], "warnings": [], "checked_rules": []}

    cfg = resolved["config"]
    criteria = resolved.get("acceptance_criteria", {})
    tol = float(criteria.get("tolerance_pt", 0.05))
    errors: list[str] = []
    warnings: list[str] = []
    checked: list[str] = []

    # 1. Background color check
    if criteria.get("require_exact_background"):
        checked.append("exact_background")
        expected_bg = cfg["canvas"]["background"].upper()
        bg_clr = root.find("p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
        if bg_clr is None or (bg_clr.get("val") or "").upper() != expected_bg:
            errors.append(f"template/{template_id}: slide background expected #{expected_bg}")

    graph = plan["diagram"]

    # 2. Semantic shape nodes: geometry, fill, border width, border color, no shadow/gradient, no overlap
    box_nodes = [
        n for n in graph.get("nodes", [])
        if n.get("kind", "box") in SEMANTIC_NODE_KINDS and not n.get("decorative")
    ]
    if criteria.get("require_sharp_rect_nodes"):
        checked.append("sharp_rect_nodes")
    if criteria.get("require_exact_node_border_width"):
        checked.append("node_border_width")
    if criteria.get("forbid_shadows"):
        checked.append("forbid_shadows")
    if criteria.get("forbid_gradients"):
        checked.append("forbid_gradients")

    for node in box_nodes:
        sname = "node/" + node["id"]
        shape = shapes.get(sname)
        if shape is None:
            continue
        spPr = shape.find("p:spPr", NS)
        if spPr is None:
            continue
        if criteria.get("require_sharp_rect_nodes") and node.get("kind", "box") == "box":
            prst = spPr.find("a:prstGeom", NS)
            if prst is None or prst.get("prst") != "rect":
                errors.append(f"template/{template_id}: {sname} must be a sharp rectangle (rect)")
        if criteria.get("forbid_gradients") and spPr.find("a:gradFill", NS) is not None:
            errors.append(f"template/{template_id}: {sname} must not use gradient fill")
        if criteria.get("forbid_shadows"):
            if spPr.find(".//a:outerShdw", NS) is not None or spPr.find(".//a:innerShdw", NS) is not None:
                errors.append(f"template/{template_id}: {sname} must not have shadow")
        if criteria.get("require_exact_node_border_width") and node.get("stroke") is not None:
            expected_sw = float(node.get("stroke_width", cfg["node"]["stroke_width"]))
            ln = spPr.find("a:ln", NS)
            if ln is None or ln.get("w") is None:
                errors.append(f"template/{template_id}: {sname} missing explicit border width")
            else:
                actual_sw = int(ln.get("w")) / EMU
                if abs(actual_sw - expected_sw) > tol:
                    errors.append(f"template/{template_id}: {sname} border width {actual_sw:.2f}pt != expected {expected_sw:.2f}pt")
            expected_stroke = str(node.get("stroke", cfg["node"]["stroke"])).upper()
            ln_clr = ln.find("a:solidFill/a:srgbClr", NS) if ln is not None else None
            if ln_clr is None or (ln_clr.get("val") or "").upper() != expected_stroke:
                errors.append(f"template/{template_id}: {sname} border color != #{expected_stroke}")
        if node.get("fill") is not None:
            expected_fill = str(node.get("fill", cfg["node"]["fill"])).upper()
            fill_clr = spPr.find("a:solidFill/a:srgbClr", NS)
            if fill_clr is None or (fill_clr.get("val") or "").upper() != expected_fill:
                errors.append(f"template/{template_id}: {sname} fill color != #{expected_fill}")

    if criteria.get("require_no_node_overlap"):
        checked.append("no_node_overlap")
        for i, n1 in enumerate(box_nodes):
            for n2 in box_nodes[i + 1 :]:
                if _boxes_overlap(n1["box"], n2["box"]):
                    errors.append(f"template/{template_id}: nodes {n1['id']} and {n2['id']} overlap")

    # 3. Edge checks: width, transparency=0, arrowhead type/size, orthogonal continuous dashed polylines
    if criteria.get("require_exact_edge_width"):
        checked.append("edge_width")
    if criteria.get("require_exact_arrowhead_type_and_size"):
        checked.append("arrowhead_type_and_size")
    if criteria.get("require_zero_edge_transparency"):
        checked.append("edge_transparency")
    if criteria.get("require_orthogonal_polylines"):
        checked.append("orthogonal_polylines")
    if criteria.get("require_continuous_dashed_polylines"):
        checked.append("continuous_dashed_polylines")

    for edge in graph.get("edges", []):
        sname = "edge/" + edge["id"]
        shape = shapes.get(sname)
        if shape is None:
            continue
        style = edge["style"]
        ln = shape.find("p:spPr/a:ln", NS)
        if ln is None:
            continue
        if criteria.get("forbid_shadows"):
            if shape.find("p:spPr//a:outerShdw", NS) is not None:
                errors.append(f"template/{template_id}: {sname} must not have shadow")
        if criteria.get("require_zero_edge_transparency") and float(style.get("transparency", 0.0)) == 0.0:
            alpha = ln.find("a:solidFill/a:srgbClr/a:alpha", NS)
            if alpha is not None and int(alpha.get("val", "100000")) < 100000:
                errors.append(f"template/{template_id}: {sname} has non-zero transparency")
        if criteria.get("require_exact_arrowhead_type_and_size"):
            for tag, end_k, w_k, l_k in (
                ("headEnd", "begin", "begin_width", "begin_length"),
                ("tailEnd", "end", "end_width", "end_length"),
            ):
                if style.get(end_k, "none") != "none":
                    el = ln.find("a:" + tag, NS)
                    if el is None:
                        errors.append(f"template/{template_id}: {sname} missing {tag}")
                    else:
                        exp_w = style.get(w_k, "med")
                        exp_l = style.get(l_k, "med")
                        if el.get("w", "med") != exp_w or el.get("len", "med") != exp_l:
                            errors.append(
                                f"template/{template_id}: {sname} {tag} size ({el.get('w')},{el.get('len')}) != expected ({exp_w},{exp_l})"
                            )
        if criteria.get("require_orthogonal_polylines") and edge.get("kind") == "polyline":
            pts = edge.get("points", [])
            for p1, p2 in zip(pts, pts[1:]):
                if abs(p1[0] - p2[0]) > 1e-4 and abs(p1[1] - p2[1]) > 1e-4:
                    errors.append(f"template/{template_id}: {sname} has non-orthogonal segment {p1}->{p2}")
        if criteria.get("require_continuous_dashed_polylines") and style.get("dash") != "solid":
            if edge.get("kind") == "polyline":
                path = shape.find("p:spPr/a:custGeom/a:pathLst/a:path", NS)
                if path is None:
                    errors.append(f"template/{template_id}: dashed polyline {sname} missing single custGeom path")

    # 4. Typography & native sub/superscript checks
    if criteria.get("require_dual_script_fonts"):
        checked.append("dual_script_fonts")
        exp_latin = cfg["typography"]["latin_font"]
        ea_aliases = set(cfg["typography"].get("east_asian_font_aliases", []))
        ea_aliases.add(cfg["typography"]["east_asian_font"])
        if cfg["typography"]["east_asian_font"] in {"黑体", "SimHei"}:
            ea_aliases.update({"黑体", "SimHei"})
        for item in box_nodes + list(graph.get("texts", [])):
            if not item.get("text"):
                continue
            prefix = "text/" if item in graph.get("texts", []) else "node/"
            shape = shapes.get(prefix + item["id"])
            if shape is None:
                continue
            runs = shape.findall(".//p:txBody/a:p/a:r", NS)
            if not runs:
                continue
            has_latin = any((r.find("a:rPr/a:latin", NS) is not None and r.find("a:rPr/a:latin", NS).get("typeface") == exp_latin) for r in runs)
            has_ea = any((r.find("a:rPr/a:ea", NS) is not None and r.find("a:rPr/a:ea", NS).get("typeface") in ea_aliases) for r in runs)
            if not has_latin:
                errors.append(f"template/{template_id}: {prefix}{item['id']} missing latin font '{exp_latin}'")
            if not has_ea:
                errors.append(f"template/{template_id}: {prefix}{item['id']} missing East Asian font in {sorted(ea_aliases)}")

    if criteria.get("require_native_sub_superscripts_when_present"):
        checked.append("native_sub_superscripts")
        for item in box_nodes + list(graph.get("texts", [])):
            rich = item.get("rich_text")
            if not rich:
                continue
            expect_sub = any(r.get("subscript") for p in rich for r in p.get("runs", []))
            expect_sup = any(r.get("superscript") for p in rich for r in p.get("runs", []))
            if not expect_sub and not expect_sup:
                continue
            prefix = "text/" if item in graph.get("texts", []) else "node/"
            shape = shapes.get(prefix + item["id"])
            if shape is None:
                continue
            baselines = [int(rpr.get("baseline", "0")) for rpr in shape.findall(".//p:txBody/a:p/a:r/a:rPr", NS) if rpr.get("baseline")]
            if expect_sub and not any(b < 0 for b in baselines):
                errors.append(f"template/{template_id}: {prefix}{item['id']} missing native subscript baseline")
            if expect_sup and not any(b > 0 for b in baselines):
                errors.append(f"template/{template_id}: {prefix}{item['id']} missing native superscript baseline")

    if criteria.get("require_no_text_overflow"):
        checked.append("no_text_overflow")

    # 5. COM Line.Weight cross-check on nodes & uniform default border consistency
    com_nodes = {n["id"]: n for n in receipt.get("diagram", {}).get("nodes", [])}
    if criteria.get("require_com_line_weight_match") and com_nodes:
        checked.append("com_line_weight_match")
        for node in box_nodes:
            entry = com_nodes.get(node["id"])
            if entry is None or entry.get("line_weight") is None:
                continue
            expected_sw = float(node.get("stroke_width", cfg["node"]["stroke_width"]))
            actual_com_sw = float(entry["line_weight"])
            if abs(actual_com_sw - expected_sw) > tol:
                errors.append(
                    f"template/{template_id}: node/{node['id']} COM Line.Weight {actual_com_sw:.2f}pt != expected {expected_sw:.2f}pt"
                )

    if criteria.get("require_uniform_default_border_width"):
        checked.append("uniform_default_border_width")
        default_sw = float(cfg["node"]["stroke_width"])
        non_explicit = [n for n in box_nodes if not n.get("explicit_stroke_width")]
        for node in non_explicit:
            sw = float(node.get("stroke_width", default_sw))
            if abs(sw - default_sw) > tol:
                errors.append(
                    f"template/{template_id}: node/{node['id']} border width {sw:.2f}pt deviates from uniform default {default_sw:.2f}pt without explicit user override"
                )

    # 6. Unicode dash codepoint audit across actual OOXML text runs & COM text receipt
    dash_cfg = cfg["typography"].get("dash_convention", {})
    forbid_en_em = bool(dash_cfg.get("forbid_en_em_dash", False))
    dash_audit_summary = {"ascii_hyphen_count": 0, "math_minus_count": 0, "forbidden_dash_violations": []}
    if criteria.get("require_ascii_hyphen_ranges") and forbid_en_em:
        checked.append("ascii_hyphen_unicode_audit")
        for item in box_nodes + list(graph.get("texts", [])):
            if not item.get("text"):
                continue
            prefix = "text/" if item in graph.get("texts", []) else "node/"
            shape = shapes.get(prefix + item["id"])
            if shape is None:
                continue
            xml_text = "\n".join("".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in shape.findall("p:txBody/a:p", NS))
            res = audit_text_dashes(xml_text, forbid_en_em_dash=True)
            dash_audit_summary["ascii_hyphen_count"] += len(res["ascii_hyphens"])
            dash_audit_summary["math_minus_count"] += len(res["math_minuses"])
            for v in res["violations"]:
                entry = {"object": prefix + item["id"], **v}
                dash_audit_summary["forbidden_dash_violations"].append(entry)
                errors.append(
                    f"template/{template_id}: {prefix}{item['id']} contains forbidden {v['unicode']} in {v['context']!r}; use ASCII hyphen '-' (U+002D) for ranges/compounds"
                )

    # 7. Enforce connector object integrity (no split straight arrows)
    if criteria.get("forbid_split_straight_arrows"):
        checked.append("forbid_split_straight_arrows")
        for w in plan.get("warnings", []):
            if str(w).startswith("Split straight arrow"):
                errors.append(f"template/{template_id}: {w}")

    return {
        "template_id": template_id,
        "status": "fail" if errors else "pass",
        "checked_rules": checked,
        "errors": errors,
        "warnings": warnings,
        "unicode_dash_audit": dash_audit_summary,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect and validate the RouteGraph template library.")
    parser.add_argument("--list", action="store_true", help="List registered templates")
    parser.add_argument("--info", type=str, help="Show resolved template configuration for a template ID")
    parser.add_argument("--override", action="append", default=[], help="Override parameter (key.path=value)")
    parser.add_argument("--validate-registry", action="store_true", help="Validate registry and all implemented templates")
    args = parser.parse_args()

    if args.list:
        print(json.dumps(list_templates(), ensure_ascii=False, indent=2))
        return
    if args.info:
        resolved = resolve_template(args.info, overrides=parse_cli_overrides(args.override))
        print(json.dumps(resolved, ensure_ascii=False, indent=2))
        return
    if args.validate_registry:
        reg = load_registry()
        checked = []
        for entry in reg.get("templates", []):
            if entry.get("status") == "implemented":
                res = resolve_template(entry["id"])
                checked.append({"id": res["id"], "version": res["version"], "status": "ok"})
        print(json.dumps({"registry": "ok", "checked": checked}, ensure_ascii=False, indent=2))
        return
    parser.print_help()


if __name__ == "__main__":
    main()
