"""Generate 11 native editable PowerPoint (.pptx) + PNG Design Resource Atlases.

Every atlas is compiled through RouteGraph's own diagram.v1 -> render-plan.v1 ->
PowerPoint COM pipeline so 100% of shapes, swatches, icons, connectors, and formulas
are native editable PowerPoint vector objects (zero raster images).
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from design_library import (
    compose_design_resources,
    list_resources,
    load_style_presets,
)
from diagram import compile_diagram
from templates import parse_rich_text
from verify_diagram import verify as verify_diagram_pptx

RENDER_PS1 = REPO_ROOT / "scripts" / "render_instrument.ps1"


def _rt(text: str, fs: float, color: str = "1E293B", bold: bool = False, align: int = 2) -> tuple[str, list[dict[str, Any]]]:
    return parse_rich_text(
        text,
        font_size=fs,
        color=color,
        muted_color="475569",
        bold=bold,
        align=align,
        space_before=2.0,
        latin_font="Times New Roman",
        east_asian_font="黑体",
        auto_normalize_ranges=True,
    )


class AtlasBuilder:
    def __init__(self, title: str, subtitle: str, width: float = 1120.0, height: float = 640.0):
        self.w = width
        self.h = height
        self.panels: list[dict[str, Any]] = []
        self.nodes: list[dict[str, Any]] = []
        self.texts: list[dict[str, Any]] = []
        self.edges: list[dict[str, Any]] = []
        self._seq = 0
        # Clean header bar
        self.panel("hdr-bg", [0, 0, width, 66], fill="F8FAFC", stroke="E2E8F0", stroke_width=0.75, z_order=1)
        self.panel("hdr-bar", [0, 0, 6, 66], fill="2B4C7E", z_order=2)
        self.text("atlas-title", title, [22, 10, width - 44, 28], fs=19, color="0F172A", bold=True, align=1, z_order=20)
        self.text("atlas-sub", subtitle, [22, 39, width - 44, 20], fs=11.5, color="475569", bold=False, align=1, z_order=20)

    def _uid(self, prefix: str) -> str:
        self._seq += 1
        return f"{prefix}-{self._seq}"

    def panel(
        self,
        pid: str,
        box: list[float],
        *,
        kind: str = "box",
        corner_radius: float = 0.0,
        fill: str | None = "FFFFFF",
        stroke: str | None = None,
        stroke_width: float = 1.0,
        stroke_dash: str = "solid",
        z_order: int = 2,
    ) -> str:
        item: dict[str, Any] = {
            "id": pid,
            "kind": kind,
            "box": [round(float(v), 2) for v in box],
            "shadow": False,
            "z_order": z_order,
        }
        if kind == "round_rect":
            item["corner_radius"] = corner_radius
        if fill is not None:
            item["fill"] = fill
        if stroke is not None:
            item["stroke"] = stroke
            item["stroke_width"] = stroke_width
            item["stroke_dash"] = stroke_dash
        self.panels.append(item)
        return pid

    def node(
        self,
        nid: str,
        box: list[float],
        *,
        kind: str = "box",
        corner_radius: float = 0.0,
        chevron_depth: float | None = None,
        fill: str | None = "FFFFFF",
        stroke: str | None = "000000",
        stroke_width: float = 1.5,
        stroke_dash: str = "solid",
        text: str | None = None,
        fs: float = 12.0,
        color: str = "0F172A",
        bold: bool = False,
        align: int = 2,
        padding: list[float] | None = None,
        z_order: int = 10,
    ) -> str:
        item: dict[str, Any] = {
            "id": nid,
            "kind": kind,
            "box": [round(float(v), 2) for v in box],
            "shadow": False,
            "z_order": z_order,
        }
        if kind == "round_rect":
            item["corner_radius"] = corner_radius
        if chevron_depth is not None and kind in {"chevron", "pentagon"}:
            item["chevron_depth"] = chevron_depth
        if fill is not None:
            item["fill"] = fill
        if stroke is not None:
            item["stroke"] = stroke
            item["stroke_width"] = stroke_width
            item["stroke_dash"] = stroke_dash
        if text is not None:
            plain, rich = _rt(text, fs, color=color, bold=bold, align=align)
            item.update(
                {
                    "text": plain,
                    "rich_text": rich,
                    "font_size": fs,
                    "color": color,
                    "bold": bold,
                    "align": align,
                    "vertical_align": "middle",
                    "padding": padding or [6, 3, 6, 3],
                    "font_latin": "Times New Roman",
                    "font_east_asian": "黑体",
                }
            )
        self.nodes.append(item)
        return nid

    def junction(self, jid: str, cx: float, cy: float, size: float = 0.4) -> str:
        self.nodes.append(
            {
                "id": jid,
                "kind": "junction",
                "box": [round(cx - size / 2, 2), round(cy - size / 2, 2), size, size],
                "shadow": False,
                "z_order": 5,
            }
        )
        return jid

    def text(
        self,
        tid: str,
        txt: str,
        box: list[float],
        *,
        fs: float = 12.0,
        color: str = "0F172A",
        bold: bool = False,
        align: int = 1,
        z_order: int = 15,
    ) -> str:
        plain, rich = _rt(txt, fs, color=color, bold=bold, align=align)
        self.texts.append(
            {
                "id": tid,
                "box": [round(float(v), 2) for v in box],
                "text": plain,
                "rich_text": rich,
                "font_size": fs,
                "color": color,
                "bold": bold,
                "align": align,
                "vertical_align": "middle",
                "padding": [0, 0, 0, 0],
                "font_latin": "Times New Roman",
                "font_east_asian": "黑体",
                "z_order": z_order,
            }
        )
        return tid

    def edge(
        self,
        eid: str,
        src: str,
        sp: str,
        tgt: str,
        tp: str,
        *,
        kind: str = "connector",
        connector_type: str = "straight",
        waypoints: list[list[float]] | None = None,
        style: dict[str, Any] | None = None,
        z_order: int = 12,
    ) -> str:
        item: dict[str, Any] = {
            "id": eid,
            "kind": kind,
            "source": {"node": src, "port": sp},
            "target": {"node": tgt, "port": tp},
            "style": style or {"color": "1E293B", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"},
            "z_order": z_order,
        }
        if kind == "connector" and connector_type != "straight":
            item["connector_type"] = connector_type
        if kind == "polyline":
            item["route"] = {"orthogonal": bool(waypoints is None or not getattr(self, "_allow_diag", False)), "waypoints": waypoints or []}
        self.edges.append(item)
        return eid

    def card_shell(self, idx: int, x: float, y: float, w: float, h: float, title: str, res_id: str, note: str) -> None:
        self.panel(f"card-{idx}", [x, y, w, h], kind="round_rect", corner_radius=0.04, fill="FFFFFF", stroke="CBD5E1", stroke_width=0.9, z_order=2)
        self.text(f"card-t-{idx}", title, [x + 10, y + 7, w - 20, 18], fs=12, color="0F172A", bold=True, align=1)
        self.text(f"card-id-{idx}", f"ID: {res_id}", [x + 10, y + 25, w - 20, 15], fs=9.5, color="2B4C7E", bold=False, align=1)
        self.text(f"card-n-{idx}", note, [x + 10, y + h - 24, w - 20, 18], fs=8.8, color="64748B", bold=False, align=1)

    def build_scene(self) -> dict[str, Any]:
        return {
            "schema_version": "routegraph.diagram.v1",
            "canvas": [self.w, self.h],
            "canvas_background": "FFFFFF",
            "font": "Times New Roman",
            "font_east_asian": "黑体",
            "edge_styles": {},
            "panels": self.panels,
            "nodes": self.nodes,
            "texts": self.texts,
            "edges": self.edges,
            "groups": [],
            "crossings": [],
            "references": [],
            "uncertainties": [],
        }


def build_01_color_atlas() -> dict[str, Any]:
    items = list_resources("color")
    ab = AtlasBuilder("01 | 配色库图鉴 (Color Library)", "7 套独立科研配色方案 — 仅控制色彩角色，不改变 1.5 pt 线宽或布局；支持 60-30-10 低饱和点缀与黑白打印安全", 1120, 620)
    cols = 4
    cw, ch, gx, gy = 256.0, 238.0, 16.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x = x0 + c * (cw + gx)
        y = y0 + r * (ch + gy)
        p = it["parameters"]
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:2]))
        swatches = [
            ("边框", p["node_stroke"]),
            ("强调", p["accent_color"]),
            ("高亮底", p["highlight_fill"]),
            ("容器底", p["container_fill"]),
            ("容器标", p["container_header_fill"]),
            ("箭头", p["edge_solid_color"]),
        ]
        sw_w = 34.0
        for si, (slbl, hex_c) in enumerate(swatches):
            sx = x + 12 + si * (sw_w + 5)
            sy = y + 48
            ab.node(f"sw-{idx}-{si}", [sx, sy, sw_w, 26], kind="round_rect", corner_radius=0.14, fill=hex_c, stroke="CBD5E1", stroke_width=0.75)
            ab.text(f"swl-{idx}-{si}", slbl, [sx - 2, sy + 28, sw_w + 4, 14], fs=8.5, color="475569", align=2)
        # Mini preview: container + standard node + highlight node + arrow
        ab.panel(f"prev-c-{idx}", [x + 12, y + 96, cw - 24, 108], kind="round_rect", corner_radius=0.05, fill=p["container_fill"], stroke=p["container_stroke"], stroke_width=0.9, stroke_dash="dash", z_order=3)
        ab.panel(f"prev-ch-{idx}", [x + 13, y + 97, cw - 26, 20], fill=p["container_header_fill"], z_order=4)
        ab.text(f"prev-ct-{idx}", "阶段容器示例", [x + 18, y + 98, cw - 36, 18], fs=9.5, color=p["container_header_text_color"], bold=True, align=1, z_order=5)
        n1 = ab.node(f"pn1-{idx}", [x + 22, y + 125, 88, 34], kind="round_rect", corner_radius=0.10, fill=p["node_fill"], stroke=p["node_stroke"], stroke_width=1.5, text="常规步骤", fs=10.5, color=p["text_color"])
        n2 = ab.node(f"pn2-{idx}", [x + 138, y + 125, 92, 34], kind="round_rect", corner_radius=0.10, fill=p["highlight_fill"], stroke=p["highlight_stroke"], stroke_width=1.5, text="核心模块", fs=10.5, color=p["accent_text_color"], bold=True)
        ab.edge(f"pe-{idx}", n1, "right", n2, "left", style={"color": p["edge_solid_color"], "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
        ab.text(f"prev-cap-{idx}", f"主色 #{p['accent_color']} · 高亮 #{p['highlight_fill']}", [x + 20, y + 172, cw - 40, 22], fs=9.5, color=p["muted_color"], align=2)
    return ab.build_scene()


def build_02_shape_atlas() -> dict[str, Any]:
    items = list_resources("shape")
    cols = 4
    cw, ch, gx, gy = 294.0, 150.0, 16.0, 16.0
    rows = (len(items) + cols - 1) // cols
    canvas_w = int(24 * 2 + cols * cw + (cols - 1) * gx)
    canvas_h = int(86 + rows * ch + (rows - 1) * gy + 24)
    ab = AtlasBuilder(
        f"02 | 节点与方框形态库图鉴 (Shape Library — {len(items)} 种 Visio 启发式原生形状)",
        "全部 100% 原生 PowerPoint AutoShape — 继承 1.5 pt 框线基准、文本安全区补偿与实测 COM 中点连接位自动跟随",
        canvas_w,
        canvas_h,
    )
    x0, y0 = 24.0, 86.0
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        p = it["parameters"]
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:2]))
        kind = p["shape_kind"]
        cr = float(p.get("corner_radius", 0.0))
        dash = str(p.get("stroke_dash", "solid"))
        stroke = None if p.get("card_style") == "borderless" else "1E293B"
        fill = "EEF2F6" if p.get("card_style") == "borderless" else "FFFFFF"
        bx, by, bw, bh = x + 42, y + 48, 210, 58
        if kind == "diamond":
            ab.node(f"sh-{idx}", [x + 74, y + 44, 146, 66], kind="diamond", fill="FFFFFF", stroke="1E293B", stroke_width=1.5, text="判定条件?", fs=11, color="0F172A", bold=True)
        elif kind == "chevron":
            ab.node(f"sh-{idx}-1", [x + 28, y + 54, 114, 44], kind="pentagon", chevron_depth=0.20, fill="2B4C7E", stroke="2B4C7E", stroke_width=1.5, text="阶段 1", fs=11, color="FFFFFF", bold=True)
            ab.node(f"sh-{idx}-2", [x + 148, y + 54, 118, 44], kind="chevron", chevron_depth=0.20, fill="475569", stroke="475569", stroke_width=1.5, text="阶段 2", fs=11, color="FFFFFF", bold=True)
        elif p.get("card_style") == "header_band":
            ab.panel(f"sh-bg-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=cr, fill="FFFFFF", z_order=7)
            ab.panel(f"sh-hb-{idx}", [bx + 1, by + 1, bw - 2, 22], fill="2D3748", z_order=8)
            ab.text(f"sh-ht-{idx}", "核心方法标题", [bx + 6, by + 2, bw - 12, 20], fs=10.5, color="FFFFFF", bold=True, align=2, z_order=12)
            ab.text(f"sh-bt-{idx}", "参数与表达式说明", [bx + 6, by + 28, bw - 12, 24], fs=10, color="334155", align=2, z_order=12)
            ab.node(f"sh-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=cr, fill=None, stroke="1E293B", stroke_width=1.5, z_order=11)
        elif p.get("card_style") == "accent_left":
            ab.node(f"sh-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=cr, fill="F5F8FC", stroke="2B4C7E", stroke_width=1.5, text="左侧强调条卡片\nC_{pred}(*t*) − C_{CF}(*t*)", fs=10.5, color="1E293B", padding=[14, 4, 6, 4])
            ab.node(f"sh-bar-{idx}", [bx + 1.5, by + 3.5, 4.5, bh - 7.0], kind="box", fill="2B4C7E", stroke=None, z_order=12)
        elif it["id"] == "shape-pill-endpoints":
            ab.node(f"sh-{idx}-1", [x + 22, y + 56, 102, 40], kind="pill", fill="F1F5F9", stroke="1E293B", stroke_width=1.5, text="起止胶囊", fs=10.5, color="0F172A")
            ab.node(f"sh-{idx}-2", [x + 150, y + 56, 118, 40], kind="round_rect", corner_radius=0.12, fill="FFFFFF", stroke="334155", stroke_width=1.5, text="过程微圆角", fs=10.5, color="0F172A")
            ab.edge(f"sh-e-{idx}", f"sh-{idx}-1", "right", f"sh-{idx}-2", "left")
        elif kind == "parallelogram":
            ab.node(f"sh-{idx}", [x + 42, y + 50, 210, 52], kind="parallelogram", fill="FFFFFF", stroke="1E293B", stroke_width=1.5, text="多源观测数据输入", fs=11, color="0F172A", padding=[18, 4, 18, 4])
        elif kind == "cylinder":
            ab.node(f"sh-{idx}", [x + 62, y + 46, 170, 62], kind="cylinder", fill="F8FAFC", stroke="1E293B", stroke_width=1.5, text="历史监测数据库", fs=10.5, color="0F172A", padding=[8, 16, 8, 4])
        elif kind == "predefined_process":
            ab.node(f"sh-{idx}", [x + 42, y + 50, 210, 54], kind="predefined_process", fill="F5F8FC", stroke="2B4C7E", stroke_width=1.5, text="XGBoost 核心模型", fs=11, color="0F172A", bold=True, padding=[16, 4, 16, 4])
        elif kind == "document":
            ab.node(f"sh-{idx}", [x + 54, y + 48, 186, 58], kind="document", fill="FFFFFF", stroke="1E293B", stroke_width=1.5, text="归因诊断报告", fs=11, color="0F172A", padding=[8, 4, 8, 12])
        elif kind == "multi_document":
            ab.node(f"sh-{idx}", [x + 54, y + 48, 186, 58], kind="multi_document", fill="FFFFFF", stroke="1E293B", stroke_width=1.5, text="多情景清单集合", fs=10.5, color="0F172A", padding=[10, 8, 12, 12])
        elif kind == "hexagon":
            ab.node(f"sh-{idx}", [x + 42, y + 50, 210, 52], kind="hexagon", fill="FFFFFF", stroke="1E293B", stroke_width=1.5, text="实验前处理与初始化", fs=10.5, color="0F172A", padding=[18, 4, 18, 4])
        elif kind == "merge_node":
            n_l = ab.node(f"sh-{idx}-l", [x + 22, y + 59, 80, 34], kind="box", fill="FFFFFF", stroke="334155", stroke_width=1.2, text="分支 A", fs=10, color="0F172A")
            n_m = ab.node(f"sh-{idx}", [x + 128, y + 57, 38, 38], kind="merge_node", fill="F1F5F9", stroke="1E293B", stroke_width=1.5, text="Σ", fs=12, color="0F172A", bold=True, padding=[2, 2, 2, 2])
            n_r = ab.node(f"sh-{idx}-r", [x + 192, y + 59, 80, 34], kind="box", fill="FFFFFF", stroke="334155", stroke_width=1.2, text="汇聚后", fs=10, color="0F172A")
            ab.edge(f"sh-e1-{idx}", n_l, "right", n_m, "left")
            ab.edge(f"sh-e2-{idx}", n_m, "right", n_r, "left")
        elif kind == "note":
            ab.node(f"sh-{idx}", [x + 48, y + 48, 198, 56], kind="note", fill="F8FAFC", stroke="64748B", stroke_width=1.2, text="参数限制与注释说明\n(L = 120 h, *p* < 0.05)", fs=10, color="334155", padding=[8, 4, 14, 4])
        elif kind in {"left_bracket", "right_bracket"}:
            ab.node(f"sh-{idx}-lb", [x + 34, y + 48, 14, 58], kind="left_bracket", fill=None, stroke="1E293B", stroke_width=1.5)
            ab.node(f"sh-{idx}-b1", [x + 56, y + 52, 180, 22], kind="box", fill="FFFFFF", stroke="64748B", stroke_width=1.0, text="并行任务 1", fs=9.5, color="0F172A")
            ab.node(f"sh-{idx}-b2", [x + 56, y + 80, 180, 22], kind="box", fill="FFFFFF", stroke="64748B", stroke_width=1.0, text="并行任务 2", fs=9.5, color="0F172A")
            ab.node(f"sh-{idx}-rb", [x + 244, y + 48, 14, 58], kind="right_bracket", fill=None, stroke="1E293B", stroke_width=1.5)
        else:
            ab.node(f"sh-{idx}", [bx, by, bw, bh], kind=kind, corner_radius=cr, fill=fill, stroke=stroke, stroke_width=1.5, stroke_dash=dash, text="模块标题\nPM_{2.5} 归因分析", fs=11, color="0F172A")
    return ab.build_scene()


def build_03_arrow_atlas() -> dict[str, Any]:
    items = list_resources("arrow")
    ab = AtlasBuilder("03 | 箭头样式库图鉴 (Arrow Library)", "6 套原生箭头样式 + 宽导向箭头 — 统一继承 1.5 pt 线宽规范，与拓扑路由完全解耦", 1120, 560)
    cols = 2
    cw, ch, gx, gy = 524.0, 138.0, 24.0, 18.0
    x0, y0 = 24.0, 88.0
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        p = it["parameters"]
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:2]))
        # Show solid & dashed variants side by side
        for vi, (vkey, vlbl, ox) in enumerate((("solid", "实线主流程", x + 22), ("dashed", "虚线/反馈流", x + 272))):
            ep = dict(p[vkey])
            ep["color"] = "1E293B"
            ep["width"] = p["width"]
            ab.text(f"al-{idx}-{vi}", vlbl, [ox, y + 48, 220, 16], fs=10, color="475569", align=1)
            j1 = ab.junction(f"aj1-{idx}-{vi}", ox + 6, y + 82)
            j2 = ab.junction(f"aj2-{idx}-{vi}", ox + 210, y + 82)
            ab.edge(f"ae-{idx}-{vi}", j1, "right", j2, "left", style=ep)
    return ab.build_scene()


def build_04_connector_atlas() -> dict[str, Any]:
    ab = AtlasBuilder("04 | 连接符与路由库图鉴 (Connector Library)", "全部原生 PowerPoint 连接符与正交路由范式 — 贯穿直线不拆分、原生肘形优先、零断点零重叠、节点拖动自动跟随", 1120, 580)
    demos = [
        ("直连贯穿箭头（单对象不拆分）", "conn-orthogonal-native", "直线箭头为单一原生连接符，穿过多路汇线不拆段"),
        ("原生肘形连接符（自动跟随）", "conn-orthogonal-native", "简单 L/Z 型转折优先使用原生肘形连接符"),
        ("多源总线汇聚（U型汇流 + 贯穿直连）", "conn-bus-converge-fanout", "中心对齐箭头保持完整单对象，两侧汇流连续无断点"),
        ("单枢纽多路分发（对称正交总线）", "conn-bus-converge-fanout", "共享输入/核心模型向多维产出均衡分发"),
        ("外围跨层共享（独立非重叠通道）", "conn-peripheral-feedback", "多条外绕虚线自动分配独立外围通道与端口，零重叠"),
        ("迭代闭环反馈（外围带标签回环）", "conn-peripheral-feedback", "由下游判定/输出安全绕回上游修正模块"),
    ]
    cw, ch, gx, gy = 344.0, 224.0, 20.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, (title, rid, note) in enumerate(demos):
        r, c = divmod(idx, 3)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, title, rid, note)
        if idx == 0:
            a = ab.node("c0a", [x + 112, y + 54, 120, 32], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="1E293B", text="上游节点", fs=11)
            b = ab.node("c0b", [x + 112, y + 148, 120, 32], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="下游节点", fs=11)
            ab.edge("ce0", a, "bottom", b, "top", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
        elif idx == 1:
            a = ab.node("c1a", [x + 30, y + 60, 108, 34], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="1E293B", text="模块 A", fs=11)
            b = ab.node("c1b", [x + 204, y + 140, 108, 34], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="模块 B", fs=11)
            ab.edge("ce1", a, "right", b, "top", kind="connector", connector_type="elbow", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
        elif idx == 2:
            s1 = ab.node("c2s1", [x + 24, y + 54, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="输入 1", fs=10.5)
            s2 = ab.node("c2s2", [x + 130, y + 54, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="输入 2", fs=10.5)
            s3 = ab.node("c2s3", [x + 236, y + 54, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="输入 3", fs=10.5)
            tgt = ab.node("c2t", [x + 102, y + 146, 140, 34], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="核心融合模型", fs=11)
            ab.edge("ce2p", s2, "bottom", tgt, "top", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
            ab.edge("ce2u", s1, "bottom", s3, "bottom", kind="polyline", waypoints=[[x + 66, y + 114], [x + 278, y + 114]], style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "none"})
        elif idx == 3:
            src = ab.node("c3s", [x + 102, y + 54, 140, 32], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="共享核心枢纽", fs=11)
            t1 = ab.node("c3t1", [x + 24, y + 148, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="产出 1", fs=10.5)
            t2 = ab.node("c3t2", [x + 130, y + 148, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="产出 2", fs=10.5)
            t3 = ab.node("c3t3", [x + 236, y + 148, 84, 30], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="334155", text="产出 3", fs=10.5)
            jm = ab.junction("c3j", x + 172, y + 116, 0.2)
            ab.edge("ce3p", src, "bottom", t2, "top", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
            ab.edge("ce3l", jm, "left", t1, "top", kind="polyline", waypoints=[[x + 66, y + 116]], style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
            ab.edge("ce3r", jm, "right", t3, "top", kind="polyline", waypoints=[[x + 278, y + 116]], style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
        elif idx == 4:
            m = ab.node("c4m", [x + 122, y + 54, 150, 30], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="共享基础模型", fs=10.5)
            d1 = ab.node("c4d1", [x + 122, y + 106, 150, 28], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", text="下游分析 A", fs=10.5)
            d2 = ab.node("c4d2", [x + 122, y + 152, 150, 28], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", text="下游分析 B", fs=10.5)
            ab.edge("ce4a", m, "left", d1, "left", kind="polyline", waypoints=[[x + 86, y + 69], [x + 86, y + 120]], style={"color": "2B4C7E", "width": 1.5, "dash": "dash", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
            ab.edge("ce4b", m, "left", d2, "left", kind="polyline", waypoints=[[x + 56, y + 69], [x + 56, y + 166]], style={"color": "5A769A", "width": 1.5, "dash": "dash", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
        else:
            s = ab.node("c5s", [x + 54, y + 54, 146, 32], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", text="模型训练与参数", fs=10.5)
            g = ab.node("c5g", [x + 76, y + 122, 102, 52], kind="diamond", fill="EAF1FA", stroke="2B4C7E", text="精度达标?", fs=10.5)
            ab.edge("ce5f", s, "bottom", g, "top", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
            ab.edge("ce5r", g, "right", s, "right", kind="polyline", waypoints=[[x + 266, y + 148], [x + 266, y + 70]], style={"color": "5A769A", "width": 1.5, "dash": "dash", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
            ab.text("ce5l", "否: 调参", [x + 270, y + 98, 62, 20], fs=9.5, color="2B4C7E", align=1)
    return ab.build_scene()


def build_05_container_atlas() -> dict[str, Any]:
    items = list_resources("container")
    ab = AtlasBuilder("05 | 模块与容器库图鉴 (Container Library)", "5 种 Visio 风格底层背景容器 — 全部渲染于低 z_order 图层，绝不破坏顶层节点的原生连接符绑定", 1120, 560)
    cols = 3
    cw, ch, gx, gy = 344.0, 212.0, 20.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:2]))
        bx, by, bw, bh = x + 20, y + 50, cw - 40, 126
        if it["id"] == "container-none":
            n1 = ab.node(f"ct-{idx}-1", [bx + 24, by + 38, 108, 42], kind="box", fill="FFFFFF", stroke="000000", text="步骤 A", fs=11)
            n2 = ab.node(f"ct-{idx}-2", [bx + 172, by + 38, 108, 42], kind="box", fill="FFFFFF", stroke="000000", text="步骤 B", fs=11)
            ab.edge(f"cte-{idx}", n1, "right", n2, "left")
        elif it["id"] == "container-dashed-frame":
            ab.panel(f"ctp-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=0.05, fill="F8FAFC", stroke="94A3B8", stroke_width=1.0, stroke_dash="dash", z_order=3)
            ab.panel(f"ctph-{idx}", [bx + 10, by + 6, 104, 20], kind="round_rect", corner_radius=0.25, fill="E2E8F0", z_order=4)
            ab.text(f"ctpt-{idx}", "阶段一：建模", [bx + 12, by + 6, 100, 20], fs=10, color="1E293B", bold=True, align=2, z_order=5)
            n1 = ab.node(f"ct-{idx}-1", [bx + 18, by + 48, 114, 44], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", text="特征构建", fs=11)
            n2 = ab.node(f"ct-{idx}-2", [bx + 170, by + 48, 114, 44], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", text="响应训练", fs=11)
            ab.edge(f"cte-{idx}", n1, "right", n2, "left")
        elif it["id"] == "container-header-banner":
            ab.panel(f"ctp-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=0.04, fill="F6F9FC", stroke="AFC3DC", stroke_width=1.0, stroke_dash="solid", z_order=3)
            ab.panel(f"ctph-{idx}", [bx + 1, by + 1, bw - 2, 26], fill="2B4C7E", z_order=4)
            ab.text(f"ctpt-{idx}", "本研究反事实归因模块", [bx + 8, by + 2, bw - 16, 24], fs=11, color="FFFFFF", bold=True, align=2, z_order=5)
            n1 = ab.node(f"ct-{idx}-1", [bx + 18, by + 50, 114, 44], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="2B4C7E", text="情景构建", fs=11)
            n2 = ab.node(f"ct-{idx}-2", [bx + 170, by + 50, 114, 44], kind="round_rect", corner_radius=0.1, fill="EAF1FA", stroke="2B4C7E", text="TreeSHAP", fs=11)
            ab.edge(f"cte-{idx}", n1, "right", n2, "left", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
        elif it["id"] == "container-tinted-soft":
            ab.panel(f"ctp-{idx}", [bx, by, bw, bh], kind="round_rect", corner_radius=0.06, fill="F1F5F9", stroke=None, z_order=3)
            ab.text(f"ctpt-{idx}", "核心分析区（无框柔和底色）", [bx + 12, by + 6, bw - 24, 20], fs=10.5, color="334155", bold=True, align=1, z_order=5)
            n1 = ab.node(f"ct-{idx}-1", [bx + 18, by + 48, 114, 44], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="475569", text="子模块 1", fs=11)
            n2 = ab.node(f"ct-{idx}-2", [bx + 170, by + 48, 114, 44], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="475569", text="子模块 2", fs=11)
            ab.edge(f"cte-{idx}", n1, "right", n2, "left")
        else:
            ab.panel(f"ctp-{idx}-a", [bx + 68, by + 8, bw - 68, 52], fill="F8FAFC", stroke="CBD5E1", stroke_width=0.9, z_order=3)
            ab.panel(f"cth-{idx}-a", [bx, by + 8, 68, 52], fill="2A5C52", stroke="CBD5E1", stroke_width=0.9, z_order=4)
            ab.text(f"ctt-{idx}-a", "观测端", [bx + 4, by + 18, 60, 32], fs=10.5, color="FFFFFF", bold=True, align=2, z_order=5)
            ab.panel(f"ctp-{idx}-b", [bx + 68, by + 64, bw - 68, 52], fill="FFFFFF", stroke="CBD5E1", stroke_width=0.9, z_order=3)
            ab.panel(f"cth-{idx}-b", [bx, by + 64, 68, 52], fill="475569", stroke="CBD5E1", stroke_width=0.9, z_order=4)
            ab.text(f"ctt-{idx}-b", "模型端", [bx + 4, by + 74, 60, 32], fs=10.5, color="FFFFFF", bold=True, align=2, z_order=5)
            n1 = ab.node(f"ct-{idx}-1", [bx + 90, by + 18, 92, 32], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="2A5C52", text="质控观测", fs=10.5)
            n2 = ab.node(f"ct-{idx}-2", [bx + 198, by + 74, 92, 32], kind="round_rect", corner_radius=0.1, fill="ECF5F2", stroke="2A5C52", text="归因建模", fs=10.5)
            ab.edge(f"cte-{idx}", n1, "right", n2, "top", kind="connector", connector_type="elbow", style={"color": "2A5C52", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
    return ab.build_scene()


def build_06_typography_atlas() -> dict[str, Any]:
    ab = AtlasBuilder("06 | 字体与文字排版库图鉴 (Typography Library)", "统一中文黑体 (SimHei) + 英文/数字 Times New Roman；原生上下标 + 严格区分 ASCII '-' (U+002D) 与数学负号 '−' (U+2212)", 1120, 560)
    # Left panel: 4-tier typographic scale
    ab.panel("tp-left", [24, 88, 524, 444], kind="round_rect", corner_radius=0.04, fill="FFFFFF", stroke="CBD5E1", stroke_width=0.9)
    ab.text("tp-lh", "字号层级与中英混排示例", [40, 100, 490, 22], fs=13.5, color="2B4C7E", bold=True, align=1)
    samples = [
        ("L1 图标题 (20 pt)", "PM_{2.5} 污染过程驱动因素定量归因方法对比", 18.5, True),
        ("L2 栏目/阶段大标题 (17 pt)", "传统方法 (Hou et al., 2022)  vs  本研究方法", 16.0, True),
        ("L3 节点主标题 (16 pt)", "逐小时反事实背景 TreeSHAP 归因模块", 15.0, False),
        ("L4 公式与参数副标题 (14 pt)", "C_{pred}(*t*) − C_{CF,mean}(*t*) = Σφ_{*j*}(*t*), N = 440", 13.5, False),
        ("L5 边标签与图例 (13-14 pt)", "2021-2025年10-12月 | L = 120 h | −23.13 μg/m^{3}", 13.0, False),
    ]
    yy = 136.0
    for idx, (lbl, txt, fsz, bld) in enumerate(samples):
        ab.text(f"tpl-{idx}", lbl, [40, yy, 490, 16], fs=10, color="64748B", align=1)
        ab.text(f"tpt-{idx}", txt, [40, yy + 18, 490, 32], fs=fsz, color="0F172A", bold=bld, align=1)
        yy += 74.0

    # Right panel: 4 Typography Library presets + dash convention audit card
    ab.panel("tp-right", [572, 88, 524, 444], kind="round_rect", corner_radius=0.04, fill="FFFFFF", stroke="CBD5E1", stroke_width=0.9)
    ab.text("tp-rh", "4 套排版库预设与横线/符号规范", [588, 100, 490, 22], fs=13.5, color="2B4C7E", bold=True, align=1)
    presets = list_resources("typography")
    yy = 136.0
    for idx, it in enumerate(presets):
        fsz_title = it["parameters"]["font_sizes"]["node_title"]
        fsz_sub = it["parameters"]["font_sizes"]["node_subtitle"]
        al = "居中" if it["parameters"]["align"] == 2 else "左对齐"
        ab.node(
            f"tp-card-{idx}",
            [588, yy, 492, 62],
            kind="round_rect",
            corner_radius=0.08,
            fill="F8FAFC",
            stroke="94A3B8",
            stroke_width=1.0,
            text=f"**{it['name_zh']}** ({it['id']})\n主标题 {fsz_title} pt / 副标题 {fsz_sub} pt · {al} · 黑体 + Times New Roman",
            fs=11.5,
            color="1E293B",
            align=1,
            padding=[12, 4, 10, 4],
        )
        yy += 74.0
    ab.node(
        "tp-dash",
        [588, 440, 492, 74],
        kind="round_rect",
        corner_radius=0.08,
        fill="EAF1FA",
        stroke="2B4C7E",
        stroke_width=1.5,
        text="**横线与公式编码铁律（OOXML 自动审计）**\n范围/复合词用 ASCII '-' (U+002D): 2021-2025, 10-12月, Counterfactual-SHAP\n数学减号/负号用 '−' (U+2212): PM_{2.5,Obs} − PM_{2.5,MN}, −23.13 μg/m^{3}",
        fs=10.5,
        color="1E293B",
        align=1,
        padding=[12, 4, 10, 4],
    )
    return ab.build_scene()


def build_07_symbol_atlas() -> dict[str, Any]:
    ab = AtlasBuilder(
        "07 | 科研符号与原生矢量图标库图鉴 (Symbol Library — 8 图标 + 2 科学符号集)",
        "原生 PowerPoint 上下标科学记号 + 8 类已接入 node.icon 的纯原生矢量科研图标（支持 native_group 组合且连接符拖动跟随）",
        1180,
        740,
    )
    # Top 2 rows: 8 pure native PowerPoint vector icons (all wired into route_layout.py via node.icon)
    icons = [
        ("数据库 / 观测集", "icon-vector-data", "node.icon='icon-vector-data'"),
        ("文档 / 数据集", "icon-vector-doc", "node.icon='icon-vector-doc'"),
        ("核心计算模型", "icon-vector-model", "node.icon='icon-vector-model'"),
        ("统计趋势 / 柱状", "icon-vector-trend", "node.icon='icon-vector-trend'"),
        ("分布 / 比例分析", "icon-vector-pie", "node.icon='icon-vector-pie'"),
        ("归因目标 / 产出", "icon-vector-target", "node.icon='icon-vector-target'"),
        ("迭代闭环 / 反馈", "icon-vector-loop", "node.icon='icon-vector-loop'"),
        ("监测站点 / 传感器", "icon-vector-station", "node.icon='icon-vector-station'"),
    ]
    cw, ch, gx, gy = 270.0, 160.0, 17.0, 16.0
    x0, y0 = 24.0, 86.0
    for idx, (title, rid, note) in enumerate(icons):
        r, c = divmod(idx, 4)
        x = x0 + c * (cw + gx)
        y = y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, title, rid, note)
        # Render both large standalone vector icon (left) and embedded-in-node preview (right)
        cx, cy = x + 52.0, y + 88.0
        if idx == 0:  # cylinder database
            ab.node("ic0-c", [cx - 18, cy - 20, 36, 40], kind="cylinder", fill="EEF4FA", stroke="2B4C7E", stroke_width=1.5)
        elif idx == 1:  # document
            ab.node("ic1-p", [cx - 16, cy - 20, 32, 40], kind="document", fill="FFFFFF", stroke="2B4C7E", stroke_width=1.5)
            for li in range(3):
                ab.node(f"ic1-l{li}", [cx - 9, cy - 11 + li * 8, 18, 2.2], kind="box", fill="2B4C7E", stroke=None, z_order=12)
        elif idx == 2:  # model
            ab.node("ic2-o", [cx - 20, cy - 18, 40, 36], kind="round_rect", corner_radius=0.14, fill="EEF4FA", stroke="2B4C7E", stroke_width=1.5)
            ab.node("ic2-i", [cx - 10, cy - 9, 20, 18], kind="diamond", fill="2B4C7E", stroke="2B4C7E", stroke_width=1.2, z_order=12)
        elif idx == 3:  # bar trend
            ab.node("ic3-bg", [cx - 20, cy - 18, 40, 36], kind="round_rect", corner_radius=0.10, fill="FFFFFF", stroke="2B4C7E", stroke_width=1.2)
            ab.node("ic3-b1", [cx - 13, cy + 2, 6, 12], kind="box", fill="2B4C7E", stroke=None, z_order=12)
            ab.node("ic3-b2", [cx - 3, cy - 5, 6, 19], kind="box", fill="2B4C7E", stroke=None, z_order=12)
            ab.node("ic3-b3", [cx + 7, cy - 11, 6, 25], kind="box", fill="2B4C7E", stroke=None, z_order=12)
        elif idx == 4:  # pie
            ab.node("ic4-o", [cx - 18, cy - 18, 36, 36], kind="ellipse", fill="EEF4FA", stroke="2B4C7E", stroke_width=1.5)
            ab.node("ic4-h", [cx - 18, cy - 1, 36, 2], kind="box", fill="2B4C7E", stroke=None, z_order=12)
            ab.node("ic4-v", [cx - 1, cy - 18, 2, 18], kind="box", fill="2B4C7E", stroke=None, z_order=12)
        elif idx == 5:  # target
            ab.node("ic5-1", [cx - 19, cy - 19, 38, 38], kind="ellipse", fill="FFFFFF", stroke="2B4C7E", stroke_width=1.5)
            ab.node("ic5-2", [cx - 11, cy - 11, 22, 22], kind="ellipse", fill="EEF4FA", stroke="2B4C7E", stroke_width=1.4, z_order=11)
            ab.node("ic5-3", [cx - 4, cy - 4, 8, 8], kind="ellipse", fill="2B4C7E", stroke=None, z_order=12)
        elif idx == 6:  # loop
            ab.node("ic6-ring", [cx - 17, cy - 17, 34, 34], kind="ellipse", fill="FFFFFF", stroke="2B4C7E", stroke_width=1.8, stroke_dash="dash")
            ab.node("ic6-d1", [cx - 4, cy - 20, 8, 8], kind="ellipse", fill="2B4C7E", stroke=None, z_order=12)
            ab.node("ic6-d2", [cx - 4, cy + 12, 8, 8], kind="ellipse", fill="2B4C7E", stroke=None, z_order=12)
        else:  # station
            ab.node("ic7-base", [cx - 14, cy + 6, 28, 12], kind="hexagon", fill="EEF4FA", stroke="2B4C7E", stroke_width=1.3)
            ab.node("ic7-mast", [cx - 1.5, cy - 12, 3, 20], kind="box", fill="2B4C7E", stroke=None, z_order=12)
            ab.node("ic7-tip", [cx - 5, cy - 19, 10, 10], kind="ellipse", fill="2B4C7E", stroke=None, z_order=12)

        # Mini embedded-in-node preview on right side of card
        ab.node(
            f"ic-emb-{idx}",
            [x + 96, y + 64, 158, 44],
            kind="round_rect",
            corner_radius=0.08,
            fill="F8FAFC",
            stroke="475569",
            stroke_width=1.2,
            text=f"嵌入示例\n{title.split('/')[0].strip()}",
            fs=9.5,
            color="1E293B",
            padding=[26, 3, 6, 3],
        )
        ab.node(f"ic-embi-{idx}", [x + 104, y + 79, 14, 14], kind="ellipse" if idx in {4, 5, 6, 7} else "round_rect", corner_radius=0.2, fill="2B4C7E", stroke=None, z_order=12)

    # Bottom row: Scientific notation tables (Atmospheric & Math/ML)
    ab.node(
        "sym-atm",
        [24, 442, 558, 266],
        kind="round_rect",
        corner_radius=0.04,
        fill="F8FAFC",
        stroke="CBD5E1",
        stroke_width=1.0,
        text="**大气与环境化学原生符号集** (symbol-atmospheric-chem)\nPM_{2.5} · PM_{2.5,Obs} · PM_{2.5,MN} · PM_{2.5,Meteo}\nO_{*x*} · NO_{2} · SO_{2} · SO_{4}^{2−} · NO_{3}^{−}\n浓度单位: μg/m^{3} · 温度/湿度: ℃, RH (%)\n全部编译为 PowerPoint 原生 OOXML 上下标与斜体 Run\n支持 node.icon='icon-vector-*' 原生矢量组合与拖动跟随",
        fs=13,
        color="1E293B",
        align=1,
        padding=[16, 12, 16, 12],
    )
    ab.node(
        "sym-ml",
        [598, 442, 558, 266],
        kind="round_rect",
        corner_radius=0.04,
        fill="F8FAFC",
        stroke="CBD5E1",
        stroke_width=1.0,
        text="**统计与机器学习数学符号集** (symbol-math-ml)\nC_{pred}(*t*) − C_{CF,mean}(*t*) = Σφ_{*j*}(*t*)\nΔφ_{*j*} = Mean(φ_{*j*,Poll}) − Mean(φ_{*j*,Pre})\n拟合优度与显著性: *R*^{2} = 0.94, RMSE, *p* < 0.05\n严格使用 Unicode 数学负号 '−' (U+2212) 与原生斜体变量\n严禁使用位图贴图、Emoji 或强制给所有节点加图标",
        fs=13,
        color="1E293B",
        align=1,
        padding=[16, 12, 16, 12],
    )
    return ab.build_scene()


def build_08_marker_atlas() -> dict[str, Any]:
    items = list_resources("marker")
    ab = AtlasBuilder("08 | 编号与阶段标识库图鉴 (Marker Library)", "5 种阶段与步骤编号风格 — 置于卡片左上角原生矢量层，零遮挡文字与中点连接符", 1120, 520)
    cw, ch, gx, gy = 344.0, 186.0, 20.0, 20.0
    x0, y0 = 24.0, 88.0
    samples = [
        ("none", []),
        ("pill", ["01", "02", "03"]),
        ("round_rect", ["S1", "S2", "S3"]),
        ("ellipse", ["1", "2", "3"]),
        ("ellipse", ["A", "B", "C"]),
    ]
    colors = ["1F2937", "2B4C7E", "2D3748", "2A5C52", "334155"]
    for idx, (it, (bkind, labels)) in enumerate(zip(items, samples)):
        r, c = divmod(idx, 3)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:2]))
        for bi in range(3):
            bx = x + 22 + bi * 104
            by = y + 78
            ab.node(f"mk-box-{idx}-{bi}", [bx, by, 92, 56], kind="round_rect", corner_radius=0.10, fill="FFFFFF", stroke="334155", stroke_width=1.5, text=f"步骤卡片", fs=10.5, color="1E293B")
            if labels:
                bw = 26 if len(labels[bi]) >= 2 else 20
                bh = 18 if bkind != "ellipse" else 20
                ab.node(f"mk-b-{idx}-{bi}", [bx + 6, by - bh / 2.0, bw, bh], kind=bkind, corner_radius=0.25, fill=colors[idx], stroke=None, text=labels[bi], fs=10, color="FFFFFF", bold=True, padding=[1, 0, 1, 0], z_order=14)
    return ab.build_scene()


def build_09_annotation_atlas() -> dict[str, Any]:
    ab = AtlasBuilder("09 | 辅助标注与分隔库图鉴 (Annotation Library)", "栏间分隔线（严格继承 0.75 pt 虚线基准）、语义图例、边标签与分组括弧标注", 1120, 520)
    # 4 clean showcase cards
    cards = [
        ("标准 0.75 pt 虚线分隔", "annot-academic-standard", "双路径对比栏间分隔，细于 1.5 pt 主流程线"),
        ("点线柔和分隔", "annot-subtle-dotted-divider", "极简细线风轻量分栏分隔"),
        ("实线 / 虚线语义图例", "annot-academic-standard", "区分主流程数据流与跨层模型共享"),
        ("边标签与列底本质总结", "annot-academic-standard", "精准对齐边中心与列中心，零压线碰撞"),
    ]
    cw, ch, gx, gy = 524.0, 188.0, 24.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, (title, rid, note) in enumerate(cards):
        r, c = divmod(idx, 2)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, title, rid, note)
        if idx in (0, 1):
            dash = "dash" if idx == 0 else "round_dot"
            ab.node(f"an-{idx}-l", [x + 42, y + 64, 176, 54], kind="round_rect", corner_radius=0.08, fill="F8FAFC", stroke="334155", text="方法 A 流程模块", fs=11)
            ab.node(f"an-{idx}-r", [x + 306, y + 64, 176, 54], kind="round_rect", corner_radius=0.08, fill="EAF1FA", stroke="2B4C7E", text="方法 B 流程模块", fs=11)
            jt = ab.junction(f"anjt-{idx}", x + 262, y + 54)
            jb = ab.junction(f"anjb-{idx}", x + 262, y + 132)
            ab.edge(f"ane-{idx}", jt, "bottom", jb, "top", style={"color": "64748B", "width": 0.75, "dash": dash, "begin": "none", "end": "none"})
        elif idx == 2:
            for li, (dash, lbl, dy) in enumerate((("solid", "数据与主流程 (1.5 pt 实线)", 74), ("dash", "同一模型共享 / 反馈闭环 (1.5 pt 虚线)", 114))):
                j1 = ab.junction(f"anlg1-{li}", x + 52, y + dy)
                j2 = ab.junction(f"anlg2-{li}", x + 124, y + dy)
                ab.edge(f"anlge-{li}", j1, "right", j2, "left", style={"color": "1E293B", "width": 1.5, "dash": dash, "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
                ab.text(f"anlgt-{li}", lbl, [x + 138, y + dy - 11, 340, 22], fs=12, color="1E293B", align=1)
        else:
            n1 = ab.node("an3-1", [x + 34, y + 72, 160, 44], kind="round_rect", corner_radius=0.08, fill="F8FAFC", stroke="334155", text="气象归一化模块", fs=11)
            n2 = ab.node("an3-2", [x + 330, y + 72, 160, 44], kind="round_rect", corner_radius=0.08, fill="EAF1FA", stroke="2B4C7E", text="反事实归因模块", fs=11)
            ab.edge("an3-e", n1, "right", n2, "left", style={"color": "2B4C7E", "width": 1.5, "dash": "solid", "begin": "none", "end": "stealth", "end_width": "lg", "end_length": "lg"})
            ab.text("an3-el", "固定代理变量 PM_{2.5,MN}", [x + 196, y + 66, 132, 22], fs=10, color="2B4C7E", bold=True, align=2)
            ab.text("an3-ft", "列底核心结论：相对于历史环境参照的异常变化", [x + 40, y + 126, 444, 22], fs=11, color="475569", align=2)
    return ab.build_scene()


def build_10_layout_atlas() -> dict[str, Any]:
    items = list_resources("layout")
    ab = AtlasBuilder("10 | 布局结构库图鉴 (Layout Library)", "7 套去重科研技术路线图拓扑结构模板 — 每套均可与任意配色/方框/箭头/容器资源自由组合", 1120, 620)
    cols = 4
    cw, ch, gx, gy = 256.0, 238.0, 16.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        ab.card_shell(idx, x, y, cw, ch, it["name_zh"], it["id"], " / ".join(it["applicable_scenarios"][:1]))
        mx, my = x + 16, y + 52
        if it["id"] == "academic-monochrome":
            for i in range(3):
                ab.node(f"ly0-t{i}", [mx + i * 76, my, 70, 24], fill="FFFFFF", stroke="000000", stroke_width=1.2, text=f"源{i+1}", fs=9.5)
            ab.node("ly0-h", [mx + 42, my + 48, 140, 28], fill="FFFFFF", stroke="000000", stroke_width=1.2, text="核心模型枢纽", fs=10)
            ab.node("ly0-l", [mx + 12, my + 100, 92, 30], fill="FFFFFF", stroke="000000", stroke_width=1.2, text="路径 A", fs=9.5)
            ab.node("ly0-r", [mx + 120, my + 100, 92, 30], fill="FFFFFF", stroke="000000", stroke_width=1.2, text="路径 B", fs=9.5)
            ab.edge("ly0-e1", "ly0-t1", "bottom", "ly0-h", "top")
        elif it["id"] == "modular-zoned":
            ab.panel("ly1-z1", [mx, my, 106, 134], kind="round_rect", corner_radius=0.05, fill="F6F9FC", stroke="94A3B8", stroke_dash="dash", z_order=3)
            ab.panel("ly1-z2", [mx + 118, my, 106, 134], kind="round_rect", corner_radius=0.05, fill="F6F9FC", stroke="2B4C7E", stroke_dash="dash", z_order=3)
            ab.panel("ly1-h1", [mx + 1, my + 1, 104, 18], fill="CBD5E1", z_order=4)
            ab.panel("ly1-h2", [mx + 119, my + 1, 104, 18], fill="2B4C7E", z_order=4)
            for ci, ox in enumerate((mx + 10, mx + 128)):
                n1 = ab.node(f"ly1-n{ci}1", [ox, my + 28, 86, 32], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", stroke_width=1.2, text="步骤 1", fs=9.5)
                n2 = ab.node(f"ly1-n{ci}2", [ox, my + 82, 86, 32], kind="round_rect", corner_radius=0.1, fill="EAF1FA" if ci else "FFFFFF", stroke="2B4C7E" if ci else "334155", stroke_width=1.2, text="步骤 2", fs=9.5)
                ab.edge(f"ly1-e{ci}", n1, "bottom", n2, "top")
        elif it["id"] == "horizontal-chevron":
            for si in range(3):
                ab.node(f"ly2-c{si}", [mx + si * 75, my + 4, 72, 28], kind="pentagon" if si == 0 else "chevron", chevron_depth=0.22, fill="2B4C7E" if si == 1 else "475569", stroke="2B4C7E", stroke_width=1.0, text=f"S{si+1}", fs=9.5, color="FFFFFF", bold=True)
                ab.node(f"ly2-b{si}1", [mx + si * 75 + 2, my + 46, 68, 34], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="475569", stroke_width=1.2, text="任务", fs=9)
                ab.node(f"ly2-b{si}2", [mx + si * 75 + 2, my + 94, 68, 34], kind="round_rect", corner_radius=0.1, fill="F8FAFC", stroke="475569", stroke_width=1.2, text="输出", fs=9)
        elif it["id"] == "research-swimlane":
            for li in range(3):
                ly = my + li * 45
                ab.panel(f"ly3-h{li}", [mx, ly, 42, 40], fill="2A5C52" if li == 1 else "475569", stroke="CBD5E1", z_order=3)
                ab.panel(f"ly3-b{li}", [mx + 42, ly, 182, 40], fill="F8FAFC" if li % 2 == 0 else "FFFFFF", stroke="CBD5E1", z_order=2)
                ab.node(f"ly3-n{li}", [mx + 56 + li * 44, ly + 8, 66, 24], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="2A5C52", stroke_width=1.2, text=f"L{li+1}", fs=9)
            ab.edge("ly3-e1", "ly3-n0", "right", "ly3-n1", "top", kind="connector", connector_type="elbow")
            ab.edge("ly3-e2", "ly3-n1", "right", "ly3-n2", "top", kind="connector", connector_type="elbow")
        elif it["id"] == "iterative-feedback":
            n1 = ab.node("ly4-1", [mx + 22, my + 4, 118, 28], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="334155", stroke_width=1.2, text="模型构建", fs=9.5)
            n2 = ab.node("ly4-2", [mx + 38, my + 54, 86, 40], kind="diamond", fill="EAF1FA", stroke="2B4C7E", stroke_width=1.2, text="校验?", fs=9.5)
            n3 = ab.node("ly4-3", [mx + 22, my + 114, 118, 26], kind="pill", fill="F1F5F9", stroke="1E293B", stroke_width=1.2, text="定型输出", fs=9.5)
            ab.edge("ly4-e1", n1, "bottom", n2, "top")
            ab.edge("ly4-e2", n2, "bottom", n3, "top")
            ab.edge("ly4-fb", n2, "right", n1, "right", kind="polyline", waypoints=[[mx + 196, my + 74], [mx + 196, my + 18]], style={"color": "2B4C7E", "width": 1.4, "dash": "dash", "begin": "none", "end": "stealth", "end_width": "med", "end_length": "lg"})
        elif it["id"] == "hierarchical-tree":
            root = ab.node("ly5-r", [mx + 52, my + 4, 120, 26], kind="round_rect", corner_radius=0.1, fill="2D3748", stroke="2D3748", stroke_width=1.2, text="总科学目标", fs=9.5, color="FFFFFF", bold=True)
            m1 = ab.node("ly5-m1", [mx + 12, my + 54, 90, 26], kind="round_rect", corner_radius=0.1, fill="E9EDF2", stroke="334155", stroke_width=1.2, text="子课题 1", fs=9.5)
            m2 = ab.node("ly5-m2", [mx + 122, my + 54, 90, 26], kind="round_rect", corner_radius=0.1, fill="E9EDF2", stroke="334155", stroke_width=1.2, text="子课题 2", fs=9.5)
            for bi in range(4):
                ab.node(f"ly5-b{bi}", [mx + bi * 57, my + 104, 52, 26], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="64748B", stroke_width=1.1, text=f"指标{bi+1}", fs=8.5)
            ab.edge("ly5-e1", root, "bottom", m1, "top", kind="connector", connector_type="elbow")
            ab.edge("ly5-e2", root, "bottom", m2, "top", kind="connector", connector_type="elbow")
        else:  # input-process-output
            titles_ipo = [("输入", "EEF4FA"), ("处理", "E3ECF7"), ("输出", "EEF4FA")]
            for ci, (tl, fl) in enumerate(titles_ipo):
                ox = mx + ci * 78
                ab.panel(f"ly6-p{ci}", [ox, my, 64, 134], kind="round_rect", corner_radius=0.06, fill=fl, stroke="94A3B8", stroke_dash="dash", z_order=3)
                ab.panel(f"ly6-h{ci}", [ox + 1, my + 1, 62, 18], fill="2B4C7E", z_order=4)
                ab.text(f"ly6-t{ci}", tl, [ox + 2, my + 1, 60, 18], fs=9, color="FFFFFF", bold=True, align=2, z_order=5)
                ab.node(f"ly6-n{ci}a", [ox + 6, my + 32, 52, 34], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="2B4C7E", stroke_width=1.1, text="块 A", fs=8.5)
                ab.node(f"ly6-n{ci}b", [ox + 6, my + 82, 52, 34], kind="round_rect", corner_radius=0.1, fill="FFFFFF", stroke="2B4C7E", stroke_width=1.1, text="块 B", fs=8.5)
            ab.node("ly6-a0", [mx + 66, my + 62, 10, 14], kind="block_arrow", fill="2B4C7E", stroke=None)
            ab.node("ly6-a1", [mx + 144, my + 62, 10, 14], kind="block_arrow", fill="2B4C7E", stroke=None)
    return ab.build_scene()


def build_11_style_presets_atlas() -> dict[str, Any]:
    presets = load_style_presets()
    ab = AtlasBuilder("11 | 组合式视觉风格预设图鉴 (Style Presets Atlas)", "7 套视觉预设全部由 12 类独立设计资源库组合而成 — 支持一键切换预设或单维替换任意设计元素", 1120, 620)
    cols = 4
    cw, ch, gx, gy = 256.0, 238.0, 16.0, 20.0
    x0, y0 = 24.0, 88.0
    for idx, pr in enumerate(presets):
        r, c = divmod(idx, cols)
        x, y = x0 + c * (cw + gx), y0 + r * (ch + gy)
        composed = compose_design_resources(preset_id=pr["id"])
        cfg = composed["config_patch"]
        ncfg = cfg["node"]
        ccfg = cfg["container"]
        ecfg = cfg["edge"]["solid"]
        bcfg = cfg["badge"]
        tcfg = cfg["typography"]
        res = pr["resources"]
        ab.card_shell(idx, x, y, cw, ch, pr["name_zh"], pr["id"], f"{res['color']} + {res['shape']}")
        # Mini real-styled flowchart inside card
        mx, my, mw, mh = x + 14, y + 48, cw - 28, 152
        if ccfg.get("enabled"):
            ab.panel(
                f"sp-c-{idx}",
                [mx, my, mw, mh],
                kind=ccfg.get("shape_kind", "round_rect"),
                corner_radius=float(ccfg.get("corner_radius", 0.04)),
                fill=ccfg.get("fill", "F8F9FA"),
                stroke=ccfg.get("stroke") if ccfg.get("stroke_enabled", True) else None,
                stroke_width=float(ccfg.get("stroke_width", 0.9)),
                stroke_dash=str(ccfg.get("stroke_dash", "dash")),
                z_order=3,
            )
            if ccfg.get("header_style") == "top_banner":
                ab.panel(f"sp-ch-{idx}", [mx + 1, my + 1, mw - 2, 20], fill=ccfg.get("header_fill", "2B4C7E"), z_order=4)
                ab.text(f"sp-ct-{idx}", "核心方法区", [mx + 8, my + 1, mw - 16, 18], fs=9.5, color=ccfg.get("header_text_color", "FFFFFF"), bold=True, align=2, z_order=5)
        n_kind = ncfg.get("shape_kind", "box")
        n_cr = float(ncfg.get("corner_radius", 0.0))
        hub_kind = ncfg.get("role_styles", {}).get("hub", {}).get("shape_kind", n_kind)
        hub_fill = ncfg.get("role_styles", {}).get("hub", {}).get("fill", ncfg["fill"])
        hub_stroke = ncfg.get("role_styles", {}).get("hub", {}).get("stroke", ncfg["stroke"])
        n1 = ab.node(f"sp-n1-{idx}", [mx + 22, my + 28, mw - 44, 34], kind=hub_kind, corner_radius=n_cr, fill=hub_fill, stroke=hub_stroke, stroke_width=1.5, text="多源观测输入", fs=10.5, color=tcfg["text_color"])
        n2 = ab.node(f"sp-n2-{idx}", [mx + 22, my + 90, mw - 44, 44], kind=n_kind, corner_radius=n_cr, fill=ncfg["highlight_fill"], stroke=ncfg["highlight_stroke"], stroke_width=1.5, text="核心反事实模型\nPM_{2.5} 归因分解", fs=10, color=tcfg["accent_text_color"], bold=True)
        if ncfg.get("card_style") == "accent_left":
            ab.node(f"sp-bar-{idx}", [mx + 23.5, my + 93, 4.0, 38], kind="box", fill=ncfg["accent_color"], stroke=None, z_order=12)
        if bcfg.get("enabled"):
            ab.node(f"sp-b-{idx}", [mx + 26, my + 82, 22, 14], kind=bcfg.get("shape_kind", "pill"), corner_radius=0.25, fill=bcfg["fill"], stroke=None, text="01", fs=8.5, color=bcfg["text_color"], bold=True, padding=[1, 0, 1, 0], z_order=14)
        ab.edge(f"sp-e-{idx}", n1, "bottom", n2, "top", style=ecfg)
    return ab.build_scene()


ATLAS_BUILDERS = [
    ("01_color_atlas", build_01_color_atlas),
    ("02_shape_atlas", build_02_shape_atlas),
    ("03_arrow_atlas", build_03_arrow_atlas),
    ("04_connector_atlas", build_04_connector_atlas),
    ("05_container_atlas", build_05_container_atlas),
    ("06_typography_atlas", build_06_typography_atlas),
    ("07_symbol_atlas", build_07_symbol_atlas),
    ("08_marker_atlas", build_08_marker_atlas),
    ("09_annotation_atlas", build_09_annotation_atlas),
    ("10_layout_atlas", build_10_layout_atlas),
    ("11_style_presets_atlas", build_11_style_presets_atlas),
]


def render_atlas(name: str, scene: dict[str, Any], out_dir: Path) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    scene_p = out_dir / f"{name}.scene.json"
    plan_p = out_dir / f"{name}.plan.json"
    pptx_p = out_dir / f"{name}.pptx"
    png_p = out_dir / f"{name}.png"
    receipt_p = out_dir / f"{name}.render.json"
    for p in (scene_p, plan_p, pptx_p, png_p, receipt_p):
        if p.exists():
            p.unlink()
    scene_p.write_text(json.dumps(scene, ensure_ascii=False, indent=2), encoding="utf-8")
    plan = compile_diagram(scene, scene_p, style={})
    plan_p.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    import os
    clean_env = {k: v for k, v in os.environ.items() if k.upper() != "PSMODULEPATH"}
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(RENDER_PS1), "-PlanPath", str(plan_p), "-OutputPath", str(pptx_p)],
        capture_output=True,
        text=True,
        env=clean_env,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"PowerShell render failed for {name}:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    receipt = json.loads(receipt_p.read_text(encoding="utf-8-sig"))
    ver = verify_diagram_pptx(scene, plan, receipt, pptx_p)
    return {"name": name, "status": ver["status"], "errors": ver["errors"], "pptx": str(pptx_p), "png": str(png_p), "counts": ver["counts"]}


def main() -> None:
    parser = argparse.ArgumentParser(description="Build all 11 native PowerPoint Design Resource Atlases.")
    parser.add_argument("--out-dir", type=Path, default=REPO_ROOT / "build" / "design-library-atlas")
    parser.add_argument("--only", type=str, default=None, help="Build only a single atlas by name prefix")
    args = parser.parse_args()

    results = []
    for name, fn in ATLAS_BUILDERS:
        if args.only and not name.startswith(args.only):
            continue
        scene = fn()
        res = render_atlas(name, scene, args.out_dir)
        results.append(res)
        print(f"[{res['status'].upper()}] {name} -> counts={res['counts']} errs={len(res['errors'])}")
        if res["errors"]:
            for err in res["errors"][:5]:
                print("   ERR:", err)
    (args.out_dir / "atlas_manifest.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    if any(r["status"] != "pass" for r in results):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
