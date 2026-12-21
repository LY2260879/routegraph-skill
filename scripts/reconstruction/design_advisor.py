"""AI Agent autonomous design advisor for RouteGraph technical roadmaps.

Analyzes either a structured routegraph.route-spec.v1 JSON or a scientific research text
description, detects all 11 semantic relation types, and recommends ranked layout-template
+ visual-style + independent-resource combinations tailored to the target audience
without distorting scientific logic.

Standard-library only.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

TASK_MODES = ("reference_reconstruction", "scientific_design", "style_redesign")

SEMANTIC_RELATIONS = (
    "sequence",
    "parallel",
    "branch",
    "convergence",
    "comparison",
    "hierarchy",
    "containment",
    "feedback",
    "data_sharing",
    "model_sharing",
    "stage_progression",
)


def extract_logical_graph(spec: dict[str, Any]) -> dict[str, Any]:
    """Extract a visual-style-independent Logical Graph IR from a route-spec.v1 document.

    Preserves exact scientific node IDs, canonical text, and directed semantic edges
    so style redesigns can be mathematically proven to preserve 100% scientific logic.
    """
    nodes: dict[str, str] = {}

    def _canon_node(nspec: dict[str, Any]) -> str:
        if "paragraphs" in nspec:
            lines = [p["text"] if isinstance(p, dict) else str(p) for p in nspec["paragraphs"]]
            return "\n".join(lines).strip()
        if "subtitle" in nspec:
            return f"{nspec.get('text', '')}\n{nspec['subtitle']}".strip()
        return str(nspec.get("text", "")).strip()

    for t in spec.get("tiers", []):
        tt = t.get("type", "row")
        if tt == "row":
            for n in t.get("nodes", []):
                nodes[n["id"]] = _canon_node(n)
        elif tt == "hub":
            n = t["node"]
            nodes[n["id"]] = _canon_node(n)
        elif tt == "columns":
            for c in t.get("columns", []):
                for n in c.get("nodes", []):
                    nodes[n["id"]] = _canon_node(n)
    for st in spec.get("stages", []):
        for n in st.get("nodes", []):
            nodes[n["id"]] = _canon_node(n)
    for ln in spec.get("lanes", []):
        for n in ln.get("nodes", []):
            nodes[n["id"]] = _canon_node(n)
    for col in spec.get("columns", []):
        for n in col.get("nodes", []):
            nodes[n["id"]] = _canon_node(n)

    edges: list[dict[str, Any]] = []
    for c in spec.get("connections", []):
        ct = c.get("type", "direct")
        sk = str(c.get("style_key", "dashed" if ct in {"peripheral", "feedback"} else "solid"))
        if ct == "bus_merge":
            for s in c.get("sources", []):
                edges.append({"source": s, "target": c["target"], "style_key": sk, "relation": "convergence"})
        elif ct == "bus_split":
            for tgt in c.get("targets", []):
                edges.append({"source": c["source"], "target": tgt, "style_key": sk, "relation": "branch"})
        else:
            edges.append({"source": c["source"], "target": c["target"], "style_key": sk, "relation": ct})

    edges.sort(key=lambda e: (e["source"], e["target"], e["style_key"], e["relation"]))
    return {"nodes": nodes, "edges": edges}


def verify_logical_equivalence(spec_a: dict[str, Any], spec_b: dict[str, Any]) -> dict[str, Any]:
    """Verify two route specs share identical scientific nodes, text content, and directed edge topology."""
    ir_a = extract_logical_graph(spec_a)
    ir_b = extract_logical_graph(spec_b)
    diffs: list[str] = []
    if set(ir_a["nodes"]) != set(ir_b["nodes"]):
        diffs.append(f"Node IDs differ: missing={sorted(set(ir_a['nodes']) - set(ir_b['nodes']))}, extra={sorted(set(ir_b['nodes']) - set(ir_a['nodes']))}")
    for nid in sorted(set(ir_a["nodes"]) & set(ir_b["nodes"])):
        if ir_a["nodes"][nid] != ir_b["nodes"][nid]:
            diffs.append(f"Node '{nid}' text differs")
    # Compare edge multisets by (source, target, dashed_vs_solid)
    def _edge_sig(ir: dict[str, Any]) -> list[tuple[str, str, str]]:
        return sorted((e["source"], e["target"], "dashed" if e["style_key"] in {"dashed", "feedback"} else "solid") for e in ir["edges"])
    if _edge_sig(ir_a) != _edge_sig(ir_b):
        diffs.append("Directed edge topology or solid/dashed semantics differ")
    return {
        "equivalent": len(diffs) == 0,
        "node_count_a": len(ir_a["nodes"]),
        "node_count_b": len(ir_b["nodes"]),
        "edge_count_a": len(ir_a["edges"]),
        "edge_count_b": len(ir_b["edges"]),
        "differences": diffs,
    }


def classify_task_mode(prompt: str, *, has_reference_image: bool = False, has_existing_spec: bool = False) -> str:
    """Classify request into Reference Reconstruction, Style Redesign, or Scientific Design."""
    txt = prompt.lower()
    if has_reference_image and any(k in txt for k in ("复刻", "还原", "照着画", "按原图", "reconstruct", "faithful", "exact copy")):
        return "reference_reconstruction"
    if has_existing_spec and any(k in txt for k in ("换风格", "换个", "重新设计", "换配色", "换形状", "风格转换", "redesign", "restyle", "风格")):
        return "style_redesign"
    return "scientific_design"


def recommend_node_semantic_shapes(spec: dict[str, Any], *, restrained: bool = True) -> dict[str, dict[str, Any]]:
    """Suggest restrained Visio-inspired semantic shapes per node without forcing exotic shapes everywhere.

    Follows Minimal Sufficient Graphic Expression:
      - Standard processing/analysis steps remain sharp/rounded rectangles (`box`).
      - Databases / historical archives / raw monitoring inputs -> `cylinder` or `parallelogram` (optional).
      - Reusable core models (XGBoost/ML/WRF) -> `predefined_process`.
      - Genuine conditional branches -> `diamond` ONLY when conditional keywords/branches exist.
      - Final reports / multi-dimensional outputs -> `document` or `pill`.
    """
    ir = extract_logical_graph(spec)
    suggestions: dict[str, dict[str, Any]] = {}
    for nid, text in ir["nodes"].items():
        tl = text.lower()
        if any(k in text for k in ("?", "？", "是否", "达标", "满足", "阈值")):
            suggestions[nid] = {"kind": "diamond", "reason": "存在真实条件判断/分支门"}
        elif any(k in tl for k in ("xgboost", "模型构建", "响应模型", "神经网络", "wrf", "耦合模型")):
            suggestions[nid] = {"kind": "predefined_process", "reason": "核心可复用算法/模型模块"}
        elif any(k in text for k in ("观测浓度", "气象归一化浓度", "气象因子", "数据库", "历史数据")):
            suggestions[nid] = {"kind": "parallelogram", "reason": "多源观测/环境特征数据输入"}
        elif any(k in text for k in ("重抽样", "情景构建", "初始化")):
            suggestions[nid] = {"kind": "hexagon" if not restrained else "box", "reason": "情景准备/初始化（克制模式下保持矩形）"}
        elif any(k in text for k in ("分解", "动态归因", "异常诊断", "报告", "评估")):
            suggestions[nid] = {"kind": "document", "reason": "定量研究产出/诊断报告"}
        else:
            suggestions[nid] = {"kind": "box", "reason": "最小充分表达原则：常规处理步骤优先保持简洁矩形"}
    return suggestions


def analyze_route_spec(spec: dict[str, Any]) -> dict[str, Any]:
    """Extract structural signals and semantic relations from a route-spec.v1 document."""
    relations: set[str] = set()
    tiers = spec.get("tiers", [])
    stages = spec.get("stages", [])
    lanes = spec.get("lanes", [])
    ipo_cols = spec.get("columns", [])
    conns = spec.get("connections", [])
    zones = spec.get("zones", [])

    node_count = 0
    has_decision = False
    has_highlight = False
    has_columns_divider = False
    col_counts: list[int] = []

    if stages:
        relations.update({"stage_progression", "sequence"})
        for st in stages:
            node_count += len(st.get("nodes", []))
            for n in st.get("nodes", []):
                if n.get("role") == "decision" or n.get("kind") == "diamond":
                    has_decision = True
                if n.get("highlight"):
                    has_highlight = True
    if lanes:
        relations.update({"parallel", "containment", "stage_progression"})
        for ln in lanes:
            node_count += len(ln.get("nodes", []))
    if ipo_cols:
        relations.update({"stage_progression", "containment", "convergence"})
        for col in ipo_cols:
            node_count += len(col.get("nodes", []))

    for t in tiers:
        ttype = t.get("type", "row")
        if ttype == "row":
            ns = t.get("nodes", [])
            node_count += len(ns)
            if len(ns) >= 2:
                relations.add("parallel")
            for n in ns:
                if n.get("role") == "decision" or n.get("kind") == "diamond":
                    has_decision = True
                if n.get("highlight"):
                    has_highlight = True
        elif ttype == "hub":
            node_count += 1
            n = t.get("node", {})
            if n.get("role") == "decision" or n.get("kind") == "diamond":
                has_decision = True
            if n.get("highlight"):
                has_highlight = True
        elif ttype == "columns":
            cols = t.get("columns", [])
            col_counts.append(len(cols))
            if t.get("divider"):
                has_columns_divider = True
                relations.add("comparison")
            if len(cols) >= 2:
                relations.add("parallel")
            for c in cols:
                ns = c.get("nodes", [])
                node_count += len(ns)
                if len(ns) >= 2:
                    relations.add("sequence")
                for n in ns:
                    if n.get("role") == "decision" or n.get("kind") == "diamond":
                        has_decision = True
                    if n.get("highlight"):
                        has_highlight = True

    if len(tiers) >= 3:
        relations.add("sequence")
        relations.add("stage_progression")
    if zones:
        relations.add("containment")

    for c in conns:
        ct = c.get("type", "direct")
        lbl = str(c.get("label", "")) + " " + str(c.get("meaning", ""))
        if ct == "direct":
            relations.add("sequence")
        elif ct == "bus_merge":
            relations.add("convergence")
        elif ct == "bus_split":
            relations.add("branch")
            if any(t.get("type") == "columns" for t in tiers):
                relations.add("data_sharing")
        elif ct == "feedback":
            relations.add("feedback")
        elif ct == "peripheral":
            if "模型" in lbl or "model" in lbl.lower():
                relations.add("model_sharing")
            elif "反馈" in lbl or "迭代" in lbl or "feedback" in lbl.lower():
                relations.add("feedback")
            else:
                relations.add("data_sharing")

    if len(tiers) >= 3 and "branch" in relations and "convergence" not in relations and not has_columns_divider:
        relations.add("hierarchy")

    if has_decision:
        relations.add("branch")

    return {
        "node_count": node_count,
        "tier_count": len(tiers),
        "stage_count": len(stages),
        "lane_count": len(lanes),
        "connection_count": len(conns),
        "has_zones": bool(zones),
        "has_decision_gate": has_decision,
        "has_highlight": has_highlight,
        "has_comparison_divider": has_columns_divider,
        "relations": sorted(relations),
    }


def analyze_text_prompt(description: str) -> dict[str, Any]:
    """Detect likely semantic relations from a free-text research description (ZH/EN)."""
    txt = description.lower()
    relations: set[str] = set()
    kw_map = {
        "comparison": ["对比", "比较", "传统方法", "本研究方法", "comparison", "baseline", "vs"],
        "convergence": ["汇聚", "融合", "多源", "输入", "converge", "fusion", "multi-source"],
        "branch": ["分支", "拆分", "判定", "条件", "branch", "split", "decision", "if"],
        "parallel": ["并行", "双路径", "多路径", "泳道", "parallel", "swimlane", "dual"],
        "hierarchy": ["层级", "树状", "分解", "总目标", "子课题", "hierarchy", "tree", "taxonomy"],
        "containment": ["模块", "分区", "容器", "嵌套", "子系统", "module", "zone", "container", "nested"],
        "feedback": ["反馈", "闭环", "迭代", "率定", "循环", "feedback", "loop", "iterative", "calibrat"],
        "data_sharing": ["共享数据", "共享输入", "shared data", "shared input"],
        "model_sharing": ["同一模型", "共享模型", "model sharing", "same model"],
        "stage_progression": ["阶段", "步骤", "流程", "路线", "stage", "phase", "chevron", "pipeline"],
        "sequence": ["依次", "首先", "然后", "最终", "step", "sequence", "linear"],
    }
    for rel, kws in kw_map.items():
        if any(k in txt for k in kws):
            relations.add(rel)
    if not relations:
        relations.add("sequence")
    return {"relations": sorted(relations)}


def recommend_designs(
    analysis: dict[str, Any],
    *,
    scenario: str = "presentation",
    color_preference: str = "auto",
    max_schemes: int = 5,
) -> list[dict[str, Any]]:
    """Recommend a diverse ranked portfolio of (template, visual_style, resource_overrides) schemes.

    Args:
        analysis: Output from `analyze_route_spec` or `analyze_text_prompt`.
        scenario: One of 'journal', 'presentation', 'grant', 'defense', 'poster'.
        color_preference: One of 'auto', 'monochrome', 'grayscale', 'blue', 'green'.
        max_schemes: Number of distinct design schemes to propose (default 5).
    """
    rels = set(analysis.get("relations", []))
    has_stages = analysis.get("stage_count", 0) > 0
    has_lanes = analysis.get("lane_count", 0) > 0

    # Determine primary & secondary layout templates strictly from semantic topology
    if has_lanes:
        primary_tpl = "research-swimlane"
        alt_tpl = "modular-zoned"
    elif has_stages:
        primary_tpl = "horizontal-chevron"
        alt_tpl = "input-process-output"
    elif "feedback" in rels and "comparison" not in rels:
        primary_tpl = "iterative-feedback"
        alt_tpl = "modular-zoned"
    elif "hierarchy" in rels and "comparison" not in rels and "convergence" not in rels:
        primary_tpl = "hierarchical-tree"
        alt_tpl = "modular-zoned"
    elif "comparison" in rels or "convergence" in rels or "model_sharing" in rels:
        primary_tpl = "academic-monochrome"
        alt_tpl = "modular-zoned"
    elif "containment" in rels:
        primary_tpl = "modular-zoned"
        alt_tpl = "input-process-output"
    else:
        primary_tpl = "horizontal-chevron" if scenario in {"presentation", "defense"} else "academic-monochrome"
        alt_tpl = "modular-zoned"

    accent_style = "academic-green-accent" if color_preference == "green" else "academic-blue-accent"
    alt_accent_style = "academic-blue-accent" if accent_style == "academic-green-accent" else "academic-green-accent"

    candidates: list[dict[str, Any]] = [
        {
            "scheme_id": "A",
            "label": "经典学术黑白基线版",
            "template_id": primary_tpl,
            "visual_style_id": "classic-monochrome",
            "resource_overrides": {},
            "differentiators": "纯黑白锐角矩形、统一 1.5 pt 线框与 Stealth 箭头，零干扰期刊投稿基线。",
            "best_for": ["期刊黑白投稿", "学位论文插图", "严谨审稿对照基准"],
        },
        {
            "scheme_id": "B",
            "label": "Visio 风格模块化分区版",
            "template_id": alt_tpl,
            "visual_style_id": "visio-modular",
            "resource_overrides": {"shape": "shape-header-band", "container": "container-dashed-frame", "marker": "marker-badge-stage"},
            "differentiators": "引入 Visio 顶部标题带卡片、虚线分区容器与 S1/S2 阶段徽标，大幅增强模块边界感与工业秩序。",
            "best_for": ["科研组会 PPT", "复杂方法学结构拆解", "替代单一传统黑框"],
        },
        {
            "scheme_id": "C",
            "label": "现代极简黑白/灰度分层版",
            "template_id": primary_tpl,
            "visual_style_id": "modern-monochrome",
            "resource_overrides": {"shape": "shape-rounded-subtle", "arrow": "arrow-open-15pt"},
            "differentiators": "微圆角炭灰卡片、浅灰输入/产出区分与极简开口箭头，在纯黑白打印下呈现现代呼吸感。",
            "best_for": ["现代极简科研汇报", "高信息密度清爽排版"],
        },
        {
            "scheme_id": "D",
            "label": "阶段层级与局部强调版",
            "template_id": alt_tpl,
            "visual_style_id": "grayscale-hierarchy",
            "resource_overrides": {"shape": "shape-accent-left", "marker": "marker-badge-01", "container": "container-header-banner"},
            "differentiators": "三阶灰度底色 + 左侧深灰强调条 + 01/02 胶囊步骤序号 + 深灰顶部标题带，3 秒抓重点。",
            "best_for": ["基金申请书灰度印刷", "核心创新点突出汇报"],
        },
        {
            "scheme_id": "E",
            "label": "低饱和单色学术点缀版",
            "template_id": alt_tpl,
            "visual_style_id": accent_style,
            "resource_overrides": {"shape": "shape-accent-left", "marker": "marker-badge-01", "container": "container-header-banner"},
            "differentiators": "60-30-10 低饱和学术主题色点缀（石板蓝或森青绿），高汇报视觉表现力且色盲/黑白打印友好。",
            "best_for": ["答辩与学术会议 PPT", "组会展示与方法亮点凸显"],
        },
    ]

    if color_preference == "monochrome":
        candidates = [c for c in candidates if "accent" not in c["visual_style_id"]]
    elif scenario == "journal":
        # Put Classic Monochrome & Modern Monochrome first for journal manuscripts
        candidates.sort(key=lambda c: {"A": 0, "C": 1, "D": 2, "B": 3, "E": 4}.get(c["scheme_id"], 9))
    elif scenario in {"presentation", "defense"}:
        # Highlight modern modular & low-saturation accent for slides while keeping Classic A as benchmark
        candidates.sort(key=lambda c: {"E": 0, "B": 1, "D": 2, "C": 3, "A": 4}.get(c["scheme_id"], 9))

    # Attach exact CLI invocation snippet for each recommended scheme
    for scheme in candidates:
        parts = [
            f"python scripts/reconstruction/route_layout.py SPEC.json",
            f"--template {scheme['template_id']}",
            f"--visual-style {scheme['visual_style_id']}",
        ]
        for lib_k, res_id in scheme.get("resource_overrides", {}).items():
            parts.append(f"--{lib_k} {res_id}")
        parts.append("--out SCENE.json --plan PLAN.json")
        scheme["cli"] = " ".join(parts)
        scheme["alt_accent_style"] = alt_accent_style

    return candidates[:max_schemes]


def main() -> None:
    parser = argparse.ArgumentParser(description="Analyze a scientific route spec or prompt and recommend RouteGraph designs.")
    parser.add_argument("--spec", type=Path, default=None, help="Path to routegraph.route-spec.v1 JSON")
    parser.add_argument("--prompt", type=str, default=None, help="Free-text scientific workflow description")
    parser.add_argument("--scenario", choices=["journal", "presentation", "grant", "defense", "poster"], default="presentation")
    parser.add_argument("--color-pref", choices=["auto", "monochrome", "grayscale", "blue", "green"], default="auto")
    parser.add_argument("--max-schemes", type=int, default=5)
    args = parser.parse_args()

    if args.spec:
        spec = json.loads(args.spec.read_text(encoding="utf-8-sig"))
        analysis = analyze_route_spec(spec)
    elif args.prompt:
        analysis = analyze_text_prompt(args.prompt)
    else:
        raise SystemExit("Provide --spec or --prompt")

    recs = recommend_designs(analysis, scenario=args.scenario, color_preference=args.color_pref, max_schemes=args.max_schemes)
    print(json.dumps({"analysis": analysis, "recommendations": recs}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
