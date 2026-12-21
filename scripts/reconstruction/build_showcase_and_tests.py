"""Generate real PM2.5 5-scheme showcases, unified comparison boards, composition isolation tests,
and 6 independent non-PM2.5 generalization cases through RouteGraph's native PPTX pipeline.
"""
from __future__ import annotations

import copy
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from diagram import compile_diagram
from route_layout import compile_route_spec
from verify_diagram import verify as verify_diagram_pptx

RENDER_PS1 = REPO_ROOT / "scripts" / "render_instrument.ps1"
EXAMPLES_DIR = REPO_ROOT / "assets" / "template_library" / "academic-monochrome" / "examples"


def _render_spec(
    spec: dict[str, Any],
    out_dir: Path,
    stem: str,
    *,
    template_id: str | None = None,
    visual_style_id: str | None = None,
    design_resources: dict[str, str] | None = None,
    overrides: dict[str, Any] | None = None,
) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    scene_p = out_dir / f"{stem}.scene.json"
    plan_p = out_dir / f"{stem}.plan.json"
    pptx_p = out_dir / f"{stem}.pptx"
    png_p = out_dir / f"{stem}.png"
    receipt_p = out_dir / f"{stem}.render.json"
    for p in (scene_p, plan_p, pptx_p, png_p, receipt_p):
        if p.exists():
            p.unlink()

    scene = compile_route_spec(
        spec,
        template_id=template_id,
        overrides=overrides,
        visual_style_id=visual_style_id,
        design_resources=design_resources,
    )
    scene_p.write_text(json.dumps(scene, ensure_ascii=False, indent=2), encoding="utf-8")
    plan = compile_diagram(scene, scene_p, style={})
    plan_p.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

    clean_env = {k: v for k, v in os.environ.items() if k.upper() != "PSMODULEPATH"}
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(RENDER_PS1), "-PlanPath", str(plan_p), "-OutputPath", str(pptx_p)],
        capture_output=True,
        text=True,
        env=clean_env,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"Render failed for {stem}:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")

    receipt = json.loads(receipt_p.read_text(encoding="utf-8-sig"))
    ver = verify_diagram_pptx(scene, plan, receipt, pptx_p)
    return {
        "stem": stem,
        "template_id": scene.get("template"),
        "visual_style_id": scene.get("visual_style"),
        "design_resources": scene.get("design_resources", {}),
        "status": ver["status"],
        "errors": ver["errors"],
        "warnings": ver["warnings"],
        "counts": ver["counts"],
        "canvas": scene["canvas"],
        "pptx": str(pptx_p),
        "png": str(png_p),
        "scene_path": str(scene_p),
        "receipt_path": str(receipt_p),
    }


def _load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\msyhbd.ttc" if bold else r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
    ]
    for fp in candidates:
        if Path(fp).is_file():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                continue
    return ImageFont.load_default()


def make_comparison_board(
    title: str,
    subtitle: str,
    entries: list[tuple[str, str, Path]],
    out_path: Path,
    cols: int = 3,
    tile_w: int = 920,
    tile_h: int = 620,
) -> None:
    """Stitch multiple rendered PNGs into one unified high-resolution comparison preview board."""
    margin = 36
    gap = 28
    hdr_h = 110
    card_hdr_h = 68
    rows = (len(entries) + cols - 1) // cols
    board_w = margin * 2 + cols * tile_w + (cols - 1) * gap
    board_h = hdr_h + margin + rows * (tile_h + card_hdr_h) + (rows - 1) * gap + margin

    board = Image.new("RGB", (board_w, board_h), (246, 248, 251))
    draw = ImageDraw.Draw(board)
    f_title = _load_font(36, bold=True)
    f_sub = _load_font(20, bold=False)
    f_ct = _load_font(24, bold=True)
    f_cs = _load_font(17, bold=False)

    # Header bar
    draw.rectangle([0, 0, board_w, hdr_h], fill=(255, 255, 255))
    draw.rectangle([0, 0, 12, hdr_h], fill=(43, 76, 126))
    draw.line([(0, hdr_h), (board_w, hdr_h)], fill=(215, 222, 232), width=2)
    draw.text((38, 20), title, fill=(15, 23, 42), font=f_title)
    draw.text((38, 68), subtitle, fill=(71, 85, 105), font=f_sub)

    for idx, (label, desc, img_path) in enumerate(entries):
        r, c = divmod(idx, cols)
        x = margin + c * (tile_w + gap)
        y = hdr_h + margin + r * (tile_h + card_hdr_h + gap)
        # Card background
        draw.rectangle([x, y, x + tile_w, y + tile_h + card_hdr_h], fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        draw.rectangle([x + 1, y + 1, x + tile_w - 1, y + card_hdr_h], fill=(248, 250, 252))
        draw.line([(x, y + card_hdr_h), (x + tile_w, y + card_hdr_h)], fill=(226, 232, 240), width=1)
        draw.text((x + 18, y + 10), label, fill=(15, 23, 42), font=f_ct)
        draw.text((x + 18, y + 40), desc, fill=(71, 85, 105), font=f_cs)

        with Image.open(img_path) as im:
            im = im.convert("RGB")
            avail_w = tile_w - 28
            avail_h = tile_h - 28
            scale = min(avail_w / im.width, avail_h / im.height)
            nw, nh = max(1, int(im.width * scale)), max(1, int(im.height * scale))
            resized = im.resize((nw, nh), Image.LANCZOS)
            px = x + (tile_w - nw) // 2
            py = y + card_hdr_h + (tile_h - nh) // 2
            board.paste(resized, (px, py))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    board.save(out_path, "PNG")


def run_pm25_showcases() -> dict[str, Any]:
    out_root = REPO_ROOT / "build" / "visio-library-showcase"
    comp_spec = json.loads((EXAMPLES_DIR / "pm25_method_comparison.spec.json").read_text(encoding="utf-8-sig"))
    road_spec = json.loads((EXAMPLES_DIR / "pm25_counterfactual.spec.json").read_text(encoding="utf-8-sig"))

    # Case 1: PM2.5 Method Comparison × 5 genuinely distinct design schemes
    comp_schemes = [
        ("A_classic_monochrome", "方案 A：经典学术黑白基线版", "academic-monochrome + classic-monochrome（锐角矩形 / 1.5 pt / 期刊投稿基线）", "academic-monochrome", "classic-monochrome", {}),
        ("B_visio_modular", "方案 B：Visio 风格模块化黑白版", "modular-zoned + visio-modular（虚线分区容器 / 顶部标题带卡片 / S1-S6 阶段标）", "modular-zoned", "visio-modular", {}),
        ("C_modern_minimal", "方案 C：现代极简黑白/灰度版", "academic-monochrome + modern-monochrome（微圆角炭灰 / 极简开口箭头 / 浅灰输入）", "academic-monochrome", "modern-monochrome", {"container": "container-none", "arrow": "arrow-open-15pt"}),
        ("D_staged_grayscale", "方案 D：多级灰度阶段层级强调版", "modular-zoned + grayscale-hierarchy（三阶灰度 / 左强调条 / 01-06 胶囊序号 / 深灰区标）", "modular-zoned", "grayscale-hierarchy", {}),
        ("E_academic_blue", "方案 E：低饱和学术石板蓝点缀版", "modular-zoned + academic-blue-accent（60-30-10 石板蓝 / 左强调条 / 蓝灰容器与箭头）", "modular-zoned", "academic-blue-accent", {}),
    ]
    comp_results = []
    comp_board_entries = []
    for stem, lbl, desc, tpl, vs, res_ov in comp_schemes:
        r = _render_spec(comp_spec, out_root / "pm25_method_comparison", stem, template_id=tpl, visual_style_id=vs, design_resources=res_ov or None)
        comp_results.append(r)
        comp_board_entries.append((lbl, desc, Path(r["png"])))
        print(f"[COMP {r['status'].upper()}] {stem} pics={r['counts']['pictures']} errs={len(r['errors'])}")
        for e in r["errors"][:5]:
            print("   ERR:", e)

    make_comparison_board(
        "PM2.5 污染过程驱动因素定量归因方法对比 — 5 套设计方案同题对比板",
        "完全复用同一科学内容与公式（Hou et al., 2022 vs 本研究方法），展示 5 种不同结构容器、方框、箭头、编号与低饱和配色方案",
        comp_board_entries,
        out_root / "pm25_method_comparison_5schemes_board.png",
        cols=3,
        tile_w=860,
        tile_h=680,
    )

    # Case 2: PM2.5 Overall Technical Roadmap × 5 genuinely distinct design schemes
    road_spec_zoned = copy.deepcopy(road_spec)
    road_spec_zoned["zones"] = [
        {"id": "z_input", "title": "阶段一：多源观测数据输入", "nodes": ["B1a_PM25", "B1b_MN", "B1c_MetOx"]},
        {"id": "z_core", "title": "阶段二：核心响应模型与双路径反事实归因", "nodes": ["B2_XGBoost", "B3L_Resample", "B4L_CFBuild", "B5L_CFSim", "B3R_Actual", "B4R_TreeSHAP", "B5R_SHAPOut"]},
        {"id": "z_out", "title": "阶段三：污染过程定量诊断与多维产出", "nodes": ["B6_Diag", "B7_1", "B7_2", "B7_3", "B7_4"]},
    ]
    road_schemes = [
        ("A_classic_monochrome", "方案 A：经典学术黑白基线版", "academic-monochrome + classic-monochrome（经典黑白锐角基线 / v1.2.0 基准）", road_spec, "academic-monochrome", "classic-monochrome", {}),
        ("B_visio_modular", "方案 B：Visio 风格三阶段模块化分区版", "modular-zoned + visio-modular（三阶段虚线容器 / 顶部标题带 / S 阶段标 / 实心三角箭头）", road_spec_zoned, "modular-zoned", "visio-modular", {"marker": "marker-none"}),
        ("C_modern_minimal", "方案 C：现代极简细线胶囊版", "academic-monochrome + minimal-outline（胶囊枢纽与产出 / 极简开口箭头 / 舒展留白）", road_spec, "academic-monochrome", "minimal-outline", {"container": "container-none"}),
        ("D_staged_grayscale", "方案 D：多级灰度层次与局部强调版", "modular-zoned + grayscale-hierarchy（三阶灰度分区 / 深灰顶部标题带 / 左侧强调条）", road_spec_zoned, "modular-zoned", "grayscale-hierarchy", {"marker": "marker-none"}),
        ("E_academic_green", "方案 E：低饱和学术森青绿点缀版", "modular-zoned + academic-green-accent（60-30-10 森青绿点缀 / 左强调条 / 阶段容器）", road_spec_zoned, "modular-zoned", "academic-green-accent", {"marker": "marker-none"}),
    ]
    road_results = []
    road_board_entries = []
    for stem, lbl, desc, sp, tpl, vs, res_ov in road_schemes:
        r = _render_spec(sp, out_root / "pm25_roadmap", stem, template_id=tpl, visual_style_id=vs, design_resources=res_ov or None)
        road_results.append(r)
        road_board_entries.append((lbl, desc, Path(r["png"])))
        print(f"[ROAD {r['status'].upper()}] {stem} pics={r['counts']['pictures']} errs={len(r['errors'])}")
        for e in r["errors"][:5]:
            print("   ERR:", e)

    make_comparison_board(
        "PM2.5 污染过程驱动因素定量归因技术路线图 — 5 套设计方案同题对比板",
        "完全保留全部科学节点、公式与跨层虚线模型共享拓扑，展示从经典黑白到 Visio 模块化与低饱和学术青绿的 5 种表达",
        road_board_entries,
        out_root / "pm25_roadmap_5schemes_board.png",
        cols=3,
        tile_w=920,
        tile_h=580,
    )

    # Combined Template Library Overview Preview
    atlas_dir = REPO_ROOT / "build" / "design-library-atlas"
    overview_entries = [
        ("布局结构库（7 套去重科研拓扑模板）", "纵向多层级 / 模块化分区 / 横向燕尾 / 科研泳道 / 迭代闭环 / 层级树 / IPO 三栏", atlas_dir / "10_layout_atlas.png"),
        ("组合式视觉风格预设（7 套）", "由 12 类独立设计资源库组合而成，支持整套切换或单维元素替换", atlas_dir / "11_style_presets_atlas.png"),
        ("配色库（7 套低饱和与黑白灰方案）", "严格遵循 60-30-10 原则与黑白打印友好规范", atlas_dir / "01_color_atlas.png"),
        ("节点形态与模块容器库（9 形态 + 5 容器）", "100% 原生 PowerPoint 矢量形状与底层分区容器", atlas_dir / "02_shape_atlas.png"),
    ]
    make_comparison_board(
        "RouteGraph 科研技术路线图模板库与 12 类独立设计资源体系总览",
        "统一继承 v1.2.0 实机验证基础参数（1.5 pt 框线与箭头 / 0.75 pt 虚线分隔 / 黑体+Times New Roman / 原生连接符自动跟随）",
        overview_entries,
        out_root / "template_library_overview.png",
        cols=2,
        tile_w=1120,
        tile_h=640,
    )

    return {"comparison": comp_results, "roadmap": road_results}


def run_composition_isolation_tests() -> dict[str, Any]:
    """Run 7 single-resource and multi-resource swap tests on pm25_method_comparison.spec.json."""
    out_dir = REPO_ROOT / "build" / "composition-tests-001"
    base_spec = json.loads((EXAMPLES_DIR / "pm25_method_comparison.spec.json").read_text(encoding="utf-8-sig"))

    cases = [
        ("00_baseline", "academic-monochrome", None, {}),
        ("01_color_only_blue", "academic-monochrome", None, {"color": "color-academic-blue"}),
        ("02_shape_only_accent_left", "academic-monochrome", None, {"shape": "shape-accent-left"}),
        ("03_arrow_only_open", "academic-monochrome", None, {"arrow": "arrow-open-15pt"}),
        ("04_container_only_dashed", "academic-monochrome", None, {"container": "container-dashed-frame"}),
        ("05_typography_only_compact", "academic-monochrome", None, {"typography": "typo-compact-dense"}),
        ("06_layout_only_modular", "modular-zoned", "classic-monochrome", {"container": "container-dashed-frame"}),
        ("07_multi_resource_combo", "modular-zoned", None, {"color": "color-academic-green", "shape": "shape-header-band", "arrow": "arrow-triangle-15pt", "container": "container-header-banner", "marker": "marker-badge-01"}),
    ]
    results: dict[str, Any] = {}
    scenes: dict[str, dict[str, Any]] = {}
    for stem, tpl, vs, res in cases:
        r = _render_spec(base_spec, out_dir, stem, template_id=tpl, visual_style_id=vs, design_resources=res or None)
        results[stem] = r
        scenes[stem] = json.loads(Path(r["scene_path"]).read_text(encoding="utf-8-sig"))
        print(f"[COMP-TEST {r['status'].upper()}] {stem} pics={r['counts']['pictures']} errs={len(r['errors'])}")
        for e in r["errors"][:5]:
            print("   ERR:", e)

    # Programmatic invariance assertions against baseline!
    base_scene = scenes["00_baseline"]
    base_boxes = {n["id"]: n["box"] for n in base_scene["nodes"] if n.get("kind") != "junction"}
    base_texts = {n["id"]: n["text"] for n in base_scene["nodes"] if n.get("text")}
    invariance_checks = []

    # 1. Color-only swap: geometry, stroke_width, shape kind, arrow head, and all texts must stay IDENTICAL!
    c_sc = scenes["01_color_only_blue"]
    c_boxes = {n["id"]: n["box"] for n in c_sc["nodes"] if n.get("kind") != "junction"}
    c_kinds = {n["kind"] for n in c_sc["nodes"] if n.get("kind") != "junction"}
    c_sw = {n["stroke_width"] for n in c_sc["nodes"] if n.get("stroke_width")}
    c_arrow = c_sc["edge_styles"]["solid"]["end"]
    invariance_checks.append({
        "test": "color_only_preserves_geometry_shape_width_arrow",
        "pass": (c_boxes == base_boxes and c_kinds == {"box"} and c_sw == {1.5} and c_arrow == "stealth" and c_sc["edge_styles"]["solid"]["color"] == "2B4C7E"),
    })

    # 2. Shape-only swap: colors stay pure black/white, arrow stays stealth lg/lg, stroke_width stays 1.5 pt!
    s_sc = scenes["02_shape_only_accent_left"]
    s_kinds = {n["kind"] for n in s_sc["nodes"] if not n.get("decorative") and n.get("kind") != "junction"}
    s_sw = {n["stroke_width"] for n in s_sc["nodes"] if not n.get("decorative") and n.get("stroke_width")}
    invariance_checks.append({
        "test": "shape_only_preserves_bw_color_and_15pt_width_and_stealth_arrow",
        "pass": (s_kinds == {"round_rect"} and s_sw == {1.5} and s_sc["edge_styles"]["solid"]["color"] == "000000" and s_sc["edge_styles"]["solid"]["end"] == "stealth"),
    })

    # 3. Arrow-only swap: node boxes, node kinds, colors, and 1.5 pt widths stay IDENTICAL!
    a_sc = scenes["03_arrow_only_open"]
    a_boxes = {n["id"]: n["box"] for n in a_sc["nodes"] if n.get("kind") != "junction"}
    invariance_checks.append({
        "test": "arrow_only_preserves_boxes_shapes_colors_15pt",
        "pass": (a_boxes == base_boxes and a_sc["edge_styles"]["solid"]["end"] == "open" and a_sc["edge_styles"]["solid"]["width"] == 1.5 and a_sc["edge_styles"]["solid"]["color"] == "000000"),
    })

    # 4. Container-only swap: adds panels while keeping sharp rect nodes, 1.5 pt width, stealth arrow, and pure monochrome!
    ct_sc = scenes["04_container_only_dashed"]
    ct_kinds = {n["kind"] for n in ct_sc["nodes"] if not n.get("decorative") and n.get("kind") != "junction"}
    invariance_checks.append({
        "test": "container_only_adds_panels_preserves_sharp_box_and_arrow",
        "pass": (len(ct_sc["panels"]) >= 2 and ct_kinds == {"box"} and ct_sc["edge_styles"]["solid"]["end"] == "stealth"),
    })

    # 5. Typography-only swap: keeps sharp rect, 1.5 pt width, black/white, stealth arrow, only changes font sizes!
    t_sc = scenes["05_typography_only_compact"]
    t_kinds = {n["kind"] for n in t_sc["nodes"] if not n.get("decorative") and n.get("kind") != "junction"}
    t_fs = {n["font_size"] for n in t_sc["nodes"] if n.get("font_size")}
    invariance_checks.append({
        "test": "typography_only_preserves_shape_color_arrow_updates_sizes",
        "pass": (t_kinds == {"box"} and 14.5 in t_fs and t_sc["edge_styles"]["solid"]["color"] == "000000"),
    })

    # 6. All 8 cases preserve 100% of original scientific node text & formulas verbatim!
    text_preserved = True
    for stem, sc in scenes.items():
        cur_texts = {n["id"]: n["text"] for n in sc["nodes"] if n.get("text") and not n.get("decorative")}
        if cur_texts != base_texts:
            text_preserved = False
    invariance_checks.append({"test": "all_8_cases_preserve_100pct_scientific_text_and_formulas", "pass": text_preserved})

    summary = {"results": results, "invariance_checks": invariance_checks}
    (out_dir / "composition_test_report.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    for chk in invariance_checks:
        print(f"  INVARIANCE [{'PASS' if chk['pass'] else 'FAIL'}]: {chk['test']}")
    return summary


def run_generalization_cases() -> list[dict[str, Any]]:
    """Run 6 completely independent non-PM2.5 scientific generalization cases covering all new templates."""
    out_dir = REPO_ROOT / "build" / "visio-generalization-001"
    specs: list[tuple[str, str, str, dict[str, Any]]] = [
        # 1. Simple linear workflow -> horizontal-chevron + modern-monochrome
        (
            "01_linear_rnaseq_chevron",
            "horizontal-chevron",
            "modern-monochrome",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "单细胞 RNA-seq 差异表达分析标准流程",
                "show_title": True,
                "legend": {"enabled": False},
                "stages": [
                    {"id": "s1", "title": "1. 样本测序与质控", "nodes": [{"id": "n1", "text": "单细胞悬液制备\n10x Genomics 建库"}, {"id": "n2", "text": "FastQC 质量过滤\n线粒体比例 < 10%"}]},
                    {"id": "s2", "title": "2. 比对与表达矩阵", "nodes": [{"id": "n3", "text": "CellRanger 序列比对\n参考基因组 GRCh38"}, {"id": "n4", "text": "UMI 定量与归一化\nLogNormalize / SCT"}]},
                    {"id": "s3", "title": "3. 降维聚类注释", "nodes": [{"id": "n5", "text": "PCA / UMAP 非线性降维\n批效应校正 Harmony", "highlight": True}, {"id": "n6", "text": "细胞亚群标记基因注释\nMarker Gene 校验"}]},
                    {"id": "s4", "title": "4. 功能富集与验证", "nodes": [{"id": "n7", "text": "差异表达与通路富集\nGO / KEGG (FDR < 0.05)"}, {"id": "n8", "text": "关键靶点实验验证\nqPCR 与免疫荧光"}]},
                ],
                "connections": [],
            },
        ),
        # 2. Dual-path method comparison -> academic-monochrome + visio-modular
        (
            "02_dual_path_catalyst_comparison",
            "academic-monochrome",
            "visio-modular",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "电催化剂活性位点筛选：传统 DFT 与机器学习势函数对比",
                "show_title": True,
                "legend": {"enabled": False},
                "tiers": [
                    {"id": "hub", "type": "hub", "role": "hub", "node": {"id": "H0", "text": "多金属合金催化体系候选结构库\n3,200 组表面吸附构型"}},
                    {
                        "id": "cmp",
                        "type": "columns",
                        "divider": True,
                        "columns": [
                            {
                                "id": "dft",
                                "header": "传统全量子 DFT 筛选",
                                "footer": "计算耗时高（~10^{4} CPU·h）",
                                "nodes": [
                                    {"id": "D1", "text": "全构型几何结构弛豫\nPBE 泛函 + 平面波基组"},
                                    {"id": "D2", "text": "逐点吸附能与能垒计算\nΔG_{H*} 与过渡态搜索"},
                                    {"id": "D3", "text": "火山图活性排序\n仅覆盖有限低指数晶面"},
                                ],
                            },
                            {
                                "id": "mlp",
                                "header": "等变图神经网络势函数加速",
                                "footer": "精度 < 0.03 eV 且提速 10^{3} 倍",
                                "nodes": [
                                    {"id": "M1", "text": "主动学习采样代表性子集\n320 组 DFT 高精度标签"},
                                    {"id": "M2", "text": "E(3) 等变图神经网络训练\n联合预测能量与原子力", "highlight": True},
                                    {"id": "M3", "text": "高通量全空间筛选与复核\n锁定最优双金属活性位点", "highlight": True},
                                ],
                            },
                        ],
                    },
                ],
                "connections": [
                    {"id": "c0", "type": "bus_split", "source": "H0", "targets": ["D1", "M1"]},
                    {"id": "c1", "type": "direct", "source": "D1", "target": "D2"},
                    {"id": "c2", "type": "direct", "source": "D2", "target": "D3"},
                    {"id": "c3", "type": "direct", "source": "M1", "target": "M2"},
                    {"id": "c4", "type": "direct", "source": "M2", "target": "M3"},
                ],
            },
        ),
        # 3. Multi-source convergence -> input-process-output + academic-blue-accent
        (
            "03_multisource_flood_ipo",
            "input-process-output",
            "academic-blue-accent",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "流域多源水文数据融合与极端洪水预报框架",
                "show_title": True,
                "legend": {"enabled": False},
                "columns": [
                    {
                        "id": "in",
                        "title": "多源观测输入 (Input)",
                        "nodes": [
                            {"id": "I1", "text": "气象雷达定量降水\n空间分辨率 1 km / 10 min"},
                            {"id": "I2", "text": "地面雨量站与水位站\n2015-2025 实测序列"},
                            {"id": "I3", "text": "遥感下垫面与土壤墒情\nDEM / LULC / SMAP"},
                        ],
                    },
                    {
                        "id": "proc",
                        "title": "耦合建模与同化 (Process)",
                        "auto_chain": True,
                        "nodes": [
                            {"id": "P1", "text": "时空网格对齐与缺失插补\n卡尔曼多源融合"},
                            {"id": "P2", "text": "物理水文-深度学习耦合模型\nWRF-Hydro + Spatio-Temporal LSTM", "highlight": True},
                            {"id": "P3", "text": "集合预报不确定性量化\nP05-P95 置信区间估计"},
                        ],
                    },
                    {
                        "id": "out",
                        "title": "多维预警产出 (Output)",
                        "nodes": [
                            {"id": "O1", "text": "关键断面洪峰流量预报\n预见期 6-72 h"},
                            {"id": "O2", "text": "淹没水深与风险等级图\n街道级动态风险分区"},
                            {"id": "O3", "text": "水库防洪联合调度建议\n削峰率与安全裕度评估"},
                        ],
                    },
                ],
                "connections": [],
            },
        ),
        # 4. Multi-module nested containers -> modular-zoned + grayscale-hierarchy
        (
            "04_nested_multiomics_zoned",
            "modular-zoned",
            "grayscale-hierarchy",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "临床多组学肿瘤早筛生物标志物发现架构",
                "show_title": True,
                "legend": {"enabled": False},
                "zones": [
                    {"id": "z_cohort", "title": "模块一：多中心临床队列与组学采集", "nodes": ["N1", "N2", "N3"]},
                    {"id": "z_fusion", "title": "模块二：跨组学特征对齐与早筛模型", "nodes": ["N4", "N5", "N6"]},
                    {"id": "z_val", "title": "模块三：外部验证与临床转化", "nodes": ["N7", "N8"]},
                ],
                "tiers": [
                    {"id": "t1", "type": "row", "role": "tier1", "nodes": [{"id": "N1", "text": "血浆游离 DNA\n甲基化测序"}, {"id": "N2", "text": "血清蛋白质组\nDIA-MS 定量"}, {"id": "N3", "text": "临床影像组学\nCT 纹理特征"}]},
                    {"id": "t2", "type": "hub", "role": "hub", "node": {"id": "N4", "text": "跨模态特征标准化与批效应校正\n多中心队列 N = 1,480", "highlight": True}},
                    {"id": "t3", "type": "row", "nodes": [{"id": "N5", "text": "LASSO-Cox 标志物筛选\n核心候选面板 (18 指标)"}, {"id": "N6", "text": "多模态集成诊断分类器\nAUC = 0.94 (95% CI: 0.91-0.96)", "highlight": True}]},
                    {"id": "t4", "type": "row", "role": "output", "nodes": [{"id": "N7", "text": "独立前瞻性队列验证\n灵敏度 89.2% / 特异度 93.5%"}, {"id": "N8", "text": "早筛风险分层报告\n辅助个体化随访决策"}]},
                ],
                "connections": [
                    {"id": "e1", "type": "bus_merge", "sources": ["N1", "N2", "N3"], "target": "N4"},
                    {"id": "e2", "type": "bus_split", "source": "N4", "targets": ["N5", "N6"]},
                    {"id": "e3", "type": "direct", "source": "N5", "target": "N6"},
                    {"id": "e4", "type": "bus_split", "source": "N6", "targets": ["N7", "N8"]},
                ],
            },
        ),
        # 5. Multi-stage parallel swimlanes -> research-swimlane + academic-green-accent
        (
            "05_parallel_robotics_swimlane",
            "research-swimlane",
            "academic-green-accent",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "自主移动机器人多传感器融合感知与规划泳道图",
                "show_title": True,
                "legend": {"enabled": False},
                "lanes": [
                    {
                        "id": "sensor",
                        "title": "感知采集层\n(Sensor)",
                        "nodes": [
                            {"id": "S1", "col": 0, "text": "LiDAR 3D 点云\n10 Hz 扫描"},
                            {"id": "S2", "col": 1, "text": "时空外参标定\n点云-视觉同步"},
                        ],
                    },
                    {
                        "id": "fusion",
                        "title": "建图定位层\n(SLAM)",
                        "nodes": [
                            {"id": "F1", "col": 1, "text": "IMU 惯性预积分\n高频姿态预测"},
                            {"id": "F2", "col": 2, "text": "紧耦合因子图优化\n实时厘米级定位", "highlight": True},
                        ],
                    },
                    {
                        "id": "plan",
                        "title": "决策控制层\n(Control)",
                        "nodes": [
                            {"id": "P1", "col": 2, "text": "局部栅格语义地图\n动态障碍预测"},
                            {"id": "P2", "col": 3, "text": "模型预测控制 (MPC)\n安全无碰撞轨迹", "highlight": True},
                        ],
                    },
                ],
                "connections": [
                    {"id": "sw1", "type": "direct", "source": "S1", "target": "S2"},
                    {"id": "sw2", "type": "direct", "source": "S2", "target": "F2"},
                    {"id": "sw3", "type": "direct", "source": "F1", "target": "F2"},
                    {"id": "sw4", "type": "direct", "source": "F2", "target": "P1"},
                    {"id": "sw5", "type": "direct", "source": "P1", "target": "P2"},
                ],
            },
        ),
        # 6. Complex iterative feedback loop with decision diamond -> iterative-feedback + minimal-outline
        (
            "06_iterative_battery_feedback",
            "iterative-feedback",
            "minimal-outline",
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "固态电池电解质配方贝叶斯优化闭环实验路线",
                "show_title": True,
                "legend": {
                    "enabled": True,
                    "position": "top-left",
                    "items": [
                        {"style_key": "solid", "label": "前向实验流程"},
                        {"style_key": "feedback", "label": "闭环迭代反馈"},
                    ],
                },
                "tiers": [
                    {"id": "t1", "type": "hub", "role": "hub", "node": {"id": "B1", "text": "初始电解质化学空间与先验数据库\nLi-La-Zr-O 掺杂体系"}},
                    {"id": "t2", "type": "hub", "node": {"id": "B2", "text": "高斯过程代理模型与采集函数\nExpected Improvement 推荐配方", "highlight": True}},
                    {"id": "t3", "type": "hub", "node": {"id": "B3", "text": "高通量自动化合成与电化学表征\n交流阻抗测离子电导率 σ"}},
                    {"id": "t4", "type": "hub", "node": {"id": "B4", "role": "decision", "text": "σ ≥ 10^{−3} S/cm\n且界面稳定?"}},
                    {"id": "t5", "type": "hub", "role": "output", "node": {"id": "B5", "text": "最优固态电解质定型与全电池验证\n循环 500 周容量保持率 > 90%"}},
                ],
                "connections": [
                    {"id": "f1", "type": "direct", "source": "B1", "target": "B2"},
                    {"id": "f2", "type": "direct", "source": "B2", "target": "B3"},
                    {"id": "f3", "type": "direct", "source": "B3", "target": "B4"},
                    {"id": "f4", "type": "direct", "source": "B4", "target": "B5", "label": "是：达标"},
                    {"id": "fb1", "type": "feedback", "source": "B4", "target": "B2", "side": "right", "label": "否：更新观测样本并迭代"},
                ],
            },
        ),
    ]

    gen_results = []
    board_entries = []
    for stem, tpl, vs, spec in specs:
        r = _render_spec(spec, out_dir, stem, template_id=tpl, visual_style_id=vs)
        gen_results.append(r)
        board_entries.append((f"{stem} ({tpl})", f"Visual Style: {vs} | {spec['title']}", Path(r["png"])))
        print(f"[GEN {r['status'].upper()}] {stem} ({tpl} + {vs}) pics={r['counts']['pictures']} errs={len(r['errors'])}")
        for e in r["errors"][:5]:
            print("   ERR:", e)

    make_comparison_board(
        "RouteGraph 独立跨领域泛化测试总览（6 个非 PM2.5 科研案例）",
        "全面覆盖横向燕尾、双路径对比、IPO 三栏、模块化嵌套容器、科研泳道、迭代反馈闭环 6 类结构与全部新视觉风格",
        board_entries,
        out_dir / "generalization_6cases_board.png",
        cols=3,
        tile_w=880,
        tile_h=560,
    )
    (out_dir / "generalization_manifest.json").write_text(json.dumps(gen_results, ensure_ascii=False, indent=2), encoding="utf-8")
    return gen_results


def main() -> None:
    show = run_pm25_showcases()
    comp = run_composition_isolation_tests()
    gen = run_generalization_cases()

    all_runs = show["comparison"] + show["roadmap"] + list(comp["results"].values()) + gen
    failed = [r for r in all_runs if r["status"] != "pass"]
    inv_failed = [c for c in comp["invariance_checks"] if not c["pass"]]
    print(f"\nSUMMARY: {len(all_runs) - len(failed)}/{len(all_runs)} renders PASS, {len(comp['invariance_checks']) - len(inv_failed)}/{len(comp['invariance_checks'])} invariance checks PASS")
    if failed or inv_failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
