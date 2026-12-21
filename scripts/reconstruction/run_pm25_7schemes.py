"""Execute the PM2.5 7-Scheme Same-Content / Same-Logic Multi-Style Verification (Section 11).

Generates 7 native editable PPTX + PNG renders from the exact user PM2.5 counterfactual
roadmap, verifies 100% logical equivalence across all 7 schemes, verifies live PowerPoint
COM drag-follow on Visio semantic shapes and native-grouped icon nodes, and stitches a
unified comparison board.
"""
from __future__ import annotations

import copy
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from build_showcase_and_tests import make_comparison_board
from design_advisor import verify_logical_equivalence
from diagram import compile_diagram
from route_layout import compile_route_spec
from verify_diagram import verify as verify_diagram_pptx

RENDER_PS1 = REPO_ROOT / "scripts" / "render_instrument.ps1"
BASE_SPEC_PATH = REPO_ROOT / "assets" / "template_library" / "academic-monochrome" / "examples" / "pm25_counterfactual.spec.json"
OUT_DIR = REPO_ROOT / "build" / "v2-pm25-7schemes"


def _apply_node_attrs(spec: dict[str, Any], updates: dict[str, dict[str, Any]]) -> dict[str, Any]:
    out = copy.deepcopy(spec)
    for t in out.get("tiers", []):
        if t.get("type", "row") == "row":
            for n in t.get("nodes", []):
                if n["id"] in updates:
                    n.update(copy.deepcopy(updates[n["id"]]))
        elif t.get("type") == "hub":
            n = t["node"]
            if n["id"] in updates:
                n.update(copy.deepcopy(updates[n["id"]]))
        elif t.get("type") == "columns":
            for c in t.get("columns", []):
                for n in c.get("nodes", []):
                    if n["id"] in updates:
                        n.update(copy.deepcopy(updates[n["id"]]))
    return out


def _with_zones(spec: dict[str, Any]) -> dict[str, Any]:
    out = copy.deepcopy(spec)
    out["zones"] = [
        {"id": "z_input", "title": "阶段一：多源观测数据输入", "nodes": ["B1a_PM25", "B1b_MN", "B1c_MetOx"]},
        {
            "id": "z_core",
            "title": "阶段二：核心响应模型与双路径反事实归因",
            "nodes": ["B2_XGBoost", "B3L_Resample", "B4L_CFBuild", "B5L_CFSim", "B3R_Actual", "B4R_TreeSHAP", "B5R_SHAPOut"],
        },
        {"id": "z_out", "title": "阶段三：污染过程定量诊断与多维产出", "nodes": ["B6_Diag", "B7_1", "B7_2", "B7_3", "B7_4"]},
    ]
    return out


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    base_spec = json.loads(BASE_SPEC_PATH.read_text(encoding="utf-8-sig"))

    # Scheme 3: Restrained Visio-inspired Black & White Semantic Shapes (P0 centerpiece!)
    spec_visio_bw = _apply_node_attrs(
        base_spec,
        {
            "B1a_PM25": {"kind": "parallelogram"},
            "B1b_MN": {"kind": "parallelogram"},
            "B1c_MetOx": {"kind": "parallelogram"},
            "B2_XGBoost": {"kind": "predefined_process"},
            "B6_Diag": {"kind": "round_rect", "corner_radius": 0.14},
            "B7_1": {"kind": "document"},
            "B7_2": {"kind": "document"},
            "B7_3": {"kind": "document"},
            "B7_4": {"kind": "document"},
        },
    )

    # Scheme 6: Restrained Scientific Symbol-Assisted Monochrome (native vector icons + native Group)
    spec_symbols_bw = _apply_node_attrs(
        base_spec,
        {
            "B1a_PM25": {"icon": {"id": "icon-vector-station", "placement": "inside-left", "size_pt": 15, "color": "000000"}},
            "B1b_MN": {"icon": {"id": "icon-vector-data", "placement": "inside-left", "size_pt": 15, "color": "000000"}},
            "B1c_MetOx": {"icon": {"id": "icon-vector-trend", "placement": "inside-left", "size_pt": 15, "color": "000000"}},
            "B2_XGBoost": {"icon": {"id": "icon-vector-model", "placement": "inside-left", "size_pt": 16, "color": "000000"}},
            "B3L_Resample": {"icon": {"id": "icon-vector-loop", "placement": "inside-left", "size_pt": 15, "color": "000000"}},
            "B4R_TreeSHAP": {"icon": {"id": "icon-vector-pie", "placement": "inside-left", "size_pt": 15, "color": "000000"}},
            "B6_Diag": {"icon": {"id": "icon-vector-target", "placement": "inside-left", "size_pt": 16, "color": "000000"}},
        },
    )

    spec_zoned = _with_zones(base_spec)

    schemes = [
        (
            "01_faithful_original_bw",
            "方案 1：忠实复刻原始黑白矩形版",
            "canvas_fill 原始比例复刻，纯黑白锐角矩形与统一 1.5 pt 基线",
            base_spec,
            "academic-monochrome",
            "classic-monochrome",
            None,
            {"sizing": {"mode": "canvas_fill"}},
        ),
        (
            "02_refined_classic_bw",
            "方案 2：优化间距与对齐经典黑白版",
            "content_driven 最小充分框，消除多余留白、严格对齐与 1.5 pt 规范",
            base_spec,
            "academic-monochrome",
            "classic-monochrome",
            None,
            None,
        ),
        (
            "03_visio_semantic_bw",
            "方案 3：Visio 启发式黑白语义形状版（重点）",
            "数据输入=平行四边形 / 核心模型=预定义过程 / 双分支步骤=简洁矩形 / 产出=文档",
            spec_visio_bw,
            "academic-monochrome",
            "classic-monochrome",
            None,
            None,
        ),
        (
            "04_grayscale_hierarchy",
            "方案 4：黑白灰信息层次版",
            "三阶灰度填充 + 左侧深炭强调条，零彩色建立清晰阅读主次",
            base_spec,
            "academic-monochrome",
            "grayscale-hierarchy",
            {"container": "container-none", "marker": "marker-none"},
            None,
        ),
        (
            "05_modular_zoned_bw",
            "方案 5：黑白模块容器与研究任务分区版",
            "纯黑白三阶段虚线容器清晰划分数据输入 / 核心反事实归因 / 定量诊断产出",
            spec_zoned,
            "modular-zoned",
            "classic-monochrome",
            {"shape": "shape-rounded-subtle", "container": "container-dashed-frame"},
            None,
        ),
        (
            "06_symbol_assisted_bw",
            "方案 6：适度科研符号辅助黑白版",
            "仅在 7 个关键语义节点内嵌纯原生矢量图标 + 原生 Group（拖动不脱节）",
            spec_symbols_bw,
            "academic-monochrome",
            "classic-monochrome",
            None,
            None,
        ),
        (
            "07_modern_low_sat_modular",
            "方案 7：现代低饱和模块化科研汇报版",
            "60-30-10 低饱和石板蓝 + 顶部标题带卡片 + 三阶段蓝灰分区容器",
            spec_zoned,
            "modular-zoned",
            "academic-blue-accent",
            {"shape": "shape-header-band", "container": "container-header-banner", "marker": "marker-none"},
            None,
        ),
    ]

    clean_env = {k: v for k, v in os.environ.items() if k.upper() != "PSMODULEPATH"}
    manifest: list[dict[str, Any]] = []
    board_entries: list[tuple[str, str, Path]] = []

    for stem, title_zh, rationale, sp, tpl, vs, res_ov, ov in schemes:
        equiv = verify_logical_equivalence(base_spec, sp)
        if not equiv["equivalent"]:
            raise RuntimeError(f"Logical equivalence failed for {stem}: {equiv}")

        sp_p = OUT_DIR / f"{stem}.spec.json"
        sc_p = OUT_DIR / f"{stem}.scene.json"
        pl_p = OUT_DIR / f"{stem}.plan.json"
        px_p = OUT_DIR / f"{stem}.pptx"
        pn_p = OUT_DIR / f"{stem}.png"
        rc_p = OUT_DIR / f"{stem}.render.json"
        for p in (sp_p, sc_p, pl_p, px_p, pn_p, rc_p):
            if p.exists():
                p.unlink()

        sp_p.write_text(json.dumps(sp, ensure_ascii=False, indent=2), encoding="utf-8")
        scene = compile_route_spec(sp, template_id=tpl, visual_style_id=vs, design_resources=res_ov, overrides=ov)
        sc_p.write_text(json.dumps(scene, ensure_ascii=False, indent=2), encoding="utf-8")
        plan = compile_diagram(scene, sc_p, style={})
        pl_p.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")

        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(RENDER_PS1), "-PlanPath", str(pl_p), "-OutputPath", str(px_p)],
            capture_output=True,
            text=True,
            env=clean_env,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Render failed for {stem}:\n{proc.stdout}\n{proc.stderr}")

        rcpt = json.loads(rc_p.read_text(encoding="utf-8-sig"))
        ver = verify_diagram_pptx(scene, plan, rcpt, px_p)
        print(f"[{ver['status'].upper()}] {stem} equiv={equiv['equivalent']} counts={ver['counts']} errs={ver['errors']}")
        if ver["status"] != "pass":
            raise SystemExit(1)

        manifest.append({
            "stem": stem,
            "title": title_zh,
            "rationale": rationale,
            "template_id": tpl,
            "visual_style_id": vs,
            "design_resources": scene.get("design_resources", {}),
            "logical_equivalence": equiv,
            "verification": {"status": ver["status"], "counts": ver["counts"], "errors": ver["errors"]},
            "files": {"spec": str(sp_p), "pptx": str(px_p), "png": str(pn_p)},
        })
        board_entries.append((title_zh, rationale, pn_p))

    make_comparison_board(
        "PM2.5 污染过程驱动因素定量诊断技术路线图 — 7 套同内容同逻辑设计方案对比板",
        "7 套方案经程序验证节点内容、公式与有向边拓扑 100% 逻辑等价；重点展示 Visio 启发式黑白语义形状与原生矢量符号分组",
        board_entries,
        OUT_DIR / "pm25_7schemes_comparison_board.png",
        cols=3,
        tile_w=920,
        tile_h=580,
    )

    # Live PowerPoint COM drag-follow test on Scheme 3 (Visio semantic shapes) & Scheme 6 (native icon Group)
    ps_drag = r"""
$ErrorActionPreference = 'Stop'
$ppt = New-Object -ComObject PowerPoint.Application
$checks = @(
  @{path='E:\文档\Routegraph\routegraph-skill-repo\build\v2-pm25-7schemes\03_visio_semantic_bw.pptx'; move='node/B2_XGBoost'; node='node/B2_XGBoost'},
  @{path='E:\文档\Routegraph\routegraph-skill-repo\build\v2-pm25-7schemes\03_visio_semantic_bw.pptx'; move='node/B1b_MN'; node='node/B1b_MN'},
  @{path='E:\文档\Routegraph\routegraph-skill-repo\build\v2-pm25-7schemes\06_symbol_assisted_bw.pptx'; move='group/grp-B2_XGBoost'; node='node/B2_XGBoost'},
  @{path='E:\文档\Routegraph\routegraph-skill-repo\build\v2-pm25-7schemes\06_symbol_assisted_bw.pptx'; move='group/grp-B1b_MN'; node='node/B1b_MN'}
)
foreach ($c in $checks) {
  $pres = $ppt.Presentations.Open($c.path, 0, 0, 0)
  try {
    $slide = $pres.Slides.Item(1)
    $mover = $slide.Shapes.Item($c.move)
    $bound = @()
    foreach ($s in $slide.Shapes) {
      if ($s.Connector -eq -1) {
        $cf = $s.ConnectorFormat
        if (($cf.BeginConnected -eq -1 -and $cf.BeginConnectedShape.Name -eq $c.node) -or ($cf.EndConnected -eq -1 -and $cf.EndConnectedShape.Name -eq $c.node)) {
          $bound += $s
        }
      }
    }
    if ($bound.Count -lt 1) { throw "No bound connector for $($c.node) in $($c.path)" }
    $e = $bound[0]
    $before = @($e.Left, $e.Top, $e.Width, $e.Height)
    $mover.Left = $mover.Left + 28
    $mover.Top = $mover.Top + 14
    $e.RerouteConnections()
    $after = @($e.Left, $e.Top, $e.Width, $e.Height)
    $delta = [Math]::Abs($after[0]-$before[0]) + [Math]::Abs($after[1]-$before[1]) + [Math]::Abs($after[2]-$before[2]) + [Math]::Abs($after[3]-$before[3])
    if ($delta -lt 1.0) { throw "Connector did not follow $($c.move) in $($c.path)" }
    Write-Output "LIVE_DRAG_PASS: $([IO.Path]::GetFileName($c.path)) mover=$($c.move) bound=$($bound.Count) delta=$([Math]::Round($delta,1))"
  } finally {
    $pres.Saved = -1
    $pres.Close()
  }
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
"""
    drag_proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps_drag], capture_output=True, text=True, env=clean_env)
    print(drag_proc.stdout.strip())
    if drag_proc.returncode != 0:
        raise RuntimeError(f"Drag test failed:\n{drag_proc.stderr}")

    (OUT_DIR / "pm25_7schemes_manifest.json").write_text(
        json.dumps({"schemes": manifest, "live_drag_log": drag_proc.stdout.strip().splitlines()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print("ALL 7 PM2.5 SCHEMES + LOGICAL EQUIVALENCE + LIVE DRAG-FOLLOW PASSED!")


if __name__ == "__main__":
    main()
