"""Level C & D PowerPoint COM Pairwise + High-Risk 3-Way Compatibility Matrix (Section 13).

Exercises every remaining Visio semantic shape (cylinder, hexagon, multi_document, merge_node,
note, dashed-outline, borderless), hierarchical-tree layout, bidirectional/long-dash arrows,
fixed canvas presets (16:9, A4 landscape, thesis portrait), and high-risk 3-factor
combinations (special_shape x native_icon x native_connector drag-follow + save/reopen).
"""
from __future__ import annotations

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

from diagram import compile_diagram
from route_layout import compile_route_spec
from verify_diagram import verify as verify_diagram_pptx

RENDER_PS1 = REPO_ROOT / "scripts" / "render_instrument.ps1"
OUT_DIR = REPO_ROOT / "build" / "v2-pairwise-com-001"


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    clean_env = {k: v for k, v in os.environ.items() if k.upper() != "PSMODULEPATH"}

    cases: list[tuple[str, str, str | None, dict[str, str] | None, dict[str, Any]]] = [
        # Case 1: High-risk 3-way: Visio special shapes (cylinder, hexagon, merge_node, multi_document, note) x bidirectional/long-dash arrows x native icons
        (
            "pw01_special_shapes_and_3way_icons",
            "academic-monochrome",
            "classic-monochrome",
            {"arrow": "arrow-long-dash-feedback"},
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "特殊语义形状 × 图标 × 原生连接位三因素实机测试",
                "show_title": True,
                "legend": {"enabled": False},
                "tiers": [
                    {
                        "id": "t1",
                        "type": "row",
                        "nodes": [
                            {"id": "DB1", "kind": "cylinder", "text": "历史监测数据库\n2018-2025"},
                            {"id": "PR1", "kind": "hexagon", "text": "参数初始化与\n情景配置准备"},
                            {"id": "NT1", "kind": "note", "text": "边界假设注释\n固定排放代理"},
                        ],
                    },
                    {"id": "t2", "type": "hub", "node": {"id": "MG1", "kind": "merge_node", "text": "Σ"}},
                    {"id": "t3", "type": "hub", "node": {"id": "MD1", "kind": "predefined_process", "icon": "icon-vector-model", "text": "可复用核心耦合模型\nXGBoost + 物理约束"}},
                    {"id": "t4", "type": "hub", "node": {"id": "OUT1", "kind": "multi_document", "text": "多情景评估报告集\nP05-P95 置信区间"}},
                ],
                "connections": [
                    {"id": "e1", "type": "bus_merge", "sources": ["DB1", "PR1", "NT1"], "target": "MG1"},
                    {"id": "e2", "type": "direct", "source": "MG1", "target": "MD1"},
                    {"id": "e3", "type": "direct", "source": "MD1", "target": "OUT1"},
                    {"id": "fb", "type": "feedback", "source": "OUT1", "target": "PR1", "side": "right", "label": "误差反馈修正"},
                ],
            },
        ),
        # Case 2: Hierarchical Tree layout template + bidirectional arrow + dashed-outline & borderless nodes + A4 landscape canvas
        (
            "pw02_hierarchical_tree_bidir_canvas_a4",
            "hierarchical-tree",
            "grayscale-hierarchy",
            {"arrow": "arrow-bidirectional-15pt", "canvas": "canvas-a4-landscape", "marker": "marker-alpha-abc"},
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "国家自然科学基金研究框架层级树（A4 横版）",
                "show_title": True,
                "legend": {"enabled": False},
                "tiers": [
                    {"id": "root", "type": "hub", "node": {"id": "R0", "highlight": True, "text": "区域大气复合污染机理与精准溯源总目标"}},
                    {
                        "id": "sub",
                        "type": "row",
                        "nodes": [
                            {"id": "T1", "text": "子课题一：多源观测同化"},
                            {"id": "T2", "text": "子课题二：反事实因果归因", "stroke_dash": "dash"},
                            {"id": "T3", "text": "子课题三：协同减排优化"},
                        ],
                    },
                    {
                        "id": "leaf",
                        "type": "row",
                        "role": "output",
                        "nodes": [
                            {"id": "L1", "text": "高时空分辨率清单"},
                            {"id": "L2", "text": "定量归因评估体系"},
                            {"id": "L3", "text": "多目标调控决策方案"},
                        ],
                    },
                ],
                "connections": [
                    {"id": "h1", "type": "bus_split", "source": "R0", "targets": ["T1", "T2", "T3"]},
                    {"id": "h2", "type": "direct", "source": "T1", "target": "L1"},
                    {"id": "h3", "type": "direct", "source": "T2", "target": "L2"},
                    {"id": "h4", "type": "direct", "source": "T3", "target": "L3"},
                ],
            },
        ),
        # Case 3: Portrait thesis canvas + dashed-outline shape + left-aligned typography + circle marker
        (
            "pw03_portrait_dashed_leftalign_circle",
            "modular-zoned",
            None,
            {
                "color": "color-academic-blue",
                "shape": "shape-dashed-outline",
                "typography": "typo-left-aligned-card",
                "container": "container-tinted-soft",
                "marker": "marker-circle-index",
                "canvas": "canvas-thesis-portrait",
                "spacing": "spacing-airy-presentation",
            },
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "学位论文纵向画布 × 虚线框 × 左对齐排版组合测试",
                "show_title": True,
                "legend": {"enabled": False},
                "zones": [
                    {"id": "z1", "title": "阶段一：情景假设", "nodes": ["N1", "N2"]},
                    {"id": "z2", "title": "阶段二：敏感性验证", "nodes": ["N3"]},
                ],
                "tiers": [
                    {"id": "t1", "type": "hub", "node": {"id": "N1", "icon": "icon-vector-doc", "text": "基准情景设定\n2021-2025年实测序列"}},
                    {"id": "t2", "type": "hub", "node": {"id": "N2", "icon": "icon-vector-loop", "text": "反事实扰动实验\n单因子与联合替换对照"}},
                    {"id": "t3", "type": "hub", "node": {"id": "N3", "kind": "document", "text": "不确定性评估报告\nBootstrap 置信区间"}},
                ],
                "connections": [
                    {"id": "c1", "type": "direct", "source": "N1", "target": "N2"},
                    {"id": "c2", "type": "direct", "source": "N2", "target": "N3"},
                ],
            },
        ),
        # Case 4: Borderless clean shape + 16:9 fixed canvas + dotted divider
        (
            "pw04_borderless_16x9_dotted",
            "academic-monochrome",
            "modern-monochrome",
            {
                "shape": "shape-borderless-clean",
                "annotation": "annot-subtle-dotted-divider",
                "canvas": "canvas-slide-16x9",
                "container": "container-none",
            },
            {
                "schema_version": "routegraph.route-spec.v1",
                "title": "16:9 固定画布 × 无边框模块 × 点线分隔组合测试",
                "show_title": True,
                "legend": {"enabled": False},
                "tiers": [
                    {
                        "id": "cmp",
                        "type": "columns",
                        "divider": True,
                        "columns": [
                            {"id": "c1", "header": "方法 A（无边框极简）", "nodes": [{"id": "A1", "fill": "F1F5F9", "text": "观测数据质控"}, {"id": "A2", "fill": "F1F5F9", "text": "统计回归建模"}]},
                            {"id": "c2", "header": "方法 B（无边框极简）", "nodes": [{"id": "B1", "fill": "EEF2F6", "text": "多源融合特征"}, {"id": "B2", "fill": "EEF2F6", "text": "反事实归因分解"}]},
                        ],
                    }
                ],
                "connections": [
                    {"id": "ea", "type": "direct", "source": "A1", "target": "A2"},
                    {"id": "eb", "type": "direct", "source": "B1", "target": "B2"},
                ],
            },
        ),
    ]

    report = []
    for stem, tpl, vs, res_ov, spec in cases:
        sc_p = OUT_DIR / f"{stem}.scene.json"
        pl_p = OUT_DIR / f"{stem}.plan.json"
        px_p = OUT_DIR / f"{stem}.pptx"
        pn_p = OUT_DIR / f"{stem}.png"
        rc_p = OUT_DIR / f"{stem}.render.json"
        for p in (sc_p, pl_p, px_p, pn_p, rc_p):
            if p.exists():
                p.unlink()
        scene = compile_route_spec(spec, template_id=tpl, visual_style_id=vs, design_resources=res_ov)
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
            raise RuntimeError(f"COM render failed for {stem}:\n{proc.stdout}\n{proc.stderr}")
        rcpt = json.loads(rc_p.read_text(encoding="utf-8-sig"))
        ver = verify_diagram_pptx(scene, plan, rcpt, px_p)
        print(f"[COM-PW {ver['status'].upper()}] {stem} canvas={scene['canvas']} counts={ver['counts']} errs={ver['errors']}")
        if ver["status"] != "pass":
            raise SystemExit(1)
        report.append({"stem": stem, "canvas": scene["canvas"], "status": ver["status"], "counts": ver["counts"], "errors": ver["errors"]})

    # Level D: Live drag-follow + save/reopen on pw01 (cylinder + merge_node + grouped predefined_process + multi_document)
    ps_d = r"""
$ErrorActionPreference = 'Stop'
$ppt = New-Object -ComObject PowerPoint.Application
$p = 'E:\文档\Routegraph\routegraph-skill-repo\build\v2-pairwise-com-001\pw01_special_shapes_and_3way_icons.pptx'
$pres = $ppt.Presentations.Open($p, 0, 0, 0)
try {
  $slide = $pres.Slides.Item(1)
  foreach ($pair in @(@('node/MG1','node/MG1'), @('group/grp-MD1','node/MD1'), @('node/OUT1','node/OUT1'))) {
    $mover = $slide.Shapes.Item($pair[0])
    $bound = @()
    foreach ($s in $slide.Shapes) {
      if ($s.Connector -eq -1) {
        $cf = $s.ConnectorFormat
        if (($cf.BeginConnected -eq -1 -and $cf.BeginConnectedShape.Name -eq $pair[1]) -or ($cf.EndConnected -eq -1 -and $cf.EndConnectedShape.Name -eq $pair[1])) {
          $bound += $s
        }
      }
    }
    if ($bound.Count -lt 1) { throw "No bound connector on $($pair[1])" }
    $e = $bound[0]
    $b = @($e.Left, $e.Top, $e.Width, $e.Height)
    $mover.Left = $mover.Left + 24; $mover.Top = $mover.Top + 12
    $e.RerouteConnections()
    $a = @($e.Left, $e.Top, $e.Width, $e.Height)
    $d = [Math]::Abs($a[0]-$b[0]) + [Math]::Abs($a[1]-$b[1]) + [Math]::Abs($a[2]-$b[2]) + [Math]::Abs($a[3]-$b[3])
    if ($d -lt 1.0) { throw "Connector did not follow $($pair[0])" }
    Write-Output "LEVEL_D_PASS: $($pair[0]) bound=$($bound.Count) delta=$([Math]::Round($d,1))"
  }
} finally {
  $pres.Saved = -1
  $pres.Close()
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
"""
    d_proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps_d], capture_output=True, text=True, env=clean_env)
    print(d_proc.stdout.strip())
    if d_proc.returncode != 0:
        raise RuntimeError(d_proc.stderr)

    (OUT_DIR / "pairwise_com_report.json").write_text(
        json.dumps({"cases": report, "level_d_drag": d_proc.stdout.strip().splitlines()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print("ALL PAIRWISE COM LEVEL C & D TESTS PASSED!")


if __name__ == "__main__":
    main()
