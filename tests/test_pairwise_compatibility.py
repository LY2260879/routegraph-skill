"""Constrained Pairwise & High-Risk 3-Way Compatibility Tests (Levels A & B).

Covers all 11 required pairwise interaction dimensions + high-risk 3-factor combinations
across the 12 independent Design Resource Libraries, Visio semantic shapes, native symbols,
and 7 layout templates. Level C/D real PowerPoint COM execution is tested separately in
`scripts/reconstruction/run_pairwise_com_matrix.py`.
"""
from __future__ import annotations

import json
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "scripts" / "reconstruction"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from design_advisor import classify_task_mode, extract_logical_graph, recommend_node_semantic_shapes, verify_logical_equivalence
from diagram import CONNECTABLE_NODE_KINDS, SHAPE_SITES, compile_diagram, port, validate
from layout_extensions import SUPPORTED_VECTOR_ICONS
from route_layout import compile_route_spec

EXAMPLES_DIR = REPO_ROOT / "assets" / "template_library" / "academic-monochrome" / "examples"


def _mini_spec(kind: str = "box", text: str = "模型模块\nPM_{2.5} 归因", icon: dict | str | None = None) -> dict:
    n1 = {"id": "A", "kind": kind, "text": text}
    if icon:
        n1["icon"] = icon
    return {
        "schema_version": "routegraph.route-spec.v1",
        "title": "Pairwise Test",
        "show_title": True,
        "legend": {"enabled": False},
        "tiers": [
            {"id": "t1", "type": "hub", "node": n1},
            {"id": "t2", "type": "hub", "node": {"id": "B", "kind": "box", "text": "下游输出"}},
        ],
        "connections": [
            {"id": "e1", "type": "direct", "source": "A", "target": "B"},
        ],
    }


class PairwiseCompatibilityTests(unittest.TestCase):
    def test_01_shape_x_arrow_and_connection_sites(self) -> None:
        shapes = ["box", "round_rect", "parallelogram", "cylinder", "predefined_process", "document", "multi_document", "hexagon", "diamond", "pill", "merge_node", "note"]
        arrows = ["arrow-stealth-15pt", "arrow-triangle-15pt", "arrow-open-15pt", "arrow-bidirectional-15pt", "arrow-long-dash-feedback"]
        tested = 0
        for idx, sh in enumerate(shapes):
            arr = arrows[idx % len(arrows)]
            sp = _mini_spec(kind=sh, text="Σ" if sh == "merge_node" else "数据/模型模块")
            sc = compile_route_spec(sp, template_id="academic-monochrome", design_resources={"arrow": arr}, measure_backend="heuristic")
            plan = compile_diagram(sc, Path("pw_sh_arr.scene.json"), style={})
            self.assertEqual(len(plan["diagram"]["edges"]), 1)
            e = plan["diagram"]["edges"][0]
            expected_bottom = SHAPE_SITES.get(sh, {"bottom": 3})["bottom"]
            self.assertEqual(e["source_site"], expected_bottom, msg=f"Shape {sh} wrong bottom site")
            self.assertIn(sh, CONNECTABLE_NODE_KINDS)
            tested += 1
        self.assertEqual(tested, 12)

    def test_02_shape_x_font_and_long_text_safe_area(self) -> None:
        long_txt = "基于 2021-2025年10-12月多源观测的反事实背景 TreeSHAP\nC_{pred}(*t*) − C_{CF,mean}(*t*) = Σφ_{*j*}(*t*)"
        typos = ["typo-academic-standard", "typo-presentation-crisp", "typo-compact-dense", "typo-left-aligned-card"]
        for sh, ty in zip(("parallelogram", "cylinder", "predefined_process", "document", "hexagon", "diamond"), typos + typos[:2]):
            sc = compile_route_spec(_mini_spec(kind=sh, text=long_txt), template_id="academic-monochrome", design_resources={"typography": ty}, measure_backend="heuristic")
            sc_rect = compile_route_spec(_mini_spec(kind="box", text=long_txt), template_id="academic-monochrome", design_resources={"typography": ty}, measure_backend="heuristic")
            b_sh = next(n["box"] for n in sc["nodes"] if n["id"] == "A")
            b_rc = next(n["box"] for n in sc_rect["nodes"] if n["id"] == "A")
            # Special shape must expand width or height to preserve text safe area!
            self.assertTrue(b_sh[2] > b_rc[2] or b_sh[3] > b_rc[3], msg=f"{sh} did not apply safe-area expansion")
            validate(sc)

    def test_03_shape_x_symbol_and_native_connector(self) -> None:
        placements = ["inside-left", "inside-right", "outside-left", "outside-top"]
        icons = sorted(SUPPORTED_VECTOR_ICONS)
        for idx, ic in enumerate(icons):
            pl = placements[idx % len(placements)]
            sh = ("box", "round_rect", "predefined_process", "parallelogram")[idx % 4]
            sc = compile_route_spec(
                _mini_spec(kind=sh, icon={"id": ic, "placement": pl, "size_pt": 16, "native_group": True}),
                template_id="academic-monochrome",
                measure_backend="heuristic",
            )
            icon_parts = [n for n in sc["nodes"] if n.get("icon_owner") == "A"]
            self.assertGreaterEqual(len(icon_parts), 1, msg=f"Icon {ic} emitted no native vector primitives")
            grp = next((g for g in sc["groups"] if "A" in g["members"]), None)
            self.assertIsNotNone(grp)
            self.assertTrue(grp.get("native_group"))
            plan = compile_diagram(sc, Path("pw_sym.scene.json"), style={})
            self.assertEqual(plan["diagram"]["edges"][0]["kind"], "connector")

    def test_04_container_x_layout_x_canvas_x_spacing(self) -> None:
        base_spec = json.loads((EXAMPLES_DIR / "pm25_method_comparison.spec.json").read_text(encoding="utf-8-sig"))
        combos = [
            ("modular-zoned", "container-dashed-frame", "canvas-slide-16x9", "spacing-academic-standard"),
            ("modular-zoned", "container-header-banner", "canvas-thesis-portrait", "spacing-compact-dense"),
            ("academic-monochrome", "container-tinted-soft", "canvas-slide-4x3", "spacing-airy-presentation"),
            ("academic-monochrome", "container-none", "canvas-compact-auto", "spacing-academic-standard"),
        ]
        for tpl, cont, cnv, spc in combos:
            sc = compile_route_spec(
                base_spec,
                template_id=tpl,
                design_resources={"container": cont, "canvas": cnv, "spacing": spc},
                measure_backend="heuristic",
            )
            validate(sc)
            if cont != "container-none":
                self.assertGreaterEqual(len(sc["panels"]), 2, msg=f"{cont} created no panels")
            if cnv == "canvas-thesis-portrait":
                self.assertGreaterEqual(sc["canvas"][1], 1120.0)
            if cnv == "canvas-slide-16x9":
                self.assertGreaterEqual(sc["canvas"][0], 1280.0)

    def test_05_color_x_annotation_and_dashed_multibend(self) -> None:
        road_spec = json.loads((EXAMPLES_DIR / "pm25_counterfactual.spec.json").read_text(encoding="utf-8-sig"))
        for col, ann in (
            ("color-classic-bw", "annot-academic-standard"),
            ("color-academic-blue", "annot-subtle-dotted-divider"),
            ("color-academic-green", "annot-no-legend-clean"),
            ("color-academic-amber-neutral", "annot-academic-standard"),
        ):
            sc = compile_route_spec(
                road_spec,
                template_id="academic-monochrome",
                design_resources={"color": col, "annotation": ann},
                measure_backend="heuristic",
            )
            plan = compile_diagram(sc, Path("pw_col_ann.scene.json"), style={})
            dashed_edges = [e for e in plan["diagram"]["edges"] if e["style"]["dash"] != "solid"]
            self.assertGreaterEqual(len(dashed_edges), 2)
            for de in dashed_edges:
                if de["kind"] == "polyline":
                    self.assertGreaterEqual(len(de["points"]), 3)

    def test_06_logical_equivalence_and_task_mode_classification(self) -> None:
        road_spec = json.loads((EXAMPLES_DIR / "pm25_counterfactual.spec.json").read_text(encoding="utf-8-sig"))
        ir = extract_logical_graph(road_spec)
        self.assertEqual(len(ir["nodes"]), 15)
        self.assertTrue(verify_logical_equivalence(road_spec, road_spec)["equivalent"])

        self.assertEqual(classify_task_mode("按原图忠实复刻这张路线图", has_reference_image=True), "reference_reconstruction")
        self.assertEqual(classify_task_mode("保持逻辑不变，换个蓝色现代风格", has_existing_spec=True), "style_redesign")
        self.assertEqual(classify_task_mode("请为我的水文洪水预报研究设计一张技术路线图"), "scientific_design")

        sugs = recommend_node_semantic_shapes(road_spec, restrained=True)
        self.assertEqual(sugs["B2_XGBoost"]["kind"], "predefined_process")
        self.assertEqual(sugs["B1a_PM25"]["kind"], "parallelogram")
        # Restrained mode: standard steps must stay box, never forced diamond
        self.assertEqual(sugs["B3L_Resample"]["kind"], "box")
        self.assertNotIn("diamond", {v["kind"] for v in sugs.values()})

    def test_07_tiered_diagnostics_overlap_and_safe_geometry_repair(self) -> None:
        from verify_diagram import classify_scene_diagnostics, suggest_safe_geometry_patch
        from scene import apply_patch

        # 1. Legitimate container & embedded icon => INFO, 0 ERROR/WARNING
        ok_scene = {
            "schema_version": "routegraph.diagram.v1",
            "canvas": [600.0, 400.0],
            "nodes": [
                {"id": "ZonePanel_1", "kind": "round_rect", "role": "container", "box": [20.0, 20.0, 300.0, 160.0]},
                {"id": "N1", "kind": "box", "box": [50.0, 60.0, 180.0, 44.0], "text": "模型输入", "padding": [30.0, 7.0, 11.0, 7.0]},
                {"id": "Icon_N1_0", "kind": "box", "icon_owner": "N1", "box": [56.0, 74.0, 16.0, 16.0]},
                {"id": "N2", "kind": "diamond", "box": [350.0, 60.0, 140.0, 64.0], "text": "精度达标?"},
            ],
            "edges": [],
            "texts": [],
            "panels": [],
        }
        diag = classify_scene_diagnostics(ok_scene)
        self.assertEqual(diag["errors"], [])
        self.assertEqual(diag["warnings"], [])
        codes = {d["code"] for d in diag["diagnostics"]}
        self.assertIn("legitimate_container_enclosure", codes)
        self.assertIn("legitimate_embedded_icon", codes)

        # 2. Illegal semantic node overlap => ERROR; undersized diamond => WARNING
        bad_scene = {
            "schema_version": "routegraph.diagram.v1",
            "canvas": [600.0, 400.0],
            "nodes": [
                {"id": "A", "kind": "box", "box": [40.0, 40.0, 140.0, 44.0], "text": "节点A"},
                {"id": "B", "kind": "box", "box": [120.0, 50.0, 140.0, 44.0], "text": "节点B"},
                {"id": "D_small", "kind": "diamond", "box": [360.0, 40.0, 90.0, 40.0], "text": "判断"},
            ],
            "edges": [],
            "texts": [],
            "panels": [],
            "meta": {"user_locked_boxes": ["A"]},
        }
        diag2 = classify_scene_diagnostics(bad_scene)
        self.assertTrue(any("Illegal node overlap" in e for e in diag2["errors"]))
        self.assertTrue(any("special_shape_undersized" == d["code"] for d in diag2["diagnostics"]))

        # 3. Safe deterministic geometry repair: fixes text overflow (respecting lock) + undersized diamond, never touches text/edges
        fake_receipt = {
            "diagram": {
                "texts": [
                    {"id": "node/A", "overflow": True},
                    {"id": "node/B", "overflow": True},
                ]
            }
        }
        rep = suggest_safe_geometry_patch(bad_scene, receipt=fake_receipt)
        self.assertTrue(rep["safe"])
        targets = {c["target"] for c in rep["changes"]}
        self.assertNotIn("A", targets)  # user-locked!
        self.assertIn("B", targets)
        self.assertIn("D_small", targets)
        patched = apply_patch(bad_scene, rep["patch"])
        b_after = {n["id"]: n for n in patched["nodes"]}["B"]
        self.assertEqual(b_after["text"], "节点B")
        self.assertGreater(b_after["box"][2], 140.0)
        d_after = {n["id"]: n for n in patched["nodes"]}["D_small"]
        self.assertGreater(d_after["box"][2], 90.0)

    def test_08_merge_node_compact_sizing(self) -> None:
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "tiers": [
                {"type": "row", "nodes": [{"id": "N1", "text": "Σ", "kind": "merge_node"}]},
                {"type": "hub", "node": {"id": "N2", "text": "汇聚输出"}},
            ],
            "connections": [{"id": "C1", "type": "direct", "source": "N1", "target": "N2"}],
        }
        sc = compile_route_spec(spec, template_id="academic-monochrome", measure_backend="heuristic")
        n = {nd["id"]: nd for nd in sc["nodes"]}["N1"]
        self.assertLessEqual(n["box"][2], 60.0)
        self.assertAlmostEqual(n["box"][2], n["box"][3], places=2)


if __name__ == "__main__":
    unittest.main()
