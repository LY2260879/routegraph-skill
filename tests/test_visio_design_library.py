"""Comprehensive unit tests for the 12 Design Resource Libraries, Base Design Tokens,
7 Composable Visual Style Presets, 7 Layout Templates, Single-Resource Isolation, and AI Design Advisor.
"""
from __future__ import annotations

import copy
import json
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "scripts" / "reconstruction"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from design_advisor import SEMANTIC_RELATIONS, analyze_route_spec, analyze_text_prompt, recommend_designs
from design_library import (
    RESOURCE_LIBRARY_KEYS,
    compose_design_resources,
    load_design_tokens,
    load_library_registry,
    load_style_presets,
    validate_all_libraries,
)
from diagram import compile_diagram, validate
from route_layout import compile_route_spec
from templates import list_templates, resolve_template
from visual_styles import list_visual_styles, load_visual_style

EXAMPLES_DIR = REPO_ROOT / "assets" / "template_library" / "academic-monochrome" / "examples"


class VisioDesignLibraryTests(unittest.TestCase):
    def test_base_design_tokens_match_verified_v12_defaults(self) -> None:
        tokens = load_design_tokens()["tokens"]
        self.assertEqual(tokens["typography"]["east_asian_font"], "黑体")
        self.assertEqual(tokens["typography"]["latin_font"], "Times New Roman")
        self.assertEqual(tokens["box"]["stroke_width_pt"], 1.5)
        self.assertEqual(tokens["box"]["highlight_stroke_width_pt"], 1.5)
        self.assertEqual(tokens["box"]["padding_cm"], [0.4, 0.25, 0.4, 0.25])
        self.assertEqual(tokens["arrow"]["line_width_pt"], 1.5)
        self.assertEqual(tokens["arrow"]["head_style"], "stealth")
        self.assertEqual(tokens["arrow"]["head_width"], "lg")
        self.assertEqual(tokens["arrow"]["head_length"], "lg")
        self.assertEqual(tokens["divider"]["width_pt"], 0.75)
        self.assertEqual(tokens["divider"]["dash"], "dash")
        self.assertEqual(tokens["sizing"]["mode"], "content_driven")

    def test_all_12_resource_libraries_and_7_presets_validate(self) -> None:
        reg = load_library_registry()
        lib_ids = [lib["id"] for lib in reg["libraries"]]
        self.assertEqual(tuple(lib_ids), RESOURCE_LIBRARY_KEYS)
        summary = validate_all_libraries()
        self.assertEqual(len(summary["libraries"]), 12)
        self.assertGreaterEqual(len(summary["presets"]), 7)
        # Every composable visual style preset must inherit verified 1.5 pt box & arrow width by default
        for preset in load_style_presets():
            composed = compose_design_resources(preset_id=preset["id"])
            cfg = composed["config_patch"]
            self.assertEqual(cfg["node"]["stroke_width"], 1.5, msg=preset["id"])
            self.assertEqual(cfg["edge"]["solid"]["width"], 1.5, msg=preset["id"])
            self.assertEqual(cfg["edge"]["divider"]["width"], 0.75, msg=preset["id"])
            self.assertEqual(cfg["typography"]["east_asian_font"], "黑体", msg=preset["id"])
            self.assertEqual(cfg["typography"]["latin_font"], "Times New Roman", msg=preset["id"])

    def test_visual_style_facade_matches_design_library(self) -> None:
        styles = list_visual_styles()
        ids = {s["id"] for s in styles}
        for expected in (
            "classic-monochrome",
            "modern-monochrome",
            "grayscale-hierarchy",
            "minimal-outline",
            "visio-modular",
            "academic-blue-accent",
            "academic-green-accent",
        ):
            self.assertIn(expected, ids)
            loaded = load_visual_style(expected)
            self.assertEqual(loaded["id"], expected)
            self.assertIn("resources", loaded)

    def test_all_7_layout_templates_registered_and_resolvable(self) -> None:
        tpls = {t["id"] for t in list_templates()}
        expected = {
            "academic-monochrome",
            "modular-zoned",
            "horizontal-chevron",
            "research-swimlane",
            "iterative-feedback",
            "hierarchical-tree",
            "input-process-output",
        }
        self.assertTrue(expected.issubset(tpls))
        for tid in expected:
            res = resolve_template(tid)
            self.assertEqual(res["id"], tid)

    def test_single_resource_isolation_invariance_on_pm25_comparison(self) -> None:
        spec = json.loads((EXAMPLES_DIR / "pm25_method_comparison.spec.json").read_text(encoding="utf-8-sig"))
        base = compile_route_spec(spec, template_id="academic-monochrome", measure_backend="heuristic")
        base_boxes = {n["id"]: n["box"] for n in base["nodes"] if n.get("kind") != "junction"}
        base_texts = {n["id"]: n["text"] for n in base["nodes"] if n.get("text")}

        # 1. Color-only swap preserves boxes, sharp rect shape, 1.5 pt widths, stealth arrow
        sc_color = compile_route_spec(spec, template_id="academic-monochrome", design_resources={"color": "color-academic-blue"}, measure_backend="heuristic")
        self.assertEqual({n["id"]: n["box"] for n in sc_color["nodes"] if n.get("kind") != "junction"}, base_boxes)
        self.assertEqual({n["kind"] for n in sc_color["nodes"] if n.get("kind") != "junction"}, {"box"})
        self.assertEqual(sc_color["edge_styles"]["solid"]["color"], "2B4C7E")
        self.assertEqual(sc_color["edge_styles"]["solid"]["width"], 1.5)
        self.assertEqual(sc_color["edge_styles"]["solid"]["end"], "stealth")

        # 2. Arrow-only swap preserves boxes, sharp rect, pure black color, 1.5 pt width
        sc_arrow = compile_route_spec(spec, template_id="academic-monochrome", design_resources={"arrow": "arrow-open-15pt"}, measure_backend="heuristic")
        self.assertEqual({n["id"]: n["box"] for n in sc_arrow["nodes"] if n.get("kind") != "junction"}, base_boxes)
        self.assertEqual(sc_arrow["edge_styles"]["solid"]["end"], "open")
        self.assertEqual(sc_arrow["edge_styles"]["solid"]["color"], "000000")
        self.assertEqual(sc_arrow["edge_styles"]["solid"]["width"], 1.5)

        # 3. Shape-only swap keeps pure black/white colors and stealth arrow
        sc_shape = compile_route_spec(spec, template_id="academic-monochrome", design_resources={"shape": "shape-rounded-subtle"}, measure_backend="heuristic")
        self.assertEqual({n["kind"] for n in sc_shape["nodes"] if not n.get("decorative") and n.get("kind") != "junction"}, {"round_rect"})
        self.assertEqual(sc_shape["edge_styles"]["solid"]["color"], "000000")
        self.assertEqual(sc_shape["edge_styles"]["solid"]["end"], "stealth")

        # 4. Marker-only swap adds decorative badges without changing sharp box or color
        sc_marker = compile_route_spec(spec, template_id="academic-monochrome", design_resources={"marker": "marker-badge-01"}, measure_backend="heuristic")
        badges = [n for n in sc_marker["nodes"] if n["id"].endswith("__badge")]
        self.assertEqual(len(badges), 12)
        self.assertEqual({n["kind"] for n in sc_marker["nodes"] if not n.get("decorative") and n.get("kind") != "junction"}, {"box"})

        # All preserve exact scientific text
        for sc in (sc_color, sc_arrow, sc_shape, sc_marker):
            self.assertEqual({n["id"]: n["text"] for n in sc["nodes"] if n.get("text") and not n.get("decorative")}, base_texts)
            validate(sc)

    def test_new_layout_modes_compile_cleanly(self) -> None:
        # horizontal-chevron
        chev_spec = {
            "schema_version": "routegraph.route-spec.v1",
            "title": "Test Chevron",
            "show_title": True,
            "legend": {"enabled": False},
            "stages": [
                {"id": "s1", "title": "Stage 1", "nodes": [{"id": "n1", "text": "Step A"}]},
                {"id": "s2", "title": "Stage 2", "nodes": [{"id": "n2", "text": "Step B"}]},
            ],
            "connections": [],
        }
        sc_chev = compile_route_spec(chev_spec, template_id="horizontal-chevron", measure_backend="heuristic")
        self.assertIn("pentagon", {n["kind"] for n in sc_chev["nodes"]})
        self.assertIn("chevron", {n["kind"] for n in sc_chev["nodes"]})
        validate(sc_chev)

        # swimlane
        lane_spec = {
            "schema_version": "routegraph.route-spec.v1",
            "title": "Test Swimlane",
            "show_title": True,
            "legend": {"enabled": False},
            "lanes": [
                {"id": "l1", "title": "Lane A", "nodes": [{"id": "a1", "col": 0, "text": "Task A"}]},
                {"id": "l2", "title": "Lane B", "nodes": [{"id": "b1", "col": 1, "text": "Task B"}]},
            ],
            "connections": [{"id": "e1", "type": "direct", "source": "a1", "target": "b1"}],
        }
        sc_lane = compile_route_spec(lane_spec, template_id="research-swimlane", measure_backend="heuristic")
        self.assertGreaterEqual(len(sc_lane["panels"]), 4)
        validate(sc_lane)

        # ipo_three_column
        ipo_spec = {
            "schema_version": "routegraph.route-spec.v1",
            "title": "Test IPO",
            "show_title": True,
            "legend": {"enabled": False},
            "columns": [
                {"id": "in", "title": "Input", "nodes": [{"id": "i1", "text": "Data"}]},
                {"id": "pr", "title": "Process", "nodes": [{"id": "p1", "text": "Model"}]},
                {"id": "ou", "title": "Output", "nodes": [{"id": "o1", "text": "Result"}]},
            ],
            "connections": [],
        }
        sc_ipo = compile_route_spec(ipo_spec, template_id="input-process-output", measure_backend="heuristic")
        self.assertIn("block_arrow", {n["kind"] for n in sc_ipo["nodes"]})
        validate(sc_ipo)

        # iterative-feedback with diamond decision gate
        fb_spec = {
            "schema_version": "routegraph.route-spec.v1",
            "title": "Test Feedback",
            "show_title": True,
            "legend": {"enabled": False},
            "tiers": [
                {"id": "t1", "type": "hub", "node": {"id": "f1", "text": "Train"}},
                {"id": "t2", "type": "hub", "node": {"id": "f2", "role": "decision", "text": "OK?"}},
                {"id": "t3", "type": "hub", "role": "output", "node": {"id": "f3", "text": "Done"}},
            ],
            "connections": [
                {"id": "e1", "type": "direct", "source": "f1", "target": "f2"},
                {"id": "e2", "type": "direct", "source": "f2", "target": "f3"},
                {"id": "e3", "type": "feedback", "source": "f2", "target": "f1", "label": "Retry"},
            ],
        }
        sc_fb = compile_route_spec(fb_spec, template_id="iterative-feedback", measure_backend="heuristic")
        self.assertIn("diamond", {n["kind"] for n in sc_fb["nodes"]})
        self.assertIn("pill", {n["kind"] for n in sc_fb["nodes"]})
        plan_fb = compile_diagram(sc_fb, Path("test_fb.scene.json"), style={})
        self.assertEqual(plan_fb["template_id"], "iterative-feedback")

    def test_ai_design_advisor_recognizes_relations_and_proposes_diverse_schemes(self) -> None:
        comp_spec = json.loads((EXAMPLES_DIR / "pm25_method_comparison.spec.json").read_text(encoding="utf-8-sig"))
        road_spec = json.loads((EXAMPLES_DIR / "pm25_counterfactual.spec.json").read_text(encoding="utf-8-sig"))

        a_comp = analyze_route_spec(comp_spec)
        self.assertIn("comparison", a_comp["relations"])
        self.assertIn("parallel", a_comp["relations"])
        self.assertIn("data_sharing", a_comp["relations"])

        a_road = analyze_route_spec(road_spec)
        self.assertIn("convergence", a_road["relations"])
        self.assertIn("model_sharing", a_road["relations"])

        a_txt = analyze_text_prompt("构建多源数据融合与层级分解框架，并引入模型验证反馈闭环与双路径方法对比")
        for expected_rel in ("convergence", "hierarchy", "feedback", "comparison"):
            self.assertIn(expected_rel, a_txt["relations"])
        self.assertEqual(len(SEMANTIC_RELATIONS), 11)

        recs = recommend_designs(a_comp, scenario="presentation", color_preference="blue", max_schemes=5)
        self.assertEqual(len(recs), 5)
        self.assertEqual(len({r["visual_style_id"] for r in recs}), 5)
        self.assertEqual(recs[0]["visual_style_id"], "academic-blue-accent")

        recs_journal = recommend_designs(a_comp, scenario="journal", color_preference="monochrome", max_schemes=5)
        self.assertEqual(recs_journal[0]["visual_style_id"], "classic-monochrome")
        self.assertTrue(all("accent" not in r["visual_style_id"] for r in recs_journal))


if __name__ == "__main__":
    unittest.main()
