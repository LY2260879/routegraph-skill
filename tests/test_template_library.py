import copy
import json
import sys
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts/reconstruction"))
sys.path.insert(0, str(ROOT / "tests"))

from diagram import compile_diagram, validate
from make_diagram_cases import stress
from route_layout import compile_route_spec
from scene import compile_scene, read_json
from templates import (
    ASCII_HYPHEN,
    CM_TO_PT,
    MATH_MINUS,
    TEMPLATE_LIB_DIR,
    audit_text_dashes,
    list_templates,
    load_registry,
    load_template,
    normalize_dash_characters,
    parse_cli_overrides,
    parse_rich_text,
    resolve_template,
    verify_template_compliance,
)
from text_metrics import measure_items


class TemplateLibraryTests(unittest.TestCase):
    def setUp(self):
        self.style = read_json(ROOT / "assets/style_presets/scientific_metallic.json")
        self.examples_dir = TEMPLATE_LIB_DIR / "academic-monochrome" / "examples"

    def test_registry_lists_academic_monochrome_v1_2(self):
        reg = load_registry()
        self.assertEqual("routegraph.template-registry.v1", reg["schema_version"])
        ids = [t["id"] for t in list_templates()]
        self.assertIn("academic-monochrome", ids)
        tpl = load_template("academic-monochrome")
        self.assertEqual("implemented", tpl["status"])
        self.assertEqual("1.2.0", tpl["version"])
        self.assertTrue((TEMPLATE_LIB_DIR / "academic-monochrome" / tpl["reference"]["preview"]).is_file())

    def test_unknown_template_rejected(self):
        with self.assertRaises(ValueError):
            load_template("nonexistent-template")

    def test_academic_monochrome_v1_1_refined_defaults(self):
        resolved = resolve_template("academic-monochrome")
        cfg = resolved["config"]
        self.assertEqual("FFFFFF", cfg["canvas"]["background"])
        self.assertEqual("黑体", cfg["typography"]["east_asian_font"])
        self.assertEqual("Times New Roman", cfg["typography"]["latin_font"])
        self.assertFalse(cfg["typography"]["bold"])
        self.assertEqual("000000", cfg["typography"]["text_color"])
        self.assertEqual("000000", cfg["typography"]["muted_color"])
        self.assertTrue(cfg["typography"]["dash_convention"]["forbid_en_em_dash"])
        self.assertEqual("U+002D", cfg["typography"]["dash_convention"]["range_and_compound_unicode"])
        self.assertEqual("U+2212", cfg["typography"]["dash_convention"]["math_minus_unicode"])

        # Unified 1.5 pt borders (regular & core) + title_bold emphasis + 0.4/0.25 cm padding
        self.assertEqual("FFFFFF", cfg["node"]["fill"])
        self.assertEqual("000000", cfg["node"]["stroke"])
        self.assertEqual(1.5, cfg["node"]["stroke_width"])
        self.assertEqual(1.5, cfg["node"]["highlight_stroke_width"])
        self.assertEqual("title_bold", cfg["node"]["emphasis_mode"])
        self.assertEqual([0.4, 0.25, 0.4, 0.25], cfg["node"]["padding_cm"])
        self.assertAlmostEqual(0.4 * CM_TO_PT, cfg["node"]["padding"][0], places=1)
        self.assertAlmostEqual(0.25 * CM_TO_PT, cfg["node"]["padding"][1], places=1)
        self.assertFalse(cfg["node"]["shadow"])

        # Unified 1.5 pt solid/dashed/bus arrows + 0.75 pt divider
        for edge_kind in ("solid", "dashed"):
            ec = cfg["edge"][edge_kind]
            self.assertEqual("000000", ec["color"])
            self.assertEqual(1.5, ec["width"])
            self.assertEqual(0.0, ec["transparency"])
            self.assertEqual("none", ec["begin"])
            self.assertEqual("stealth", ec["end"])
            self.assertEqual("lg", ec["end_width"])
            self.assertEqual("lg", ec["end_length"])
        self.assertEqual(1.5, cfg["edge"]["bus"]["width"])
        self.assertEqual(0.75, cfg["edge"]["divider"]["width"])
        self.assertEqual("dash", cfg["edge"]["divider"]["dash"])
        self.assertEqual("none", cfg["edge"]["divider"]["end"])
        self.assertEqual("content_driven", cfg["sizing"]["mode"])

    def test_short_text_adaptive_box(self):
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "tiers": [
                {"id": "t1", "type": "row", "nodes": [{"id": "n1", "text": "输入"}, {"id": "n2", "text": "输出"}]},
            ],
            "connections": [
                {"id": "e1", "type": "direct", "source": "n1", "target": "n2", "source_port": "right", "target_port": "left"}
            ],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, measure_backend="heuristic")
        self.assertEqual([], validate(scene))
        n1 = next(n for n in scene["nodes"] if n["id"] == "n1")
        # Short text stays compact (close to min_width 110 pt), NOT stretched to 400+ pt
        self.assertLessEqual(n1["box"][2], 140.0)
        self.assertLess(scene["canvas"][0], 400.0)

    def test_long_and_multiline_adaptive_box(self):
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "tiers": [
                {
                    "id": "t1",
                    "type": "hub",
                    "node": {
                        "id": "long1",
                        "paragraphs": [
                            {"text": "逐小时反事实背景 TreeSHAP 归因计算"},
                            {"text": "*C*_{pred}(*t*) − *C*_{CF,mean}(*t*) = Σ*φ*_{*j*}(*t*)"},
                            {"text": "2021-2025 年 10-12 月滑窗（*L* = 120 h，*S* = 24 h，*N* = 440）"},
                        ],
                    },
                },
                {"id": "t2", "type": "hub", "node": {"id": "short1", "text": "汇总输出"}},
            ],
            "connections": [{"id": "e1", "type": "direct", "source": "long1", "target": "short1"}],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, measure_backend="heuristic")
        self.assertEqual([], validate(scene))
        long_box = next(n for n in scene["nodes"] if n["id"] == "long1")["box"]
        short_box = next(n for n in scene["nodes"] if n["id"] == "short1")["box"]
        self.assertGreater(long_box[2], short_box[2] + 150.0)
        self.assertGreater(long_box[3], short_box[3] + 25.0)

    def test_mixed_script_formula_measurement(self):
        plain, rich = parse_rich_text(
            "PM_{2.5} 与 O_{*x*} 及 SO_{4}^{2−} (10^{−3} S·cm^{−1})\nPre-pollution 2021-2025",
            font_size=18,
            subtitle_font_size=14,
            latin_font="Times New Roman",
            east_asian_font="黑体",
        )
        m = measure_items(
            [{"id": "f1", "text": plain, "rich_text": rich, "font_size": 18, "font_latin": "Times New Roman", "font_east_asian": "黑体"}],
            backend="heuristic",
        )["f1"]
        self.assertGreater(m["text_width_pt"], 180.0)
        self.assertGreater(m["text_height_pt"], 36.0)
        self.assertEqual(2, len(m["paragraph_widths_pt"]))

    def test_dual_column_comparison_coordination_and_alignment(self):
        spec = read_json(self.examples_dir / "pm25_method_comparison.spec.json")
        scene = compile_route_spec(spec, measure_backend="heuristic")
        warnings = validate(scene)
        self.assertEqual([], warnings, f"Unexpected warnings: {warnings}")
        by_id = {n["id"]: n for n in scene["nodes"]}
        # Left & right columns are coordinated to equal compact widths (~390-440 pt, far smaller than legacy 620 pt)
        self.assertAlmostEqual(by_id["L1_MeteoExtract"]["box"][2], by_id["R1_ProxyEnv"]["box"][2], places=2)
        self.assertLess(by_id["L1_MeteoExtract"]["box"][2], 470.0)
        # All 6 corresponding left/right rows align horizontally in Y and height
        pairs = [
            ("L1_MeteoExtract", "R1_ProxyEnv"),
            ("L2_MLModel", "R2_XGBoost"),
            ("L3_ActualInput", "R3_CFBuild"),
            ("L4_SHAP", "R4_CFSHAP"),
            ("L5_StageDiff", "R5_CFDiff"),
            ("L6_Decomp", "R6_Decomp"),
        ]
        for lid, rid in pairs:
            self.assertAlmostEqual(by_id[lid]["box"][1], by_id[rid]["box"][1], places=2)
            self.assertAlmostEqual(by_id[lid]["box"][3], by_id[rid]["box"][3], places=2)
        # Center divider uses 0.75 pt dashed style
        div_edge = next(e for e in scene["edges"] if e["id"].startswith("Divider_"))
        self.assertEqual("divider", div_edge["style_key"])
        self.assertEqual(0.75, scene["edge_styles"]["divider"]["width"])

    def test_asymmetric_multicolumn_independent_widths(self):
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "tiers": [
                {"id": "h1", "type": "hub", "node": {"id": "hub", "text": "核心模型"}},
                {
                    "id": "cols",
                    "type": "columns",
                    "columns": [
                        {"id": "narrow", "nodes": [{"id": "c1", "text": "短模块"}]},
                        {"id": "wide", "nodes": [{"id": "c2", "text": "超长说明文本的独立列模块宽度验证测试"}, {"id": "c3", "text": "次级节点"}]},
                        {"id": "mid", "nodes": [{"id": "c4", "text": "中等长度节点模块"}]},
                    ],
                },
            ],
            "connections": [{"id": "s1", "type": "bus_split", "source": "hub", "targets": ["c1", "c2", "c4"]}],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, measure_backend="heuristic")
        self.assertEqual([], validate(scene))
        by_id = {n["id"]: n for n in scene["nodes"]}
        # Narrow column must NOT be forced to stretch to the wide column's width
        self.assertLess(by_id["c1"]["box"][2] + 100.0, by_id["c2"]["box"][2])
        self.assertLess(by_id["c1"]["box"][2], by_id["c4"]["box"][2])

    def test_core_module_border_consistency_and_title_bold(self):
        spec = read_json(self.examples_dir / "pm25_method_comparison.spec.json")
        scene = compile_route_spec(spec, measure_backend="heuristic")
        by_id = {n["id"]: n for n in scene["nodes"]}
        # Core highlighted modules MUST have identical 1.5 pt border width as regular modules
        self.assertEqual(1.5, by_id["L3_ActualInput"]["stroke_width"])
        self.assertEqual(1.5, by_id["R3_CFBuild"]["stroke_width"])
        self.assertEqual(1.5, by_id["R4_CFSHAP"]["stroke_width"])
        # Core highlighted modules emphasize via bold title paragraph only
        self.assertTrue(by_id["R3_CFBuild"]["rich_text"][0]["bold"])
        self.assertFalse(by_id["R3_CFBuild"]["rich_text"][1]["bold"])
        self.assertFalse(by_id["L3_ActualInput"]["rich_text"][0]["bold"])

    def test_ascii_hyphen_vs_math_minus_unicode_rules(self):
        # Context-aware normalization converts en/em-dash in ranges & compounds to ASCII '-' while preserving U+2212 math minus
        raw = "2021–2025 年 10—12 月，P05–P95，20%–30%，Pre–pollution，Counterfactual–background；差值 −23.13 μg/m³，PM_{2.5,Obs} − PM_{2.5,MN}"
        norm = normalize_dash_characters(raw, enforce_ascii_hyphen=True)
        self.assertIn("2021-2025", norm)
        self.assertIn("10-12", norm)
        self.assertIn("P05-P95", norm)
        self.assertIn("20%-30%", norm)
        self.assertIn("Pre-pollution", norm)
        self.assertIn("Counterfactual-background", norm)
        self.assertIn(f"{MATH_MINUS}23.13", norm)
        self.assertIn(f"PM_{{2.5,Obs}} {MATH_MINUS} PM_{{2.5,MN}}", norm)
        audit = audit_text_dashes(norm, forbid_en_em_dash=True)
        self.assertEqual([], audit["violations"])
        self.assertEqual(6, len(audit["ascii_hyphens"]))
        self.assertEqual(2, len(audit["math_minuses"]))

        # Audit detects forbidden U+2013 / U+2014 when present
        bad_audit = audit_text_dashes("2021\u20132025 和 10\u201412 月", forbid_en_em_dash=True)
        self.assertEqual(2, len(bad_audit["violations"]))
        self.assertEqual("U+2013", bad_audit["violations"][0]["unicode"])
        self.assertEqual("U+2014", bad_audit["violations"][1]["unicode"])

    def test_custom_box_width_line_weight_and_padding_overrides(self):
        ov = parse_cli_overrides([
            "node.stroke_width=2.25",
            "node.padding_cm=[0.6,0.3,0.6,0.3]",
            "edge.solid.width=1.75",
            "edge.dashed.width=1.25",
            "edge.divider.width=1.0",
            "edge.dashed.end=triangle",
            "edge.dashed.end_width=med",
            "edge.dashed.end_length=med",
        ])
        resolved = resolve_template("academic-monochrome", overrides=ov)
        cfg = resolved["config"]
        self.assertEqual(2.25, cfg["node"]["stroke_width"])
        self.assertEqual(2.25, cfg["node"]["highlight_stroke_width"])
        self.assertAlmostEqual(0.6 * CM_TO_PT, cfg["node"]["padding"][0], places=1)
        self.assertAlmostEqual(0.3 * CM_TO_PT, cfg["node"]["padding"][1], places=1)
        self.assertEqual(1.75, cfg["edge"]["solid"]["width"])
        self.assertEqual(1.75, cfg["edge"]["bus"]["width"])
        self.assertEqual(1.25, cfg["edge"]["dashed"]["width"])
        self.assertEqual(1.0, cfg["edge"]["divider"]["width"])
        self.assertEqual("triangle", cfg["edge"]["dashed"]["end"])

        # Explicit per-node width & stroke_width override still honored
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "tiers": [{"id": "t1", "type": "row", "nodes": [{"id": "n1", "text": "自定义", "width": 320, "stroke_width": 2.5}]}],
            "connections": [],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, overrides=ov, measure_backend="heuristic")
        n1 = scene["nodes"][0]
        self.assertEqual(320.0, n1["box"][2])
        self.assertEqual(2.5, n1["stroke_width"])
        self.assertTrue(n1["explicit_stroke_width"])

    def test_invalid_override_rejected(self):
        with self.assertRaises(ValueError):
            resolve_template("academic-monochrome", overrides={"node": {"stroke_width": -1}})
        with self.assertRaises(ValueError):
            resolve_template("academic-monochrome", overrides={"edge": {"solid": {"end_width": "xxl"}}})
        with self.assertRaises(ValueError):
            resolve_template("academic-monochrome", overrides={"sizing": {"min_width": 500, "max_width": 300}})

    def test_pm25_roadmap_and_cross_domain_and_materials_examples_clean(self):
        for fname in (
            "pm25_counterfactual.spec.json",
            "pm25_method_comparison.spec.json",
            "biomedical_drug_discovery.spec.json",
            "asymmetric_materials.spec.json",
        ):
            spec = read_json(self.examples_dir / fname)
            scene = compile_route_spec(spec, measure_backend="heuristic")
            warnings = validate(scene)
            self.assertEqual([], warnings, f"{fname} had warnings: {warnings}")
            plan = compile_scene(scene, ROOT, self.style)
            self.assertEqual("academic-monochrome", plan["template_id"])
            if fname == "biomedical_drug_discovery.spec.json":
                serialized = json.dumps(scene, ensure_ascii=False)
                for forbidden in ("PM2.5", "XGBoost", "TreeSHAP"):
                    self.assertNotIn(forbidden, serialized)

    def test_legacy_canvas_fill_mode_and_backward_compatibility_without_template(self):
        # 1. Legacy canvas_fill mode still works when explicitly selected
        spec = read_json(self.examples_dir / "pm25_counterfactual.spec.json")
        scene_fill = compile_route_spec(spec, overrides={"sizing": {"mode": "canvas_fill"}}, measure_backend="heuristic")
        self.assertEqual([], validate(scene_fill))
        self.assertEqual([1280.0, 720.0], scene_fill["canvas"])

        # 2. Legacy diagram without template remains completely untouched
        legacy = stress()
        plan = compile_scene(legacy, ROOT, self.style)
        self.assertNotIn("template_id", plan)
        self.assertNotIn("template_resolved", plan)
        self.assertEqual("Arial", plan["font"])
        self.assertEqual("triangle", plan["diagram"]["edges"][1]["style"]["end"])
        self.assertNotIn("end_width", plan["diagram"]["edges"][1]["style"])

    def test_ooxml_compliance_catches_border_mismatch_and_forbidden_endash(self):
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "overrides": {"typography": {"dash_convention": {"auto_normalize_ranges": False}}},
            "tiers": [
                {"id": "t1", "type": "row", "nodes": [{"id": "n1", "text": "2021\u20132025 PM_{2.5}"}, {"id": "n2", "text": "输出"}]},
            ],
            "connections": [
                {"id": "e1", "type": "direct", "source": "n1", "target": "n2", "source_port": "right", "target_port": "left"}
            ],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, measure_backend="heuristic")
        plan = compile_diagram(scene, ROOT, self.style)
        bad_xml = """
        <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:cSld>
            <p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:bgPr></p:bg>
            <p:spTree>
              <p:sp>
                <p:nvSpPr><p:cNvPr id="2" name="node/n1"/></p:nvSpPr>
                <p:spPr>
                  <a:prstGeom prst="rect"/>
                  <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
                  <a:ln w="47625"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
                </p:spPr>
                <p:txBody><a:p><a:r><a:rPr><a:latin typeface="Times New Roman"/><a:ea typeface="黑体"/></a:rPr><a:t>2021\u20132025 PM2.5</a:t></a:r></a:p></p:txBody>
              </p:sp>
              <p:cxnSp>
                <p:nvCxnSpPr><p:cNvPr id="3" name="edge/e1"/></p:nvCxnSpPr>
                <p:spPr>
                  <a:ln w="12700">
                    <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
                    <a:headEnd type="none"/>
                    <a:tailEnd type="stealth" w="lg" len="lg"/>
                  </a:ln>
                </p:spPr>
              </p:cxnSp>
            </p:spTree>
          </p:cSld>
        </p:sld>
        """
        root = ET.fromstring(bad_xml)
        shapes = {}
        for sh in root.find("p:cSld/p:spTree", {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}):
            nv = sh.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
            if nv is not None:
                shapes[nv.get("name")] = sh
        fake_receipt = {"diagram": {"nodes": [{"id": "n1", "line_weight": 3.75}]}}
        report = verify_template_compliance(scene, plan, fake_receipt, root, shapes)
        self.assertEqual("fail", report["status"])
        joined = "\n".join(report["errors"])
        self.assertIn("border width 3.75pt != expected 1.50pt", joined)
        self.assertIn("COM Line.Weight 3.75pt != expected 1.50pt", joined)
        self.assertIn("U+2013", joined)

    def test_pass_through_vertical_arrow_unbroken_in_bus_merge_and_split(self):
        # 1. 3-to-1 merge in PM2.5 roadmap: B1b_MN -> B2_XGBoost is ONE unbroken bound straight connector
        pm25 = compile_route_spec(read_json(self.examples_dir / "pm25_counterfactual.spec.json"), measure_backend="heuristic")
        self.assertEqual([], validate(pm25))
        e_map = {e["id"]: e for e in pm25["edges"]}
        self.assertIn("A01_Inputs_to_Model-pass", e_map)
        pass_e = e_map["A01_Inputs_to_Model-pass"]
        self.assertEqual("connector", pass_e["kind"])
        self.assertEqual({"node": "B1b_MN", "port": "bottom"}, pass_e["source"])
        self.assertEqual({"node": "B2_XGBoost", "port": "top"}, pass_e["target"])
        self.assertEqual("solid", pass_e["style_key"])
        # Side sources use ONE continuous U-collector polyline (no junction splitting the vertical arrow)
        self.assertIn("A01_Inputs_to_Model-collector", e_map)
        self.assertEqual("polyline", e_map["A01_Inputs_to_Model-collector"]["kind"])
        self.assertTrue(any(c.get("pass_through") == "A01_Inputs_to_Model-pass" for c in pm25["crossings"]))

        # 2. 1-to-3 split in biomedical roadmap: H2_Prioritize -> O2_Cell is ONE unbroken bound straight connector
        bio = compile_route_spec(read_json(self.examples_dir / "biomedical_drug_discovery.spec.json"), measure_backend="heuristic")
        self.assertEqual([], validate(bio))
        bio_edges = {e["id"]: e for e in bio["edges"]}
        self.assertEqual({"node": "H2_Prioritize", "port": "bottom"}, bio_edges["C10_Split-pass"]["source"])
        self.assertEqual({"node": "O2_Cell", "port": "top"}, bio_edges["C10_Split-pass"]["target"])
        self.assertEqual("connector", bio_edges["C10_Split-pass"]["kind"])

        # 3. 1-to-5 split in asymmetric materials: H2_Pareto -> F3 is ONE unbroken bound straight connector
        mat = compile_route_spec(read_json(self.examples_dir / "asymmetric_materials.spec.json"), measure_backend="heuristic")
        self.assertEqual([], validate(mat))
        mat_edges = {e["id"]: e for e in mat["edges"]}
        self.assertEqual({"node": "H2_Pareto", "port": "bottom"}, mat_edges["E09_Split5-pass"]["source"])
        self.assertEqual({"node": "F3", "port": "top"}, mat_edges["E09_Split5-pass"]["target"])
        self.assertEqual("connector", mat_edges["E09_Split5-pass"]["kind"])

    def test_bent_direct_arrow_prefers_native_elbow_connector(self):
        spec = {
            "schema_version": "routegraph.route-spec.v1",
            "template": "academic-monochrome",
            "tiers": [
                {"id": "t1", "type": "row", "nodes": [{"id": "a", "text": "模块 A"}, {"id": "b", "text": "模块 B"}]},
                {"id": "t2", "type": "row", "nodes": [{"id": "c", "text": "模块 C"}, {"id": "d", "text": "模块 D"}]},
            ],
            "connections": [
                {"id": "elbow_e", "type": "direct", "source": "a", "target": "d", "source_port": "bottom", "target_port": "top"},
                {"id": "straight_e", "type": "direct", "source": "a", "target": "c"},
            ],
            "legend": {"enabled": False},
        }
        scene = compile_route_spec(spec, measure_backend="heuristic")
        self.assertEqual([], validate(scene))
        e_elbow = next(e for e in scene["edges"] if e["id"] == "elbow_e")
        e_straight = next(e for e in scene["edges"] if e["id"] == "straight_e")
        self.assertEqual("connector", e_elbow["kind"])
        self.assertEqual("elbow", e_elbow.get("connector_type"))
        self.assertEqual("connector", e_straight["kind"])
        self.assertNotEqual("elbow", e_straight.get("connector_type"))

    def test_split_straight_arrow_detected_and_rejected_by_template(self):
        bad_scene = {
            "schema_version": "routegraph.diagram.v1",
            "template": "academic-monochrome",
            "canvas": [400, 300],
            "nodes": [
                {"id": "top_box", "box": [120, 20, 160, 50], "text": "上方框"},
                {"id": "mid_j", "kind": "junction", "box": [199.5, 120, 1, 1]},
                {"id": "bot_box", "box": [120, 180, 160, 50], "text": "下方框"},
            ],
            "edges": [
                {"id": "upper_half", "kind": "connector", "source": {"node": "top_box", "port": "bottom"}, "target": {"node": "mid_j", "port": "top"}, "style_key": "bus"},
                {"id": "lower_half", "kind": "connector", "source": {"node": "mid_j", "port": "bottom"}, "target": {"node": "bot_box", "port": "top"}, "style_key": "solid"},
            ],
        }
        plan = compile_diagram(bad_scene, ROOT, self.style)
        self.assertTrue(any(w.startswith("Split straight arrow") for w in plan["warnings"]), plan["warnings"])
        empty_root = ET.fromstring(
            '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:bgPr></p:bg><p:spTree/></p:cSld></p:sld>'
        )
        rep = verify_template_compliance(bad_scene, plan, {}, empty_root, {})
        self.assertEqual("fail", rep["status"])
        self.assertTrue(any("Split straight arrow" in err for err in rep["errors"]))


if __name__ == "__main__":
    unittest.main()
