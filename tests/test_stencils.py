"""Component, connector and pattern regressions without a desktop dependency."""
import copy
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts/reconstruction"))
from stencils import NATIVE, PATTERNS, catalog, expand_stencils
from build_stencil_atlas import FAMILIES, NOTES, sampler
from diagram import compile_diagram, port, validate, CONNECTABLE_NODE_KINDS
from route_layout import compile_route_spec
from verify_diagram import classify_scene_diagnostics


def load(key):
    return json.loads((PATTERNS / (key + ".spec.json")).read_text(encoding="utf8"))


class StencilTests(unittest.TestCase):
    def test_catalog_and_sampler(self):
        keys = [k for *_, entries in FAMILIES for k, _ in entries]
        self.assertCountEqual(catalog(), keys)
        self.assertEqual(len(keys), 36)
        for index in range(1, 5):
            scene = sampler(index, "heuristic")
            self.assertFalse(validate(scene))
            self.assertFalse(classify_scene_diagnostics(scene)["errors"])

    def test_native_mapping(self):
        script = (ROOT / "scripts/render_diagram.ps1").read_text(encoding="utf-8-sig")
        self.assertEqual(len(NATIVE), 16)
        for kind, item in NATIVE.items():
            self.assertIn(kind, CONNECTABLE_NODE_KINDS)
            self.assertIn(kind + " {" + str(item["ppt_shape_type"]["id"]) + "}", script)
            sites = item["connection_sites"]
            self.assertEqual(set(sites), {"top","left","bottom","right"})
            self.assertEqual(len(set(sites.values())), 4)
            for side in sites:
                p = port(dict(kind=kind,box=[20,10,180,72]), side)
                self.assertEqual(p["site"], sites[side])

    def test_sloping_and_asymmetric_ports(self):
        for k,side,xy,num in [
            ("manual_input","top",[100,6],1), ("manual_operation","left",[20,30],2),
            ("offline_storage","right",[150,30],1), ("magnetic_disk","top",[100,0],2),
            ("direct_storage","right",[200,30],5), ("punched_tape","bottom",[100,54],3)
        ]:
            p=port(dict(kind=k,box=[0,0,200,60]),side)
            self.assertEqual(p["point"], xy)
            self.assertEqual(p["site"], num)

    def test_expansion(self):
        node={"id":"n","text":"我的模型","stencil":"sci.model","stroke":"993300"}
        spec={"tiers":[{"node":node},{"columns":[{"nodes":[node]}]}],
              "stages":[{"nodes":[node]}],"lanes":[{"nodes":[node]}],"columns":[{"nodes":[node]}]}
        new=expand_stencils(spec)
        self.assertNotIn("icon",node)
        for n in [new["tiers"][0]["node"],new["tiers"][1]["columns"][0]["nodes"][0],
                  *[new[k][0]["nodes"][0] for k in ("lanes","stages","columns")]]:
            self.assertEqual(n["icon"]["id"], "icon-vector-model")
            self.assertEqual(n["stroke"], "993300")
            self.assertEqual(n["text"],node["text"])

    def test_invalid_inputs(self):
        for bad in ({"stencil":"typo"},{"kind":"diamond"},{"cell":[1,0]},{"cell":[-1,0]}):
            spec=load("feedback")
            spec["tiers"][0]["nodes"][0].update(bad)
            with self.assertRaises(ValueError):
                compile_route_spec(spec,measure_backend="heuristic")

    def test_patterns_preserve_bindings(self):
        self.assertCountEqual(NOTES,[p.name.split(".")[0] for p in PATTERNS.glob("*.spec.json")])
        for key in NOTES:
            spec=load(key)
            original=copy.deepcopy(spec)
            for style in ("classic-monochrome","academic-blue-accent","academic-green-accent"):
                scene=compile_route_spec(spec,visual_style_id=style,measure_backend="heuristic")
                plan=compile_diagram(scene,Path("test.scene.json"),{})
                self.assertFalse(plan["warnings"],key)
                self.assertFalse(classify_scene_diagnostics(scene)["errors"])
                self.assertTrue(all(e["kind"]=="connector" for e in scene["edges"]))
                self.assertCountEqual([(e["source"]["node"],e["target"]["node"]) for e in scene["edges"]],
                                      [(e["source"],e["target"]) for e in spec["connections"]])
                self.assertEqual(spec, original)

    def test_content_growth(self):
        spec=load("fusion")
        w=compile_route_spec(spec,measure_backend="heuristic")["canvas"][0]
        spec["tiers"][0]["nodes"][0]["text"]="地面站点小时分辨率细颗粒物浓度监测数据"
        scene=compile_route_spec(spec,measure_backend="heuristic")
        self.assertGreater(scene["canvas"][0], w)
        self.assertFalse(validate(scene))
