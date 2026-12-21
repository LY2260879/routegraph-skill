"""Visual Style Preset facade backed by the unified 12-library Design Resource System.

Preserves a clean `--visual-style` API while guaranteeing Single Source of Truth:
every preset is dynamically composed from `assets/design_library/style_presets.json`
and the 12 independent resource libraries referencing verified Base Design Tokens.
Standard-library only.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

from design_library import (
    DESIGN_LIB_DIR,
    compose_design_resources,
    get_style_preset,
    load_style_presets,
)


def list_visual_styles(style_dir: Path | None = None) -> list[dict[str, Any]]:
    lib_dir = style_dir if style_dir else DESIGN_LIB_DIR
    return [
        {
            "id": p["id"],
            "name": p["name"],
            "name_zh": p.get("name_zh", p["name"]),
            "category": p.get("category", "monochrome"),
            "status": "implemented",
            "summary": p.get("summary", ""),
            "recommended_for": p.get("recommended_for", []),
            "resources": p.get("resources", {}),
        }
        for p in load_style_presets(lib_dir=lib_dir)
    ]


def load_visual_style(style_id: str, style_dir: Path | None = None) -> dict[str, Any]:
    lib_dir = style_dir if style_dir else DESIGN_LIB_DIR
    preset = get_style_preset(style_id, lib_dir=lib_dir)
    composed = compose_design_resources(preset_id=style_id, lib_dir=lib_dir)
    return {
        "schema_version": "routegraph.visual-style.v1",
        "id": preset["id"],
        "name": preset["name"],
        "name_zh": preset.get("name_zh", preset["name"]),
        "category": preset.get("category", "monochrome"),
        "resources": composed["active_resources"],
        "overrides": composed["config_patch"],
        "acceptance_adjustments": composed["acceptance_patch"],
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect composable RouteGraph visual style presets.")
    parser.add_argument("--list", action="store_true", help="List composable visual style presets")
    parser.add_argument("--info", type=str, help="Show composed visual style definition by ID")
    parser.add_argument("--validate-registry", action="store_true", help="Validate all visual style presets")
    args = parser.parse_args()

    if args.list:
        print(json.dumps(list_visual_styles(), ensure_ascii=False, indent=2))
        return
    if args.info:
        print(json.dumps(load_visual_style(args.info), ensure_ascii=False, indent=2))
        return
    if args.validate_registry:
        checked = []
        for entry in list_visual_styles():
            st = load_visual_style(entry["id"])
            checked.append({"id": st["id"], "category": st["category"], "resources": st["resources"], "status": "ok"})
        print(json.dumps({"registry": "ok", "checked": checked}, ensure_ascii=False, indent=2))
        return
    parser.print_help()


if __name__ == "__main__":
    main()
