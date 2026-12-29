<p align="left">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/branding/routegraph-banner-dark.svg" />
    <source media="(prefers-color-scheme: light)" srcset="assets/branding/routegraph-banner-light.svg" />
    <img alt="RouteGraph Skill" src="assets/branding/routegraph-banner-light.svg" width="460" />
  </picture>
</p>

English · [简体中文](README.zh-CN.md) · [![Release](https://img.shields.io/github/v/release/LY2260879/routegraph-skill?label=Release&color=0F768E)](https://github.com/LY2260879/routegraph-skill/releases/latest) [![Scene unit tests](https://github.com/LY2260879/routegraph-skill/actions/workflows/tests.yml/badge.svg)](https://github.com/LY2260879/routegraph-skill/actions/workflows/tests.yml) [![License: MIT](https://img.shields.io/badge/License-MIT-1F6E5C.svg)](LICENSE)

RouteGraph is an Agent Skill for turning technical route diagrams, paper figures, screenshots, sketches, or structured research descriptions into editable PowerPoint diagrams.

It is designed for scientific and engineering workflows where the final output should be native PowerPoint shapes, text boxes, and connectors rather than a flattened screenshot — bringing Visio-grade diagramming discipline directly inside PowerPoint.

[1-minute walkthrough](#1-minute-walkthrough) · [Technical route](#technical-route-example) · [Visio library](#visio-inspired-component--template-library) · [Instrument](#scientific-instrument-example) · [Install](#installation) · [Repository layout](#repository-layout)

## 1-minute walkthrough

Watch RouteGraph turn paper figures, instrument photos, and methodology text into 100% editable native PowerPoint decks (Chinese voiceover with subtitles):

https://github.com/user-attachments/assets/ccf11fa2-99a4-4179-bff0-14cf036f52a4

## Technical route example

![RouteGraph reference-to-PowerPoint workflow](assets/examples/reconstruction_workflow/preview.png)

[Download the editable PowerPoint](assets/examples/reconstruction_workflow/workflow.pptx) · [View the drawing script and example](assets/examples/reconstruction_workflow/)

This example shows the reference-to-output workflow, including local correction after review. Text, panels and arrows are native editable objects. Reading the reference and checking its scientific meaning remain Agent tasks.

## Visio-inspired component & template library

![RouteGraph Visio-inspired component and template system overview](assets/examples/template_showcase/routegraph_design_system_overview.png)

[Template registry & specification](references/template_library.md) · [Design selection guide](references/design_selection_guide.md) · [Visio design research](docs/visio_scientific_roadmap_design_research.md)

### Copyable PowerPoint stencils

[12-slide native gallery](assets/stencils/RouteGraph-Stencils.pptx) · [Component guide](references/stencils.md) · [Eight route patterns](assets/stencils/patterns/)

Search the 28 native geometries and 8 grouped research components with `python -X utf8 scripts/reconstruction/stencils.py --list`. Use `--pattern fusion --out build/fusion.spec.json` to create an editable route spec. Specialized layouts require compatible input structures.

### Research route galleries

| Gallery | Contents | Editable slides |
|---|---|---|
| [Monochrome](assets/monochrome/) | Eight research structures and six reusable blocks | [Monochrome deck](assets/monochrome/RouteGraph-Monochrome.pptx) |
| [Matched green and blue routes](assets/paired-routes/) | Eight topics shown as vertical modules and horizontal stages | [Green deck](assets/paired-routes/Academic-Green-Modular.pptx) · [Blue deck](assets/paired-routes/Horizontal-Chevron-Blue.pptx) |
| [Journal A–D](assets/journal-abcd/) | Two fits and two scenario comparisons, illustrated with energy demand | [Four-panel figure](assets/journal-abcd/Journal-ABCD.pptx) |

After downloading the repository, open RouteGraph-Monochrome.html or RouteGraph-Paired.html in its gallery folder to browse and download individual slides offline. Check freeform bus and feedback endpoints after moving green nodes.

Beyond reference reconstruction, RouteGraph provides a decoupled **12 Visio-inspired design resource libraries (93 design resources) × 7 layout templates × 7 visual style presets** system on the same PowerPoint COM pipeline (`pictures == 0`, no second drawing engine). One semantic `route-spec` can switch cleanly between strict journal monochrome (`academic-monochrome`) and presentation-ready Visio-style layouts (`modular-zoned`, `horizontal-chevron`, `research-swimlane`, `iterative-feedback`, `hierarchical-tree`, `input-process-output`) while keeping every shape and bound connector 100% editable.

<details>
<summary>Cross-domain native PPT generalization (6 disciplines) & CLI quick start</summary>

![Cross-domain generalization across 6 disciplines](assets/examples/template_showcase/cross_domain_6cases.png)

```powershell
# Inspect templates, visual styles, and 12 Visio-inspired design resource libraries
python scripts/reconstruction/templates.py --list
python scripts/reconstruction/visual_styles.py --list
python scripts/reconstruction/design_library.py --validate-all

# Recommend layouts & styles from a scientific spec or prompt
python scripts/reconstruction/design_advisor.py --spec assets/template_library/academic-monochrome/examples/pm25_counterfactual.spec.json --scenario presentation

# Compile, render to native PPTX/PNG, and verify OOXML compliance
python scripts/reconstruction/route_layout.py assets/template_library/academic-monochrome/examples/pm25_counterfactual.spec.json `
  --template modular-zoned --visual-style academic-green-accent `
  --out build/pm25_green.scene.json --plan build/pm25_green.plan.json
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 -PlanPath build/pm25_green.plan.json -OutputPath build/pm25_green.pptx
python scripts/reconstruction/verify.py build/pm25_green.pptx --scene build/pm25_green.scene.json --plan build/pm25_green.plan.json --receipt build/pm25_green.render.json --out build/pm25_green.validation.json
```

When `--template` and `--visual-style` are omitted, all existing workflows and defaults remain unchanged.

</details>

## Scientific instrument example

![Editable Photonion instrument exterior](assets/examples/photonion_exterior/preview.png)

[Download the editable PowerPoint](assets/examples/photonion_exterior/photonion.pptx) · [View the scene, materials and reproduction commands](assets/examples/photonion_exterior/)

This Photonion exterior illustration contains 39 named components, including the cabinets, monitor, red upper panel, rack panels, hinges and visible casters. The PowerPoint contains editable native shapes and text. The example includes its scene JSON, material palette and structural validation report.

Exterior proportions and small panel features are illustrative. The original photograph supplied the visual reference, and scientific interpretation was reviewed by the Agent.

### Sequential COM construction & multi-cursor swarm

Watch any generated native PowerPoint figure build up smoothly inside a new PowerPoint slide with zero-flicker native reveal (exact coordinates, Z-order, and bound connectors stay intact throughout playback). `--batch-size 1` keeps each component group and its complete text together, and `--order` supports `source` (default), `top-to-bottom`, `left-to-right`, or `auto` workflow pacing.

Use Windows with Microsoft PowerPoint installed and a logged-in desktop session. Run from the repository root. Install the playback dependency once, then start either sequential or multi-cursor swarm playback:

```powershell
python -m pip install pywin32

# Sequential build (add --order top-to-bottom / left-to-right / auto for workflow order)
python scripts/progressive_pptx.py `
  --source-pptx assets/examples/photonion_exterior/photonion.pptx `
  --output-dir build/photonion-progressive-001 `
  --mode progressive --batch-size 1 --duration 30 --live-only

# Multi-cursor swarm mode (synchronized animated cursors building in waves; press Esc to stop)
python scripts/progressive_pptx.py `
  --source-pptx assets/examples/photonion_exterior/photonion.pptx `
  --output-dir build/photonion-swarm-001 `
  --mode swarm --order top-to-bottom --cursors 6 --duration 15 --live-only
```

`--duration` sets the construction pacing target in seconds and `--cursors` controls the number of synchronized presentation cursors (2–30; 6 works cleanly for vertical roadmaps). Choose a new output directory for each run, such as `build/photonion-progressive-002` on the next run. PowerPoint remains open for editing when construction finishes.

The output directory contains the editable `progressive.pptx`, a clean `final.png`, the execution report `process.json` and the construction schedule `schedule.json`. To also export intermediate PNG frames and `build.gif`, install Pillow with `python -m pip install Pillow` and remove `--live-only`.

[Playback parameters and behavior](references/progressive_pptx.md)

## What It Does

- Guides the Agent to identify panel structure, text, components and arrows from an input figure or description; this is not an automatic OCR or segmentation engine.
- Supports three explicit task modes: `reference_reconstruction`, `scientific_design` (content-driven from text/specs), and `style_redesign` (restyling while guaranteeing 100% logical graph equivalence).
- Requires an arrow topology table before generating standalone COM scripts, and compiles structured `routegraph.diagram.v1` / `routegraph.route-spec.v1` scenes through the shared native COM renderer.
- Prioritizes correct arrow source, target, direction, and route over decorative polish.
- Keeps each logical arrow in one continuous native PowerPoint object (`BeginConnect`/`EndConnect` bound connectors for straight & elbow routes, open orthogonal polylines for explicit multi-bend routes, and true cubics for smooth curves).
- Provides 7 decoupled layout templates, 7 composable visual styles, and 12 Visio-inspired atomic design resource libraries (77 resources).
- Supports iterative refinement from screenshots of the generated PowerPoint.

## Requirements

- Windows
- Microsoft PowerPoint installed
- PowerShell
- An agent that can load local skills and run PowerShell scripts (e.g., Antigravity, Codex, Claude Code)
- Python 3.10+ (standard library only for scene compilation, design library, and unit tests)

PowerPoint COM automation is Windows-specific. The generated diagrams are intended to be opened and edited in PowerPoint.

## Installation

**With an Agent (Antigravity, Codex, Claude Code, etc.)** that can load local skills and run Windows PowerShell commands, paste this request directly:

> Install the RouteGraph skill from https://github.com/LY2260879/routegraph-skill into my active skills directory as `routegraph` (keeping any existing copy backed up). Verify `SKILL.md` is loaded and run `python -m unittest discover -s tests -v` to confirm the environment is ready.

**Manual installation (Windows PowerShell)** from the cloned repository root:

```powershell
# Antigravity / standard .agents skills directory:
$target = "$env:USERPROFILE\.agents\skills\routegraph"
New-Item -ItemType Directory -Force -Path $target
Copy-Item -Recurse -Force .\* $target

# Codex on Windows:
$target = "$env:USERPROFILE\.codex\skills\routegraph"
New-Item -ItemType Directory -Force -Path $target
Copy-Item -Recurse -Force .\* $target
```

Reload skills or restart your agent if required.

## Typical Use

Ask your agent to use RouteGraph on an image or route description:

```text
Use routegraph to convert this technical route diagram into an editable PowerPoint.
```

For a local file:

```text
Read image: C:\path\to\figure.png and output a PPT to the Desktop.
```

For content-driven design with the template & Visio-inspired style library:

```text
Use routegraph to design a horizontal chevron roadmap in academic-blue-accent style from this methodology description, and export an editable PPTX.
```

RouteGraph should inspect the input, produce an arrow topology plan, run native PowerPoint COM drawing, verify the output, and report the `.pptx` path.

## Workflow

1. Understand the input diagram or scientific text (and classify task mode).
2. Extract structure and arrow topology.
3. Compile a `routegraph.diagram.v1` scene or generate a PowerShell COM script with editable native PPT elements.
4. Save the `.pptx` and export a PNG preview.
5. Review a screenshot for second-pass fixes.

The required arrow topology format is:

```text
Arrow ID | From | To | Style | Meaning | Priority
```

## Continuous Arrow Routing

RouteGraph treats an arrow as a logical object, not a collection of decorative line fragments.

- Straight routes use one bound native connector (`Add-LineArrow` / `kind: "connector"`), including vertical arrows passing through horizontal convergence or branching buses.
- Simple L-shaped or Z-shaped routes prefer bound native elbow connectors (`Add-ElbowArrow` / `connector_type: "elbow"`) so edges follow node movement automatically in Office.
- Controlled multi-bend routes use `Add-PolylineArrow` (`kind: "polyline"`).
- Dashed routes should remain one shape so the dash pattern does not restart at every bend.
- Multiple shapes are reserved for true branching junctions or intentional occlusion breaks.

The templates cast PowerPoint COM line weights and freeform coordinates to `[single]` for compatibility with PowerShell 7.

## Repository Layout

- `SKILL.md`: skill entry point, unified scientific design principles, and operating rules.
- `assets/template_library/`: 7 decoupled layout templates (`registry.json`, `academic-monochrome/`, `modular-zoned/`, `horizontal-chevron/`, `research-swimlane/`, `iterative-feedback/`, `hierarchical-tree/`, `input-process-output/`).
- `assets/design_library/`: 12 independent Visio-inspired design resource libraries (77 atomic resources, `design_tokens.json`, and 7 visual style presets).
- `assets/templates/`: reusable PowerShell COM drawing templates (`four_panel_route_template.ps1`, `pm25_counterfactual_framework.ps1`, `continuous_arrow_regression.ps1`).
- `assets/style_presets/`: visual style presets.
- `assets/branding/`: vector SVG icon, light/dark README banners, and GitHub social preview cover.
- `assets/examples/`: bundled editable examples (`reconstruction_workflow/`, `photonion_exterior/`, `instrument_reconstruction/`, `complex_diagram/`, `template_showcase/`).
- `docs/`: scientific design language guides, semantic shape selection guide, and Visio design research.
- `references/`: focused guidance for Diagram Graph, template library, design selection, arrows, text normalization, PowerPoint COM, experience library, and progressive playback.
- `scripts/reconstruction/`: COM-independent scene validation, Diagram Graph, template layout engine, design library, AI design advisor, playback planner, and OOXML verifier.
- `scripts/render_instrument.ps1` & `scripts/render_diagram.ps1`: native PowerPoint COM renderers.
- `scripts/progressive_pptx.py`: sequential and multi-cursor swarm live PowerPoint construction.
- `tests/`: 104 standard-library unit tests and Windows/PowerPoint integration regressions.

## Advanced Technical Details & Validation

<details>
<summary>Scientific figure reconstruction pipeline, CLI commands, and test suites</summary>

The existing route templates are unchanged. Instrument reconstruction and Diagram Graph share the incremental path:

```text
Agent reference inspection → Scene / Route-Spec JSON → route_layout.py / scene.py
→ render plan JSON → render_instrument.ps1 → native PPTX + PNG + render receipt
→ verify.py + visual inspection → explicit local scene patch → new output
```

Implemented geometry: Cylinder, HollowCylinder, Cuboid and Panel. Parameters control dimensions, origin, rotation and material. Named native surfaces form a component group. Scientific Metallic separates steel and polymer materials from geometry. The compatible NativeReference adapter copies selected native PPT shapes for detailed parts that have not been parameterized.

The bundled exploded instrument case is derived from a previous generated PPT, **not from the original paper image**. It cannot establish scientific accuracy against the paper. Photonion photographs were unavailable during Phase 1; a subsequently supplied photograph has now been used for an independent exterior reconstruction. Photo segmentation, automatic OCR, Slotted Box and multi-image integration are not implemented.

Run from this skill folder, choosing unused output filenames:

```powershell
python scripts/reconstruction/scene.py `
  assets/examples/instrument_reconstruction/charging_collection.reviewed.scene.json `
  --out build/instrument.plan.json
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 `
  -PlanPath build/instrument.plan.json -OutputPath build/instrument.pptx
python scripts/reconstruction/verify.py build/instrument.pptx `
  --scene assets/examples/instrument_reconstruction/charging_collection.reviewed.scene.json `
  --plan build/instrument.plan.json --receipt build/instrument.render.json `
  --out build/instrument.validation.json
```

PowerPoint COM needs a desktop login session. Use `pwsh` if preferred. New commands refuse to overwrite inputs or outputs and close only the presentations they opened.

Tests:

```powershell
python -m unittest discover -s tests -v
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_regressions.ps1 -OutputDirectory build/regression-001 -PythonExecutable python
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_template_regressions.ps1 -OutputDirectory build/template-reg-001 -PythonExecutable python
```

See [audit and architecture](references/reconstruction_audit.md), [Diagram Graph](references/diagram_graph.md), [scene contract and limits](references/instrument_reconstruction.md), and [Phase 1 acceptance report](references/phase1_acceptance.md).

</details>

<details>
<summary>Photo exterior extension & v0.4.0 update scope</summary>

### Photo exterior extension

The shared Cuboid compiler supports either visible side for an above-object oblique view. Panel adds named rectangle/ellipse features for visible controls, openings and grilles; features must remain inside the panel and use material tone keys. This extends the same renderer and leaves legacy scene output unchanged.

See [photo exterior workflow](references/photo_exterior.md). A photo-specific palette is supplied with `scene.py SCENE --style PALETTE --out PLAN`; it remains separate from the component geometry. The library does not infer concealed interiors or instrument readings.

### Update scope and validation

This update integrates **Diagram Graph**, the **7-template Professional Template Library**, the **12-library Visio-Inspired Design Resource System (77 resources & 7 visual styles)**, and the **AI Design Advisor** directly into the shared native PowerPoint COM pipeline (`scene.py → render_instrument.ps1 → verify.py`).

- **101 standard-library unit tests** cover instrument reconstruction, Diagram Graph routing, pairwise resource compatibility, template compliance, Visio design library validation, and playback planning. GitHub Actions runs them on Python 3.10 and 3.12.
- Windows desktop regressions exercise real PowerPoint COM rendering, bound connector movement, continuous dashed polylines, and save/reopen persistence.
- Automatic image recognition/OCR, Scientific Flat and Anime Tech instrument presets remain future work.

</details>

## Notes

RouteGraph intentionally avoids pasting the source image as the final slide background unless explicitly requested. The goal is an editable PowerPoint artifact that users can continue refining.

## License

MIT

## Star History

[![Star History Chart](https://api.star-history.com/svg?repos=LY2260879/routegraph-skill&type=Date)](https://www.star-history.com/#LY2260879/routegraph-skill&Date)
