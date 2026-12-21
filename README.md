# RouteGraph Skill

RouteGraph is an Agent Skill for turning technical route diagrams, paper figures, screenshots, sketches, or structured research descriptions into editable PowerPoint diagrams.

It is designed for scientific and engineering workflows where the final output should be native PowerPoint shapes, text boxes, and connectors rather than a flattened screenshot — bringing Visio-grade diagramming discipline directly inside PowerPoint.

## Technical route example

![RouteGraph reference-to-PowerPoint workflow](assets/examples/reconstruction_workflow/preview.png)

[Download the editable PowerPoint](assets/examples/reconstruction_workflow/workflow.pptx) · [View the drawing script and example](assets/examples/reconstruction_workflow/)

This example shows the reference-to-output workflow, including local correction after review. Text, panels and arrows are native editable objects. Reading the reference and checking its scientific meaning remain Agent tasks.

## Content-driven template library (Visio-inspired)

Beyond reference reconstruction, RouteGraph includes a decoupled **7 layout templates × 7 visual styles × 12 Visio-inspired design resource libraries** system on the same native PowerPoint COM pipeline (`pictures == 0`, no second drawing engine). One semantic `route-spec` can switch cleanly between journal monochrome and modern presentation layouts without rewriting scientific content.

### Layout templates by research structure (7 layouts)

| Category | Template ID | Best For |
| :--- | :--- | :--- |
| **Paper & Method Comparison** | `academic-monochrome` | Journal-standard vertical roadmaps, dual-path method comparisons, shared-input convergence |
| **Staged & Proposal Roadmaps** | `modular-zoned` | Multi-stage frameworks with Visio-style containers & header bands (defenses, NSFC proposals) |
| **16:9 Slide Overview** | `horizontal-chevron` | Left-to-right 3–5 stage chevron progression with step detail cards |
| **Parallel / Multi-Layer** | `research-swimlane` | Horizontal/vertical swimlanes separating observation, modeling, and validation tracks |
| **Closed-Loop Optimization** | `iterative-feedback` | Forward core pipeline + decision diamond gate + labeled dashed feedback loop |
| **Top-Down Decomposition** | `hierarchical-tree` | Overall objective → sub-modules → concrete methods / metrics hierarchy |
| **3-Column Framework** | `input-process-output` | Elsevier-style Input → Core Model/Process → Multi-dimensional Output |

### Composable visual styles (7 styles, orthogonal to any layout)

- **Monochrome & Grayscale (Print / Journal Ready)**: `classic-monochrome` (strict black-and-white sharp boxes), `modern-monochrome` (subtle rounded cards + charcoal hairlines), `grayscale-hierarchy` (3-tier soft gray fills + header bands), `minimal-outline` (pill endpoints + airy whitespace), and `visio-modular` (Visio stage badges, header bands & left accent bars).
- **Low-Saturation Academic Accents (Presentations & Proposals, print-safe)**: `academic-blue-accent` (slate blue `#2B4C7E`) and `academic-green-accent` (forest teal `#2A5C52`), plus 12 swappable atomic resource libraries (`color`, `shape`, `arrow`, `connector`, `typography`, `container`, `layout`, `spacing`, `symbol`, `marker`, `annotation`, `canvas` — 77 resources in total).

### Classic academic monochrome (`academic-monochrome`)

![Classic academic monochrome technical roadmap](assets/template_library/academic-monochrome/reference/reference_preview.png)

[Template registry & specification](references/template_library.md) · [View example spec](assets/template_library/academic-monochrome/examples/pm25_counterfactual.spec.json)

Strict publication monochrome with content-driven minimum bounding boxes, mixed `SimHei` + `Times New Roman` typography, native PowerPoint superscripts/subscripts, and unbroken bound connectors (`BeginConnect`/`EndConnect`).

### Visio-inspired modular & horizontal presentation styles

![Academic green modular technical roadmap](assets/examples/template_showcase/academic_green_modular.png)

![Horizontal chevron academic blue technical roadmap](assets/examples/template_showcase/horizontal_chevron_blue.png)

[Design selection guide](references/design_selection_guide.md) · [Visio design research](docs/visio_scientific_roadmap_design_research.md)

The exact same scientific logic rendered as a staged modular container diagram (`modular-zoned` + `academic-green-accent`) and a 16:9 horizontal chevron roadmap (`horizontal-chevron` + `academic-blue-accent`). Every container, accent bar, chevron, text block, and connector remains a native editable PowerPoint object.

<details>
<summary>More native PPT showcases: Warm Ochre IPO · 17 Visio-Inspired Shapes · 6 Cross-Domain Cases</summary>

#### Input–Process–Output 3-column layout (`input-process-output`)
![Warm ochre IPO 3-column roadmap](assets/examples/template_showcase/ipo_warm_ochre.png)

#### 17 Visio-inspired native PowerPoint shapes (`assets/design_library/shape/`)
![17 Visio-inspired native PowerPoint shapes](assets/examples/template_showcase/visio_shape_atlas.png)

#### Cross-domain generalization across 6 disciplines
Validated across single-cell RNA-seq, electrocatalysis DFT vs. MLIP, flood hydrology, clinical multi-omics, robotics swimlanes, and solid-state battery optimization:

![Cross-domain generalization across 6 disciplines](assets/examples/template_showcase/cross_domain_6cases.png)

</details>

### Quick start (template library & AI design advisor)

```powershell
# Inspect registered layout templates, visual styles, and 12 design resource libraries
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

## Scientific instrument example

![Editable Photonion instrument exterior](assets/examples/photonion_exterior/preview.png)

[Download the editable PowerPoint](assets/examples/photonion_exterior/photonion.pptx) · [View the scene, materials and reproduction commands](assets/examples/photonion_exterior/)

This Photonion exterior illustration contains 39 named components, including the cabinets, monitor, red upper panel, rack panels, hinges and visible casters. The PowerPoint contains editable native shapes and text. The example includes its scene JSON, material palette and structural validation report.

Exterior proportions and small panel features are illustrative. The original photograph supplied the visual reference, and scientific interpretation was reviewed by the Agent.

### Sequential COM construction (逐组件动画展示)

Watch this Photonion instrument build up in a new PowerPoint slide. PowerPoint COM adds one native component group or shape at each step, following the source slide's object order. `--batch-size 1` keeps each component group and its complete text together.

Use Windows with Microsoft PowerPoint installed and a logged-in desktop session. Run from the repository root. Install the playback dependency once, then start the live demonstration.

```powershell
python -m pip install pywin32
python scripts/progressive_pptx.py --source-pptx assets/examples/photonion_exterior/photonion.pptx --output-dir build/photonion-progressive-001 --mode progressive --batch-size 1 --duration 30 --live-only
```

`--duration 30` sets the construction pacing target in seconds. COM copying and saving can add time. Choose a new output directory for each run, such as `build/photonion-progressive-002` on the next run. PowerPoint remains open for editing when construction finishes.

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

Install the repository as a `routegraph` folder in your agent’s skills directory. Run from the repository root:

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
- `assets/examples/`: bundled editable examples (`reconstruction_workflow/`, `photonion_exterior/`, `instrument_reconstruction/`, `complex_diagram/`, `template_showcase/`).
- `docs/`: scientific design language guides, semantic shape selection guide, and Visio design research.
- `references/`: focused guidance for Diagram Graph, template library, design selection, arrows, text normalization, PowerPoint COM, experience library, and progressive playback.
- `scripts/reconstruction/`: COM-independent scene validation, Diagram Graph, template layout engine, design library, AI design advisor, playback planner, and OOXML verifier.
- `scripts/render_instrument.ps1` & `scripts/render_diagram.ps1`: native PowerPoint COM renderers.
- `scripts/progressive_pptx.py`: sequential and multi-cursor swarm live PowerPoint construction.
- `tests/`: 101 standard-library unit tests and Windows/PowerPoint integration regressions.

## Scientific Figure Reconstruction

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
python scripts/reconstruction/scene.py assets/examples/instrument_reconstruction/charging_collection.reviewed.scene.json --out build/instrument.plan.json
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 -PlanPath build/instrument.plan.json -OutputPath build/instrument.pptx
python scripts/reconstruction/verify.py build/instrument.pptx --scene assets/examples/instrument_reconstruction/charging_collection.reviewed.scene.json --plan build/instrument.plan.json --receipt build/instrument.render.json --out build/instrument.validation.json
```

PowerPoint COM needs a desktop login session. Use `pwsh` if preferred. New commands refuse to overwrite inputs or outputs and close only the presentations they opened.

Tests:

```powershell
python -m unittest discover -s tests -v
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_regressions.ps1 -OutputDirectory build/regression-001 -PythonExecutable python
powershell -NoProfile -ExecutionPolicy Bypass -File tests/run_template_regressions.ps1 -OutputDirectory build/template-reg-001 -PythonExecutable python
```

See [audit and architecture](references/reconstruction_audit.md), [Diagram Graph](references/diagram_graph.md), [scene contract and limits](references/instrument_reconstruction.md), and [Phase 1 acceptance report](references/phase1_acceptance.md).

## Photo exterior extension

The shared Cuboid compiler supports either visible side for an above-object oblique view. Panel adds named rectangle/ellipse features for visible controls, openings and grilles; features must remain inside the panel and use material tone keys. This extends the same renderer and leaves legacy scene output unchanged.

See [photo exterior workflow](references/photo_exterior.md). A photo-specific palette is supplied with `scene.py SCENE --style PALETTE --out PLAN`; it remains separate from the component geometry. The library does not infer concealed interiors or instrument readings.

## Update scope and validation

This update integrates **Diagram Graph**, the **7-template Professional Template Library**, the **12-library Visio-Inspired Design Resource System (77 resources & 7 visual styles)**, and the **AI Design Advisor** directly into the shared native PowerPoint COM pipeline (`scene.py → render_instrument.ps1 → verify.py`).

- **101 standard-library unit tests** cover instrument reconstruction, Diagram Graph routing, pairwise resource compatibility, template compliance, Visio design library validation, and playback planning. GitHub Actions runs them on Python 3.10 and 3.12.
- Windows desktop regressions exercise real PowerPoint COM rendering, bound connector movement, continuous dashed polylines, and save/reopen persistence.
- Automatic image recognition/OCR, Scientific Flat and Anime Tech instrument presets remain future work.

## Notes

RouteGraph intentionally avoids pasting the source image as the final slide background unless explicitly requested. The goal is an editable PowerPoint artifact that users can continue refining.

## License

MIT

## Star History

[![Star History Chart](https://api.star-history.com/svg?repos=LY2260879/routegraph-skill&type=Date)](https://www.star-history.com/#LY2260879/routegraph-skill&Date)
