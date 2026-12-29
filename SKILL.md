---
name: routegraph
description: Reconstruct scientific figures and technical routes as editable native PowerPoint objects through PowerShell COM. Supports reference-based drawing, reliable arrows, stable-ID local repairs, sequential element construction and optional multi-cursor swarm presentations when requested.
---

# RouteGraph

## Purpose

Create editable PowerPoint technical route diagrams, not flattened screenshots. Prefer PowerShell + PowerPoint COM scripts that draw native PPT shapes, text boxes, connectors, and grouped visual structure so the user can refine the result in PowerPoint.

RouteGraph optimizes for correct scientific and workflow logic first. Visual polish is secondary to arrow topology, readable layout, stable text, and editability.

## Fast-Path Pipeline & Agent Execution Rules (Mandatory)

For any technical roadmap or flowchart request (from text, paper methodology, or restyling), **do NOT bypass the RouteGraph layout compiler** by improvising raw `python-pptx` or ad-hoc COM box coordinates. Always author a `routegraph.route-spec.v1` JSON (see examples under `assets/template_library/`) and run the exact 3-step pipeline:

```powershell
# 1. Compile route-spec JSON -> diagram.v1 scene + render plan (add --overwrite to re-run in place)
python scripts/reconstruction/route_layout.py MY_ROUTE.spec.json `
  --template modular-zoned --visual-style academic-blue-accent --measure-backend com `
  --out build/route.scene.json --plan build/route.plan.json --overwrite

# 2. Render 100% native editable PPTX + PNG (+ optional PDF) via PowerPoint COM
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 `
  -PlanPath build/route.plan.json -OutputPath build/route.pptx -Overwrite

# 3. Verify native editability, arrow continuity, and zero illegal overlaps
python scripts/reconstruction/verify.py build/route.pptx `
  --scene build/route.scene.json --plan build/route.plan.json `
  --receipt build/route.render.json --out build/route.validation.json
```

- **Environment check**: Native PPTX rendering (`render_instrument.ps1`, `--measure-backend com`, and `progressive_pptx.py`) requires **Windows + installed Microsoft PowerPoint** in a local desktop session (e.g., Antigravity, Codex, Claude Code, or Doubao Desktop with **Local PC / 本地电脑** enabled). On Linux/cloud sandboxes, compile and validate with `--measure-backend heuristic` and inform the user that final COM rendering requires Windows PowerPoint.
- **Quick Template × Visual Style Cheat Sheet**:
  - **Templates (`--template`)**: `academic-monochrome` (journal B&W vertical), `modular-zoned` (grouped module bands), `horizontal-chevron` (wide 4-stage PPT), `research-swimlane`, `iterative-feedback`, `hierarchical-tree`, `input-process-output`.
  - **Visual Styles (`--visual-style`)**: `classic-monochrome`, `modern-monochrome`, `grayscale-hierarchy`, `minimal-outline`, `visio-modular`, `academic-blue-accent`, `academic-green-accent`.

## Reusable components and workflow patterns

For Visio-style component requests, consult [the stencil guide](references/stencils.md) and run `python -X utf8 scripts/reconstruction/stencils.py --list` or `--search KEYWORD`. The component palette exposes 28 native geometries and 8 grouped scientific icons with text. Use `stencil` on a route node, e.g. `{"id":"lab","stencil":"manual_input","text":"样品登记"}`. Keep user labels, stable IDs and directions. Avoid a conflicting `kind`. Use compact labels for triangles. These components are native PowerPoint shapes, not Visio files.

For reusable structures, check the eight editable grid patterns in `assets/stencils/patterns/`. Export a working copy via `python -X utf8 scripts/reconstruction/stencils.py --pattern feedback --out build/feedback.spec.json`. Preserve the pattern's `layout_mode`, adapt the cells and connections, then compile, render, verify and inspect as above. The grid grows with text. It does not reroute arbitrary graph edits. For a copyable component deck see `assets/stencils/RouteGraph-Stencils.pptx`. Rebuild via `pwsh -NoProfile -File scripts/render_stencil_atlas.ps1 -BuildDir build/atlas` into a new folder.

### Optional research galleries

When the user asks for examples or a specific gallery, browse [monochrome structures](assets/monochrome/README.md), [matched green modules and blue stages](assets/paired-routes/README.md), or [Journal A–D](assets/journal-abcd/README.md). Keep existing routes, labels, layout, styles and connector directions intact unless the user requests changes. Gallery examples do not change layout defaults.

Use a working copy of the chosen spec. For the fixed four-panel profile use the journal build script with a copy of J03.content.json. The gallery scripts wrap the RouteGraph compiler, renderer and verifier. The journal profile includes extra ports and requires its wrapper. Check freeform buses after moving nodes.

## Unified Scientific Design Principles & Three Task Modes

Before selecting templates, shapes, or colors, always apply three core principles (see `docs/routegraph_scientific_design_language.md`, `docs/routegraph_semantic_shape_selection_guide.md`, and `docs/routegraph_black_white_roadmap_design_guide.md`):

1. **Scientific Logic First**: Preserve exact data sources, task hierarchy, model/algorithm roles, arrow directions, branching/merging/feedback/sharing relations, and outputs. Never distort scientific logic for visual symmetry or ornament.
2. **Minimal Sufficient Graphical Representation**: Prefer plain rectangles when they communicate clearly; do not introduce special shapes, icons, extra colors, or legends unless they carry real semantic distinction. Design library richness must stay decoupled from single-figure complexity.
3. **Native Editability First**: Deliver 100% native PowerPoint AutoShapes, editable rich text, bound connectors (`BeginConnect`/`EndConnect`), and native groups (`pictures = 0`). Never substitute flattened bitmaps for editable diagram structure.
4. **Classify Task Mode Explicitly**:
   - `reference_reconstruction`: Faithful reproduction of a reference image/spec — keep original layout, shape language, and color restraint; do not inject unrequested ornaments or colors.
   - `scientific_design`: Designing from natural-language scientific text — infer semantic structure, select the simplest appropriate template and restrained shape/style set.
   - `style_redesign`: Restyling an existing figure/spec — guarantee 100% logical graph equivalence (same semantic node IDs & edge topology; verifiable via `design_advisor.verify_logical_equivalence`) while changing only visual resources.

## Complex figures and drawing decisions

Use direct reference inspection, native drawing, preview comparison and local repair as the normal reconstruction workflow. The local source-linked experience library is an optional reference for an unfamiliar technique and can be searched with `python scripts/reconstruction/experience.py "KEYWORDS"`.

For multi-panel, mixed scientific figures, dense routes or local revisions, read [references/diagram_graph.md](references/diagram_graph.md). Use the existing `scene.py → render_instrument.ps1 → verify.py` chain with `routegraph.diagram.v1`. Existing instrument inputs and template calls remain supported.

- Inspect the whole figure for panel types, reading order, modules, complete text blocks, legend, connections and occlusion. A figure can contain several visual types.
- Crop and enlarge dense regions. Trace a polyline from source to target, recording ordered bends, terminal arrowheads and source pixels. Review crossings and shared trunks separately from ordinary bends. Return to the whole figure to confirm cross-panel endpoints.
- Record each element's selected native shape or component recipe and the reason for that choice. Use `construction_steps` for dependencies and `z_order` with `occlusion` for front/back relationships. The video-informed component study under `assets/examples/complex_diagram/` demonstrates separate solid faces, editable organic contours, repeated components, gradients and a true cubic arrow.
- Keep unresolved text and geometry in source-linked `uncertainties`. Use the current reference legend for color and line semantics, with explicit user overrides.
- Before rendering, check inventory, full text, arrow direction, port bindings, junction degrees, crossings and layers. Review `preflight` and warnings, then inspect the PNG against full and cropped references. Code validates the Agent-authored structure and renders its geometry.
- Revise by stable ID with evidence-based patches. Group translation moves its specified panels, nodes and text. Connected edges are recomputed from ports. Instrument geometry patches retain component grouping and update bounds and label anchors.

## Professional template library & 12 independent design resource libraries

For standardized, publication-ready or presentation-grade technical roadmaps, read [references/template_library.md](references/template_library.md) and [references/design_selection_guide.md](references/design_selection_guide.md). All templates and resources compile directly into `routegraph.diagram.v1` through the existing `scene.py → render_instrument.ps1 → verify.py` native COM chain without creating a second drawing engine.

- **7 Layout Structure Templates (`assets/template_library/`)**: `academic-monochrome` (v1.2.0 baseline, untouched defaults), `modular-zoned`, `horizontal-chevron`, `research-swimlane`, `iterative-feedback`, `hierarchical-tree`, and `input-process-output`. Inspect via `python scripts/reconstruction/templates.py --list`.
- **12 Independent Design Resource Libraries (`assets/design_library/`, 93 design resources)**: `color` (7), `shape` (33 shape resources including 16 additional Office flowchart shapes with COM-verified connection sites & safe-area sizing: `box`, `round_rect`, `parallelogram`, `cylinder`, `predefined_process`, `document`, `multi_document`, `hexagon`, `diamond`, `pill`, `merge_node`, `note`, `chevron`/`pentagon`, plus card variants), `arrow` (6), `connector` (4), `typography` (4), `container` (5), `layout` (7), `spacing` (3), `symbol` (10: 2 native OOXML notation sets + 8 native vector icons wired into `node.icon` with native PowerPoint `Group()` preserving bound connectors), `marker` (5), `annotation` (3), and `canvas` (6). All inherit verified v1.2.0 Base Design Tokens (`design_tokens.json`: `1.5 pt` borders/arrows, `0.75 pt` dashed dividers, SimHei + Times New Roman, `content_driven` sizing). Inspect via `python scripts/reconstruction/design_library.py --validate-all`.
- **7 Composable Visual Style Presets**: `classic-monochrome`, `modern-monochrome`, `grayscale-hierarchy`, `minimal-outline`, `visio-modular`, `academic-blue-accent`, `academic-green-accent` (`python scripts/reconstruction/visual_styles.py --list`).
- **Autonomous AI Design Advisor & Tiered Verification**: Run `python scripts/reconstruction/design_advisor.py --spec SPEC.json --scenario presentation` (or `--prompt "..."`) to detect semantic relations, classify task mode, check logical equivalence, and propose ranked `(template, visual_style, resource_overrides)` portfolios. `verify.py` emits tiered `ERROR` / `WARNING` / `INFO` diagnostics (separating legitimate container/icon/header-entry overlaps from illegal node collisions) and supports deterministic geometry-only repair suggestions (`verify_diagram.suggest_safe_geometry_patch`).
- **Single-Resource Swapping & Composition**: Pass `--template`, `--visual-style`, and/or any independent resource flag (`--color`, `--shape`, `--arrow`, `--connector`, `--typography`, `--container`, `--spacing`, `--marker`, `--annotation`, `--canvas`) plus `--override key.path=value` to `scripts/reconstruction/route_layout.py`.
- **Backward Compatibility**: When no template or visual style is specified, all existing Diagram Graph, Instrument Scene, and standalone `.ps1` template defaults remain unchanged.

## Instrument reconstruction mode

For instrument diagrams, exploded views, or instrument photographs, read [references/instrument_reconstruction.md](references/instrument_reconstruction.md). Use the scene compiler and existing COM renderer described there. Keep the technical-route workflow below for ordinary diagrams.

- Inspect accessible references before creating a scene. Separate visible structure, justified simplification and unverified inference. Do not render an unknown interior as established fact.
- Use semantic components before geometry. Cylinder, HollowCylinder, Cuboid and Panel are implemented. NativeReference preserves selected editable components from an existing PPTX for incremental migration; it is not an image or SVG fallback.
- For an actual instrument photograph, read [references/photo_exterior.md](references/photo_exterior.md). Keep visible exterior features and record uncertainty; do not merge different panel configurations from multiple photographs.
- Scientific Metallic is implemented. Scientific Flat and Anime Tech are reserved interfaces, not completed presets.
- Render previews locally, inspect them and run structural checks. Apply explicit local scene patches when needed. Ask for a screenshot only if local rendering is unavailable.
- Routegraph owns scientific structure, parametric geometry and native COM rendering. General presentation tools may validate the resulting file; they do not need to redraw it with a second engine. See [the audited call chain](references/reconstruction_audit.md).
- Do not claim automated OCR, photo segmentation, internal reconstruction, physical CAD accuracy, or reference fidelity beyond the available evidence.

## Optional sequential and mouse-swarm presentations

When requested, use `scripts/progressive_pptx.py` to play back an existing native figure into a fresh PowerPoint slide with zero-flicker native visibility reveal (`Visible = 0 -> -1`, preserving exact original coordinates, stacking order, and bound connectors). Read [references/progressive_pptx.md](references/progressive_pptx.md). The original native drawing workflow produces the source PPTX first. Each playback unit is one top-level native shape or component group, including complete text blocks and gradients.

- For "逐元素叠加" / "从上到下逐流程演示", use `--mode progressive --order top-to-bottom --batch-size 1 --duration 15 --live-only` (or `--order left-to-right` / `--order auto` for wide horizontal roadmaps).
- For "鼠标集群" / "多个光标一起画", use `--mode swarm --order top-to-bottom --cursors 6 --duration 14 --live-only` (6 cursors keeps vertical roadmaps crisp and avoids overlapping cursor labels; up to 30 supported via `--cursors`).
- For "直接生成", use the normal renderer or `--mode instant` when copying an existing native PPTX.
- `--order {source,top-to-bottom,left-to-right,auto}` defaults to `source` for backward compatibility; flow orders automatically bundle zero-area connector anchors, module header bands, Visio card backgrounds/headers/icons, and node accents/badges so every step reveals a complete visual unit without blank ticks or orphan fragments.
- Add `--live-only` for a live presentation without intermediate frame/GIF export. The source canvas and its aspect ratio are retained. Select a new output directory.
- Swarm mode uses one COM worker for zero-flicker native visibility waves and a mouse-through overlay for animated presentation cursors. Report the actual elapsed construction time from `process.json`. Whole groups remain editable units.
- Check the live alignment and final preview. Swarm mode establishes physical-pixel DPI awareness before creating the overlay and refreshes the slide rectangle between waves. Keep the view steady while observing a wave.

The command emits `progressive.pptx`, `final.png`, `process.json` and `schedule.json`. Recorded progressive modes also emit native exported frames and `build.gif`. The final PPTX and PNG contain the figure. Cursor graphics appear in the live overlay and swarm replay.

## Workflow

1. Understand the input.
   - For reference images, read `references/reference_reconstruction.md` for transparency, photographic insets and source-parameter handling.
   - For an uploaded figure or sketch, identify panels, reading order, text blocks, boxes, model blocks, result blocks, background regions, and arrows.
   - For a text-only request, infer the same structure before writing code.
   - If the diagram is complex, read `references/prompts/image_to_structure.md`.

2. Output a structure plan before code.
   - Always include an arrow topology table before generating a full script.
   - Use this format:

```text
Arrow ID | From | To | Style | Meaning | Priority
```

3. Generate a PowerShell COM script.
   - Use native editable PPT elements.
   - Use absolute coordinates.
   - Reuse helper patterns from `assets/templates/*.ps1`.
   - Keep PowerShell special symbols stable, especially Greek letters and subscripts.
   - Do not paste the entire source figure as a background image unless the user explicitly asks.

4. Provide run instructions.

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\routegraph_generate.ps1
```

5. Iterate from screenshots.
   - Export a PNG with PowerPoint COM and inspect it when local rendering is available. Otherwise ask the user to return a screenshot.
   - On revision, inspect arrows first, then layout, then text and styling.
   - If revising from a screenshot, read `references/prompts/screenshot_revision.md`.

## Critical Rules

- Arrow logic has highest priority. Wrong source, target, direction, missing critical arrows, or mismatched arrow style are high-severity failures.
- Draw each logical arrow as one continuous PowerPoint shape whenever possible (Minimal Sufficient Object Representation / 对象完整性规范):
  - Every complete straight arrow MUST be ONE native PowerPoint connector bound to source/target boxes (`BeginConnect`/`EndConnect`), with shaft and arrowhead on the same object via native arrowhead attributes (`EndArrowheadStyle` etc.). Never splice a straight arrow from multiple collinear segments.
  - When a vertical straight arrow passes through a horizontal convergence or branching bus line, DO NOT split that vertical arrow into two objects at the intersection. Keep it as one unbroken native bound straight connector (`pass_through` crossing in Diagram Graph).
  - Prefer native PowerPoint elbow connectors (`connector_type: "elbow"`, bound with `BeginConnect`/`EndConnect`) for simple bent L/Z arrows so they follow box movement automatically. Reserve single-shape open `polyline` freeforms for multi-bend routes requiring explicit waypoints (such as outer peripheral channels), and `curve` for smooth cubic arcs.
  - Multi-branch / convergence buses that genuinely require multiple connecting objects must maintain continuous, exact endpoint contact with zero breakpoints and zero collinear overlapping segments.
  - Default connector and arrow line weight is unified at **`1.5 pt`** unless explicitly overridden.
  - Native connectors follow node movement in Office automatically. Freeforms use scene recompilation, with `RG-UpdateGraphEdges` available for live polyline updates. Cubic edits use scene patches and rerendering.
  - Use `Add-LineArrow` for direct straight arrows.
  - Use `Add-ElbowArrow` for simple L-shaped or Z-shaped routes.
  - Use `Add-PolylineArrow` for controlled multi-bend routes.
  - Do not build one logical arrow from several independent `Add-LineSegment` calls plus a final arrowhead unless there is a true branching junction.
  - For dashed arrows, this is mandatory: a dashed route must normally be one shape so the dash pattern is continuous across bends.
- Avoid this old segmented pattern for a single logical arrow:

```powershell
Add-LineSegment
Add-LineSegment
Add-LineArrow
```

- Prefer editable plain text for chemical/subscript-heavy labels:
  - `PM2.5` instead of `PM2.5` with rich text subscripts unless explicitly requested.
  - `NO2`, `SO2`, and `O3` instead of Unicode subscripts.
- Generate standalone special symbols through PowerShell code:

```powershell
$Delta = [char]0x0394
Add-TextBox $slide "$Delta PM2.5 air quality" 340 213 190 22 13 $true $black
```

- Use helper functions consistently: `RGB`, `Add-TextBox`, `Add-Box`, `Add-LineArrow`, `Add-ElbowArrow`, and `Add-PolylineArrow`. Use `Add-LineSegment` only for non-arrow helper lines or true branching trunks.
- Cast PowerPoint COM line weights and freeform coordinates to `[single]` so generated scripts remain compatible with PowerShell 7.
- Keep generated scripts easy to modify. Prefer semantic coordinate variables for complex diagrams.

## Resource Guide

Read only the resource needed for the task:

- `references/powershell_com_conventions.md`: PowerPoint COM helper conventions, layering, colors, fonts, and coordinates.
- `references/diagram_graph.md`: complex-figure analysis, native element selection, graph contract, mixed scenes, local patches and verified movement behavior.
- `references/text_normalization_rules.md`: text, symbols, chemical labels, and encoding-safe notation.
- `references/arrow_topology_review.md`: arrow review checklist and topology failure modes.
- `references/second_pass_review.md`: screenshot-based revision process.
- `references/prompts/structure_to_powershell.md`: guidance for converting a structure plan into PowerShell.
- `references/template_library.md`: professional template library registry, parameter overrides, `academic-monochrome` specification, and extension contract.
- `assets/template_library/registry.json`: central template registry (`academic-monochrome` and future template slots).
- `assets/templates/four_panel_route_template.ps1`: starter for multi-panel technical route diagrams.
- `assets/templates/horizontal_pipeline_template.ps1`: starter for simple horizontal pipelines.
- `assets/templates/pm25_counterfactual_framework.ps1`: detailed PM2.5 counterfactual framework example.
- `assets/templates/continuous_arrow_regression.ps1`: focused regression deck for straight, elbow, multi-bend dashed, and true-branch routes.
- `assets/style_presets/manuscript_clean.json`: restrained manuscript-style colors and typography.
- `assets/examples/`: lightweight examples for expected use cases.
- `assets/examples/photonion_exterior/`: complete instrument exterior example with editable PPTX, preview, scene, palette, validation and reproduction commands.

## Output Contract

When generating a diagram script, include:

1. A brief interpretation of the intended diagram.
2. The arrow topology table.
3. The PowerShell script or a path to the generated `.ps1` file.
4. The run command.
5. The rendered preview and review outcome, or a request for a screenshot when local rendering is unavailable.
