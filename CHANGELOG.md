# Changelog

All notable changes to the RouteGraph Skill are documented in this file.

## [0.5.0] — 2026-12-29

### Editable research galleries and stencils

- Browse eight monochrome routes, six reusable blocks and eight matched green/blue pairs. The two offline HTML galleries include single-slide downloads.
- Fill the Journal A–D content form for a four-panel methods figure. The public example covers building energy demand.
- Search 28 native geometries and eight grouped scientific components. The new stencil field and grid layout support eight workflow patterns.
- Keep the seven existing layout templates, visual presets and defaults. Complex bus and feedback paths may use editable freeforms. Check their endpoints after moving nodes.
- Test stencil handling, gallery builds and journal topology alongside the existing scene tests.

## [0.4.0] — 2026-12-22

### Added — Branding, Bilingual Documentation & Demo Walkthrough
- **Repository Branding & Onboarding**:
  - Added pure-vector SVG monogram icon (`assets/branding/routegraph-icon.svg`), dark/light adaptive README header banners (`routegraph-banner-light.svg` / `routegraph-banner-dark.svg`), and `1280×640` GitHub social preview (`assets/branding/social-preview.png`).
  - Embedded a 1-minute narrated walkthrough demo video (`routegraph-demo.mp4`), added status/release badges, quick-navigation links, a one-prompt Agent installation guide, collapsible technical sections, and a full Simplified Chinese README (`README.zh-CN.md`).

### Added & Changed — Scientific Design Language, Visio Semantic Shapes, Native Vector Icons, Tiered Diagnostics & Black-Box Verification (2026-12-08)
- **Unified Scientific Design Language & 3 Task Modes**:
  - Codified Scientific Logic First, Minimal Sufficient Graphical Representation, Native Editability First, and explicit task mode routing (`reference_reconstruction`, `scientific_design`, `style_redesign`) across `SKILL.md`, `references/design_selection_guide.md`, `docs/routegraph_scientific_design_language.md`, `docs/routegraph_semantic_shape_selection_guide.md`, and `docs/routegraph_black_white_roadmap_design_guide.md`.
  - Extended `scripts/reconstruction/design_advisor.py` with `TASK_MODES`, `classify_task_mode()`, `extract_logical_graph()`, `verify_logical_equivalence()`, and restrained `recommend_node_semantic_shapes()`.
- **Visio-Inspired Semantic Shapes with Empirical PowerPoint COM Connection Sites (`shape_library.json`: 9 → 17 shapes)**:
  - Verified exact Office `MsoAutoShapeType` constants and live COM `ConnectionSiteCount`/coordinates via OOXML + COM probes; wired `parallelogram=64` (`sites 2,3,5,6`), `cylinder=13` (`sites 2,3,4,5`), `predefined_process=65`, `document=67`, `multi_document=68`, `hexagon=70`, `merge_node=73` (`sites 1,3,5,7`, compact circular sizing), `note=16`, `left_bracket=29`, `right_bracket=30` across `diagram.py`, `render_diagram.ps1`, `templates.py`, `layout_extensions.py`, and `route_layout.py` with `SPECIAL_SHAPE_SAFE_AREA` text padding & sizing compensation.
- **Native Vector Scientific Icon Loop Closed (`symbol_library.json`: 6 → 10 items)**:
  - Wired all 8 native vector icons (`icon-vector-data`, `doc`, `model`, `trend`, `pie`, `target`, `loop`, `station`) directly into `route_layout.py` via `node.icon` (`attach_node_icon`), supporting `inside-left`/`inside-right`/`outside-left`/`outside-top` placements with automatic text-padding reservation and native PowerPoint `.Group()` (`group/<id>`) that preserves live bound connector drag-follow (verified via COM probe + `verify_diagram.py:_register_tree()`).
- **Fixed Canvas Merge Order Fix (`design_library.py` & `canvas_library.json`)**:
  - Moved `"canvas"` after `"spacing"` in `compose_design_resources()` and set `compact_canvas: false` on explicit fixed-canvas presets (`16x9`, `4x3`, `a4-landscape`, `thesis-portrait`, `journal-landscape`) so `--canvas` reliably enforces target dimensions.
- **Tiered Quality Diagnostics & Deterministic Safe Geometry Auto-Repair (`verify_diagram.py`)**:
  - Added structured `ERROR` / `WARNING` / `INFO` `diagnostics` (preserving backward-compatible `errors`/`warnings`/`status`), reclassifying legitimate container enclosures, embedded icons, and `ZoneTitle_*` container-header entries as `INFO` while flagging illegal semantic node overlaps as `ERROR` and undersized special shapes as `WARNING`; added geometry-only `suggest_safe_geometry_patch()` honoring `user_locked_boxes`.
- **PowerPoint COM Clipboard Contention Hardening (`scripts/render_instrument.ps1`)**:
  - Diagnosed intermittent `Shapes.Paste : Clipboard is empty` on `charging_collection` (`4/5` baseline → `5/5` post-fix) and mirrored `progressive_pptx.py:copy_native_batch()`'s 3-attempt bounded retry requiring unchanged `slide.Shapes.Count` (zero duplicate paste, zero swallowed errors, never force-killing PowerPoint).
- **Comprehensive Verification Suites, Updated Atlases & Reports**:
  - PM₂.₅ 7-scheme same-content/same-logic COM verification (`scripts/reconstruction/run_pm25_7schemes.py`, 7/7 PASS + 7/7 logical equivalence + 4/4 live COM drag-follow), Pairwise/3-way compatibility tests (`tests/test_pairwise_compatibility.py`, 101/101 Python unit tests PASS; `scripts/reconstruction/run_pairwise_com_matrix.py`, 4/4 COM PASS + 3/3 drag-follow PASS), Independent Fresh-Context AI Agent Black-Box Test across 12 unseen cross-domain cases (`12/12 PASS`, `pictures=0`, `docs/routegraph_agent_blackbox_test_report.md`), updated `02_shape_atlas` (17 shapes) & `07_symbol_atlas` (8 icons + embedded demo), full 77-resource capability matrix (`docs/routegraph_design_resource_capability_matrix.md`), and upgrade report (`docs/routegraph_v2_design_system_upgrade_report.md`).

### Added — Visio-Inspired Design Language, 12 Independent Design Resource Libraries & Scientific Template Expansion (`v2.0.0-dev`, 2026-12-07)
- **Unified Base Design Tokens (`assets/design_library/design_tokens.json`)**:
  - Extracted verbatim from verified RouteGraph v1.2.0 (`1.5 pt` box border & arrow line width, `0.75 pt` dashed divider, SimHei `黑体` + `Times New Roman`, `0.4 / 0.25 cm` padding, `content_driven` sizing, ASCII `-` `U+002D` vs math `−` `U+2212`). All 12 libraries and 7 composable presets inherit these tokens with zero default drift.
- **12 Independent Design Resource Libraries (`assets/design_library/` + `scripts/reconstruction/design_library.py`)**:
  - Strictly decoupled single-responsibility catalogs: `color` (7), `shape` (9), `arrow` (6), `connector` (4), `typography` (4), `container` (5), `layout` (7), `spacing` (3), `symbol` (6), `marker` (5), `annotation` (3), `canvas` (6) — 65 unique resources with ID, applicable scenarios, adjustable parameters, and constraints.
- **7 Composable Visual Style Presets (`assets/design_library/style_presets.json` + `scripts/reconstruction/visual_styles.py`)**:
  - `classic-monochrome`, `modern-monochrome`, `grayscale-hierarchy`, `minimal-outline`, `visio-modular`, `academic-blue-accent`, `academic-green-accent` — assembled purely by referencing resource IDs from the 12 libraries; supports both full preset switching (`--visual-style`) and single-resource swapping (`--color`, `--shape`, `--arrow`, `--connector`, `--typography`, `--container`, `--spacing`, `--marker`, `--annotation`, `--canvas`).
- **6 New Non-Redundant Layout Templates (`assets/template_library/` + `scripts/reconstruction/layout_extensions.py`)**:
  - Preserved `academic-monochrome` v1.2.0 100% untouched; added `modular-zoned`, `horizontal-chevron`, `research-swimlane`, `iterative-feedback`, `hierarchical-tree`, and `input-process-output` (7 templates total).
- **Native PowerPoint Shape & Ornament Extensions (`diagram.py`, `render_diagram.ps1`, `render_instrument.ps1`, `templates.py`, `scene.py`, `route_layout.py`)**:
  - Added native `round_rect` (configurable `corner_radius`), `pill` (`msoShapeFlowchartTerminator`), `diamond`, `chevron`, `pentagon` (`chevron_depth`), left accent bar, 2-zone Visio header-band card (preserving single-frame text editability), stage/step numbering badges, and low-`z_order` Visio background zone containers without breaking slide-level native connector bindings (`BeginConnect`/`EndConnect` auto-follow verified across `box`, `round_rect`, `pill`, `diamond`).
- **AI Autonomous Design Advisor & Selection Guide**:
  - Added `scripts/reconstruction/design_advisor.py` (recognizing all 11 semantic relations and recommending ranked multi-scheme portfolios) and `references/design_selection_guide.md`.
- **Visual Atlases, Real PM2.5 Showcases, Composition Isolation Tests & Full Regressions**:
  - Added `scripts/reconstruction/build_design_atlas.py` (11/11 native PPTX + PNG atlases PASS, `pictures=0`), `scripts/reconstruction/build_showcase_and_tests.py` (2 PM2.5 cases × 5 schemes = 10/10 PASS + 2 comparison boards + overview + 8/8 composition isolation renders & 6/6 invariance assertions PASS + 6/6 cross-domain generalization cases PASS), and `tests/test_visio_design_library.py` (93/93 unit tests PASS + full PowerPoint COM regressions PASS).
  - Added external research report `docs/visio_scientific_roadmap_design_research.md`, iteration report `docs/routegraph_visio_inspired_design_library_report.md`, and Codex audit handoff `docs/routegraph_visio_design_library_codex_handoff.md`.

### Added & Changed — Connector & Arrow Object Integrity (`academic-monochrome` v1.2.0 & core Diagram Graph rules, 2026-12-07)
- **Minimal Sufficient Object Representation (连接线与箭头的对象完整性规范)**:
  - Codified across `SKILL.md`, `references/arrow_topology_review.md`, `references/diagram_graph.md`, and `references/template_library.md`.
  - Extended `scripts/reconstruction/diagram.py` with `crossings[].pass_through` support so straight vertical arrows crossing horizontal convergence/branching buses remain **one unbroken native PowerPoint connector** (`BeginConnect`/`EndConnect`) instead of being split at the intersection.
  - Added automated detection in `diagram.validate()` (and enforcement via `forbid_split_straight_arrows` in `verify_template_compliance()`) warning/failing on degree-2 collinear junctions that splice a straight arrow into multiple objects.
  - Updated `scripts/reconstruction/route_layout.py`:
    - `bus_merge` and `bus_split` emit one unbroken native bound straight connector for any vertically aligned source-target pair (`B1b_MN → B2_XGBoost`, `H2_Prioritize → O2_Cell`, `H2_Pareto → F3`), paired with continuous U-collectors and `0.1 pt` invisible precision anchors (zero visible dots, zero breakpoints, zero collinear overlaps).
    - Non-collinear `direct` box-to-box arrows now emit native bound PowerPoint **elbow connectors** (`connector_type: "elbow"`) that auto-follow box movement in Office.
  - Unified `academic-monochrome` connector/arrow default line weight to **`1.5 pt`** (`edge.solid.width = 1.5`, `edge.dashed.width = 1.5`, `edge.bus.width = 1.5`, matching `node.stroke_width = 1.5` and `diagram.py` default `1.5`; auxiliary dashed divider remains `0.75 pt`).
  - Added 3 dedicated unit tests (86 total) and PowerPoint COM auto-follow regression assertions verifying unbroken pass-through straight connectors and native bound elbow connectors follow box moves automatically.

### Added — Academic Monochrome Typography & Layout Refinement (`academic-monochrome` v1.1.0, 2026-12-07)
- **Content-Driven Minimum Sufficient Bounding Box Engine**:
  - Added `scripts/measure_text.ps1` for batch native PowerPoint COM text measurement (`TextRange.BoundWidth`, `BoundHeight`, per-paragraph widths, line counts) across mixed CJK/Latin fonts, formulas, subscripts/superscripts, and bold/italic runs.
  - Added `scripts/reconstruction/text_metrics.py` providing unified `measure_items(..., backend="auto"|"com"|"heuristic")` with a PowerPoint-calibrated stdlib fallback for Linux CI.
  - Updated `scripts/reconstruction/route_layout.py` to size nodes from measured text bounds plus four-sided padding (`W_box = W_text,max + P_left + P_right`, `H_box = H_text + P_top + P_bottom`), default `padding_cm: [0.4, 0.25, 0.4, 0.25]` (`[11.34, 7.09, 11.34, 7.09] pt`), sibling width coordination (`uniform_max` / `auto` symmetric-vs-independent / `per_node`), row-by-row horizontal alignment, and compact outer canvas bounds.
  - Added first-class declarative comparison layout fields in `route_layout.py`: `show_title`, `column.header`, `column.footer`, `columns.divider`, and `node.highlight`.
- **Character & Unicode Dash Convention**:
  - Added `normalize_dash_characters()` and `audit_text_dashes()` in `scripts/reconstruction/templates.py` enforcing ASCII hyphen `-` (`U+002D`) for year/month/numeric ranges and English/CJK compounds, forbidding en-dash (`U+2013`) and em-dash (`U+2014`) in those contexts, while preserving Unicode mathematical minus `−` (`U+2212`).
  - Added direct OOXML/COM Unicode codepoint auditing in `verify_template_compliance()`.
- **COM Line.Weight Verification & Optional PDF Export**:
  - Extended `RG-DiagramReceipt` in `scripts/render_diagram.ps1` to record actual PowerPoint COM `Line.Weight`, shape bounds, and font names on every node and text shape.
  - Added optional `-ExportPdf` switch to `scripts/render_instrument.ps1` (default off; backward compatible).
  - Added `assets/template_library/academic-monochrome/examples/pm25_method_comparison.spec.json`.
  - Expanded `tests/test_template_library.py` (15 template unit tests, 83 total) and `tests/run_template_regressions.ps1` (7 PowerPoint COM cases including live COM `Line.Weight` and Unicode persistence checks).

### Changed — `academic-monochrome` Template Defaults (v1.0.0 → v1.1.0)
- Unified box border weights to **`1.5 pt`** for both regular and core/highlighted modules (`node.stroke_width = 1.5`, `node.highlight_stroke_width = 1.5`); core modules emphasize via bold title (`node.emphasis_mode = "title_bold"`) and logical hierarchy instead of thickened borders.
- Unified connector arrow weights to **`1.0 pt`** (`edge.solid.width = 1.0`, `edge.dashed.width = 1.0`, `edge.bus.width = 1.0`) with Stealth `w="lg"`, `len="lg"` arrowheads, and added `edge.divider.width = 0.75` (`dash: "dash"`).
- Set auxiliary/subtitle text default color (`typography.muted_color`) to pure black `#000000` for crisp print/reduction legibility (still user-overridable).
- Switched default sizing mode to `sizing.mode = "content_driven"` while preserving `sizing.mode = "canvas_fill"` and explicit user dimension overrides for backward compatibility.

### Added — Professional Template Library Foundation (`academic-monochrome` v1.0.0, 2026-12-07)
- Added decoupled template library under `assets/template_library/` with `registry.json`, `academic-monochrome/template.json`, reference preview, and cross-domain examples.
- Added `scripts/reconstruction/templates.py` and `scripts/reconstruction/route_layout.py` integrated into `scene.py → render_instrument.ps1 → verify.py`.
- Extended `diagram.py`, `scene.py`, `verify_diagram.py`, `native_arrows.ps1`, `render_diagram.ps1`, and `render_instrument.ps1` with optional arrowhead sizing (`sm`/`med`/`lg`), line transparency, node `stroke_width`, dual-script fonts (`Name` + `NameFarEast`), and native PowerPoint rich-text subscripts/superscripts.

## [0.3.0] — 2026-10-27 to 2026-11-16 (Prior Development)
- Added native scientific figure reconstruction (`routegraph.instrument.v1`), Diagram Graph (`routegraph.diagram.v1`), continuous routing, Photonion exterior example, and progressive/multi-cursor playback (`scripts/progressive_pptx.py`).

## [0.1.0] — 2026-05-28
- Initial RouteGraph skill release with PowerShell COM templates and continuous arrow routing conventions.
