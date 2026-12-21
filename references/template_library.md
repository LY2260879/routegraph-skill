# RouteGraph Professional Template Library

RouteGraph provides a decoupled, extensible template library under `assets/template_library/` that builds directly on the existing `scene.py → render_instrument.ps1 → verify.py` native PowerPoint COM pipeline.

## Design Principles

1. **No duplicate drawing engine**: Templates resolve into standard `routegraph.diagram.v1` scenes and render through the shared PowerPoint COM renderer (`scripts/render_instrument.ps1` + `scripts/render_diagram.ps1` + `scripts/native_arrows.ps1`).
2. **Content-driven minimum sufficient bounding box**: In `content_driven` sizing mode (default for `academic-monochrome` v1.1.0), actual text dimensions are measured natively via PowerPoint COM (`scripts/measure_text.ps1`, with calibrated fallback in `scripts/reconstruction/text_metrics.py`), then combined with four-sided padding (`W_box = W_text,max + P_left + P_right`, `H_box = H_text + P_top + P_bottom`). Content determines box dimensions, box dimensions determine compact spacing, and layout determines overall figure bounds.
3. **Visual & typographic discipline, zero hardcoded domain content**: Templates govern fonts, character Unicode conventions, line weights, arrow styles, padding, sizing coordination, and acceptance checks — never research domain content.
4. **Full parameter overrideability & backward compatibility**: Every visual and layout token can be overridden via spec JSON, scene JSON, or CLI `--override key.path=value`. When `--template` is omitted, all legacy RouteGraph workflows behave identically to prior versions.
5. **100% native editability**: All outputs consist exclusively of editable PowerPoint rectangles, text boxes, native connectors, and open orthogonal polylines (`pictures == 0`, `media_files == 0`, `graphic_frames == 0`).

## Registered Templates

### `academic-monochrome` v1.2.0 (黑白简约技术路线图)

- **Canvas**: Pure white (`#FFFFFF`), compact content-driven outer bounds by default (explicit `canvas.width` / `canvas.height` overrides still supported).
- **Character & Unicode Convention (`typography.dash_convention`)**:
  - Year ranges (`2021-2025`), month ranges (`10-12 月`), numeric/percentage ranges (`P05-P95`, `20%-30%`, `0-5 V`), English compound words (`Pre-pollution`, `Counterfactual-background`, `RNA-seq`), and general hyphens use **ASCII Hyphen `-` (`U+002D`)**.
  - En-dash `–` (`U+2013`) and em-dash `—` (`U+2014`) are forbidden in ranges/compounds and audited directly against OOXML/COM Unicode codepoints.
  - Mathematical minus signs and subtraction operators use **Unicode Minus `−` (`U+2212`)** (e.g., `−23.13 μg/m³`, `PM_{2.5,Obs} − PM_{2.5,MN}`).
- **Typography**: Mixed-script native fonts in the same textbox — Chinese `黑体` (`SimHei`) + Latin/digits `Times New Roman`, native PowerPoint superscripts/subscripts (`_{...}`, `^{...}`, `_{*...*}`), regular default weight, **pure black `#000000`** for both primary and auxiliary text (ensuring high contrast in print/reduction; explicitly overridable via `typography.muted_color`).
- **Unified Border & Arrow Line Weights**:
  - Regular rectangular box border: **`1.5 pt`** (`#000000`, pure white `#FFFFFF` fill, sharp `rect`, no shadow/gradient).
  - Core/highlighted module box border: **`1.5 pt`** (identical to regular boxes; highlighted via **bold title line** `emphasis_mode: "title_bold"` + structural hierarchy rather than thickened borders).
  - Solid connector arrow: **`1.5 pt`** (`#000000`, `0%` transparency, `begin: "none"`, `end: "stealth"`, `w="lg"`, `len="lg"`).
  - Dashed connector arrow: **`1.5 pt`** (`#000000`, `0%` transparency, continuous open orthogonal polyline, `begin: "none"`, `end: "stealth"`, `w="lg"`, `len="lg"`).
  - Auxiliary dashed column divider: **`0.75 pt`** (`#000000`, `dash: "dash"`, `begin: "none"`, `end: "none"`).
  - **Connector Object Integrity**: Straight arrows (including vertical arrows passing through horizontal convergence/branching buses) remain ONE unbroken native bound connector (`cxnSp` + `BeginConnect`/`EndConnect`); simple L/Z bends use native bound elbow connectors (`connector_type: "elbow"`); bus convergence/splitting uses continuous U-collectors and `0.1 pt` invisible anchors for exact, zero-breakpoint, zero-overlap alignment.
- **Padding & Sizing Coordination**:
  - Default four-sided padding: `padding_cm: [0.4, 0.25, 0.4, 0.25]` (`[11.34, 7.09, 11.34, 7.09] pt`).
  - Sibling coordination: single rows use `row_coordination: "uniform_max"`; dual comparison columns coordinate symmetrically (`column_coordination: "auto"`) with row-by-row horizontal alignment (`row_height_coordination: "auto"`); asymmetric 3+ columns size independently to prevent dead whitespace.

## Invocation

### 1. Inspect available templates
```powershell
python scripts/reconstruction/templates.py --list
python scripts/reconstruction/templates.py --info academic-monochrome
python scripts/reconstruction/templates.py --validate-registry
```

### 2. High-level Parametric Route Spec (`routegraph.route-spec.v1`) → Native PPTX + PNG + PDF
```powershell
python scripts/reconstruction/route_layout.py assets/template_library/academic-monochrome/examples/pm25_method_comparison.spec.json --measure-backend com --out build/cmp.scene.json --plan build/cmp.plan.json
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 -PlanPath build/cmp.plan.json -OutputPath build/cmp.pptx -ExportPdf
python scripts/reconstruction/verify.py build/cmp.pptx --scene build/cmp.scene.json --plan build/cmp.plan.json --receipt build/cmp.render.json --out build/cmp.validation.json
```

### 3. Parameter Override Example
```powershell
python scripts/reconstruction/route_layout.py SPEC.json --template academic-monochrome `
  --override node.stroke_width=2.0 `
  --override node.padding_cm=[0.5,0.3,0.5,0.3] `
  --override edge.solid.width=1.5 `
  --override edge.dashed.width=1.25 `
  --override sizing.column_coordination=independent `
  --out build/custom.scene.json --plan build/custom.plan.json
```

### 4. Applying a Template Directly to a Hand-Authored `routegraph.diagram.v1` Scene
```powershell
python scripts/reconstruction/scene.py MY_DIAGRAM.scene.json --template academic-monochrome --out build/my.plan.json
```
