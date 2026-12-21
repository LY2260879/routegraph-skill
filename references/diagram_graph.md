# Diagram Graph and local repairs

Use this model for multi-panel routes, explicit bends and composite scientific figures. The existing commands dispatch on `schema_version`. Historical Instrument Scene JSON and template parameters keep their entry points.

```powershell
python scripts/reconstruction/scene.py FIGURE.scene.json --out NEW.plan.json
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 -PlanPath NEW.plan.json -OutputPath NEW.pptx
python scripts/reconstruction/verify.py NEW.pptx --scene FIGURE.scene.json --plan NEW.plan.json --receipt NEW.render.json --out NEW.validation.json
python scripts/reconstruction/scene.py FIGURE.scene.json --patch REPAIR.patch.json --out REPAIRED.scene.json
```

Compile and render the repaired scene using the same commands. Choose fresh output paths. Patches carry the source scene SHA256 and a reason for each change. The original scene remains reproducible.

## Agent interpretation and construction

Record `figure_analysis` with figure types, reading order, panels, legend, text hierarchy, principal connections and front/back order. One figure can contain process, instrument and data panels. Use source pixel coordinates in `source_region`. Keep complete text strings, including deliberate line breaks. Record illegible text and uncertain arrow directions in `uncertainties` with `source_region` and `question`.

Crop dense regions, enlarge them, trace each route from one terminal to the other, then recheck cross-region connections on the full figure. A fold is a bend within one route. A crossing needs a connectivity decision. An enclosure edge, pipe wall, beam, annotation leader and flow edge have different meanings even when their colors coincide. At low-resolution intersections, retain the ambiguity and inspect the crop before assigning a target.

Choose editable elements from the visible geometry. Rectangles and ellipses cover panels, controls and particles. A closed freeform covers an irregular face or organic outline. Separate front, side and top faces permit independent materials and occlusion. Repeated components can share one authored contour with separate stable instance IDs. Use a real open cubic when curvature is visible, with two explicit control points. Use native block arrows and curved band arrows for broad flow symbols.

`construction_steps` records `id`, `targets`, `operation`, `reason`, optional earlier `depends_on` step IDs and `source_region`. It explains the Agent's element choices. Rendering uses the compiled geometry and `z_order`. `occlusion` declares `front` and `back` object IDs and validates their layer order. These fields allow review and correction of the construction plan. They provide no automatic image segmentation or scientific inference.

## Minimal contract

All coordinates use drawing points. IDs are globally unique across panels, nodes, text blocks, edges and groups. IDs have no slash. A compact example is under `assets/examples/complex_diagram/`.

```json
{
  "schema_version": "routegraph.diagram.v1",
  "canvas": [600, 300],
  "nodes": [
    {"id": "a", "box": [30, 50, 120, 40], "text": "Source", "fill": "EEF4FA"},
    {"id": "b", "box": [400, 160, 120, 40], "text": "Target", "fill": "EEF4FA"}
  ],
  "edges": [{
    "id": "transfer", "kind": "polyline",
    "source": {"node": "a", "port": "right"},
    "target": {"node": "b", "port": "left"},
    "route": {"orthogonal": true, "waypoints": [[270, 70], [270, 180]]},
    "style": {"color": "7957A3", "width": 1.8, "dash": "dash", "begin": "none", "end": "triangle"}
  }]
}
```

`panels` have `id`, `box`, `fill` and optional provenance. `texts` have `id`, `text`, `box`, `font_size`, `bold`, `color`, `panel`, `z_order` and optional hierarchy metadata. `nodes` have `id`, `box`, `kind`, optional text, fill/gradient/stroke, panel and provenance. Supported node kinds include `box`, `round_rect`, `pill`, `diamond`, `parallelogram`, `cylinder`, `predefined_process`, `document`, `multi_document`, `hexagon`, `merge_node`, `note`, `chevron`, `pentagon`, `left_bracket`, `right_bracket`, `junction`, `ellipse`, `block_arrow`, `ribbon`, `freeform` and `component`. `ribbon` uses the editable curved-right block arrow. Native midpoint connector bindings (`BeginConnect`/`EndConnect`) are verified across `box`, `round_rect`, `pill`, `diamond`, `parallelogram` (sites `2,3,5,6`), `cylinder` (sites `2,3,4,5`), `predefined_process`, `document`, `multi_document`, `hexagon`, `merge_node` (sites `1,3,5,7`), `note`, and `junction`. Graph groups default to semantic tag membership; setting `native_group: true` on an icon+node group emits a real PowerPoint `<p:grpSp>` (`group/<id>`) whose bound connectors still auto-follow when the group is dragged. Instrument components continue using physical native groups.

`freeform.path` contains one `move`, then `line` or `cubic` commands. Each command has a normalized local `point`. A cubic also has `control1` and `control2`. `closed` closes a filled contour. Native cubic controls use `msoEditingCorner`. `msoEditingAuto` can replace specified handles or flatten a two-node curve, so inspect the serialized path.

Edges have stable IDs, `source`, `target`, `kind`, route, style, layer, meaning and source region. Each endpoint names a node and port. Default ports are top, left, bottom and right. Named `ports` use `side` and optional `fraction`. Explicit `cross_panel: true` records a connection between different panel IDs. `edge_styles` can describe the current reference legend, with per-edge `style` overrides.

Supported endpoint names are none, triangle, open, stealth, diamond and oval. Supported dash names are solid, round_dot, dash, dash_dot and long_dash. The arrow direction follows path order and native begin/end styles. Reverse the source/target and waypoint order when the geometric route itself must reverse.

## Native connector and freeform behavior

| Representation | PowerPoint object and movement |
|---|---|
| `connector`, straight or elbow | One native connector bound with BeginConnect/EndConnect. Rectangle sites follow Office order top 1, left 2, bottom 3, right 4. Office updates bound endpoints when nodes move. Office owns elbow routing. |
| `polyline` | One open freeform with line segments and native endpoint arrow styles. Explicit bends preserve the reference route. Scene recompilation updates ports and adjacent orthogonal legs. `RG-UpdateGraphEdges` also updates a live polyline after node movement. |
| `curve` | One open cubic freeform with two absolute control points. Local endpoint/control changes use a scene patch and rerender. Direct node movement in PowerPoint requires this explicit update workflow. |

Native bindings currently support midpoint ports on graph rectangles and junction rectangles. Fractional ports and instrument component contacts use freeforms. Native connection sites and freeform coordinates are distinct capabilities. Automatic intersection checks cover straight and explicit polyline routes, including collinear overlap warnings. Office-routed elbows, cubic intersections and detailed occlusion require preview review.

An orthogonal explicit route retains its interior waypoints and adjusts the entry and exit legs to the node ports. A resulting diagonal among interior waypoints is rejected for correction. Routing preserves the supplied geometry. The Agent checks obstacles and chooses revised waypoints where needed.

Branches and merges follow the Minimal Sufficient Object Representation rule:
- Never split a complete straight box-to-box arrow merely because a horizontal convergence/branching bus crosses it. Keep the vertical straight arrow as ONE unbroken native bound connector (`BeginConnect`/`EndConnect`) and declare the T-contact in `crossings` with `connected: true` and `pass_through: "<unbroken_edge_id>"`.
- Simple bent box-to-box arrows prefer native bound elbow connectors (`kind: "connector"`, `connector_type: "elbow"`). Multi-bend outer channels use one continuous open `polyline`.
- True non-collinear branches and merges use explicit precision `junction` anchors and separately named incident edges with exact endpoint alignment and zero collinear overlap. `validate()` warns on degree-2 collinear junctions that unnecessarily split a straight arrow. `crossings` records two `edges`, a `point` and boolean `connected` (plus optional `pass_through` for unbroken pass-through arrows). Geometric proximity alone does not create a scientific connection.

`instruments` can embed existing Instrument Scenes on the shared canvas, preserving components, assemblies, geometry, projection and materials. Their group IDs receive the instrument instance prefix. A graph `component` node references `component_id` and its compiled bounds. Paths can then use that component's ports. The existing NativeReference checksum and editable-object checks still apply. Relative paths are resolved from the owning scene file.

## Repairs and checks

Graph patches (`routegraph.diagram-patch.v1`) require exact `source_scene_sha256` (computed by `diagram.digest(scene)`, matching the scene file being patched) and a `changes` array where each entry carries `collection`, `id`, `set` (or `translate` for groups), and an evidence-based `reason`:

```json
{
  "schema_version": "routegraph.diagram-patch.v1",
  "source_scene_sha256": "<64-hex-sha256-of-canonical-scene>",
  "changes": [
    {
      "collection": "nodes",
      "id": "D1_Threshold",
      "set": {"text": "PCE ≥ 25% 且湿热老化\n1000 h 保持率 ≥ 92%？"},
      "reason": "Update screening threshold per user revision"
    }
  ]
}
```

Collection defaults to `nodes`. Groups use `translate: [dx,dy]` to move their nodes, panels and text, plus interior waypoints whose two endpoint nodes belong to the group. Edges can change endpoints, route, representation and styles. `action: add` creates an explicit new stable object and extends its expected inventory. A patch cannot reuse an existing ID.

Instrument patches retain `component_id`. Moving a component moves its label and leader anchors. Parametric geometry changes recompute the component bounds when the patch omits them. Panel feature coordinates remain explicit geometry, so include proportionally adjusted features when resizing a detailed panel. Label text and annotation text can be repaired directly.

Preflight checks references, stable IDs, full text block types, inventory, endpoint existence, port sites, path geometry, branch/merge degrees, cross-panel declarations and declared occlusion. It reports unresolved crossings, route/text intersections and source ambiguities. The renderer measures text overflow. The verifier (`verify_diagram.py`) inspects actual OOXML path commands, native arrow properties, source/target object IDs and sites (including nodes inside native `group/<id>` icon assemblies), counts, colors, widths, COM receipts and save hashes, and emits tiered `ERROR` / `WARNING` / `INFO` `diagnostics` (distinguishing legitimate container/icon/header-entry overlaps from illegal semantic node collisions) plus optional deterministic geometry-only repair patches (`suggest_safe_geometry_patch`). Agent review compares rendered appearance and scientific relationships with the reference.

Run the existing integration regression and the focused graph edit test on Windows with PowerPoint. The edit test takes the generated topology case, changes both native endpoint styles, moves nodes, updates a continuous dashed path, saves, reopens and verifies the results.
