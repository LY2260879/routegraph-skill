# Photonion instrument exterior

An editable scientific illustration of the Photonion cabinet exterior, reconstructed from a laboratory photograph reviewed by the Agent.

![Photonion exterior rendered in PowerPoint](preview.png)

[Download editable PowerPoint](photonion.pptx) · [Scene JSON](photonion.scene.json) · [Material palette](photonion.style.json) · [Structural validation](validation.json)

## Editable content

The illustration contains 39 named semantic components. These cover the tall and low cabinets, monitor and stand, red upper panel, doors, rack panels, ventilation details, hinges, frame and two visible casters. PowerPoint's Selection Pane exposes component names. Ungroup a component to edit its individual surfaces, then regroup it as needed. The Photonion wordmark is editable text.

The drawing uses the shared Panel and Cuboid geometry, a photo-specific material palette and PowerPoint COM rendering. The generated file has one slide, 37 groups and 313 native shapes, including one text-bearing shape.

## Reproduce

Use Windows, Microsoft PowerPoint, PowerShell and Python 3.10 or later. Run these commands from the repository root with unused output filenames.

```powershell
python scripts/reconstruction/scene.py assets/examples/photonion_exterior/photonion.scene.json --style assets/examples/photonion_exterior/photonion.style.json --out build/photonion-example/photonion.plan.json
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/render_instrument.ps1 -PlanPath build/photonion-example/photonion.plan.json -OutputPath build/photonion-example/photonion.pptx
python scripts/reconstruction/verify.py build/photonion-example/photonion.pptx --scene assets/examples/photonion_exterior/photonion.scene.json --plan build/photonion-example/photonion.plan.json --receipt build/photonion-example/photonion.render.json --out build/photonion-example/photonion.validation.json
```

Rendering also exports `photonion.png` and `photonion.render.json` beside the generated PPTX. The scene and palette contain all geometry and styling needed to reproduce the illustration.

## Reference and review

The scene records the original photograph's SHA256, image dimensions, instrument region and per-component evidence. The photograph remains in the original local project. The downloadable example renders from the bundled scene and palette.

Proportions, cabinet depth, grille patterns and small controls are illustrative. Scientific interpretation covers the visible exterior. The brand lettering approximates the reference. The saved PPTX was rendered for visual review and checked for component presence, bounds, text fit and editable native objects. The validation report includes component comparisons against manually identified reference regions.
