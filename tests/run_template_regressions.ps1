param(
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [string]$PythonExecutable='python'
)
$ErrorActionPreference='Stop'
$repo=Split-Path $PSScriptRoot -Parent
$out=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $out){ throw 'Choose a fresh output directory; regression artifacts are never overwritten' }
$null=New-Item -ItemType Directory -Path $out

function Invoke-TplPython([string[]]$Arguments) {
    & $PythonExecutable @Arguments
    if($LASTEXITCODE -ne 0){ throw "Python command failed: $($Arguments -join ' ')" }
}

function Run-SpecCase([string]$Name, [string]$SpecPath, [string[]]$ExtraArgs=@(), [switch]$ExportPdf) {
    $scenePath = Join-Path $out ($Name + '.scene.json')
    $planPath  = Join-Path $out ($Name + '.plan.json')
    $pptxPath  = Join-Path $out ($Name + '.pptx')
    $rcptPath  = Join-Path $out ($Name + '.render.json')
    $valPath   = Join-Path $out ($Name + '.validation.json')
    $layoutArgs = @((Join-Path $repo 'scripts/reconstruction/route_layout.py'), $SpecPath, '--measure-backend', 'com', '--out', $scenePath, '--plan', $planPath) + $ExtraArgs
    Invoke-TplPython $layoutArgs
    if($ExportPdf) {
        & (Join-Path $repo 'scripts/render_instrument.ps1') -PlanPath $planPath -OutputPath $pptxPath -ExportPdf
    } else {
        & (Join-Path $repo 'scripts/render_instrument.ps1') -PlanPath $planPath -OutputPath $pptxPath
    }
    if($LASTEXITCODE -ne 0){ throw "PowerPoint render failed for $Name" }
    Invoke-TplPython @((Join-Path $repo 'scripts/reconstruction/verify.py'), $pptxPath, '--scene', $scenePath, '--plan', $planPath, '--receipt', $rcptPath, '--out', $valPath)
}

Write-Host "=== 1. Validate Template Registry ==="
Invoke-TplPython @((Join-Path $repo 'scripts/reconstruction/templates.py'), '--validate-registry')

$exDir = Join-Path $repo 'assets/template_library/academic-monochrome/examples'

Write-Host "=== 2. Case 1: PM2.5 Counterfactual SHAP Roadmap (Content-Driven v1.1.0) ==="
Run-SpecCase 'pm25_reproduction' (Join-Path $exDir 'pm25_counterfactual.spec.json') -ExportPdf

Write-Host "=== 3. Case 2: PM2.5 Method Comparison (Dual-Column + Divider + Dash Unicode) ==="
Run-SpecCase 'pm25_method_comparison' (Join-Path $exDir 'pm25_method_comparison.spec.json') -ExportPdf

Write-Host "=== 4. Case 3: Cross-Domain Biomedical Drug Discovery ==="
Run-SpecCase 'biomedical_cross_domain' (Join-Path $exDir 'biomedical_drug_discovery.spec.json')

Write-Host "=== 5. Case 4: Asymmetric Multi-Column Solid-State Materials ==="
Run-SpecCase 'asymmetric_materials' (Join-Path $exDir 'asymmetric_materials.spec.json')

Write-Host "=== 6. Case 5: Custom Style, Padding & Line Weight Overrides ==="
Run-SpecCase 'custom_overrides' (Join-Path $exDir 'pm25_counterfactual.spec.json') @(
    '--override', 'node.stroke_width=2.5',
    '--override', 'node.padding_cm=[0.55,0.3,0.55,0.3]',
    '--override', 'edge.solid.width=1.75',
    '--override', 'edge.dashed.width=1.25',
    '--override', 'edge.dashed.end=triangle',
    '--override', 'edge.dashed.end_width=med',
    '--override', 'edge.dashed.end_length=med'
)

Write-Host "=== 7. Case 6: Direct diagram.v1 + Native Bound Elbow Connector With --template academic-monochrome ==="
$directScene = Join-Path $out 'direct_diagram.scene.json'
$directPlan  = Join-Path $out 'direct_diagram.plan.json'
$directPptx  = Join-Path $out 'direct_diagram.pptx'
$directRcpt  = Join-Path $out 'direct_diagram.render.json'
$directVal   = Join-Path $out 'direct_diagram.validation.json'
@'
{
  "schema_version": "routegraph.diagram.v1",
  "canvas": [960, 440],
  "nodes": [
    {"id": "src", "box": [80, 100, 220, 64], "text": "原料前驱体 Li_{2}CO_{3}"},
    {"id": "mid", "box": [380, 100, 220, 64], "text": "2021-2025 烧结 850 °C"},
    {"id": "dst", "box": [680, 220, 220, 64], "text": "电导率 σ > 10^{−3} S·cm^{−1}"}
  ],
  "edges": [
    {"id": "e1", "kind": "connector", "source": {"node": "src", "port": "right"}, "target": {"node": "mid", "port": "left"}, "style_key": "solid"},
    {"id": "e2_elbow", "kind": "connector", "connector_type": "elbow", "source": {"node": "mid", "port": "right"}, "target": {"node": "dst", "port": "top"}, "style_key": "solid"},
    {"id": "fb", "kind": "polyline", "source": {"node": "dst", "port": "bottom"}, "target": {"node": "src", "port": "bottom"}, "style_key": "dashed", "route": {"orthogonal": true, "waypoints": [[790, 350], [190, 350]]}}
  ]
}
'@ | Set-Content -LiteralPath $directScene -Encoding UTF8
Invoke-TplPython @((Join-Path $repo 'scripts/reconstruction/scene.py'), $directScene, '--template', 'academic-monochrome', '--out', $directPlan)
& (Join-Path $repo 'scripts/render_instrument.ps1') -PlanPath $directPlan -OutputPath $directPptx
Invoke-TplPython @((Join-Path $repo 'scripts/reconstruction/verify.py'), $directPptx, '--scene', $directScene, '--plan', $directPlan, '--receipt', $directRcpt, '--out', $directVal)

Write-Host "=== 8. Case 7: Real PowerPoint COM Object Integrity, Auto-Follow, Line.Weight & Unicode Persistence ==="
. (Join-Path $repo 'scripts/native_arrows.ps1')
. (Join-Path $repo 'scripts/render_diagram.ps1')
function RG-Color([string]$hex){return [int]([Convert]::ToInt32($hex.Substring(0,2),16)+256*[Convert]::ToInt32($hex.Substring(2,2),16)+65536*[Convert]::ToInt32($hex.Substring(4,2),16))}

$roadmapPptx = Join-Path $out 'pm25_reproduction.pptx'
$srcPptx = Join-Path $out 'pm25_method_comparison.pptx'
$editedPptx = Join-Path $out 'pm25_method_comparison_edited.pptx'
$editedPng  = Join-Path $out 'pm25_method_comparison_edited.png'
$editReport = Join-Path $out 'pm25_method_comparison_edited.report.json'

$app=$null; $pres=$null
try {
    $app = New-Object -ComObject PowerPoint.Application

    # 8a. Verify unbroken pass-through vertical straight connector in pm25_reproduction.pptx + auto-follow on box move
    $pres = $app.Presentations.Open($roadmapPptx, -1, 0, 0)
    $s1 = $pres.Slides.Item(1)
    $passEdge = $s1.Shapes.Item('edge/A01_Inputs_to_Model-pass')
    if($passEdge.Connector -ne -1){ throw "A01 pass-through edge is not a native PowerPoint connector" }
    if($passEdge.ConnectorFormat.BeginConnectedShape.Name -ne 'node/B1b_MN' -or $passEdge.ConnectorFormat.EndConnectedShape.Name -ne 'node/B2_XGBoost'){
        throw "Pass-through vertical arrow not bound directly from B1b_MN to B2_XGBoost"
    }
    if([Math]::Abs($passEdge.Line.Weight - 1.5) -gt 0.05){ throw "Pass-through arrow Line.Weight expected 1.5, got $($passEdge.Line.Weight)" }
    if($passEdge.Line.EndArrowheadStyle -ne 4 -or $passEdge.Line.EndArrowheadWidth -ne 3 -or $passEdge.Line.EndArrowheadLength -ne 3){
        throw "Pass-through arrow lost Stealth lg/lg"
    }
    # Move B2_XGBoost downward +10pt and confirm bound connector follows automatically
    $xgb = $s1.Shapes.Item('node/B2_XGBoost')
    $origH = $passEdge.Height
    $xgb.Top = [single]($xgb.Top + 10)
    if([Math]::Abs(($passEdge.Height - $origH) - 10) -gt 1.0){ throw "Bound pass-through connector did not auto-follow moved B2_XGBoost" }
    $pres.Saved = -1; $pres.Close(); $pres=$null

    # 8b. Verify native bound elbow connector in direct_diagram.pptx auto-follows box move
    $pres = $app.Presentations.Open($directPptx, -1, 0, 0)
    $sd = $pres.Slides.Item(1)
    $el = $sd.Shapes.Item('edge/e2_elbow')
    if($el.Connector -ne -1 -or $el.ConnectorFormat.Type -ne 2){ throw "e2_elbow is not a native PowerPoint elbow connector" }
    if($el.ConnectorFormat.BeginConnectedShape.Name -ne 'node/mid' -or $el.ConnectorFormat.EndConnectedShape.Name -ne 'node/dst'){ throw "Elbow connector binding mismatch" }
    $dst = $sd.Shapes.Item('node/dst'); $origElW = $el.Width
    $dst.Left = [single]($dst.Left + 15)
    if([Math]::Abs(($el.Width - $origElW) - 15) -gt 1.5){ throw "Bound elbow connector did not auto-follow moved dst box" }
    $pres.Saved = -1; $pres.Close(); $pres=$null

    # 8c. Verify pm25_method_comparison.pptx COM Line.Weight (1.5pt boxes, 1.5pt arrows, 0.75pt divider), Unicode & save/reopen persistence
    $pres = $app.Presentations.Open($srcPptx, -1, 0, 0)
    $slide = $pres.Slides.Item(1)
    $beforeCount = $slide.Shapes.Count

    $r3 = $slide.Shapes.Item('node/R3_CFBuild')
    $l3 = $slide.Shapes.Item('node/L3_ActualInput')
    $a02 = $slide.Shapes.Item('edge/A02_L1_L2')
    $div = $slide.Shapes.Item('edge/Divider_1_0')
    if([Math]::Abs($r3.Line.Weight - 1.5) -gt 0.05){ throw "R3 initial COM Line.Weight expected 1.5, got $($r3.Line.Weight)" }
    if([Math]::Abs($l3.Line.Weight - 1.5) -gt 0.05){ throw "L3 initial COM Line.Weight expected 1.5, got $($l3.Line.Weight)" }
    if([Math]::Abs($a02.Line.Weight - 1.5) -gt 0.05){ throw "A02 initial COM Line.Weight expected 1.5, got $($a02.Line.Weight)" }
    if([Math]::Abs($div.Line.Weight - 0.75) -gt 0.05){ throw "Divider initial COM Line.Weight expected 0.75, got $($div.Line.Weight)" }

    $r3Text = $r3.TextFrame.TextRange.Text
    if($r3Text.IndexOf([char]0x2013) -ge 0 -or $r3Text.IndexOf([char]0x2014) -ge 0){ throw "Forbidden en/em-dash found in COM text" }
    if($r3Text.IndexOf('2021-2025') -lt 0 -or $r3Text.IndexOf('10-12') -lt 0){ throw "ASCII hyphen ranges missing in COM text" }

    $r4Text = $slide.Shapes.Item('node/R4_CFSHAP').TextFrame.TextRange.Text
    if($r4Text.IndexOf([char]0x2212) -lt 0){ throw "Unicode math minus U+2212 missing in R4 formula" }

    # Live native edits + save/reopen
    $r3.Line.Weight = [single]2.0
    $r3.TextFrame.TextRange.Paragraphs(1).Text = '历史环境反事实情景构建（已修订）'
    $origLeft = $r3.Left
    $r3.Left = [single]($origLeft + 6)

    $pres.SaveAs($editedPptx, 24)
    $pres.Close(); $pres=$null

    $pres = $app.Presentations.Open($editedPptx, -1, 0, 0)
    $slide = $pres.Slides.Item(1)
    if($slide.Shapes.Count -ne $beforeCount){ throw "Object count changed after live edit" }
    $r3Re = $slide.Shapes.Item('node/R3_CFBuild')
    if([Math]::Abs($r3Re.Line.Weight - 2.0) -gt 0.05){ throw "Edited Line.Weight did not persist" }
    if($r3Re.TextFrame.TextRange.Text -notmatch '已修订'){ throw "Edited text did not persist" }
    if([Math]::Abs($r3Re.Left - ($origLeft + 6)) -gt 0.5){ throw "Moved shape position did not persist" }
    $r4ReText = $slide.Shapes.Item('node/R4_CFSHAP').TextFrame.TextRange.Text
    if($r4ReText.IndexOf([char]0x2212) -lt 0){ throw "Unicode math minus U+2212 lost after save/reopen" }

    $slide.Export($editedPng, 'PNG', 1920, 1440)
    @{
        status = 'pass'
        shape_count = $slide.Shapes.Count
        verified_initial_com_weights = @{ R3_box = 1.5; L3_box = 1.5; A02_arrow = 1.5; A01_pass_arrow = 1.5; Center_divider = 0.75 }
        checks = @(
            'verified A01_Inputs_to_Model-pass is ONE unbroken native bound straight connector (B1b_MN -> B2_XGBoost) that auto-follows B2_XGBoost move',
            'verified native bound elbow connector e2_elbow (Type=2) auto-follows moved target box',
            'verified initial COM Line.Weight 1.5pt boxes, 1.5pt arrows, 0.75pt divider',
            'verified COM native Unicode text has ASCII hyphen U+002D in 2021-2025 & 10-12 and math minus U+2212 in formulas',
            'live edited R3 border weight 1.5pt -> 2.0pt, title text, and position +6pt; save/reopen persisted cleanly with zero rasterization'
        )
    } | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $editReport -Encoding UTF8
} finally {
    if($pres){ $pres.Saved = -1; $pres.Close() }
    if($app){ [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}

Write-Host "Template library v1.2.0 regressions PASS: $out"
