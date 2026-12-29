param([Parameter(Mandatory=$true)][string]$BuildDir, [switch]$UseExistingPlans)
$ErrorActionPreference='Stop'
$dir=[IO.Path]::GetFullPath($BuildDir)
if (-not $UseExistingPlans) {
    python -B -X utf8 "$PSScriptRoot/reconstruction/build_stencil_atlas.py" $dir --measure-backend com
    if ($LASTEXITCODE) { throw 'Atlas compilation failed' }
}
$target=Join-Path $dir 'RouteGraph-Stencils.pptx'
if (Test-Path -LiteralPath $target) { throw "Output already exists: $target" }
$app=New-Object -ComObject PowerPoint.Application
$deck=$app.Presentations.Add(0)
try {
    $deck.PageSetup.SlideWidth=1152
    $deck.PageSetup.SlideHeight=648
    foreach($i in 1..12) {
        $stem=Join-Path $dir $i.ToString("00")
        & "$PSScriptRoot/render_instrument.ps1" -PlanPath "$stem.plan.json" -OutputPath "$stem.pptx"
        python -B -X utf8 "$PSScriptRoot/reconstruction/verify.py" "$stem.pptx" --scene "$stem.scene.json" --plan "$stem.plan.json" --receipt "$stem.render.json" --out "$stem.validation.json"
        if ($LASTEXITCODE) { throw "Verification failed on page $i" }
        $added=$deck.Slides.InsertFromFile("$stem.pptx",$deck.Slides.Count)
        if ($added -ne 1) { throw "Failed to import page $i" }
    }
    $deck.SaveAs($target,24)
} finally {
    $deck.Saved=-1
    $deck.Close()
}
