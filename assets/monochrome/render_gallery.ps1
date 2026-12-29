param([Parameter(Mandatory=$true)][string]$BuildDir,[switch]$ReusePlans)
$ErrorActionPreference='Stop'
$dir=[IO.Path]::GetFullPath($BuildDir)
$scripts=Join-Path $PSScriptRoot '../../scripts'
if(-not $ReusePlans) {
    python -B -X utf8 "$PSScriptRoot/compile_gallery.py" $dir
    if($LASTEXITCODE){throw 'Compilation failed'}
}
$target=Join-Path $dir 'RouteGraph-Monochrome.pptx'
if(Test-Path -LiteralPath $target){throw 'Use a new output folder'}
$app=New-Object -ComObject PowerPoint.Application
$deck=$app.Presentations.Add(0)
try {
    $deck.PageSetup.SlideWidth=1100
    $deck.PageSetup.SlideHeight=660
    $issues=@()
    foreach($i in 1..8){
        $stem=Join-Path $dir $i.ToString('00')
        & "$scripts/render_instrument.ps1" -PlanPath "$stem.plan.json" -OutputPath "$stem.pptx" | Out-Null
        python -B -X utf8 "$scripts/reconstruction/verify.py" "$stem.pptx" --scene "$stem.scene.json" --plan "$stem.plan.json" --receipt "$stem.render.json" --out "$stem.validation.json"
        if ($LASTEXITCODE) {$issues+=$i}
        $null=$deck.Slides.InsertFromFile("$stem.pptx",$deck.Slides.Count)
        $deck.Slides.Item($i).Export("$stem.preview.png",'PNG',990,594)
    }
    if($issues.Count){ throw "Review these pages $issues" }
    $deck.SaveAs($target,24)
} finally {
    $deck.Saved=-1
    $deck.Close()
}
