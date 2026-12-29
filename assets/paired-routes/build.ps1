param([Parameter(Mandatory=$true)][string]$BuildDir,[switch]$ReusePlans)
$ErrorActionPreference='Stop'
$d=[IO.Path]::GetFullPath($BuildDir)
$scripts=Join-Path $PSScriptRoot '../../scripts'
$null=New-Item -ItemType Directory -Force -Path $d
$app=New-Object -ComObject PowerPoint.Application
$hold=$app.Presentations.Add(0)
try {
    foreach($family in 'G','B'){
        $target=Join-Path $d $(if($family -eq 'G'){'Academic-Green-Modular.pptx'}else{'Horizontal-Chevron-Blue.pptx'})
        if(Test-Path -LiteralPath $target){throw 'Choose a new build directory'}
        $deck=$app.Presentations.Add(0)
        try {
            if($family -eq 'G'){$deck.PageSetup.SlideWidth=860;$deck.PageSetup.SlideHeight=790}
            else{$deck.PageSetup.SlideWidth=1152;$deck.PageSetup.SlideHeight=648}
            foreach($i in 1..8){
                $key=$family+$i.ToString('00')
                $stem=Join-Path $d $key
                if(-not $ReusePlans){
                    python -B -X utf8 "$PSScriptRoot/compile_pairs.py" $d --only $key
                    if($LASTEXITCODE){throw "Compile error $key"}
                }
                & "$scripts/render_instrument.ps1" -PlanPath "$stem.plan.json" -OutputPath "$stem.pptx" | Out-Null
                python -B -X utf8 "$scripts/reconstruction/verify.py" "$stem.pptx" --scene "$stem.scene.json" --plan "$stem.plan.json" --receipt "$stem.render.json" --out "$stem.validation.json"
                if($LASTEXITCODE){throw "Verification error $key"}
                $null=$deck.Slides.InsertFromFile("$stem.pptx",$deck.Slides.Count)
                $deck.Slides.Item($i).Export("$stem.preview.png",'PNG',[int]$deck.PageSetup.SlideWidth,[int]$deck.PageSetup.SlideHeight)
            }
            $deck.SaveAs($target,24)
        } finally {$deck.Saved=-1; $deck.Close()}
    }
} finally {$hold.Saved=-1; $hold.Close()}
