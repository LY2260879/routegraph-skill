param([Parameter(Mandatory=$true)][string]$BuildDir,[string[]]$Keys=@('J03'),[string]$ContentFile)
$ErrorActionPreference='Stop'
$d=[IO.Path]::GetFullPath($BuildDir)
$scripts=Join-Path $PSScriptRoot '../../scripts'
$target=Join-Path $d 'Journal-ABCD.pptx'
if((Test-Path -LiteralPath $d) -and (Get-ChildItem -LiteralPath $d -Force)){throw 'Choose an empty directory'}
$null=New-Item -ItemType Directory -Force -Path $d
$app=New-Object -ComObject PowerPoint.Application
$deck=$app.Presentations.Add(0)
try {
    $deck.PageSetup.SlideWidth=1325
    $deck.PageSetup.SlideHeight=321
    if($ContentFile){$Keys=@('Custom')}
    foreach($key in $Keys){
        if($key -notmatch '^[A-Za-z0-9_-]+$'){throw 'Invalid key'}
        $stem=Join-Path $d $key
        if($ContentFile){
            python -B -X utf8 "$PSScriptRoot/compile_journal.py" $d --content $ContentFile
        }else{
            python -B -X utf8 "$PSScriptRoot/compile_journal.py" $d --only $key
        }
        if($LASTEXITCODE){throw "Compile error $key"}
        & "$scripts/render_instrument.ps1" -PlanPath "$stem.plan.json" -OutputPath "$stem.pptx" | Out-Null
        python -B -X utf8 "$scripts/reconstruction/verify.py" "$stem.pptx" --scene "$stem.scene.json" --plan "$stem.plan.json" --receipt "$stem.render.json" --out "$stem.validation.json"
        if($LASTEXITCODE){throw "Verification error $key"}
        $null=$deck.Slides.InsertFromFile("$stem.pptx",$deck.Slides.Count)
        $deck.Slides.Item($deck.Slides.Count).Export("$stem.preview.png",'PNG',1325,321)
    }
    $deck.SaveAs($target,24)
} finally {$deck.Saved=-1; $deck.Close()}
