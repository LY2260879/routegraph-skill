param(
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [string]$PythonExecutable='python'
)
$ErrorActionPreference='Stop'
$repo=Split-Path $PSScriptRoot -Parent
$out=[IO.Path]::GetFullPath($OutputDirectory)
if(Test-Path -LiteralPath $out){throw 'Choose a fresh output directory'}
$null=New-Item -ItemType Directory -Path $out
function Invoke-GraphPython([string[]]$Arguments) {
    & $PythonExecutable @Arguments
    if($LASTEXITCODE -ne 0){throw "Python command failed: $Arguments"}
}
Invoke-GraphPython @((Join-Path $PSScriptRoot 'make_diagram_cases.py'),$out)
function Render-GraphCase($name,$scenePath) {
    $planPath=Join-Path $out ($name+'.plan.json')
    Invoke-GraphPython @((Join-Path $repo 'scripts/reconstruction/scene.py'),$scenePath,'--out',$planPath)
    & (Join-Path $repo 'scripts/render_instrument.ps1') -PlanPath $planPath -OutputPath (Join-Path $out ($name+'.pptx'))
    Invoke-GraphPython @((Join-Path $repo 'scripts/reconstruction/verify.py'),(Join-Path $out ($name+'.pptx')),'--scene',$scenePath,'--plan',$planPath,'--receipt',(Join-Path $out ($name+'.render.json')),'--out',(Join-Path $out ($name+'.validation.json')))
}
foreach($name in @('workflow','topology','tissue-study')) {
    Render-GraphCase $name (Join-Path $out ($name+'.scene.json'))
}
foreach($name in @('workflow','topology')) {
    $repaired=Join-Path $out ($name+'.repaired.scene.json')
    Invoke-GraphPython @((Join-Path $repo 'scripts/reconstruction/scene.py'),(Join-Path $out ($name+'.scene.json')),'--patch',(Join-Path $out ($name+'.patch.json')),'--out',$repaired)
    Render-GraphCase ($name+'.repaired') $repaired
}
& (Join-Path $PSScriptRoot 'test_diagram_editing.ps1') -InputPath (Join-Path $out 'topology.pptx') -PlanPath (Join-Path $out 'topology.plan.json') -OutputPath (Join-Path $out 'topology.live-edited.pptx')
Write-Output "Diagram regression artifacts: $out"
