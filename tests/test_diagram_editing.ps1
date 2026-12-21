param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$PlanPath,
    [Parameter(Mandatory=$true)][string]$OutputPath
)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../scripts/native_arrows.ps1')
. (Join-Path $PSScriptRoot '../scripts/render_diagram.ps1')
function RG-Color([string]$hex){return [int]([Convert]::ToInt32($hex.Substring(0,2),16)+256*[Convert]::ToInt32($hex.Substring(2,2),16)+65536*[Convert]::ToInt32($hex.Substring(4,2),16))}
$InputPath=[IO.Path]::GetFullPath($InputPath);$OutputPath=[IO.Path]::GetFullPath($OutputPath)
$preview=[IO.Path]::ChangeExtension($OutputPath,'.png')
$report=[IO.Path]::ChangeExtension($OutputPath,'.json')
foreach($path in @($OutputPath,$preview,$report)){if(Test-Path -LiteralPath $path){throw "Refusing overwrite: $path"}}
$plan=Get-Content -LiteralPath $PlanPath -Raw -Encoding UTF8 | ConvertFrom-Json
$hash=(Get-FileHash -LiteralPath $InputPath).Hash
$app=$null;$pres=$null
try {
    $app=New-Object -ComObject PowerPoint.Application
    $pres=$app.Presentations.Open($InputPath,-1,0,0);$slide=$pres.Slides.Item(1)
    $nodes=@{};foreach($node in $plan.diagram.nodes){$nodes[$node.id]=$slide.Shapes.Item('node/'+$node.id)}
    $beforeCount=$slide.Shapes.Count
    $nodes['input'].Left=[single]($nodes['input'].Left+20)
    $nodes['input'].Top=[single]($nodes['input'].Top+15)
    $nodes['return'].Top=[single]($nodes['return'].Top+8)
    $nodes['return'].Left=[single]($nodes['return'].Left+10)
    $trunk=$slide.Shapes.Item('edge/trunk')
    if($trunk.ConnectorFormat.BeginConnectedShape.Name -ne 'node/input'){throw 'Wrong native connector binding'}
    $trunk.Line.BeginArrowheadStyle=5;$trunk.Line.EndArrowheadStyle=3
    $feedback=$slide.Shapes.Item('edge/feedback')
    $feedback.Line.BeginArrowheadStyle=5;$feedback.Line.EndArrowheadStyle=3
    $feedbackId=[int]$feedback.Id
    RG-UpdateGraphEdges $slide $plan.diagram $nodes
    if($feedback.Id -ne $feedbackId){throw 'Same-node-count update replaced the native freeform'}
    if($slide.Shapes.Count -ne $beforeCount){throw 'Edit duplicated or omitted an object'}
    $manifest=RG-DiagramReceipt $slide $plan.diagram $nodes
    $feedbackData=$manifest.edges | Where-Object id -eq 'feedback'
    $first=$feedbackData.points[0];$last=$feedbackData.points[-1]
    if([Math]::Abs($first[1]-405) -gt .1 -or [Math]::Abs($last[0]-125) -gt .1 -or [Math]::Abs($last[1]-199) -gt .1){throw 'Polyline did not follow moved nodes'}
    $pres.SaveAs($OutputPath,24);$pres.Close();$pres=$null
    $pres=$app.Presentations.Open($OutputPath,-1,0,0);$slide=$pres.Slides.Item(1)
    $feedback=$slide.Shapes.Item('edge/feedback');$trunk=$slide.Shapes.Item('edge/trunk')
    if($feedback.Line.BeginArrowheadStyle -ne 5 -or $feedback.Line.EndArrowheadStyle -ne 3 -or $feedback.Line.DashStyle -ne 4){throw 'Freeform endpoint/dash edit lost'}
    if($trunk.Line.BeginArrowheadStyle -ne 5 -or $trunk.Line.EndArrowheadStyle -ne 3){throw 'Connector endpoint edit lost'}
    if($trunk.ConnectorFormat.BeginConnectedShape.Name -ne 'node/input' -or $trunk.ConnectorFormat.BeginConnectionSite -ne 4){throw 'Binding/site lost'}
    $elbow=$slide.Shapes.Item('edge/review')
    if($elbow.ConnectorFormat.Type -ne 2 -or $elbow.ConnectorFormat.EndConnectedShape.Name -ne 'node/return' -or $elbow.ConnectorFormat.EndConnectionSite -ne 1){throw 'Native elbow binding/site lost'}
    if($slide.Shapes.Count -ne $beforeCount){throw 'Save/reopen changed object inventory'}
    $slide.Export($preview,'PNG',1920,1080)
    if((Get-FileHash -LiteralPath $InputPath).Hash -ne $hash){throw 'Input changed'}
    @{status='pass';checks=@('native connector and freeform endpoint styles edited','native connector remains attached after node move','freeform nodes updated in place after node move','one continuous multi-bend dashed path retained','save and reopen preserves edits','object inventory and input preserved');measured=$manifest} | ConvertTo-Json -Depth 30 | Set-Content -LiteralPath $report -Encoding UTF8
} finally {
    if($pres){$pres.Saved=-1;$pres.Close()}
    if($app){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
}
