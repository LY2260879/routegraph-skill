# Windows integration test: move, resize and relabel each new master in an unsaved slide.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$lib=Get-Content -LiteralPath "$root/assets/design_library/shape_library.json" -Encoding utf8 -Raw | ConvertFrom-Json
$app=New-Object -ComObject PowerPoint.Application
$pres=$app.Presentations.Add(0)
try {
    $count=0
    foreach($item in $lib.items) {
        if (-not $item.ooxml_preset) {continue}
        $slide=$pres.Slides.Add($pres.Slides.Count+1,12)
        $n=$slide.Shapes.AddShape([int]$item.ppt_shape_type.id,220,150,180,72)
        $n.TextFrame.AutoSize=0
        $n.TextFrame.TextRange.Text='Test'
        $edges=@{}
        foreach($side in 'top','left','bottom','right'){
            $site=[int]$item.connection_sites.$side
            $edge=$slide.Shapes.AddConnector(1,220,150,600,450)
            $edge.ConnectorFormat.BeginConnect($n,$site)
            $edges[$side]=$edge
        }
        foreach($step in 0,1) {
            if($step) {
                $n.Left=245; $n.Top=162; $n.Width=212; $n.Height=88
                $n.TextFrame.TextRange.Text='Edit'
            }
            $positions=@{top=@(0.5,0);left=@(0,0.5);bottom=@(0.5,1);right=@(1,0.5)}
            foreach($side in $edges.Keys){
                $edge=$edges[$side]
                $cf=$edge.ConnectorFormat
                if ($cf.BeginConnected -ne -1 -or $cf.BeginConnectedShape.Id -ne $n.Id -or $cf.BeginConnectionSite -ne [int]$item.connection_sites.$side) {throw "Binding failed $($item.id) $side"}
                $pos=$positions[$side]
                if ($item.port_offsets.$side) {$pos=$item.port_offsets.$side}
                # The free endpoint is below and to the right of every tested site.
                $dx=[Math]::Abs([double]$edge.Left-($n.Left+$n.Width*$pos[0]))
                $dy=[Math]::Abs([double]$edge.Top-($n.Top+$n.Height*$pos[1]))
                if ($dx -gt 0.3 -or $dy -gt 0.3) {throw "Port mismatch $($item.id) $side ($dx, $dy)"}
                $count++
            }
        }
    }
    if($count -ne 128) {throw "Expected 128 site checks, got $count"}
    Write-Output "$count native site checks passed"
} finally {
    $pres.Saved=-1
    $pres.Close()
}
