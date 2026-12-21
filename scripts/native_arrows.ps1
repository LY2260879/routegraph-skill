# Shared native path implementation. Segment 0 is msoSegmentLine.
function RG-OpenPath($slide, $points) {
    if($points.Count -lt 2) { throw 'Open path needs at least two points' }
    $builder=$slide.Shapes.BuildFreeform(0,[single]$points[0][0],[single]$points[0][1])
    for($i=1; $i -lt $points.Count; $i++) {
        $builder.AddNodes(0,0,[single]$points[$i][0],[single]$points[$i][1])
    }
    $shape=$builder.ConvertToShape()
    $shape.Fill.Visible=0
    return $shape
}

function RG-EndpointStyle($shape,$style) {
    $arrows=@{none=1;triangle=2;open=3;stealth=4;diamond=5;oval=6}
    $arrowSizes=@{sm=1;med=2;lg=3}
    $dashes=@{solid=1;round_dot=3;dash=4;dash_dot=5;long_dash=7}
    $shape.Line.BeginArrowheadStyle=[int]$arrows[[string]$style.begin]
    $shape.Line.EndArrowheadStyle=[int]$arrows[[string]$style.end]
    $shape.Line.BeginArrowheadLength=$(if($style.begin_length){[int]$arrowSizes[[string]$style.begin_length]}else{2})
    $shape.Line.BeginArrowheadWidth=$(if($style.begin_width){[int]$arrowSizes[[string]$style.begin_width]}else{2})
    $shape.Line.EndArrowheadLength=$(if($style.end_length){[int]$arrowSizes[[string]$style.end_length]}else{2})
    $shape.Line.EndArrowheadWidth=$(if($style.end_width){[int]$arrowSizes[[string]$style.end_width]}else{2})
    $shape.Line.DashStyle=[int]$dashes[[string]$style.dash]
    $shape.Line.Weight=[single]$style.width
    $shape.Line.ForeColor.RGB=RG-Color $style.color
    if($null -ne $style.transparency) { $shape.Line.Transparency=[single]$style.transparency }
    if($null -ne $style.shadow -and (-not [bool]$style.shadow)) { $shape.Shadow.Visible=0 }
}

function RG-CubicPath($slide,$points,$controls) {
    $a=$points[0];$b=$points[-1];$c=$controls[0];$d=$controls[1]
    $builder=$slide.Shapes.BuildFreeform(1,[single]$a[0],[single]$a[1])
    $builder.AddNodes(1,1,[single]$c[0],[single]$c[1],[single]$d[0],[single]$d[1],[single]$b[0],[single]$b[1])
    $shape=$builder.ConvertToShape();$shape.Fill.Visible=0
    return $shape
}

function RG-GraphPort($shape,$node,$name) {
    $definition=$node.ports.$name
    $side=if($definition){[string]$definition.side}else{[string]$name}
    $fraction=if($definition -and $null -ne $definition.fraction){[double]$definition.fraction}else{0.5}
    $point=switch($side) {
        top { @(($shape.Left+$shape.Width*$fraction),$shape.Top) }
        left { @($shape.Left,($shape.Top+$shape.Height*$fraction)) }
        bottom { @(($shape.Left+$shape.Width*$fraction),($shape.Top+$shape.Height)) }
        right { @(($shape.Left+$shape.Width),($shape.Top+$shape.Height*$fraction)) }
        default { throw 'Unknown graph port' }
    }
    $cx=$shape.Left+$shape.Width/2; $cy=$shape.Top+$shape.Height/2
    $px=$point[0]-$cx; $py=$point[1]-$cy
    $angle=$shape.Rotation*[Math]::PI/180
    return @(($cx+$px*[Math]::Cos($angle)-$py*[Math]::Sin($angle)),($cy+$px*[Math]::Sin($angle)+$py*[Math]::Cos($angle)))
}

function RG-UpdateGraphEdges($slide,$graph,$nodeShapes) {
    # Connectors follow bound nodes in Office. Freeforms require this explicit update.
    if(@($graph.edges | Where-Object kind -eq 'curve').Count) { throw 'Cubic control edits use the scene patch and render workflow' }
    $nodes=@{}
    foreach($node in $graph.nodes){$nodes[$node.id]=$node}
    foreach($edge in $graph.edges) {
        $shape=$slide.Shapes.Item('edge/'+$edge.id)
        if($edge.kind -eq 'connector') { continue }
        $a=RG-GraphPort $nodeShapes[$edge.source.node] $nodes[$edge.source.node] $edge.source.port
        $b=RG-GraphPort $nodeShapes[$edge.target.node] $nodes[$edge.target.node] $edge.target.port
        $points=@($edge.points | ForEach-Object { ,@([double]$_[0],[double]$_[1]) })
        $oldStart=$points[0]; $oldEnd=$points[-1]
        if($edge.route.orthogonal -and $points.Count -gt 2) {
            if($points[1][0] -eq $oldStart[0]){$points[1][0]=$a[0]}else{$points[1][1]=$a[1]}
            if($points[-2][0] -eq $oldEnd[0]){$points[-2][0]=$b[0]}else{$points[-2][1]=$b[1]}
        }
        # A formerly straight orthogonal edge needs a fresh dogleg after a move.
        if($edge.route.orthogonal -and $points.Count -eq 2 -and $a[0] -ne $b[0] -and $a[1] -ne $b[1]) {
            $sourceNode=$nodes[$edge.source.node];$targetNode=$nodes[$edge.target.node]
            $sourcePort=$sourceNode.ports.($edge.source.port);$targetPort=$targetNode.ports.($edge.target.port)
            $sourceSide=if($sourcePort){$sourcePort.side}else{$edge.source.port}
            $targetSide=if($targetPort){$targetPort.side}else{$edge.target.port}
            $horizontalStart=$sourceSide -in @('left','right')
            $horizontalEnd=$targetSide -in @('left','right')
            if($horizontalStart -and $horizontalEnd) {
                $middle=($a[0]+$b[0])/2
                $points=@($a,@($middle,$a[1]),@($middle,$b[1]),$b)
            } elseif(-not $horizontalStart -and -not $horizontalEnd) {
                $middle=($a[1]+$b[1])/2
                $points=@($a,@($a[0],$middle),@($b[0],$middle),$b)
            } elseif($horizontalStart){$points=@($a,@($b[0],$a[1]),$b)}
            else{$points=@($a,@($a[0],$b[1]),$b)}
            $oldName=$shape.Name; $oldZ=$shape.ZOrderPosition
            $lineState=@{begin=[int]$shape.Line.BeginArrowheadStyle;end=[int]$shape.Line.EndArrowheadStyle;bw=[int]$shape.Line.BeginArrowheadWidth;bl=[int]$shape.Line.BeginArrowheadLength;ew=[int]$shape.Line.EndArrowheadWidth;el=[int]$shape.Line.EndArrowheadLength;dash=[int]$shape.Line.DashStyle;weight=$shape.Line.Weight;color=$shape.Line.ForeColor.RGB;transparency=$shape.Line.Transparency;alt=$shape.AlternativeText}
            $shape.Delete(); $shape=RG-OpenPath $slide $points; $shape.Name=$oldName
            RG-EndpointStyle $shape $edge.style
            $shape.Line.BeginArrowheadStyle=$lineState.begin;$shape.Line.EndArrowheadStyle=$lineState.end
            $shape.Line.BeginArrowheadWidth=$lineState.bw;$shape.Line.BeginArrowheadLength=$lineState.bl
            $shape.Line.EndArrowheadWidth=$lineState.ew;$shape.Line.EndArrowheadLength=$lineState.el
            $shape.Line.DashStyle=$lineState.dash;$shape.Line.Weight=[single]$lineState.weight
            $shape.Line.ForeColor.RGB=$lineState.color;$shape.Line.Transparency=[single]$lineState.transparency;$shape.AlternativeText=$lineState.alt
            while($shape.ZOrderPosition -gt $oldZ){$shape.ZOrder(3)}
        } else {
            $points[0]=$a; $points[-1]=$b
            for($i=0;$i -lt $points.Count;$i++) {
                $shape.Nodes.SetPosition(($i+1),[single]$points[$i][0],[single]$points[$i][1])
            }
        }
        $edge.points=$points
    }
}
