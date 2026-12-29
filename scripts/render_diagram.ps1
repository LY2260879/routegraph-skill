# Loaded by the existing renderer. All geometry remains native PowerPoint objects.
function RG-DiagramText($shape,$item,$font,$eaFont=$null) {
    if($null -eq $item.text -and $null -eq $item.rich_text) { return }
    $tf=$shape.TextFrame
    $tf.AutoSize=0; $tf.WordWrap=0
    if($item.padding -and $item.padding.Count -eq 4) {
        $tf.MarginLeft=[single]$item.padding[0]; $tf.MarginTop=[single]$item.padding[1]
        $tf.MarginRight=[single]$item.padding[2]; $tf.MarginBottom=[single]$item.padding[3]
    } else {
        $tf.MarginLeft=3; $tf.MarginRight=3; $tf.MarginTop=1; $tf.MarginBottom=1
    }
    if($item.vertical_align) {
        $anchors=@{top=1;middle=3;bottom=4}
        if($anchors.ContainsKey([string]$item.vertical_align)) { $tf.VerticalAnchor=[int]$anchors[[string]$item.vertical_align] }
    }
    $latinName=$(if($item.font_latin){[string]$item.font_latin}else{[string]$font})
    $eaName=$(if($item.font_east_asian){[string]$item.font_east_asian}elseif($eaFont){[string]$eaFont}else{$null})
    if($item.rich_text -and $item.rich_text.Count -gt 0) {
        $paraTexts=@()
        foreach($p in $item.rich_text) {
            $sb = New-Object System.Text.StringBuilder
            foreach($r in $p.runs) { [void]$sb.Append([string]$r.text) }
            $paraTexts += $sb.ToString()
        }
        $tr=$tf.TextRange
        $tr.Text=($paraTexts -join "`r")
        $tr.Font.Name=$latinName
        if($eaName){ $tr.Font.NameFarEast=$eaName }
        for($pi=1; $pi -le $item.rich_text.Count; $pi++) {
            $pSpec=$item.rich_text[$pi-1]
            $para=$tr.Paragraphs($pi)
            $para.Font.Name=$latinName
            if($eaName){ $para.Font.NameFarEast=$eaName }
            $para.Font.Size=[single]$pSpec.font_size
            $para.Font.Color.RGB=RG-Color $pSpec.color
            $para.Font.Bold=([int][bool]$pSpec.bold)*-1
            $para.Font.Italic=([int][bool]$pSpec.italic)*-1
            if($pSpec.align){ $para.ParagraphFormat.Alignment=[int]$pSpec.align }
            $para.ParagraphFormat.SpaceBefore=[single]$(if($null -ne $pSpec.space_before){$pSpec.space_before}else{0})
            $para.ParagraphFormat.SpaceAfter=[single]0
            $offset=0
            foreach($r in $pSpec.runs) {
                $rText=[string]$r.text
                $rLen=$rText.Length
                if($rLen -gt 0) {
                    $cr=$para.Characters(($offset+1), $rLen)
                    if($r.latin_font){ $cr.Font.Name=[string]$r.latin_font }
                    if($r.east_asian_font){ $cr.Font.NameFarEast=[string]$r.east_asian_font }
                    if($r.font_size){ $cr.Font.Size=[single]$r.font_size }
                    if($r.color){ $cr.Font.Color.RGB=RG-Color $r.color }
                    $cr.Font.Bold=([int][bool]$r.bold)*-1
                    $cr.Font.Italic=([int][bool]$r.italic)*-1
                    if($r.subscript){ $cr.Font.Subscript=-1 }
                    if($r.superscript){ $cr.Font.Superscript=-1 }
                }
                $offset += $rLen
            }
        }
        return
    }
    $tf.TextRange.Text=[string]$item.text
    $tf.TextRange.Font.Name=$latinName
    if($eaName){ $tf.TextRange.Font.NameFarEast=$eaName }
    $tf.TextRange.Font.Size=[single]$(if($item.font_size){$item.font_size}else{14})
    $tf.TextRange.Font.Color.RGB=RG-Color $(if($item.color){$item.color}else{'172B4D'})
    $tf.TextRange.Font.Bold=([int][bool]$item.bold)*-1
    if($item.align){$tf.TextRange.ParagraphFormat.Alignment=[int]$item.align}
}

function RG-DiagramShape($slide,$item) {
    $b=$item.box
    if($item.kind -eq 'freeform') {
        $first=$item.path[0].point
        $builder=$slide.Shapes.BuildFreeform(1,[single]($b[0]+$first[0]*$b[2]),[single]($b[1]+$first[1]*$b[3]))
        foreach($command in @($item.path | Select-Object -Skip 1)) {
            $p=$command.point
            if($command.command -eq 'cubic') {
                $c1=$command.control1; $c2=$command.control2
                $builder.AddNodes(1,1,[single]($b[0]+$c1[0]*$b[2]),[single]($b[1]+$c1[1]*$b[3]),[single]($b[0]+$c2[0]*$b[2]),[single]($b[1]+$c2[1]*$b[3]),[single]($b[0]+$p[0]*$b[2]),[single]($b[1]+$p[1]*$b[3]))
            } else {$builder.AddNodes(0,0,[single]($b[0]+$p[0]*$b[2]),[single]($b[1]+$p[1]*$b[3]))}
        }
        if($item.closed){$builder.AddNodes(0,0,[single]($b[0]+$first[0]*$b[2]),[single]($b[1]+$first[1]*$b[3]))}
        $shape=$builder.ConvertToShape()
    } else {
        $type=switch($item.kind){
            alternate_process {62}
            internal_storage {66}
            manual_input {71}
            manual_operation {72}
            offpage {74}
            punched_card {75}
            punched_tape {76}
            extract {81}
            merge {82}
            stored_data {83}
            delay {84}
            sequential_storage {85}
            magnetic_disk {86}
            direct_storage {87}
            display {88}
            offline_storage {139}
            round_rect {5}
            pill {69}
            diamond {4}
            parallelogram {64}
            cylinder {13}
            predefined_process {65}
            document {67}
            multi_document {68}
            hexagon {70}
            merge_node {73}
            note {16}
            left_bracket {29}
            right_bracket {30}
            pentagon {51}
            chevron {52}
            block_arrow {33}
            ribbon {45}
            ellipse {9}
            default {1}
        }
        $shape=$slide.Shapes.AddShape($type,[single]$b[0],[single]$b[1],[single]$b[2],[single]$b[3])
        if($item.kind -eq 'round_rect' -and $null -ne $item.corner_radius -and $shape.Adjustments.Count -ge 1) {
            $shape.Adjustments.Item(1)=[single]$item.corner_radius
        }
        if(($item.kind -eq 'chevron' -or $item.kind -eq 'pentagon') -and $null -ne $item.chevron_depth -and $shape.Adjustments.Count -ge 1) {
            $shape.Adjustments.Item(1)=[single]$item.chevron_depth
        }
        if($item.kind -eq 'cylinder' -and $null -ne $item.cylinder_cap -and $shape.Adjustments.Count -ge 1) {
            $shape.Adjustments.Item(1)=[single]$item.cylinder_cap
        }
    }
    if($item.fill){
        $shape.Fill.Visible=-1;$shape.Fill.Solid();$shape.Fill.ForeColor.RGB=RG-Color $item.fill
        if($null -ne $item.fill_transparency){ $shape.Fill.Transparency=[single]$item.fill_transparency }
    }else{$shape.Fill.Visible=0}
    if($item.gradient){
        $shape.Fill.TwoColorGradient(1,1)
        $shape.Fill.ForeColor.RGB=RG-Color $item.gradient[0]
        $shape.Fill.BackColor.RGB=RG-Color $item.gradient[1]
    }
    if($item.stroke){
        $shape.Line.Visible=-1
        $shape.Line.ForeColor.RGB=RG-Color $item.stroke
        if($item.stroke_width){ $shape.Line.Weight=[single]$item.stroke_width }
        if($item.stroke_dash){
            $dashes=@{solid=1;round_dot=3;dash=4;dash_dot=5;long_dash=7}
            $shape.Line.DashStyle=[int]$dashes[[string]$item.stroke_dash]
        }
    }else{$shape.Line.Visible=0}
    if($null -ne $item.shadow -and (-not [bool]$item.shadow)){ $shape.Shadow.Visible=0 }
    if($item.rotation){$shape.Rotation=[single]$item.rotation}
    return $shape
}

function RG-RenderDiagram($slide,$graph,$font,$eaFont=$null) {
    $nodeShapes=@{}; $objects=@{}
    foreach($node in $graph.nodes) {
        if($node.kind -eq 'component'){$s=$slide.Shapes.Item('component/'+$node.component_id)}
        else{$s=RG-DiagramShape $slide $node; $s.Name='node/'+$node.id}
        RG-DiagramText $s $node $font $eaFont
        $s.AlternativeText=($node | ConvertTo-Json -Depth 20 -Compress)
        $nodeShapes[$node.id]=$s; $objects[$node.id]=$s
    }
    foreach($item in $graph.texts) {
        $b=$item.box
        $s=$slide.Shapes.AddTextbox(1,[single]$b[0],[single]$b[1],[single]$b[2],[single]$b[3])
        $s.Name='text/'+$item.id; RG-DiagramText $s $item $font $eaFont; $objects[$item.id]=$s
    }
    foreach($edge in $graph.edges) {
        $pts=$edge.points
        if($edge.kind -eq 'connector') {
            $type=if($edge.connector_type -eq 'elbow'){2}else{1}
            $s=$slide.Shapes.AddConnector($type,[single]$pts[0][0],[single]$pts[0][1],[single]$pts[-1][0],[single]$pts[-1][1])
            $s.ConnectorFormat.BeginConnect($nodeShapes[$edge.source.node],[int]$edge.source_site)
            $s.ConnectorFormat.EndConnect($nodeShapes[$edge.target.node],[int]$edge.target_site)
        }elseif($edge.kind -eq 'curve'){$s=RG-CubicPath $slide $pts $edge.route.controls}
        else{$s=RG-OpenPath $slide $pts}
        $s.Name='edge/'+$edge.id
        $s.AlternativeText=($edge | ConvertTo-Json -Depth 20 -Compress)
        RG-EndpointStyle $s $edge.style; $objects[$edge.id]=$s
    }
    # Keep connections editable by retaining nodes at slide level. Tags record semantic groups.
    foreach($group in $graph.groups) {
        foreach($member in $group.members){
            if($objects.ContainsKey($member)){$objects[$member].Tags.Add('routegraph_group',[string]$group.id)}
            else{$slide.Shapes.Item('panel/'+$member).Tags.Add('routegraph_group',[string]$group.id)}
        }
    }
    foreach($item in @(@($graph.nodes)+@($graph.texts)+@($graph.edges) | Sort-Object z_order)) {
        $objects[$item.id].ZOrder(0)
    }
    # Optional native PowerPoint Group() for icon+node assemblies (verified in COM to preserve bound connectors!)
    foreach($group in $graph.groups) {
        if($group.native_group -and $group.members.Count -ge 2) {
            $names = @()
            foreach($member in $group.members) {
                if($objects.ContainsKey($member)) { $names += $objects[$member].Name }
            }
            if($names.Count -ge 2) {
                $gObj = $slide.Shapes.Range([object[]]$names).Group()
                $gObj.Name = 'group/' + [string]$group.id
            }
        }
    }
    return $nodeShapes
}

function RG-DiagramReceipt($slide,$graph,$nodeShapes) {
    $edges=@(); $texts=@(); $nodes=@()
    foreach($node in $graph.nodes) {
        if($node.kind -eq 'component') { continue }
        $s=$nodeShapes[$node.id]
        $lw = if($s.Line.Visible -ne 0){ [double]$s.Line.Weight } else { $null }
        $nodes += @{
            id = $node.id
            kind = $(if($node.kind){[string]$node.kind}else{'box'})
            left = [Math]::Round([double]$s.Left, 3)
            top = [Math]::Round([double]$s.Top, 3)
            width = [Math]::Round([double]$s.Width, 3)
            height = [Math]::Round([double]$s.Height, 3)
            line_visible = ($s.Line.Visible -ne 0)
            line_weight = $lw
        }
    }
    foreach($edge in $graph.edges) {
        $s=$slide.Shapes.Item('edge/'+$edge.id)
        $entry=@{id=$edge.id; type=[int]$s.Type; connector=($s.Connector -eq -1); begin=[int]$s.Line.BeginArrowheadStyle; end=[int]$s.Line.EndArrowheadStyle; begin_width=[int]$s.Line.BeginArrowheadWidth; begin_length=[int]$s.Line.BeginArrowheadLength; end_width=[int]$s.Line.EndArrowheadWidth; end_length=[int]$s.Line.EndArrowheadLength; dash=[int]$s.Line.DashStyle; weight=[double]$s.Line.Weight; color=$s.Line.ForeColor.RGB; transparency=$s.Line.Transparency}
        if($s.Connector -eq -1) {
            $cf=$s.ConnectorFormat
            $entry.source=$cf.BeginConnectedShape.Name; $entry.target=$cf.EndConnectedShape.Name
            $entry.source_site=[int]$cf.BeginConnectionSite; $entry.target_site=[int]$cf.EndConnectionSite
        } else {
            $entry.nodes=[int]$s.Nodes.Count
            $entry.points=@(for($i=1;$i -le $s.Nodes.Count;$i++){
                $p=$s.Nodes.Item($i).Points
                ,@([double]$p.GetValue(1,1),[double]$p.GetValue(1,2))
            })
        }
        $edges+=$entry
    }
    foreach($item in @($graph.nodes)+@($graph.texts)) {
        if($null -eq $item.text){continue}
        $s=if($nodeShapes.ContainsKey($item.id)){$nodeShapes[$item.id]}else{$slide.Shapes.Item('text/'+$item.id)}
        $tr=$s.TextFrame.TextRange
        $texts+=@{
            id=$item.id
            text=$tr.Text
            shape_width=[Math]::Round([double]$s.Width, 3)
            shape_height=[Math]::Round([double]$s.Height, 3)
            bound_width=[Math]::Round([double]$tr.BoundWidth, 3)
            bound_height=[Math]::Round([double]$tr.BoundHeight, 3)
            font_latin=[string]$tr.Font.Name
            font_east_asian=[string]$tr.Font.NameFarEast
            overflow=($tr.BoundWidth -gt $s.Width+1 -or $tr.BoundHeight -gt $s.Height+1)
        }
    }
    return @{nodes=$nodes; edges=$edges; texts=$texts}
}
