param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'render_diagram.ps1')

function RG-Color([string]$hex) {
    return [int]([Convert]::ToInt32($hex.Substring(0,2),16) + 256*[Convert]::ToInt32($hex.Substring(2,2),16) + 65536*[Convert]::ToInt32($hex.Substring(4,2),16))
}

$payload = Get-Content -LiteralPath $InputPath -Raw -Encoding UTF8 | ConvertFrom-Json
$results = @{}
$app = $null; $pres = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Add(0)
    $pres.PageSetup.SlideWidth = [single]2000
    $pres.PageSetup.SlideHeight = [single]1200
    $slide = $pres.Slides.Add(1, 12)

    foreach ($item in $payload.items) {
        $initW = if ($item.wrap_width) { [single]$item.wrap_width } else { [single]1600 }
        $s = $slide.Shapes.AddTextbox(1, [single]20, [single]20, $initW, [single]40)
        $itemObj = [pscustomobject]@{
            text = $item.text
            rich_text = $item.rich_text
            font_size = $item.font_size
            color = if ($item.color) { $item.color } else { '000000' }
            bold = [bool]$item.bold
            align = if ($item.align) { [int]$item.align } else { 2 }
            padding = @(0, 0, 0, 0)
            font_latin = $item.font_latin
            font_east_asian = $item.font_east_asian
        }
        $latin = if ($item.font_latin) { [string]$item.font_latin } else { 'Times New Roman' }
        $ea = if ($item.font_east_asian) { [string]$item.font_east_asian } else { $null }
        RG-DiagramText $s $itemObj $latin $ea
        $tf = $s.TextFrame
        $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
        if ($item.wrap_width) {
            $tf.WordWrap = -1
            $s.Width = [single]$item.wrap_width
        } else {
            $tf.WordWrap = 0
        }
        $tr = $tf.TextRange
        $maxLineW = [double]$tr.BoundWidth
        $totalH = [double]$tr.BoundHeight
        $paraWidths = @()
        for ($pi = 1; $pi -le $tr.Paragraphs().Count; $pi++) {
            $pw = [double]$tr.Paragraphs($pi).BoundWidth
            $paraWidths += [Math]::Round($pw, 3)
            if ($pw -gt $maxLineW) { $maxLineW = $pw }
        }
        $results[[string]$item.id] = @{
            text_width_pt = [Math]::Round($maxLineW, 3)
            text_height_pt = [Math]::Round($totalH, 3)
            paragraph_widths_pt = $paraWidths
            line_count = [int]$tr.Lines().Count
            backend = 'powerpoint_com'
        }
        $s.Delete()
    }
    $outObj = @{
        schema_version = 'routegraph.text-metrics.v1'
        backend = 'powerpoint_com'
        measurements = $results
    }
    $outObj | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $OutputPath -Encoding UTF8
} finally {
    if ($pres) { $pres.Saved = -1; $pres.Close() }
    if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}
