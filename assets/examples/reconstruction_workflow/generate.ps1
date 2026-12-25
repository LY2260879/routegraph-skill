param([Parameter(Mandatory=$true)][string]$OutputPath)
$ErrorActionPreference = 'Stop'
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
$preview = [IO.Path]::ChangeExtension($OutputPath, '.png')
foreach ($file in @($OutputPath, $preview)) {
  if (Test-Path -LiteralPath $file) { throw "Refusing overwrite: $file" }
}
$null = New-Item -ItemType Directory -Force -Path ([IO.Path]::GetDirectoryName($OutputPath))

function RG-Color([string]$hex) {
  return [int]([Convert]::ToInt32($hex.Substring(0,2),16) + 256 * [Convert]::ToInt32($hex.Substring(2,2),16) + 65536 * [Convert]::ToInt32($hex.Substring(4,2),16))
}

function RG-Text($id, $value, $x, $y, $w, $h, $size, $color, $bold=$false) {
  $s = $slide.Shapes.AddTextbox(1, [single]$x, [single]$y, [single]$w, [single]$h)
  $s.Name = $id
  $tf = $s.TextFrame
  $tf.AutoSize = 0
  $tf.WordWrap = 0
  $tf.MarginLeft = 0
  $tf.MarginRight = 0
  $tf.MarginTop = 0
  $tf.MarginBottom = 0
  $tf.TextRange.Text = $value
  $tf.TextRange.Font.Name = 'Arial'
  $tf.TextRange.Font.Size = [single]$size
  $tf.TextRange.Font.Bold = ([int]$bold) * -1
  $tf.TextRange.Font.Color.RGB = RG-Color $color
  return $s
}

function RG-Box($id, $x, $y, $w, $h, $fill, $border=$null, $borderWeight=1.0, [bool]$dashed=$false) {
  $s = $slide.Shapes.AddShape(1, [single]$x, [single]$y, [single]$w, [single]$h)
  $s.Name = $id
  $s.Fill.ForeColor.RGB = RG-Color $fill
  if ($border) {
    $s.Line.Visible = -1
    $s.Line.ForeColor.RGB = RG-Color $border
    $s.Line.Weight = [single]$borderWeight
    if ($dashed) { $s.Line.DashStyle = 4 }
  } else {
    $s.Line.Visible = 0
  }
  return $s
}

function RG-Arrow($id, $points, $color, $dashed=$false) {
  $b = $slide.Shapes.BuildFreeform(0, [single]$points[0][0], [single]$points[0][1])
  for ($i = 1; $i -lt $points.Count; $i++) {
    $b.AddNodes(0, 0, [single]$points[$i][0], [single]$points[$i][1])
  }
  $s = $b.ConvertToShape()
  $s.Name = $id
  $s.Fill.Visible = 0
  $s.Line.ForeColor.RGB = RG-Color $color
  $s.Line.Weight = [single]2.5
  $s.Line.EndArrowheadStyle = 2
  if ($dashed) { $s.Line.DashStyle = 4 }
  return $s
}

$dot = [char]0x00B7
$times = [char]0x00D7

$app = $null
$pres = $null
try {
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 1280
  $pres.PageSetup.SlideHeight = 740
  $slide = $pres.Slides.Add(1, 12)
  $slide.Background.Fill.ForeColor.RGB = RG-Color 'FFFFFF'

  # Header
  $null = RG-Text 'title' 'From image or text to editable PowerPoint' 40 20 1200 42 29 '172B4D' $true
  $null = RG-Text 'subtitle' 'RouteGraph  /  Unified native PowerPoint COM pipeline for instruments, technical routes and flowcharts' 40 68 1200 24 15 '52627A'

  # Top feedback loop (04 top -> 02A top)
  $null = RG-Arrow 'repair/review-to-02a' @(@(1103.5,160),@(1103.5,112),@(485.5,112),@(485.5,160)) '176B8A' $true
  $null = RG-Text 'repair/label-top' 'Local correction (Path A): patch scene or graph by stable ID, then render again' 535 122 530 22 13 '176B8A'

  # Section headers
  $null = RG-Text 'section/path-a' "PATH A  $dot  INSTRUMENTS & FIGURES" 40 140 280 18 10 '176B8A' $true
  $null = RG-Text 'section/path-b' "PATH B  $dot  TEXT-TO-ROUTE DESIGN  (VISIO-INSPIRED LIBRARY FOR TECHNICAL ROUTES)" 40 374 582 18 10 '5B4BB7' $true

  # Dual-path cards (w=273, h=194)
  $dualCards = @(
    @{
      id='reference'; x=40; y=164; num='01A'; tag='AGENT';
      title='Inspect reference'; color='176B8A'; light='EFF7FA';
      a='Read labels, arrows and panels'; b='Identify visible components'; c='Record uncertain details'
    },
    @{
      id='structure'; x=349; y=164; num='02A'; tag='SCENE / DIAGRAM GRAPH';
      title='Record structure'; color='4B5BB5'; light='F1F2FA';
      a='Instrument scene or topology'; b='Geometry, labels and layers'; c='Keep source evidence'
    },
    @{
      id='text-parse'; x=40; y=398; num='01B'; tag='AGENT';
      title='Parse text and intent'; color='1D6396'; light='EDF4FB';
      a='Extract stages, nodes and flows'; b='Classify scientific task mode'; c='Author structured route-spec'
    },
    @{
      id='visio-layout'; x=349; y=398; num='02B'; tag='VISIO TEMPLATE & LIB';
      title='Compile route layout'; color='644BB5'; light='F4F0FA';
      a="7 templates $times 7 visual styles"; b='12 Visio-inspired libraries'; c='Auto-measure bound connectors'
    }
  )

  foreach ($p in $dualCards) {
    $parts = @()
    $x = $p.x
    $y = $p.y
    $id = $p.id
    $parts += RG-Box "$id/panel" $x $y 273 194 $p.light
    $parts += RG-Text "$id/number" $p.num ($x + 18) ($y + 14) 42 24 16 $p.color $true
    $parts += RG-Text "$id/tag" $p.tag ($x + 60) ($y + 18) 200 18 10 $p.color $true
    $parts += RG-Text "$id/title" $p.title ($x + 18) ($y + 44) 237 30 18.5 '172B4D' $true
    $parts += RG-Box "$id/rule" ($x + 18) ($y + 78) 34 3 $p.color
    $parts += RG-Text "$id/detail-1" $p.a ($x + 18) ($y + 92) 237 22 13.5 '34465F'
    $parts += RG-Text "$id/detail-2" $p.b ($x + 18) ($y + 119) 237 22 13.5 '34465F'
    $parts += RG-Text "$id/detail-3" $p.c ($x + 18) ($y + 146) 237 22 13.5 '34465F'
    $names = [object[]]@($parts | ForEach-Object { $_.Name })
    $g = $slide.Shapes.Range($names).Group()
    $g.Name = "stage/$id"
  }

  # Shared tall cards (y=164, h=428, w=273, midpoint y=378)
  $tallCards = @(
    @{
      id='drawing'; x=658; num='03'; tag='POWERPOINT COM';
      title='Draw native PPT'; color='267466'; light='EFF7F4'; border='C6E2DB';
      b1='Native shapes and rich text';
      b2='Bound straight & elbow arrows';
      b3='Materials and named groups';
      b4='Editable component surfaces';
      cTag='ONE UNIFIED ENGINE';
      c1='Both paths compile to one';
      c2='native PowerPoint COM plan.';
      c3='Zero bitmaps or SVGs.'
    },
    @{
      id='review'; x=967; num='04'; tag='CHECK + AGENT REVIEW';
      title='Render and review'; color='9A6419'; light='FBF6ED'; border='E8D6B5';
      b1='Verify OOXML editability';
      b2='Check structure and labels';
      b3='Inspect overlap and arrows';
      b4='Deliver PPTX, PNG and notes';
      cTag='OPTIONAL PLAYBACK';
      c1='Sequential element reveal';
      c2='or multi-cursor swarm build';
      c3='directly in PowerPoint.'
    }
  )

  foreach ($p in $tallCards) {
    $parts = @()
    $x = $p.x
    $y = 164
    $id = $p.id
    $parts += RG-Box "$id/panel" $x $y 273 428 $p.light
    $parts += RG-Text "$id/number" $p.num ($x + 18) ($y + 14) 30 24 16 $p.color $true
    $parts += RG-Text "$id/tag" $p.tag ($x + 48) ($y + 18) 210 18 10 $p.color $true
    $parts += RG-Text "$id/title" $p.title ($x + 18) ($y + 44) 237 30 19 '172B4D' $true
    $parts += RG-Box "$id/rule" ($x + 18) ($y + 78) 34 3 $p.color
    $parts += RG-Text "$id/detail-1" $p.b1 ($x + 18) ($y + 100) 237 24 14 '34465F'
    $parts += RG-Text "$id/detail-2" $p.b2 ($x + 18) ($y + 132) 237 24 14 '34465F'
    $parts += RG-Text "$id/detail-3" $p.b3 ($x + 18) ($y + 164) 237 24 14 '34465F'
    $parts += RG-Text "$id/detail-4" $p.b4 ($x + 18) ($y + 196) 237 24 14 '34465F'
    $parts += RG-Box "$id/callout-box" ($x + 18) 438 237 132 'FFFFFF' $p.border 1.0
    $parts += RG-Text "$id/callout-tag" $p.cTag ($x + 30) 454 213 18 10 $p.color $true
    $parts += RG-Text "$id/callout-1" $p.c1 ($x + 30) 478 213 20 13 '34465F'
    $parts += RG-Text "$id/callout-2" $p.c2 ($x + 30) 500 213 20 13 '34465F'
    $parts += RG-Text "$id/callout-3" $p.c3 ($x + 30) 528 213 20 13 $p.color $true
    $names = [object[]]@($parts | ForEach-Object { $_.Name })
    $g = $slide.Shapes.Range($names).Group()
    $g.Name = "stage/$id"
  }

  # Flow arrows + bottom feedback loop
  $null = RG-Arrow 'flow/ref-to-structure' @(@(316,261),@(346,261)) '73839B'
  $null = RG-Arrow 'flow/structure-to-drawing' @(@(625,261),@(655,261)) '73839B'
  $null = RG-Arrow 'flow/text-to-layout' @(@(316,495),@(346,495)) '73839B'
  $null = RG-Arrow 'flow/layout-to-drawing' @(@(625,495),@(655,495)) '73839B'
  $null = RG-Arrow 'flow/drawing-to-review' @(@(934,378),@(964,378)) '73839B'
  $null = RG-Arrow 'repair/review-to-02b' @(@(1103.5,596),@(1103.5,650),@(485.5,650),@(485.5,596)) '644BB5' $true
  $null = RG-Text 'repair/label-bottom' 'Local correction (Path B): patch route-spec or layout by stable ID, then render again' 530 616 540 22 13 '644BB5'

  # Footer
  $null = RG-Box 'footer/rule' 40 684 1200 1 'DCE3EC'
  $null = RG-Text 'footer/priorities' 'Structure first. Native editability next. Visual polish after verification.' 40 696 1200 24 14.5 '52627A'

  # Speaker notes
  $slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = 'Dual-path RouteGraph workflow. Path A handles reference reconstruction for scientific instruments and figures via Scene / Diagram Graph, with top feedback loop patching scene or graph by stable ID. Path B handles text-to-route design for technical routes and flowcharts using 7 layout templates, 7 visual styles and 12 Visio-inspired libraries, with bottom feedback loop patching route-spec or layout by stable ID. Both paths converge on the same native PowerPoint COM pipeline with zero bitmaps or SVGs.'

  $pres.SaveAs($OutputPath, 24)
  $slide.Export($preview, 'PNG', 2560, 1480)
  Write-Output "PPTX=$OutputPath`nPREVIEW=$preview"
} finally {
  if ($pres) { $pres.Close() }
  if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}
