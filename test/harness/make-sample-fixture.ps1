# Builds the public sample deck test/fixtures/sample/sample.pptx with PowerPoint
# itself (Windows + Office) and saves PowerPoint's own render of every slide:
#   test/fixtures/sample/ground-truth/slide-NN.png  (960x540)
# Everything in it is synthetic, so the deck and its renders are committed and
# anyone can run `npm run test:visual` and `npm run test:slim` against them.
# (make-p0-fixture.ps1 builds a second deck for transparency / radius / shadow.)
#
# Usage:  powershell -ExecutionPolicy Bypass -File test/harness/make-sample-fixture.ps1
# After running, remove your name from the file: python test/harness/scrub-fixture.py test/fixtures/sample/sample.pptx
$ErrorActionPreference = 'Stop'
$root = Resolve-Path (Join-Path $PSScriptRoot '..\fixtures\sample')
$gt = Join-Path $root 'ground-truth'
New-Item -ItemType Directory -Force $gt | Out-Null
$pptxPath = Join-Path $root 'sample.pptx'
$photo = Join-Path $root 'photo.png'

function RGB([int]$r, [int]$g, [int]$b) { return $r + 256 * $g + 65536 * $b }

$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Add(-1)   # with a window: PowerPoint only loads its SmartArt layouts then
try {
  $pres.PageSetup.SlideWidth = 960
  $pres.PageSetup.SlideHeight = 540
  $blank = $pres.SlideMaster.CustomLayouts.Item(7)

  function NewSlide($title) {
    $s = $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
    $t = $s.Shapes.AddTextbox(1, 20, 8, 900, 30)
    $t.TextFrame.TextRange.Text = $title
    $t.TextFrame.TextRange.Font.Name = 'Arial'
    $t.TextFrame.TextRange.Font.Size = 18
    $t.Name = 'Title'
    return $s
  }
  function Box($s, $type, $x, $y, $w, $h, $color, $name) {
    $sh = $s.Shapes.AddShape($type, $x, $y, $w, $h)
    $sh.Fill.ForeColor.RGB = $color
    $sh.Line.Visible = 0
    $sh.Name = $name
    return $sh
  }
  function Text($s, $x, $y, $w, $h, $text, $size, $name) {
    $t = $s.Shapes.AddTextbox(1, $x, $y, $w, $h)
    $t.Name = $name
    $t.TextFrame.WordWrap = -1
    $t.TextFrame.TextRange.Text = $text
    $t.TextFrame.TextRange.Font.Name = 'Arial'
    $t.TextFrame.TextRange.Font.Size = $size
    return $t
  }

  # ---------------- Slide 1: text styling ----------------
  $s = NewSlide 'Sample 1 - Text'
  $t = Text $s 40 60 420 60 'Bold, italic and underline' 28 'Mixed styles'
  $t.TextFrame.TextRange.Characters(1, 4).Font.Bold = -1
  $t.TextFrame.TextRange.Characters(7, 6).Font.Italic = -1
  $t.TextFrame.TextRange.Characters(18, 9).Font.Underline = -1
  $t = Text $s 40 130 420 50 'Whole line in italic' 28 'Italic line'
  $t.TextFrame.TextRange.Font.Italic = -1
  $t.TextFrame.TextRange.Font.Color.RGB = (RGB 200 60 30)
  $t = Text $s 40 200 420 120 "Left aligned`rCentered line`rRight aligned" 22 'Alignment'
  $t.TextFrame.TextRange.Paragraphs(2).ParagraphFormat.Alignment = 2
  $t.TextFrame.TextRange.Paragraphs(3).ParagraphFormat.Alignment = 3
  $t.Line.Visible = -1; $t.Line.ForeColor.RGB = (RGB 180 180 180)
  $t = Text $s 40 350 420 150 "First bullet`rSecond bullet`rThird bullet" 22 'Bullets'
  $t.TextFrame.TextRange.ParagraphFormat.Bullet.Visible = -1
  $t = Text $s 500 60 420 60 '+1,000  000  2.50  E=mc2  H2O' 26 'Numbers and scripts'
  $t.TextFrame.TextRange.Characters(24, 1).Font.Superscript = -1
  $t.TextFrame.TextRange.Characters(28, 1).Font.Subscript = -1
  $t = Text $s 500 130 420 60 'WIDE LETTER SPACING' 22 'Spacing'
  $t.TextFrame2.TextRange.Font.Spacing = 6
  $t = Text $s 500 200 420 130 'A longer paragraph that wraps across several lines inside its box, so line breaks and line height can be compared with PowerPoint.' 18 'Wrapped paragraph'
  $t.TextFrame.TextRange.ParagraphFormat.SpaceWithin = 1.3
  $b = Box $s 5 500 360 420 130 (RGB 30 60 120) 'Text in shape'
  $b.TextFrame.TextRange.Text = "Centered in a shape`r32 pt and 16 pt"
  $b.TextFrame.TextRange.Font.Name = 'Arial'
  $b.TextFrame.TextRange.Paragraphs(1).Font.Size = 32
  $b.TextFrame.TextRange.Paragraphs(2).Font.Size = 16
  $b.TextFrame.TextRange.Font.Color.RGB = (RGB 255 255 255)

  # ---------------- Slide 2: lines and arrows ----------------
  $s = NewSlide 'Sample 2 - Lines and arrows'
  function Ln($s, $x1, $y1, $x2, $y2, $w, $color, $name) {
    $l = $s.Shapes.AddLine($x1, $y1, $x2, $y2)
    $l.Line.Weight = $w; $l.Line.ForeColor.RGB = $color; $l.Name = $name
    return $l
  }
  $l = Ln $s 60 80 420 80 3 (RGB 0 0 0) 'Arrow end'
  $l.Line.EndArrowheadStyle = 2
  $l = Ln $s 60 130 420 130 3 (RGB 200 30 30) 'Arrow both ends'
  $l.Line.BeginArrowheadStyle = 2; $l.Line.EndArrowheadStyle = 2
  $l = Ln $s 60 180 420 180 4 (RGB 30 120 60) 'Open arrow'
  $l.Line.EndArrowheadStyle = 3
  $l = Ln $s 60 230 420 230 4 (RGB 30 60 200) 'Oval and diamond'
  $l.Line.BeginArrowheadStyle = 6; $l.Line.EndArrowheadStyle = 5
  $l = Ln $s 60 280 420 280 4 (RGB 90 90 90) 'Dashed'
  $l.Line.DashStyle = 4
  $l = Ln $s 60 320 420 320 4 (RGB 90 90 90) 'Dotted'
  $l.Line.DashStyle = 3
  $l = Ln $s 60 500 60 360 3 (RGB 0 0 0) 'Axis up'
  $l.Line.EndArrowheadStyle = 2
  $l = Ln $s 60 500 420 500 3 (RGB 0 0 0) 'Axis right'
  $l.Line.EndArrowheadStyle = 2
  $l = Ln $s 80 480 400 380 5 (RGB 230 120 0) 'Diagonal arrow'
  $l.Line.EndArrowheadStyle = 4
  $l = Ln $s 520 80 900 200 6 (RGB 120 40 160) 'Thick diagonal'
  $l = Ln $s 900 240 520 360 2 (RGB 0 0 0) 'Diagonal back with arrow'
  $l.Line.EndArrowheadStyle = 2
  $c = $s.Shapes.AddConnector(2, 520, 400, 900, 500)   # elbow connector
  $c.Line.Weight = 3; $c.Line.ForeColor.RGB = (RGB 0 120 160); $c.Line.EndArrowheadStyle = 2; $c.Name = 'Elbow connector'

  # ---------------- Slide 3: table ----------------
  $s = NewSlide 'Sample 3 - Table'
  $tb = $s.Shapes.AddTable(4, 3, 60, 80, 840, 280)
  $tb.Name = 'Table'
  $cells = @(@('Region', 'Q1', 'Q2'), @('North', '1,200', '1,450'), @('South', '980', '1,105'), @('Total', '2,180', '2,555'))
  for ($r = 1; $r -le 4; $r++) {
    for ($c = 1; $c -le 3; $c++) {
      $cell = $tb.Table.Cell($r, $c)
      $cell.Shape.TextFrame.TextRange.Text = $cells[$r - 1][$c - 1]
      $cell.Shape.TextFrame.TextRange.Font.Name = 'Arial'
      $cell.Shape.TextFrame.TextRange.Font.Size = 20
      if ($c -gt 1) { $cell.Shape.TextFrame.TextRange.ParagraphFormat.Alignment = 3 }
    }
  }
  $tb.Table.Cell(4, 1).Shape.TextFrame.TextRange.Font.Bold = -1
  $tb.Table.Columns(1).Width = 400
  $tb.Table.Columns(2).Width = 240
  $tb.Table.Columns(3).Width = 200
  $m = $s.Shapes.AddTable(2, 2, 60, 400, 400, 110)
  $m.Name = 'Table with merged cells'
  $m.Table.Cell(1, 1).Merge($m.Table.Cell(1, 2))
  $m.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = 'Merged header'
  $m.Table.Cell(2, 1).Shape.TextFrame.TextRange.Text = 'A'
  $m.Table.Cell(2, 2).Shape.TextFrame.TextRange.Text = 'B'
  $m.Table.Cell(2, 2).Shape.Fill.ForeColor.RGB = (RGB 255 230 150)

  # ---------------- Slide 4: shapes, groups, rotation, flips ----------------
  $s = NewSlide 'Sample 4 - Shapes and groups'
  $null = Box $s 7 40 70 120 110 (RGB 230 90 60) 'Triangle'
  $null = Box $s 4 190 70 120 110 (RGB 60 150 220) 'Diamond'
  $null = Box $s 10 340 70 130 110 (RGB 90 180 90) 'Hexagon'
  $null = Box $s 92 500 60 130 130 (RGB 240 190 30) 'Star'
  $null = Box $s 33 660 80 140 90 (RGB 130 80 190) 'Right arrow'
  $null = Box $s 21 830 70 100 100 (RGB 220 50 90) 'Heart'
  $r = Box $s 1 60 240 180 90 (RGB 40 40 40) 'Rotated 30'
  $r.Rotation = 30
  $r.TextFrame.TextRange.Text = 'Rotated'; $r.TextFrame.TextRange.Font.Name = 'Arial'; $r.TextFrame.TextRange.Font.Size = 20
  $f = Box $s 33 300 240 160 90 (RGB 0 140 140) 'Arrow flipped H'
  $f.Flip(0)
  $v = Box $s 7 500 230 120 110 (RGB 200 120 0) 'Triangle flipped V'
  $v.Flip(1)
  $rf = Box $s 33 680 240 180 80 (RGB 100 100 220) 'Arrow rotated and flipped'
  $rf.Flip(0); $rf.Rotation = 45
  $a = Box $s 5 80 400 200 100 (RGB 235 240 250) 'Card'
  $a.Line.Visible = -1; $a.Line.ForeColor.RGB = (RGB 120 140 200); $a.Line.Weight = 2
  $b = Box $s 9 100 420 60 60 (RGB 30 80 200) 'Dot'
  $c = Text $s 170 430 110 40 'Group' 20 'Group label'
  $g = $s.Shapes.Range(@('Card', 'Dot', 'Group label')).Group()
  $g.Name = 'Card group'
  $a2 = Box $s 1 400 400 120 60 (RGB 250 200 200) 'G2 a'
  $b2 = Box $s 1 440 440 120 60 (RGB 200 80 80) 'G2 b'
  $g2 = $s.Shapes.Range(@('G2 a', 'G2 b')).Group()
  $g2.Name = 'Rotated group'
  $g2.Rotation = 20
  $ff = $s.Shapes.BuildFreeform(0, 660, 500)
  $ff.AddNodes(0, 0, 720, 400); $ff.AddNodes(0, 0, 780, 470); $ff.AddNodes(0, 0, 840, 380); $ff.AddNodes(0, 0, 900, 500); $ff.AddNodes(0, 0, 660, 500)
  $fs = $ff.ConvertToShape()
  $fs.Name = 'Freeform'; $fs.Fill.ForeColor.RGB = (RGB 60 60 60); $fs.Line.Visible = 0

  # ---------------- Slide 5: pictures and gradients ----------------
  $s = NewSlide 'Sample 5 - Pictures and gradients'
  $s.FollowMasterBackground = 0
  $s.Background.Fill.ForeColor.RGB = (RGB 245 245 240)
  $p = $s.Shapes.AddPicture($photo, 0, -1, 40, 70, 280, 210); $p.Name = 'Picture'
  $p = $s.Shapes.AddPicture($photo, 0, -1, 350, 70, 280, 210); $p.Name = 'Picture cropped'
  $p.PictureFormat.CropLeft = 60; $p.PictureFormat.CropTop = 40
  $p = $s.Shapes.AddPicture($photo, 0, -1, 660, 70, 240, 180); $p.Name = 'Picture rotated'
  $p.Rotation = 15
  $p = $s.Shapes.AddPicture($photo, 0, -1, 40, 310, 240, 180); $p.Name = 'Picture flipped'
  $p.Flip(0)
  $g = Box $s 1 320 320 260 170 (RGB 255 120 0) 'Linear gradient 3 stops'
  $g.Fill.TwoColorGradient(1, 1)
  $g.Fill.ForeColor.RGB = (RGB 255 120 0); $g.Fill.BackColor.RGB = (RGB 120 0 200)
  $g.Fill.GradientStops.Insert((RGB 255 255 255), 0.5)
  $g.Fill.GradientAngle = 0
  $g = Box $s 9 620 310 280 190 (RGB 0 160 220) 'Vertical gradient ellipse'
  $g.Fill.TwoColorGradient(1, 1)
  $g.Fill.ForeColor.RGB = (RGB 0 160 220); $g.Fill.BackColor.RGB = (RGB 0 40 90)
  $g.Fill.GradientAngle = 90
  $g.Line.Visible = -1; $g.Line.Weight = 6; $g.Line.ForeColor.RGB = (RGB 255 255 255)

  # ---------------- Slides 6-7: preset shapes, drawn from their geometry definitions ----------------
  function Grid($title, $types) {
    $s = NewSlide $title
    $i = 0
    foreach ($t in $types) {
      $col = $i % 6; $row = [math]::Floor($i / 6)
      $sh = $s.Shapes.AddShape($t, 40 + $col * 150, 60 + $row * 118, 120, 92)
      $sh.Fill.ForeColor.RGB = (RGB (60 + 30 * $col) (120 + 20 * $row) 200)
      $sh.Line.Visible = -1; $sh.Line.Weight = 2; $sh.Line.ForeColor.RGB = (RGB 30 30 60)
      $sh.Name = "Shape $t"
      $i++
    }
  }
  # diamond, pentagon, hexagon, octagon, heart, frame / donut, pie, arc, block arc, can, corner /
  # lightning, 4/5/6/8-point stars, up-down arrow / notched arrow, snipped rectangles, alternate process
  Grid 'Sample 6 - Preset shapes' @(4, 12, 10, 6, 21, 158, 18, 142, 25, 20, 13, 162, 22, 91, 92, 147, 93, 36, 50, 155, 156, 157, 154, 62)
  # callouts, brackets, braces / flowchart shapes
  Grid 'Sample 7 - Callouts, brackets, flowchart' @(105, 106, 107, 29, 30, 27, 31, 32, 63, 64, 65, 67, 69, 70, 71, 72, 73, 74, 81, 82, 84, 61, 26, 38)

  # ---------------- Slide 8: SmartArt (imported from the drawing PowerPoint saves with it) ----------------
  $s = NewSlide 'Sample 8 - SmartArt'
  function Smart($s, $layoutId, $x, $y, $w, $h, $labels, $name) {
    $layout = $null
    foreach ($l in $app.SmartArtLayouts) { if ($l.Id -eq $layoutId) { $layout = $l; break } }
    if (-not $layout) { throw "SmartArt layout not found: $layoutId" }
    $sh = $s.Shapes.AddSmartArt($layout, $x, $y, $w, $h)
    $sh.Name = $name
    $nodes = $sh.SmartArt.AllNodes
    while ($nodes.Count -lt $labels.Count) { $null = $nodes.Add() }
    while ($nodes.Count -gt $labels.Count) { $nodes.Item($nodes.Count).Delete() }
    for ($i = 1; $i -le $labels.Count; $i++) {
      $nodes.Item($i).TextFrame2.TextRange.Text = $labels[$i - 1]
      $nodes.Item($i).TextFrame2.TextRange.Font.Name = 'Arial'
    }
    return $sh
  }
  $null = Smart $s 'urn:microsoft.com/office/officeart/2005/8/layout/process1' 40 70 880 150 @('Plan', 'Build', 'Ship') 'Process'
  $null = Smart $s 'urn:microsoft.com/office/officeart/2005/8/layout/default' 40 250 420 260 @('One', 'Two', 'Three', 'Four') 'Block list'
  $null = Smart $s 'urn:microsoft.com/office/officeart/2005/8/layout/cycle2' 500 240 400 280 @('A', 'B', 'C') 'Cycle'

  $pres.SaveAs($pptxPath)
}
finally {
  $pres.Close()
}

# ---- Ground truth: PowerPoint's own render of the saved file ----
$pres = $app.Presentations.Open($pptxPath, -1, 0, 0)   # ReadOnly, no window
try {
  $i = 1
  foreach ($sl in $pres.Slides) {
    $sl.Export((Join-Path $gt ('slide-{0:D2}.png' -f $i)), 'PNG', 960, 540)
    $i++
  }
  Write-Output "Saved $pptxPath and $($i - 1) ground-truth PNGs"
}
finally {
  $pres.Close()
  if (-not $wasRunning -and $app.Presentations.Count -eq 0) { $app.Quit() }
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
