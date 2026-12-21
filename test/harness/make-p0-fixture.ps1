# Builds test/fixtures/p0/p0.pptx with PowerPoint itself (Windows + Office) and
# exports PowerPoint's own render of every slide as ground truth:
#   test/fixtures/p0/out/ground-truth/slide-NN.png  (2x: 1920x1080)
# Covers the P0 fidelity details: transparency, corner radii, shadows/glow.
#
# Usage:  powershell -ExecutionPolicy Bypass -File test/harness/make-p0-fixture.ps1
$ErrorActionPreference = 'Stop'
$root = Resolve-Path (Join-Path $PSScriptRoot '..\fixtures\p0')
$gt = Join-Path $root 'out\ground-truth'
New-Item -ItemType Directory -Force $gt | Out-Null
$pptxPath = Join-Path $root 'p0.pptx'
$photo = Join-Path $root 'photo.png'

function RGB([int]$r, [int]$g, [int]$b) { return $r + 256 * $g + 65536 * $b }

$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
$pres = $app.Presentations.Add(0)   # msoFalse: no window
try {
  $pres.PageSetup.SlideWidth = 960
  $pres.PageSetup.SlideHeight = 540
  $blank = $pres.SlideMaster.CustomLayouts.Item(7)

  function NewSlide($title) {
    $s = $pres.Slides.AddSlide($pres.Slides.Count + 1, $blank)
    $t = $s.Shapes.AddTextbox(1, 20, 8, 900, 30)
    $t.TextFrame.TextRange.Text = $title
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

  # ---------------- Slide 1: transparency ----------------
  $s = NewSlide 'P0-1 Transparency'
  $band = Box $s 1 0 190 960 160 (RGB 40 40 40) 'Band'
  $a = Box $s 1 40 140 160 260 (RGB 230 30 30) 'Red 50%'
  $a.Fill.Transparency = 0.5
  $b = Box $s 1 230 140 160 260 (RGB 30 80 230) 'Blue 25%'
  $b.Fill.Transparency = 0.25
  $c = Box $s 9 420 150 200 200 (RGB 30 180 60) 'Green 70% + line'
  $c.Fill.Transparency = 0.7
  $c.Line.Visible = -1; $c.Line.Weight = 8; $c.Line.ForeColor.RGB = (RGB 255 140 0); $c.Line.Transparency = 0.5
  $g = Box $s 1 650 60 280 180 (RGB 30 80 230) 'Gradient fade 45deg'
  $g.Fill.TwoColorGradient(1, 1)
  $g.Fill.ForeColor.RGB = (RGB 30 80 230); $g.Fill.BackColor.RGB = (RGB 30 80 230)
  $g.Fill.GradientStops.Item(2).Transparency = 1
  $g.Fill.GradientAngle = 45
  $r = Box $s 1 650 300 280 200 (RGB 255 200 0) 'Gradient radial'
  $r.Fill.TwoColorGradient(7, 1)
  $r.Fill.ForeColor.RGB = (RGB 255 200 0); $r.Fill.BackColor.RGB = (RGB 200 0 120)
  $txt = $s.Shapes.AddTextbox(1, 40, 420, 560, 80)
  $txt.Name = 'Text 50%'
  $txt.TextFrame.TextRange.Text = 'Semi-transparent text'
  $txt.TextFrame.TextRange.Font.Size = 40
  $txt.TextFrame.TextRange.Font.Bold = -1
  $txt.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = (RGB 0 0 0)
  $txt.TextFrame2.TextRange.Font.Fill.Transparency = 0.5
  $ln = $s.Shapes.AddLine(40, 120, 600, 120)
  $ln.Line.Weight = 10; $ln.Line.ForeColor.RGB = (RGB 0 120 200); $ln.Line.Transparency = 0.6; $ln.Name = 'Line 60%'

  # ---------------- Slide 2: corner radii ----------------
  $s = NewSlide 'P0-2 Corner radius'
  $null = Box $s 5 40 70 220 120 (RGB 70 110 200) 'roundRect default'
  $p = Box $s 5 300 70 260 80 (RGB 200 90 60) 'roundRect pill'
  $p.Adjustments.Item(1) = 0.5
  $t = Box $s 5 600 60 100 220 (RGB 60 160 100) 'roundRect 10% tall'
  $t.Adjustments.Item(1) = 0.1
  $null = Box $s 151 40 260 220 140 (RGB 140 80 180) 'round1Rect'
  $q = Box $s 152 300 260 220 140 (RGB 220 150 30) 'round2SameRect'
  $q.Adjustments.Item(1) = 0.3; $q.Adjustments.Item(2) = 0.1
  $d = Box $s 153 740 60 180 160 (RGB 30 150 170) 'round2DiagRect'
  $d.Adjustments.Item(1) = 0.25
  $f = Box $s 151 560 320 200 140 (RGB 200 60 120) 'round1Rect flipH'
  $f.Flip(0)
  $big = Box $s 5 780 300 150 200 (RGB 90 90 90) 'roundRect 25% + line'
  $big.Adjustments.Item(1) = 0.25
  $big.Line.Visible = -1; $big.Line.Weight = 4; $big.Line.ForeColor.RGB = (RGB 255 0 0)

  # ---------------- Slide 3: shadows & glow ----------------
  $s = NewSlide 'P0-3 Shadows'
  function Shadowed($sh, $ox, $oy, $blur, $transp, $color) {
    $sh.Shadow.Visible = -1
    $sh.Shadow.OffsetX = $ox; $sh.Shadow.OffsetY = $oy
    $sh.Shadow.Blur = $blur
    $sh.Shadow.Transparency = $transp
    $sh.Shadow.ForeColor.RGB = $color
  }
  $x = Box $s 1 40 70 180 120 (RGB 255 255 255) 'Hard shadow 8,8'
  $x.Line.Visible = -1; $x.Line.ForeColor.RGB = (RGB 0 0 0); $x.Line.Weight = 1
  Shadowed $x 8 8 0 0.5 (RGB 0 0 0)
  $x = Box $s 1 270 70 180 120 (RGB 255 255 255) 'Blur 10 down 8'
  Shadowed $x 0 8 10 0.4 (RGB 0 0 0)
  $x = Box $s 1 500 70 180 120 (RGB 255 255 255) 'Blur 20 no offset'
  Shadowed $x 0 0 20 0.3 (RGB 0 0 0)
  $x = Box $s 9 730 60 180 140 (RGB 250 230 120) 'Ellipse red shadow'
  Shadowed $x 10 10 8 0.6 (RGB 220 0 0)
  $x = Box $s 1 40 260 180 120 (RGB 120 170 255) 'Size 110%'
  Shadowed $x 0 0 6 0.5 (RGB 0 0 0)
  $x.Shadow.Size = 110
  $x = Box $s 1 270 260 180 120 (RGB 220 220 220) 'Inner shadow'
  $x.Shadow.Visible = -1; $x.Shadow.Style = 1
  $x.Shadow.OffsetX = 4; $x.Shadow.OffsetY = 4; $x.Shadow.Blur = 10; $x.Shadow.Transparency = 0.4
  $x = Box $s 1 520 270 160 100 (RGB 80 140 230) 'Glow'
  $x.Glow.Radius = 12; $x.Glow.Color.RGB = (RGB 255 220 0); $x.Glow.Transparency = 0.3
  $x = Box $s 5 730 260 190 120 (RGB 255 255 255) 'Rounded + shadow'
  $x.Adjustments.Item(1) = 0.2
  Shadowed $x 0 6 14 0.6 (RGB 0 0 0)
  $x = Box $s 1 40 430 180 90 (RGB 230 30 30) 'Half transparent + shadow'
  $x.Fill.Transparency = 0.5
  Shadowed $x 8 8 4 0.3 (RGB 0 0 0)
  $tx = $s.Shapes.AddTextbox(1, 270, 430, 420, 80)
  $tx.Name = 'Text shadow'
  $tx.TextFrame.TextRange.Text = 'Text shadow'
  $tx.TextFrame.TextRange.Font.Size = 44
  $tx.TextFrame.TextRange.Font.Bold = -1
  $tx.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = (RGB 30 30 120)
  $sf = $tx.TextFrame2.TextRange.Font.Shadow
  $sf.Visible = -1; $sf.OffsetX = 3; $sf.OffsetY = 3; $sf.Blur = 4; $sf.Transparency = 0.5; $sf.ForeColor.RGB = (RGB 0 0 0)
  $pic = $s.Shapes.AddPicture($photo, 0, -1, 730, 420, 190, 110)
  $pic.Name = 'Rounded picture + shadow'
  $pic.AutoShapeType = 5
  $pic.Adjustments.Item(1) = 0.2
  Shadowed $pic 0 6 10 0.5 (RGB 0 0 0)

  # ---------------- Slide 4: picture transparency & ellipse crop ----------------
  $s = NewSlide 'P0-4 Pictures'
  $null = Box $s 1 0 200 960 120 (RGB 20 20 20) 'Band'
  $p1 = $s.Shapes.AddPicture($photo, 0, -1, 60, 120, 320, 240)
  $p1.Name = 'Picture 50%'   # transparency is patched into the XML below (no object-model property)
  $p2 = $s.Shapes.AddPicture($photo, 0, -1, 460, 120, 240, 240)
  $p2.Name = 'Picture ellipse'
  $p2.AutoShapeType = 9

  $s4Band = $s.Shapes.Item('Band'); $s4Band.Name = 'Band themed shadow'
  $pres.SaveAs($pptxPath)
}
finally {
  $pres.Close()
}

# ---- XML patches for what the object model cannot set ----
#  slide4 'Picture 50%': <a:alphaModFix amt="50000"/> in the blip (picture transparency)
#  slide4 band: drop its explicit <a:effectLst/> and point effectRef at theme effect style 3
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($pptxPath, 'Update')
try {
  $entry = $zip.GetEntry('ppt/slides/slide4.xml')
  $reader = New-Object System.IO.StreamReader($entry.Open())
  $xml = $reader.ReadToEnd(); $reader.Close()
  $picRe = [regex]'(?s)(name="Picture 50%".*?<a:blip r:embed="[^"]+")(\s*/>|>)'
  $xml = $picRe.Replace($xml, { param($m)
      if ($m.Groups[2].Value.Trim() -eq '/>') { $m.Groups[1].Value + '><a:alphaModFix amt="50000"/></a:blip>' }
      else { $m.Groups[1].Value + '><a:alphaModFix amt="50000"/>' } }, 1)
  $bandRe = [regex]'(?s)(name="Band themed shadow".*?)<a:effectLst/>(.*?)<a:effectRef idx="0">'
  $xml = $bandRe.Replace($xml, '$1$2<a:effectRef idx="3">', 1)
  if ($xml -notmatch 'alphaModFix' -or $xml -notmatch 'effectRef idx="3"') { throw 'slide4 patch failed' }
  $entry.Delete()
  $new = $zip.CreateEntry('ppt/slides/slide4.xml')
  $w = New-Object System.IO.StreamWriter($new.Open(), (New-Object System.Text.UTF8Encoding($false)))
  $w.Write($xml); $w.Close()
}
finally { $zip.Dispose() }

# ---- Ground truth: PowerPoint's own render of the final file ----
$pres = $app.Presentations.Open($pptxPath, -1, 0, 0)   # ReadOnly, no window
try {
  $i = 1
  foreach ($sl in $pres.Slides) {
    $sl.Export((Join-Path $gt ('slide-{0:D2}.png' -f $i)), 'PNG', 1920, 1080)
    $i++
  }
  Write-Output "Saved $pptxPath and $($i - 1) ground-truth PNGs"
}
finally {
  $pres.Close()
  if (-not $wasRunning -and $app.Presentations.Count -eq 0) { $app.Quit() }
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
