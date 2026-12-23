# ILLSim brand + ribbon icons
#   pwsh -File tools\make-icons.ps1
# Draws every icon on a 128px canvas and saves downscaled PNGs to assets\icons\
#   <name>.png      32 px  (normal ribbon buttons)
#   <name>_L.png    64 px  (large ribbon buttons)
# plus assets\logo-512.png for the README and releases.
# Same design system as ILLXL: slate strokes + blue accent, mid-tones that read on light AND dark Office themes.
# Logo: "ILL" over "SIM" on the navy-to-blue tile, with a faint bell curve behind.
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot '..\assets\icons'
New-Item -ItemType Directory -Force $out | Out-Null

function C([string]$hex) { [Drawing.ColorTranslator]::FromHtml($hex) }
$INK = C '#8A94A6'; $BLUE = C '#3B82F6'; $NAVY = C '#0F172A'; $LOGOBLUE = C '#2563EB'; $CYAN = C '#38BDF8'
$GREEN = C '#22C55E'; $RED = C '#EF4444'; $AMBER = C '#F59E0B'; $WHITE = C '#FFFFFF'
$W = 10
$FONT = 'Segoe UI Semibold'

function RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddArc($x, $y, 2 * $r, 2 * $r, 180, 90); $p.AddArc($x + $w - 2 * $r, $y, 2 * $r, 2 * $r, 270, 90)
    $p.AddArc($x + $w - 2 * $r, $y + $h - 2 * $r, 2 * $r, 2 * $r, 0, 90); $p.AddArc($x, $y + $h - 2 * $r, 2 * $r, 2 * $r, 90, 90)
    $p.CloseFigure(); $p
}
function Brush($color, [int]$alpha = 255) { New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb($alpha, $color)) }
function NewPen($color, [float]$w = $W, [int]$alpha = 255) {
    $p = New-Object Drawing.Pen ([Drawing.Color]::FromArgb($alpha, $color)), $w
    $p.StartCap = 'Round'; $p.EndCap = 'Round'; $p.LineJoin = 'Round'; $p
}
function Fill($cv, $color, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10, [int]$alpha = 255) {
    $cv.FillPath((Brush $color $alpha), (RoundRect $x $y $w $h $r))
}
function Stroke($cv, $color, [float]$width, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10) {
    $cv.DrawPath((NewPen $color $width), (RoundRect $x $y $w $h $r))
}
function Txt($cv, [string]$t, [float]$size, $color, [float]$cx, [float]$cy, [string]$font = $FONT, [string]$style = 'Regular') {
    $f = New-Object Drawing.Font $font, $size, ([Drawing.FontStyle]$style), ([Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $cv.DrawString($t, $f, (Brush $color), ([Drawing.RectangleF]::new($cx - 200, $cy - 200, 400, 400)), $sf)
}
function Line($cv, $color, [float]$w, [float[]]$pts, [switch]$Arrow, [int]$alpha = 255) {
    $pen = NewPen $color $w $alpha
    if ($Arrow) { $pen.CustomEndCap = New-Object Drawing.Drawing2D.AdjustableArrowCap 2.6, 2.6 }
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.DrawLines($pen, [Drawing.PointF[]]$p)
}
function Poly($cv, $color, [float[]]$pts, [int]$alpha = 255) {
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.FillPolygon((Brush $color $alpha), [Drawing.PointF[]]$p)
}
function Dot($cv, $color, [float]$cx, [float]$cy, [float]$r, [int]$alpha = 255) { $cv.FillEllipse((Brush $color $alpha), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function Ring($cv, $color, [float]$cx, [float]$cy, [float]$r, [float]$w = $W) { $cv.DrawEllipse((NewPen $color $w), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function LogoTile($cv) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), $NAVY, $LOGOBLUE
    $cv.FillPath($b, (RoundRect 0 0 128 128 28))
}
function Tile($cv, [string]$light, [string]$dark) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), (C $light), (C $dark)
    $cv.FillPath($b, (RoundRect 4 4 120 120 28))
}
function Bars($cv, $color, [float[]]$heights, [float]$x0, [float]$base, [float]$bw, [float]$gap) {
    for ($i = 0; $i -lt $heights.Count; $i++) {
        Fill $cv $color ($x0 + $i * ($bw + $gap)) ($base - $heights[$i]) $bw $heights[$i] 4
    }
}

$icons = [ordered]@{
    logo      = { param($cv) LogoTile $cv
                  $pts = @(); foreach ($x in 8..120) { $t = ($x - 64) / 26.0; $pts += [float]$x; $pts += [float](112 - 58 * [math]::Exp(-0.5 * $t * $t)) }
                  Line $cv $CYAN 5 $pts -alpha 90
                  Txt $cv 'ILL' 46 $WHITE 64 40 'Bahnschrift' 'Bold'; Txt $cv 'SIM' 46 $CYAN 64 86 'Bahnschrift' 'Bold' }
    addin       = { param($cv)
        Stroke $cv $INK 10 10 21 90 86 14
        Line $cv $INK 9 @(11,48,96,48)
        Dot $cv $WHITE 91 85 36
        Dot $cv (C '#7956D8') 91 85 32
        Line $cv $WHITE 9 @(91,69,91,101)
        Line $cv $WHITE 9 @(75,85,107,85)
    }
    addout      = { param($cv)
        Stroke $cv $INK 10 10 21 90 86 14
        Line $cv $INK 9 @(11,48,96,48)
        Dot $cv $WHITE 91 85 36
        Dot $cv (C '#009976') 91 85 32
        Line $cv $WHITE 9 @(75,85,86,96,107,74)
    }
    guide       = { param($cv)
        $pts = @(); foreach ($x in 10..118) { $t = ($x - 64) / 20.0; $pts += [float]$x; $pts += [float](97 - 78 * [math]::Exp(-0.5 * $t * $t)) }
        Line $cv $BLUE 12 $pts
        Line $cv $INK 9 @(10,113,118,113)
    }
    markers   = { param($cv) Fill $cv (C '#A78BFA') 14 22 66 40 10; Fill $cv (C '#4ADE80') 48 66 66 40 10; Line $cv $WHITE 7 @(30, 42, 64, 42); Line $cv $WHITE 7 @(64, 86, 98, 86) }
    mgr       = { param($cv) foreach ($y in 30, 64, 98) { Line $cv $INK $W @(40, $y, 116, $y); Dot $cv $BLUE 20 $y 8 } }
    clear     = { param($cv) Stroke $cv $INK $W 16 30 96 76 12; Line $cv $RED 11 @(42, 50, 90, 90); Line $cv $RED 11 @(90, 50, 42, 90) }
    run         = { param($cv)
        Tile $cv '#24C8A0' '#047B61'
        Poly $cv $WHITE @(43,26,43,102,104,64)
    }
    quick       = { param($cv)
        Poly $cv $AMBER @(66,6,26,71,58,71,46,123,106,46,73,46,94,6)
    }
    results   = { param($cv) Line $cv $INK 8 @(10, 108, 118, 108); Bars $cv $BLUE @(26, 52, 84, 62, 34) 14 108 16 6 }
    restore     = { param($cv)
        $cv.DrawArc((NewPen $BLUE 13),21,22,87,87,218,295)
        Poly $cv $BLUE @(10,15,10,60,55,60)
        Line $cv $INK 9 @(64,42,64,67,81,78)
    }
    attrition   = { param($cv)
        Dot $cv $INK 42 32 21
        Fill $cv $INK 10 61 65 49 19
        Line $cv (C '#E45445') 12 @(99,26,99,95)
        Poly $cv (C '#E45445') @(74,79,124,79,99,115)
    }
    corr        = { param($cv)
        Line $cv $INK 9 @(12,17,12,110,116,110)
        foreach ($p in @(@(36,85),@(47,55),@(69,73),@(83,31),@(107,47))) {Dot $cv $BLUE $p[0] $p[1] 11}
    }
    settings    = { param($cv)
        foreach ($y in 26,64,102) { Line $cv $INK 10 @(12,$y,116,$y) }
        Dot $cv $BLUE 41 26 15
        Dot $cv $BLUE 91 64 15
        Dot $cv $BLUE 52 102 15
    }
    help      = { param($cv) Ring $cv $INK 64 64 48 10; Txt $cv '?' 80 $BLUE 64 66 }
    grp_setup   = { param($cv) Tile $cv '#60A5FA' '#1D4ED8'; Line $cv $WHITE 12 @(64, 28, 64, 100); Line $cv $WHITE 12 @(28, 64, 100, 64) }
    grp_run     = { param($cv) Tile $cv '#34D399' '#047857'; Poly $cv $WHITE @(48, 30, 48, 98, 100, 64) }
    grp_results = { param($cv) Tile $cv '#A78BFA' '#5B21B6'; Bars $cv $WHITE @(24, 44, 68, 48, 28) 22 100 14 5 }
    grp_tools   = { param($cv)
        Tile $cv '#70839B' '#344665'
        foreach ($y in 34,64,94) { Line $cv $WHITE 7 @(24,$y,104,$y) }
        Dot $cv $WHITE 43 34 11; Dot $cv $WHITE 86 64 11; Dot $cv $WHITE 53 94 11
    }
    dashboard   = { param($cv)
        Tile $cv '#5594FF' '#1F57CE'
        Fill $cv $WHITE 21 22 36 84 6
        Fill $cv $WHITE 68 22 39 33 6
        Fill $cv $WHITE 68 66 39 40 6
    }
    snapshot    = { param($cv)
        Stroke $cv $INK 11 13 13 75 75 11
        Fill $cv $BLUE 40 40 78 78 12
        Line $cv $WHITE 10 @(57,96,57,81)
        Line $cv $WHITE 10 @(79,96,79,60)
        Line $cv $WHITE 10 @(101,96,101,72)
    }
    profile     = { param($cv)
        Bars $cv $INK @(35,64,90) 7 109 19 11
        Dot $cv $WHITE 79 53 40
        Ring $cv $BLUE 79 53 29 12
        Line $cv $BLUE 14 @(99,76,119,99)
    }
    demo        = { param($cv)
        Stroke $cv $INK 11 12 14 104 100 12
        Poly $cv $BLUE @(48,33,48,96,98,64)
    }
    interval    = { param($cv)
        Line $cv $INK 10 @(8,65,120,65)
        Line $cv (C '#008F88') 14 @(34,65,94,65)
        foreach ($x in 34,94) {Line $cv $BLUE 13 @($x,20,$x,109)}
    }
}

foreach ($name in $icons.Keys) {
    $big = New-Object Drawing.Bitmap 128, 128
    $cv = [Drawing.Graphics]::FromImage($big)
    $cv.SmoothingMode = 'AntiAlias'; $cv.TextRenderingHint = 'AntiAlias'; $cv.Clear([Drawing.Color]::Transparent)
    & $icons[$name] $cv
    $cv.Dispose()
    foreach ($spec in @(@{ s = 32; suffix = '' }, @{ s = 64; suffix = '_L' })) {
        $bmp = New-Object Drawing.Bitmap $spec.s, $spec.s
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.SmoothingMode = 'AntiAlias'; $g.PixelOffsetMode = 'HighQuality'
        $g.Clear([Drawing.Color]::Transparent)
        $g.DrawImage($big, 0, 0, $spec.s, $spec.s)
        $g.Dispose()
        $bmp.Save((Join-Path $out ($name + $spec.suffix + '.png')), [Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
    }
    if ($name -eq 'logo') {
        $b5 = New-Object Drawing.Bitmap 512, 512; $g = [Drawing.Graphics]::FromImage($b5)
        $g.InterpolationMode = 'HighQualityBicubic'; $g.DrawImage($big, 0, 0, 512, 512); $g.Dispose()
        $b5.Save((Join-Path $out '..\logo-512.png'), [Drawing.Imaging.ImageFormat]::Png); $b5.Dispose()
    }
    $big.Dispose()
}
"Icons written to $out"
