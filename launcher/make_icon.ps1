# make_icon.ps1
# Draws the icon of 健保附件工具.exe (launcher\app.ico): a white molar on the
# launcher's blue band, with an orange "confirmed" check badge -- the tool
# finds a visit's images and attaches them once a person has confirmed them.
# build_exe.ps1 builds it into the exe; run this again only to change the look.
#
#   powershell -ExecutionPolicy Bypass -File launcher\make_icon.ps1 [-Preview <png>]
#
# Sizes 16-256 in one .ico (PNG inside, Windows Vista and later). The 16 and
# 24 pixel ones leave the badge out so the tooth stays readable.

param([string]$Preview)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

function ConvertTo-Color([string]$hex, [int]$a = 255) {
    $v = [Convert]::ToInt32($hex, 16)
    [Drawing.Color]::FromArgb($a, ($v -shr 16) -band 255, ($v -shr 8) -band 255, $v -band 255)
}
function New-RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath; $d = $r * 2
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); return $p
}
# A molar in 256-unit space: two cusps, a waist, two roots.
function New-ToothPath([float]$dx, [float]$dy) {
    $pts = @(
        62,100, 62,62, 92,50, 112,62,
        122,68, 134,68, 144,62,
        164,50, 194,62, 194,100,
        194,128, 184,146, 178,170,
        172,196, 168,222, 156,222,
        144,222, 142,196, 136,176,
        132,164, 124,164, 120,176,
        114,196, 112,222, 100,222,
        88,222, 84,196, 78,170,
        72,146, 62,128, 62,100)
    $pf = New-Object 'System.Collections.Generic.List[Drawing.PointF]'
    for ($i = 0; $i -lt $pts.Count; $i += 2) { $pf.Add((New-Object Drawing.PointF(($pts[$i] + $dx), ($pts[$i + 1] + $dy)))) }
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddBeziers($pf.ToArray()); $p.CloseFigure(); return $p
}

function New-IconBitmap([int]$size) {
    $badge = $size -ge 32
    $bmp = New-Object Drawing.Bitmap($size, $size, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.PixelOffsetMode = 'HighQuality'; $g.InterpolationMode = 'HighQualityBicubic'
    $g.Clear([Drawing.Color]::Transparent)
    $g.ScaleTransform($size / 256.0, $size / 256.0)

    # Background: the launcher header's navy-to-blue, a soft top sheen.
    $m = if ($size -le 24) { 4 } else { 8 }
    $bg = New-RoundRect $m $m (256 - 2 * $m) (256 - 2 * $m) 56
    $grad = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.PointF(0, 0)), (New-Object Drawing.PointF(256, 256)), (ConvertTo-Color '1E3A4C'), (ConvertTo-Color '2E8BD0'))
    $g.FillPath($grad, $bg)
    $g.SetClip($bg)
    $g.FillEllipse((New-Object Drawing.SolidBrush((ConvertTo-Color 'FFFFFF' 26))), -60, -150, 380, 260)
    $g.ResetClip()

    # Tooth (bigger and centred when there is no badge).
    if ($badge) { $tooth = New-ToothPath -14 -18 } else {
        $tooth = New-ToothPath 0 -8
        $mx = New-Object Drawing.Drawing2D.Matrix; $mx.Translate(128, 120); $mx.Scale(1.12, 1.12); $mx.Translate(-128, -120); $tooth.Transform($mx)
    }
    $shadow = $tooth.Clone(); $sm = New-Object Drawing.Drawing2D.Matrix; $sm.Translate(0, 7); $shadow.Transform($sm)
    $g.FillPath((New-Object Drawing.SolidBrush((ConvertTo-Color '0B1A24' 70))), $shadow)
    $tg = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.PointF(0, 40)), (New-Object Drawing.PointF(0, 220)), (ConvertTo-Color 'FFFFFF'), (ConvertTo-Color 'DCEBF7'))
    $g.FillPath($tg, $tooth)

    if ($badge) {
        # Orange check badge, cut out of the tooth by a ring of background colour.
        $cx = 192; $cy = 192; $r = 42
        $g.FillEllipse($grad, ($cx - $r - 9), ($cy - $r - 9), (2 * ($r + 9)), (2 * ($r + 9)))
        $og = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.PointF(0, ($cy - $r))), (New-Object Drawing.PointF(0, ($cy + $r))), (ConvertTo-Color 'FFB547'), (ConvertTo-Color 'F0711A'))
        $g.FillEllipse($og, ($cx - $r), ($cy - $r), (2 * $r), (2 * $r))
        $pen = New-Object Drawing.Pen([Drawing.Color]::White, 13)
        $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'
        $g.DrawLines($pen, [Drawing.PointF[]]@((New-Object Drawing.PointF(($cx - 19), ($cy + 1))), (New-Object Drawing.PointF(($cx - 5), ($cy + 15))), (New-Object Drawing.PointF(($cx + 20), ($cy - 13)))))
    }
    $g.Dispose()
    return $bmp
}

$sizes = 16, 24, 32, 48, 64, 128, 256
$pngs = foreach ($s in $sizes) {
    $b = New-IconBitmap $s
    $ms = New-Object IO.MemoryStream; $b.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
    , $ms.ToArray()
}
# ICO: header, one 16-byte entry per size, then the PNG data.
$out = Join-Path $PSScriptRoot 'app.ico'
$fs = [IO.File]::Create($out); $w = New-Object IO.BinaryWriter($fs)
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $s = $sizes[$i]; $n = $pngs[$i].Length
    $w.Write([byte]($s % 256)); $w.Write([byte]($s % 256)); $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([uint16]1); $w.Write([uint16]32); $w.Write([uint32]$n); $w.Write([uint32]$offset)
    $offset += $n
}
foreach ($p in $pngs) { $w.Write($p) }
$w.Close()
Write-Host "已產生：$out"

if ($Preview) {
    # Every size side by side on light and dark, for checking the look.
    $sheet = New-Object Drawing.Bitmap(760, 330)
    $g = [Drawing.Graphics]::FromImage($sheet); $g.InterpolationMode = 'NearestNeighbor'
    $g.FillRectangle((New-Object Drawing.SolidBrush((ConvertTo-Color 'F1F5F9'))), 0, 0, 760, 165)
    $g.FillRectangle((New-Object Drawing.SolidBrush((ConvertTo-Color '1F2937'))), 0, 165, 760, 165)
    foreach ($row in 0, 1) {
        $x = 12
        foreach ($s in 16, 24, 32, 48, 64, 128) {
            $b = New-IconBitmap $s
            $g.DrawImage($b, $x, (12 + $row * 165 + (140 - $s) / 2), $s, $s); $b.Dispose(); $x += $s + 24
        }
    }
    $big = New-IconBitmap 256; $g.DrawImage($big, 500, 10, 256, 256); $big.Dispose()
    $g.Dispose(); $sheet.Save($Preview, [Drawing.Imaging.ImageFormat]::Png); $sheet.Dispose()
    Write-Host "預覽：$Preview"
}
