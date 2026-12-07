# video_draw.ps1 -- the look shared by the how-to videos (build_video.ps1 and
# record_video.ps1): chapter colours, the drawn title cards, the subtitle box.
# Dot-sourced after the caller has set $scenes (chapter order), $W, $H, $Video
# and $fontName.
Add-Type -AssemblyName System.Drawing

# ---------------------------------------------------------------- 2. frames and subtitle boxes
# One pastel colour set per chapter, in order. Track is the unfilled part of
# the progress line, Bar the filled part.
$palettes = @(
    @{ Bg = 'E7F1FA'; Tint = 'CFE2F3'; Accent = '2B7BB9'; Box = '1E3A4C'; Track = '3A5566'; Bar = '5FB3E8' },   # blue
    @{ Bg = 'E5F4EE'; Tint = 'C8E8DB'; Accent = '1E9873'; Box = '173F38'; Track = '30574F'; Bar = '4CC9A0' },   # mint
    @{ Bg = 'FCEBEC'; Tint = 'F5D3D7'; Accent = 'D4475E'; Box = '4A2230'; Track = '623A47'; Bar = 'F0788C' },   # pink
    @{ Bg = 'EFEBF9'; Tint = 'DCD4F2'; Accent = '6A58CF'; Box = '2E2752'; Track = '47406B'; Bar = '9D8CF0' },   # lavender
    @{ Bg = 'FDF2E4'; Tint = 'F7DEC0'; Accent = 'DD7A22'; Box = '4A3216'; Track = '634A2E'; Bar = 'F5A54A' },   # peach
    @{ Bg = 'EDF4EA'; Tint = 'D4E6CE'; Accent = '4A9650'; Box = '22392A'; Track = '3A5241'; Bar = '7CC37F' }    # sage
)
$chapterNames = @($scenes | ForEach-Object { $_.Chapter } | Select-Object -Unique)
function Get-Palette([string]$chapter) { $palettes[[Array]::IndexOf($chapterNames, $chapter) % $palettes.Count] }
$hiHex = 'FFC15E'    # key words in the subtitles
$inkHex = '1E293B'; $greyHex = '64748B'; $markHex = 'F97316'
function ConvertTo-Color([string]$hex, [int]$a = 255) {
    $v = [Convert]::ToInt32($hex, 16)
    return [Drawing.Color]::FromArgb($a, ($v -shr 16) -band 255, ($v -shr 8) -band 255, $v -band 255)
}
function New-Brush([string]$hex, [int]$a = 255) { New-Object Drawing.SolidBrush((ConvertTo-Color $hex $a)) }
# Pixel units, so sizes do not depend on the PC's DPI setting.
function New-Font([float]$px, [switch]$Bold) {
    $style = if ($Bold) { [Drawing.FontStyle]::Bold } else { [Drawing.FontStyle]::Regular }
    New-Object Drawing.Font($fontName, $px, $style, [Drawing.GraphicsUnit]::Pixel)
}
# Exact widths, so coloured words can be placed one after another.
$typo = [Drawing.StringFormat]::GenericTypographic.Clone()
$typo.FormatFlags = $typo.FormatFlags -bor [Drawing.StringFormatFlags]::MeasureTrailingSpaces
function Measure-Text($g, [string]$s, $f) { $g.MeasureString($s, $f, (New-Object Drawing.PointF(0, 0)), $typo).Width }

function New-Bitmap([int]$w, [int]$h) {
    $bmp = New-Object Drawing.Bitmap($w, $h, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'
    return @{ Bmp = $bmp; G = $g }
}
function Save-Png($c, [string]$path) { $c.G.Dispose(); $c.Bmp.Save($path, [Drawing.Imaging.ImageFormat]::Png); $c.Bmp.Dispose() }
function New-RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90); $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure(); return $p
}
# A rounded label. $x is its centre, or its right edge with -Right.
function Add-Pill($g, [string]$text, [float]$x, [float]$y, [float]$px, [string]$bgHex, [string]$fgHex, [switch]$Right) {
    $f = New-Font $px -Bold
    $w = (Measure-Text $g $text $f) + $px * 1.6; $h = $px * 1.9
    $left = if ($Right) { $x - $w } else { $x - $w / 2 }
    $g.FillPath((New-Brush $bgHex), (New-RoundRect $left $y $w $h ($h / 2)))
    $g.DrawString($text, $f, (New-Brush $fgHex), ($left + $px * 0.8), ($y + ($h - $px * 1.2) / 2), $typo)
}
# Pastel page, soft circles, a dot pattern, the header and the series label.
function Add-Backdrop($g, $pal) {
    $g.Clear((ConvertTo-Color $pal.Bg))
    $g.FillEllipse((New-Brush $pal.Tint 190), 1540, 740, 600, 600)
    $g.FillEllipse((New-Brush $pal.Tint 140), 1480, -190, 360, 360)
    $g.FillEllipse((New-Brush $pal.Tint 110), -190, 620, 400, 400)
    $dot = New-Brush $pal.Accent 45
    for ($r = 0; $r -lt 6; $r++) { for ($q = 0; $q -lt 8; $q++) { $g.FillEllipse($dot, (34 + $q * 22), (128 + $r * 22), 5, 5) } }
    $g.FillEllipse([Drawing.Brushes]::White, 44, 22, 68, 68)
    $g.DrawEllipse((New-Object Drawing.Pen((ConvertTo-Color $pal.Accent), 3)), 44, 22, 68, 68)
    $cf = New-Object Drawing.StringFormat; $cf.Alignment = 'Center'; $cf.LineAlignment = 'Center'
    $g.DrawString('Dr', (New-Font 28 -Bold), (New-Brush $pal.Accent), (New-Object Drawing.RectangleF(44, 24, 68, 68)), $cf)
    $g.DrawString('Dr. Cooper EMR', (New-Font 30 -Bold), (New-Brush $pal.Accent), 124, 22, $typo)
    $g.DrawString($(switch ($Video) { 'perio' { '示範牙醫診所．牙周病統合治療填表' } 'finding' { '示範牙醫診所．X 光 finding 填寫' } default { '示範牙醫診所．健保附件工具' } }), (New-Font 20), (New-Brush $greyHex), 126, 64, $typo)
    Add-Pill $g $(if ($Video -in 'perio', 'finding') { '醫師 小教室' } else { '附件工具 小教室' }) 1876 36 22 $pal.Accent 'FFFFFF' -Right
}
# White card with a soft shadow. (No $W/$H names here: PowerShell names are
# not case-sensitive, so they would hide the frame size.)
function Add-Card($g, [float]$x, [float]$y, [float]$cw, [float]$ch) {
    for ($i = 5; $i -ge 1; $i--) { $g.FillPath((New-Brush $inkHex 9), (New-RoundRect ($x - $i * 2) ($y - $i * 2 + 10) ($cw + $i * 4) ($ch + $i * 4) (26 + $i * 2))) }
    $g.FillPath([Drawing.Brushes]::White, (New-RoundRect $x $y $cw $ch 26))
}
# The chapter pill sits on the card's top edge; drawn last so the picture does not cover it.
function Add-ChapterPill($g, $pal, [string]$chapter, [float]$cardTop) { Add-Pill $g $chapter ($W / 2) ($cardTop - 26) 26 $pal.Accent 'FFFFFF' }
function New-CardFrame($scene, [string]$out) {
    $pal = Get-Palette $scene.Chapter
    $c = New-Bitmap $W $H; $g = $c.G
    Add-Backdrop $g $pal
    $cx = 250; $cy = 172; $cw = 1420; $ch = 690
    Add-Card $g $cx $cy $cw $ch
    Add-ChapterPill $g $pal $scene.Chapter $cy
    $ink = New-Brush $inkHex; $acc = New-Brush $pal.Accent
    $lines = @($scene.Lines)
    if ($lines.Count -eq 0) {
        $fmt = New-Object Drawing.StringFormat; $fmt.Alignment = 'Center'
        $g.DrawString($scene.Title, (New-Font 84 -Bold), $ink, (New-Object Drawing.RectangleF($cx, 340, $cw, 120)), $fmt)
        $g.FillRectangle($acc, ($W / 2 - 90), 478, 180, 8)
        $g.DrawString([string]$scene.Sub, (New-Font 56), $acc, (New-Object Drawing.RectangleF($cx, 512, $cw, 90)), $fmt)
    } else {
        $g.DrawString($scene.Title, (New-Font 64 -Bold), $ink, ($cx + 110), ($cy + 72), $typo)
        $g.FillRectangle($acc, ($cx + 112), ($cy + 162), 150, 8)
        $y = $cy + 218; $n = 0
        $f = New-Font 46
        foreach ($l in $lines) {
            $n++
            if ($scene.Numbered) {
                $g.FillEllipse($acc, ($cx + 112), ($y - 4), 60, 60)
                $nf = New-Object Drawing.StringFormat; $nf.Alignment = 'Center'; $nf.LineAlignment = 'Center'
                $g.DrawString([string]$n, (New-Font 32 -Bold), [Drawing.Brushes]::White, (New-Object Drawing.RectangleF(($cx + 112), ($y - 2), 60, 60)), $nf)
            } else { $g.FillEllipse($acc, ($cx + 130), ($y + 16), 22, 22) }
            $g.DrawString($l, $f, $ink, ($cx + 200), $y, $typo)
            $y += 104
        }
    }
    Save-Png $c $out
}
function New-LauncherFrame($scene, [string]$out) {
    $pal = Get-Palette $scene.Chapter
    $c = New-Bitmap $W $H; $g = $c.G
    Add-Backdrop $g $pal
    $src = [Drawing.Image]::FromFile((Join-Path $PSScriptRoot "assets\$($scene.Shot)"))
    try {
        $k = [Math]::Min(1.5, [Math]::Min(640.0 / $src.Height, 1300.0 / $src.Width))
        $w2 = [int]($src.Width * $k); $h2 = [int]($src.Height * $k); $x = [int](($W - $w2) / 2); $y = 200
        Add-Card $g ($x - 24) ($y - 24) ($w2 + 48) ($h2 + 48)
        $g.DrawImage($src, $x, $y, $w2, $h2)
        $pen = New-Object Drawing.Pen((ConvertTo-Color $markHex), 7)
        foreach ($b in @($scene.Boxes)) { $g.DrawPath($pen, (New-RoundRect ($x + $b[0] * $k - 6) ($y + $b[1] * $k - 6) ($b[2] * $k + 12) ($b[3] * $k + 12) 12)) }
        Add-ChapterPill $g $pal $scene.Chapter ($y - 24)
    } finally { $src.Dispose() }
    Save-Png $c $out
}
function New-PageFrame($scene, [string]$out) {
    $pal = Get-Palette $scene.Chapter
    $c = New-Bitmap $W $H; $g = $c.G
    Add-Backdrop $g $pal
    $src = [Drawing.Image]::FromFile((Join-Path $shots "$($scene.State).png"))
    try {
        $h2 = 690; $w2 = [int]($src.Width * $h2 / $src.Height); $x = [int](($W - $w2) / 2); $y = 180
        Add-Card $g ($x - 12) ($y - 12) ($w2 + 24) ($h2 + 24)
        $g.SetClip((New-RoundRect $x $y $w2 $h2 16))
        $g.DrawImage($src, $x, $y, $w2, $h2)
        $g.ResetClip()
        Add-ChapterPill $g $pal $scene.Chapter ($y - 12)
    } finally { $src.Dispose() }
    Save-Png $c $out
}
# Transparent strip with one subtitle in a dark rounded box (wrapped, key words
# in colour) and the empty progress line. Returns where the line is, so the
# clip can fill it while the sentence is read.
function New-SubtitleStrip($pal, [string]$text, [string]$out) {
    $c = New-Bitmap $W $H; $g = $c.G
    $g.Clear([Drawing.Color]::Transparent)
    $f = New-Font 40 -Bold
    $maxW = 1440
    # Break between Chinese characters, never inside an English word or number,
    # and keep closing punctuation on the line it ends.
    $tokens = New-Object System.Collections.ArrayList
    $star = $false; $quote = $false
    foreach ($m in [regex]::Matches($text, '[A-Za-z0-9.\-]+|.')) {
        $v = $m.Value
        if ($v -eq '*') { $star = -not $star; continue }
        if ($v -eq '「') { $quote = $true }
        [void]$tokens.Add(@{ T = $v; Hi = ($star -or $quote); W = (Measure-Text $g $v $f) })
        if ($v -eq '」') { $quote = $false }
    }
    $lines = New-Object System.Collections.ArrayList
    $cur = New-Object System.Collections.ArrayList; $curW = 0.0
    foreach ($tk in $tokens) {
        if ($cur.Count -gt 0 -and $curW + $tk.W -gt $maxW -and -not '，。、！？」）'.Contains($tk.T)) {
            [void]$lines.Add($cur); $cur = New-Object System.Collections.ArrayList; $curW = 0.0
            if ($tk.T -eq ' ') { continue }
        }
        [void]$cur.Add($tk); $curW += $tk.W
    }
    if ($cur.Count -gt 0) { [void]$lines.Add($cur) }
    $lineH = 54; $bw = 1560; $bx = ($W - $bw) / 2
    $bh = 30 + $lines.Count * $lineH + 14 + 6 + 22
    $by = $H - 28 - $bh
    $g.FillPath((New-Brush $pal.Box 246), (New-RoundRect $bx $by $bw $bh 20))
    $white = [Drawing.Brushes]::White; $hi = New-Brush $hiHex
    $y = $by + 30
    foreach ($ln in $lines) {
        $lw = 0.0; foreach ($tk in $ln) { $lw += $tk.W }
        $x = ($W - $lw) / 2
        foreach ($tk in $ln) { $g.DrawString($tk.T, $f, $(if ($tk.Hi) { $hi } else { $white }), $x, $y, $typo); $x += $tk.W }
        $y += $lineH
    }
    $barX = [int]($bx + 60); $barW = [int]($bw - 120); $barY = [int]($by + $bh - 22 - 6)
    $g.FillRectangle((New-Brush $pal.Track), $barX, $barY, $barW, 6)
    Save-Png $c $out
    return @{ X = $barX; Y = $barY; W = $barW }
}

