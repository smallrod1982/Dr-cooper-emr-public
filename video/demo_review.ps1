# demo_review.ps1
# Serves the real review page with made-up patients and drawn placeholder
# images, for the how-to video and for showing the page to someone without
# any real patient data on screen. It never touches Cooper, the imaging
# databases or the camera folder: uploads, undo and "pick a file" only change
# what this demo page shows.
#
#   powershell -ExecutionPolicy Bypass -File video\demo_review.ps1          (opens http://localhost:8799/)
#
# build_video.ps1 starts it with -NoAutoOpen and photographs the page.

# -PickDir <folder>  「自己選檔案」 opens a real file window in that folder (the
#                    screen-recorded video, record_video.ps1); without it the
#                    demo adds a drawn file at once.
# -ReadyText         the line printed when the page is up (the recorded video's
#                    stand-in for run_attachment_review.ps1 prints the real one,
#                    so the launcher reacts to it the same way).
param([int]$Port = 8799, [string]$WorkDir = "$PSScriptRoot\work", [switch]$NoAutoOpen, [string]$PickDir, [string]$ReadyText = '示範頁面已就緒')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path $PSScriptRoot -Parent
. "$root\build_review_tool.ps1"
. "$root\review_server.ps1"
Add-Type -AssemblyName System.Drawing

$imgDir = Join-Path $WorkDir 'demo_img'
New-Item -ItemType Directory -Path $imgDir -Force | Out-Null

# ---- placeholder images (drawn, not photographs of anyone) ----
function New-Canvas([int]$w, [int]$h, [Drawing.Color]$bg) {
    $bmp = New-Object Drawing.Bitmap($w, $h)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $g.Clear($bg)
    return @{ Bmp = $bmp; G = $g }
}
function Save-Canvas($c, [string]$path) {
    $f = New-Object Drawing.Font('Microsoft JhengHei UI', 16, [Drawing.FontStyle]::Bold)
    $b = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(150, 255, 255, 255))
    $c.G.DrawString('示意圖', $f, $b, 14, 10)
    $c.G.Dispose()
    $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $p = New-Object Drawing.Imaging.EncoderParameters(1)
    $p.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [int64]88)
    $c.Bmp.Save($path, $codec, $p); $c.Bmp.Dispose()
    return $path
}
function Add-Tooth($g, [float]$x, [float]$y, [float]$w, [float]$h, [int]$roots, [string]$canal) {
    $enamel = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(215, 215, 215))
    $dentin = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(150, 150, 150))
    $crownH = $h * 0.42
    $path = New-Object Drawing.Drawing2D.GraphicsPath
    $path.AddArc($x, $y, $w, $crownH * 1.2, 180, 180)
    $path.AddLine($x + $w, $y + $crownH * 0.6, $x + $w * 0.92, $y + $crownH)
    $path.AddLine($x + $w * 0.92, $y + $crownH, $x + $w * 0.08, $y + $crownH)
    $path.CloseFigure()
    $g.FillPath($enamel, $path)
    for ($i = 0; $i -lt $roots; $i++) {
        $rw = $w * 0.84 / $roots
        $rx = $x + $w * 0.08 + $i * $rw
        $pts = [Drawing.PointF[]]@((New-Object Drawing.PointF($rx, ($y + $crownH))), (New-Object Drawing.PointF(($rx + $rw), ($y + $crownH))), (New-Object Drawing.PointF(($rx + $rw * 0.62), ($y + $h))), (New-Object Drawing.PointF(($rx + $rw * 0.38), ($y + $h))))
        $g.FillPolygon($dentin, $pts)
        $cx = $rx + $rw / 2
        if ($canal -eq 'filled') { $pen = New-Object Drawing.Pen([Drawing.Color]::White, [Math]::Max(4, $rw * 0.16)) }
        elseif ($canal -eq 'file') { $pen = New-Object Drawing.Pen([Drawing.Color]::White, 2) }
        else { $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(60, 60, 60), [Math]::Max(3, $rw * 0.12)) }
        $g.DrawLine($pen, $cx, ($y + $crownH * 0.75), $cx, ($y + $h * 0.95))
    }
}
function New-PeriapicalImage([string]$name, [string]$canal) {
    $c = New-Canvas 800 620 ([Drawing.Color]::FromArgb(28, 28, 30))
    $br = New-Object Drawing.Drawing2D.LinearGradientBrush((New-Object Drawing.Rectangle(0, 0, 800, 620)), [Drawing.Color]::FromArgb(70, 70, 72), [Drawing.Color]::FromArgb(20, 20, 22), 90)
    $c.G.FillRectangle($br, 0, 0, 800, 620)
    Add-Tooth $c.G 70 110 190 430 2 'empty'
    Add-Tooth $c.G 300 90 210 460 2 $canal
    Add-Tooth $c.G 550 120 180 410 1 'empty'
    return (Save-Canvas $c (Join-Path $imgDir $name))
}
function New-PanoImage([string]$name) {
    $c = New-Canvas 1200 600 ([Drawing.Color]::FromArgb(24, 24, 26))
    $jaw = New-Object Drawing.Pen([Drawing.Color]::FromArgb(110, 110, 112), 46)
    $c.G.DrawArc($jaw, 120, -260, 960, 760, 20, 140)
    for ($i = 0; $i -lt 14; $i++) {
        $x = 210 + $i * 56
        $dy = [Math]::Pow(($i - 6.5) / 6.5, 2) * 60
        Add-Tooth $c.G $x (250 - $dy) 44 120 1 'empty'
        $c.G.TranslateTransform(($x + 22), (410 - $dy)); $c.G.RotateTransform(180)
        Add-Tooth $c.G -22 -60 44 120 1 'empty'
        $c.G.ResetTransform()
    }
    return (Save-Canvas $c (Join-Path $imgDir $name))
}
function New-IntraoralImage([string]$name, [string]$cardName, [int]$seed) {
    $c = New-Canvas 900 680 ([Drawing.Color]::FromArgb(172, 78, 84))
    $dam = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(46, 140, 96 + $seed * 12))
    $c.G.FillRectangle($dam, 120, 70, 660, 400)
    $tooth = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(244, 240, 226))
    for ($i = 0; $i -lt 3; $i++) { $c.G.FillEllipse($tooth, (300 + $i * 105 + $seed * 9), 200, 96, 120) }
    $steel = New-Object Drawing.Pen([Drawing.Color]::FromArgb(200, 205, 210), 10)
    $c.G.DrawArc($steel, (380 + $seed * 9), 170, 150, 180, 200, 140)
    if ($cardName) {
        $c.G.FillRectangle([Drawing.Brushes]::White, 40, 500, 380, 150)
        $c.G.FillRectangle((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(0, 122, 96))), 40, 500, 380, 34)
        $f1 = New-Object Drawing.Font('Microsoft JhengHei UI', 13, [Drawing.FontStyle]::Bold)
        $f2 = New-Object Drawing.Font('Microsoft JhengHei UI', 20, [Drawing.FontStyle]::Bold)
        $c.G.DrawString('全民健康保險（示意卡）', $f1, [Drawing.Brushes]::White, 50, 505)
        $c.G.DrawString($cardName, $f2, [Drawing.Brushes]::Black, 56, 548)
        $c.G.DrawString('A1********　70/01/01', $f1, [Drawing.Brushes]::DimGray, 56, 600)
    }
    return (Save-Canvas $c (Join-Path $imgDir $name))
}
function New-SheetImage([string]$name, [string]$title, [string]$who) {
    $c = New-Canvas 760 1000 ([Drawing.Color]::FromArgb(250, 250, 246))
    $f1 = New-Object Drawing.Font('Microsoft JhengHei UI', 24, [Drawing.FontStyle]::Bold)
    $f2 = New-Object Drawing.Font('Microsoft JhengHei UI', 16)
    $c.G.DrawString($title, $f1, [Drawing.Brushes]::Black, 60, 60)
    $c.G.DrawString($who, $f2, [Drawing.Brushes]::DarkBlue, 60, 120)
    $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(120, 120, 120), 1.5)
    for ($r = 0; $r -le 12; $r++) { $c.G.DrawLine($pen, 60, (190 + $r * 58), 700, (190 + $r * 58)) }
    for ($k = 0; $k -le 16; $k++) { $c.G.DrawLine($pen, (60 + $k * 40), 190, (60 + $k * 40), 886) }
    $rnd = New-Object Random(7 + $title.Length)
    for ($r = 0; $r -lt 12; $r += 2) { for ($k = 0; $k -lt 16; $k++) { $c.G.DrawString([string]$rnd.Next(2, 7), $f2, [Drawing.Brushes]::DarkBlue, (68 + $k * 40), (202 + $r * 58)) } }
    # the "示意圖" mark is white: put a dark strip under it on a paper sheet
    $c.G.FillRectangle((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(90, 90, 90))), 0, 0, 110, 44)
    return (Save-Canvas $c (Join-Path $imgDir $name))
}

# Real X-rays (the clinic asked for real films in the video): which file in
# xray_staging stands in for each demo film is listed in
# video\real_xrays.local.json -- a per-clinic file, not in the repo, because
# the clinic's film file names carry part of the chart number. The films carry
# no patient name (only R/L and the machine label); names, chart numbers and
# file names on the page stay made up. Without that file (or a listed film)
# the drawn placeholder is used. Photos and record sheets are always drawn,
# since real ones would show an NHI card or handwriting.
#   { "2345_1126_INTRA_3.jpg": "<a film in xray_staging>", ..., "perio_pano": "<a pano>" }
$xrayRoot = Join-Path (Split-Path $PSScriptRoot -Parent) 'xray_staging'
$realMap = @{}
$mapFile = Join-Path $PSScriptRoot 'real_xrays.local.json'
if (Test-Path -LiteralPath $mapFile) { $j = [IO.File]::ReadAllText($mapFile, [Text.Encoding]::UTF8) | ConvertFrom-Json; foreach ($pr in $j.PSObject.Properties) { $realMap[$pr.Name] = [string]$pr.Value } }
function Get-DemoXray([string]$name, [scriptblock]$drawn) {
    if ($realMap.ContainsKey($name) -and (Test-Path -LiteralPath $xrayRoot)) {
        $f = Get-ChildItem -LiteralPath $xrayRoot -Recurse -File -Filter $realMap[$name] | Select-Object -First 1
        if ($f) { $path = Join-Path $imgDir $name; Copy-Item -LiteralPath $f.FullName -Destination $path -Force; return $path }
        Write-Warning "xray_staging 裡找不到 $($realMap[$name])，$name 改用示意圖"
    }
    return (& $drawn)
}
$pre   = Get-DemoXray '2345_1126_INTRA_3.jpg' { New-PeriapicalImage '2345_1126_INTRA_3.jpg' 'empty' }
$post  = Get-DemoXray '2345_1126_INTRA_5.jpg' { New-PeriapicalImage '2345_1126_INTRA_5.jpg' 'filled' }
$photo = New-IntraoralImage '20261126_101502.jpg' '王小明' 0
$pano1 = Get-DemoXray '3456_1126_PAN_20260812_E20411.jpg' { New-PanoImage '3456_1126_PAN_20260812_E20411.jpg' }
$cand1 = New-IntraoralImage '20261126_143311.jpg' '林志皓' 1
$cand2 = New-IntraoralImage '20261126_151840.jpg' '' 2
$cand3 = New-IntraoralImage '20261126_162207.jpg' '吳佩珊' 3
$pano2 = Get-DemoXray '5678_1125_PAN_20260916_E20933.jpg' { New-PanoImage '5678_1125_PAN_20260916_E20933.jpg' }
$sheet1 = New-SheetImage '20261020_113402.jpg' '基本資料／接受檢查確認單' '姓名：張淑芬　身分證字號：B2********'
$sheet2 = New-SheetImage '20261125_170511.jpg' '牙周病檢查記錄表' ''
$sheet3 = New-SheetImage '20261125_170538.jpg' '牙菌斑控制記錄表' '姓名：張淑芬'
# P3601C: one doctor's 自我考評表 pages (drawn), attached to each of that doctor's P3601C visits.
$eval = @(1..3 | ForEach-Object { New-SheetImage ('{0:D2}_自我考評表.jpg' -f $_) "醫師自我考評表（第 $_ 頁）" '醫師：陳醫師' })
$manual = Get-DemoXray 'IMG_0042.jpg' { New-PeriapicalImage 'IMG_0042.jpg' 'file' }
$hist1 = Get-DemoXray '9012_1120_INTRA_2.jpg' { New-PeriapicalImage '9012_1120_INTRA_2.jpg' 'filled' }
$hist2 = Get-DemoXray '8123_1118_PAN_20261118_E21007.jpg' { New-PanoImage '8123_1118_PAN_20261118_E21007.jpg' }
# -PickDir: a made-up camera folder for the file window -- that day's drawn photos,
# and the one nobody matched (黃國棟's, whose visit shows "no photo found").
if ($PickDir) {
    New-Item -ItemType Directory -Path $PickDir -Force | Out-Null
    foreach ($f in $photo, $cand1, $cand2, $cand3) { Copy-Item -LiteralPath $f -Destination $PickDir -Force }
    $keepDir = $imgDir; $imgDir = $PickDir
    $null = New-IntraoralImage '20261126_164012.jpg' '黃國棟' 5
    $null = New-IntraoralImage '20261126_164020.jpg' '' 6
    $imgDir = $keepDir
}
# ---- made-up visits ----
# Where the page says a file came from: a clinic-like path, not this PC's work folder.
function Get-ShownPath([string]$path) {
    $leaf = Split-Path $path -Leaf
    if ($leaf -match '^\d{8}_\d{6}') { "\\ClinicNAS\camera\1F camera\$leaf" } else { "C:\健保附件工具\xray_staging\$leaf" }
}
function New-Item2($id, $name, $date, $code, $via, $conf, $path, $status) {
    [pscustomobject]@{ Id = $id; Name = $name; VisitDate = $date; Code = $code; Via = $via; Confidence = $conf; Source = (Get-ShownPath $path); Status = $status; PhotoPath = $path }
}
$items = @(
    (New-Item2 '000012345_1151126_012_x1' '王小明' '2026/11/26' '90015C' 'Dimaxis 根尖片：病歷編號與就診當天日期相符' 'high' $pre 'AI 視覺判讀：術前✓、術後✓'),
    (New-Item2 '000012345_1151126_012_x2' '王小明' '2026/11/26' '90015C' 'Dimaxis 根尖片：病歷編號與就診當天日期相符' 'high' $post 'AI 視覺判讀：術前✓、術後✓'),
    (New-Item2 '000012345_1151126_012' '王小明' '2026/11/26' '90012C' 'NAS照片 OCR 姓名與病患姓名完全相符' 'high' $photo '第二道核對通過：身分證字號、生日都跟病歷相符。'),
    (New-Item2 '000023456_1151126_005_x1' '陳美華' '2026/11/26' '92014C' '環口片：病歷編號相符（拍攝日見檔名）' 'high' $pano1 'EzDent-i 環口片（拍攝日 20260812）'),
    (New-Item2 '000034567_1151126_003_g1' '林志豪' '2026/11/26' '90012C' '姓名不符，請人工比對（OCR讀到：林志皓）' 'low' $cand1 '辨識備註：健保卡上的姓名第三個字不清楚'),
    (New-Item2 '000034567_1151126_003_g2' '林志豪' '2026/11/26' '90012C' '姓名不符，請人工比對（OCR讀到：(無法辨識)）' 'low' $cand2 '辨識備註：照片裡沒有拍到健保卡'),
    (New-Item2 '000034567_1151126_003_g3' '林志豪' '2026/11/26' '90012C' '姓名不符，請人工比對（OCR讀到：吳佩珊）' 'low' $cand3 '辨識備註：健保卡姓名清楚'),
    # The same photo (no NHI card in it) offered for a second patient of that day:
    # confirming it for one marks it 「有誤」 for the other (the page does that).
    (New-Item2 '000091234_1151126_007_g1' '鄭雅文' '2026/11/26' '90012C' '姓名不符，請人工比對（OCR讀到：(無法辨識)）' 'low' $cand2 '辨識備註：照片裡沒有拍到健保卡'),
    (New-Item2 '000045678_1151125_008_x1' '張淑芬' '2026/11/25' '91023C' '環口片：病歷編號相符（拍攝日見檔名）' 'high' $pano2 'EzDent-i 環口片（拍攝日 20260916）'),
    (New-Item2 '000045678_1151125_008_dconsent1' '張淑芬' '2026/11/25' '91023C' '基本資料／確認單（2026/10/20 拍）：表單上的身分證字號、姓名都跟病歷相符' 'high' $sheet1 '辨識備註：手寫姓名與身分證字號清楚'),
    (New-Item2 '000045678_1151125_008_dchart1' '張淑芬' '2026/11/25' '91023C' '牙周病檢查（囊袋深度）記錄表（2026/11/25 拍）：這張本身讀不到可核對的資料，是跟這位病患的其他表單連續拍的，請人工核對' 'low' $sheet2 '辨識備註：表單上沒有姓名欄'),
    (New-Item2 '000045678_1151125_008_dplaque1' '張淑芬' '2026/11/25' '91023C' '牙菌斑控制記錄表（2026/11/25 拍）：只有手寫姓名跟病歷相符，沒有身分證字號或生日可以再核對，請人工核對' 'mid' $sheet3 '辨識備註：手寫姓名清楚')
)
$items += @(1..3 | ForEach-Object { New-Item2 ('000067123_1151126_009_e{0}' -f $_) '周文彬' '2026/11/26' 'P3601C' "「陳醫師」醫師的自我考評表（第 $_／3 張）" 'high' $eval[$_ - 1] 'P3601C 申報：附上看診醫師的自我考評表' })
$missing = @(
    [pscustomobject]@{ Id = '000056789_1151126_021'; Name = '黃國棟'; VisitDate = '2026/11/26'; Code = '90012C'; Note = '2026/11/26 相機資料夾沒有任何照片，請確認是否忘記拍照或照片存在別處。' },
    [pscustomobject]@{ Id = '000078456_1151125_004_e'; Name = '吳建志'; VisitDate = '2026/11/25'; Code = 'P3601C'; Note = '還沒有「林醫師」醫師的自我考評表：請在啟動視窗按「位置設定」→「P3601C 考評表」，選這位醫師、上傳考評表的圖片。' }
)

$html = New-ReviewToolHtml -Matches $items -Missing $missing -Check @() -OutPath (Join-Path $WorkDir 'demo_review.html') -NoAutoOpen | Select-Object -Last 1
# Lets build_video.ps1 put the page into a given state from the address (#s=...).
$hook = [IO.File]::ReadAllText("$PSScriptRoot\demo_hook.js", [Text.Encoding]::UTF8)
$page = [IO.File]::ReadAllText($html, [Text.Encoding]::UTF8).Replace('</body>', "<script>`n$hook`n</script>`n</body>")
[IO.File]::WriteAllText($html, $page, (New-Object Text.UTF8Encoding($false)))

$server = Start-ReviewServer -HtmlPath $html -ValidIds ([string[]]@($items.Id)) -Port $Port -NoAutoOpen
$st = $server.State
foreach ($i in $items) { $st.ImagePaths[$i.Id] = $i.PhotoPath }
[void]$st.Notices.Add([ordered]@{ level = 'ok'; text = '2026/11/25：上傳清單完整（41 筆）。' })
[void]$st.Notices.Add([ordered]@{ level = 'warn'; text = '2026/11/26：上傳清單有 36 筆，估計少了 2 筆已完診的就診（李〇〇、周〇〇）。這些就診寫不進去，需要對這天重新執行「1.資料轉入選取」。' })
[void]$st.Notices.Add([ordered]@{ level = 'bad'; text = '2026/11/27：Cooper 還沒有這天的上傳清單（看診 44 筆）。找得到片也寫不進去，請先在 Cooper 執行「1.資料轉入選取」，日期起、日期止都填這一天，再回來按上傳。' })
$gaps = @(
    [ordered]@{ 就診日期 = '2026/11/26'; 姓名 = '黃國棟'; 病歷號 = '000056789'; 次數 = 21; 相關代碼 = '90012C'; 需要 = '口內照片 1 張'; 已附 = '0 件'; 說明 = '還沒有任何附件' },
    [ordered]@{ 就診日期 = '2026/11/26'; 姓名 = '蔡宜君'; 病歷號 = '000067890'; 次數 = 4; 相關代碼 = '90007C'; 需要 = 'X光片 2 張'; 已附 = '1 件（7890_1126_INTRA_2.JPG）'; 說明 = '已附的數量少於規則需要的數量，可能不齊全' },
    [ordered]@{ 就診日期 = '2026/11/25'; 姓名 = '張淑芬'; 病歷號 = '000045678'; 次數 = 8; 相關代碼 = '91023C'; 需要 = 'X光片 1 張、記錄表 3 張（基本資料／確認單、牙周病檢查（囊袋深度）記錄表、牙菌斑控制記錄表）'; 已附 = '0 件'; 說明 = '還沒有任何附件' }
)
foreach ($g in $gaps) { [void]$st.Missing.Add($g) }
function ConvertTo-DataUrl([string]$path) { 'data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath $path -MaxWidth 220) }
[void]$st.History.Add([ordered]@{ id = 'h_000089012_006_9012_1120_INTRA_2.JPG'; name = '許雅婷'; pid = '000089012'; visitNo = 6; visitDate = '2026/11/20'; file = '9012_1120_INTRA_2.JPG'; fdi = '36'; time = '2026/11/21 09:12'; locked = $false; photo = (ConvertTo-DataUrl $hist1) })
[void]$st.History.Add([ordered]@{ id = 'h_000078123_002_8123_1118_PAN_20261118_E21007.JPG'; name = '劉建宏'; pid = '000078123'; visitNo = 2; visitDate = '2026/11/18'; file = '8123_1118_PAN_20261118_E21007.JPG'; fdi = 'FM'; time = '2026/11/19 09:05'; locked = $true; photo = (ConvertTo-DataUrl $hist2) })
$st.ImagePaths['h_000089012_006_9012_1120_INTRA_2.JPG'] = $hist1
$st.ImagePaths['h_000078123_002_8123_1118_PAN_20261118_E21007.JPG'] = $hist2
$st.ValidIds = [string[]]@($items.Id + @($st.History | ForEach-Object { $_.id }))
$st.DynVersion = 1

$nameById = @{}; foreach ($i in $items) { $nameById[$i.Id] = $i }
$onUpload = {
    param($ids)
    foreach ($id in $ids) {
        $it = $nameById[$id]; if (-not $it) { continue }
        for ($k = $st.Items.Count - 1; $k -ge 0; $k--) { if ($st.Items[$k].id -eq $id) { $st.Items.RemoveAt($k) } }
        [void]$st.Items.Add([ordered]@{ id = $id; name = $it.Name; state = 'ok'; message = "【示範，沒有寫入】$((Split-Path $it.PhotoPath -Leaf).ToUpper())，掛在 $($it.Code)"; auto = $false })
        Write-Host ("上傳 {0}（{1} 第{2}次）{3} ... OK（示範，沒有寫入）" -f $it.Name, $id.Substring(0, 9), [int]$id.Substring(18, 3), (Split-Path $it.PhotoPath -Leaf).ToUpper())
        Start-Sleep -Milliseconds 120
    }
    Start-Sleep -Milliseconds 300
}
# 翻轉／旋轉 in the viewer: the same as the real tool, on a copy of the demo image.
$editDir = Join-Path $imgDir '_edited'
New-Item -ItemType Directory -Path $editDir -Force | Out-Null
$script:EditSrc = @{}
$onEdit = {
    param($req)
    $id = [string]$req.id; if (-not $nameById[$id]) { return }
    if (-not $script:EditSrc[$id]) { $script:EditSrc[$id] = $st.ImagePaths[$id] }
    $dst = Join-Path $editDir ($id + '.jpg')
    if ($req.op -eq 'reset') { $st.ImagePaths[$id] = $script:EditSrc[$id]; $edited = $false }
    else {
        $flip = @{ cw = 'Rotate90FlipNone'; ccw = 'Rotate270FlipNone'; hflip = 'RotateNoneFlipX'; vflip = 'RotateNoneFlipY' }[[string]$req.op]
        $bytes = [IO.File]::ReadAllBytes($st.ImagePaths[$id])
        $ms = New-Object IO.MemoryStream(, $bytes); $img = [Drawing.Image]::FromStream($ms)
        try { $img.RotateFlip([Drawing.RotateFlipType]$flip); $img.Save($dst, [Drawing.Imaging.ImageFormat]::Jpeg) } finally { $img.Dispose(); $ms.Dispose() }
        $st.ImagePaths[$id] = $dst; $edited = $true
    }
    $prev = $st.Edits[$id]
    $st.Edits[$id] = [ordered]@{ photo = ('data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath $st.ImagePaths[$id])); v = 1 + [int]$(if ($prev) { $prev.v }); edited = $edited }
    $st.DynVersion = 1 + [int]$st.DynVersion
}
$onUndo = {
    param($ids)
    foreach ($id in $ids) {
        if ($id -like 'h_*') { $st.Message = '【示範】已撤回。'; for ($k = $st.History.Count - 1; $k -ge 0; $k--) { if ($st.History[$k].id -eq $id) { $st.History.RemoveAt($k) } }; $st.DynVersion = 1 + [int]$st.DynVersion; continue }
        for ($k = $st.Items.Count - 1; $k -ge 0; $k--) { if ($st.Items[$k].id -eq $id) { $st.Items.RemoveAt($k) } }
        [void]$st.Items.Add([ordered]@{ id = $id; name = $nameById[$id].Name; state = 'undone'; message = '【示範】已撤回'; auto = $false })
    }
}
$script:Picked = 0
$visitName = @{}; foreach ($i in $items) { $visitName[$i.Id.Substring(0, 9)] = @{ Name = $i.Name; Date = $i.VisitDate; Roc = $i.Id.Substring(10, 7) } }
foreach ($m in $missing) { $visitName[$m.Id.Substring(0, 9)] = @{ Name = $m.Name; Date = $m.VisitDate; Roc = $m.Id.Substring(10, 7) } }
Add-Type -AssemblyName System.Windows.Forms
$onPickDialog = {
    param($req)
    # Like run_attachment_review.ps1's: a real file window on this computer, in front of the browser.
    $pid_ = ([string]$req.pid).PadLeft(9, '0'); $v = $visitName[$pid_]; $visitNo = [int]$req.visitNo
    if (-not $v) { $st.PickMessage = '就診資料不正確，沒有加入。'; return }
    $st.PickMessage = "請在這台電腦跳出的視窗選檔案：$($v.Name) $($v.Date) 的附件（JPG，可以多選）…"
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = "選 $($v.Name) $($v.Date) 的附件（X 光片、照片或記錄表）"
    $dlg.Filter = 'JPG 圖檔 (*.jpg;*.jpeg)|*.jpg;*.jpeg'; $dlg.Multiselect = $true; $dlg.InitialDirectory = $PickDir
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true; $owner.ShowInTaskbar = $false; $owner.Opacity = 0; $owner.StartPosition = 'CenterScreen'; $owner.Size = New-Object System.Drawing.Size(1, 1)
    try { $owner.Show(); $owner.Activate(); $ok = $dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK; $files = @($dlg.FileNames) } finally { $owner.Close(); $owner.Dispose(); $dlg.Dispose() }
    if (-not $ok -or $files.Count -eq 0) { $st.PickMessage = '沒有選檔案。'; return }
    foreach ($file in $files) {
        $script:Picked++
        $id = '{0}_{1}_{2:D3}_m{3}' -f $pid_, $v.Roc, $visitNo, $script:Picked
        $it = New-Item2 $id $v.Name $v.Date '90012C' '人工選的檔案（當作口內照片，掛在 90012C）' 'high' $file '這張是人工指定的，沒有經過程式比對。'
        $nameById[$id] = $it; $st.ImagePaths[$id] = $file
        [void]$st.Extra.Add([ordered]@{ id = $id; name = $v.Name; visitDate = $v.Date; code = '90012C'; via = $it.Via; confidence = 'high'; source = $it.Source; status = $it.Status; manual = $true; photo = ('data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath $file)) })
        $st.ValidIds = [string[]]@($st.ValidIds + $id)
    }
    $st.DynVersion = 1 + [int]$st.DynVersion
    $st.PickMessage = "已加入 $($files.Count) 個檔案並標成「確認」，按右上角的上傳才會寫入 Cooper。"
}
$onPick = {
    param($req)
    if ($PickDir) { & $onPickDialog $req; return }
    $script:Picked++
    $id = '000034567_1151126_003_m{0}' -f $script:Picked
    $it = New-Item2 $id '林志豪' '2026/11/26' '90012C' '人工選的檔案（口內照片）' 'high' $photo '這張是人工指定的，沒有經過程式比對。'
    $nameById[$id] = $it
    $st.ImagePaths[$id] = $manual
    [void]$st.Extra.Add([ordered]@{ id = $id; name = $it.Name; visitDate = $it.VisitDate; code = $it.Code; via = $it.Via; confidence = 'high'; source = 'D:\照片\IMG_0042.jpg'; status = $it.Status; manual = $true; photo = ('data:image/jpeg;base64,' + (Convert-ImageToReviewThumbnail -ImagePath (New-IntraoralImage 'IMG_0042_photo.jpg' '林志豪' 4))) })
    $st.ValidIds = [string[]]@($st.ValidIds + $id)
    $st.DynVersion = 1 + [int]$st.DynVersion
    $st.PickMessage = '已加入 1 個檔案並標成「確認」，按右上角的上傳才會寫入 Cooper。'
}
$st.Simulate = $true    # the page's 練習模式 bar: nothing here is written anywhere
Write-Host "$ReadyText $($server.Url)"
if (-not $NoAutoOpen) { Start-Process $server.Url }
Wait-ReviewUploads -Server $server -OnUpload $onUpload -OnUndo $onUndo -OnPick $onPick -OnEdit $onEdit
