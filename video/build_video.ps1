# build_video.ps1
# Builds the how-to video for the attachment tool:
#   1. starts the DEMO review page (video\demo_review.ps1 -- made-up patients,
#      drawn placeholder images, no real data) and photographs each step with
#      headless Edge
#   2. composes the frames (page screenshots, launcher window shots from
#      video\assets, drawn title cards) and a subtitle box per sentence
#   3. reads each sentence aloud (see -Voice)
#   4. assembles everything with ffmpeg (tools\ffmpeg.exe): slow zoom, fades,
#      a progress line under each subtitle
#
# Look: a pastel colour per chapter with soft circles, a header, the picture
# on a white card under a chapter pill, and a dark rounded subtitle box whose
# key words are in colour. In a sentence, 「…」 and *…* are shown in colour
# (the stars are not shown or read aloud).
#
#   powershell -ExecutionPolicy Bypass -File video\build_video.ps1
#
# -Voice hsiaochen  needs the `edge-tts` command (zh-TW-HsiaoChenNeural)
# -Voice local      the Windows voice installed on this PC (a stand-in)
# -Voice auto       hsiaochen when edge-tts is installed, otherwise local
# Output: video\健保附件工具_使用教學.mp4

param(
    [ValidateSet('auto', 'hsiaochen', 'local')][string]$Voice = 'auto',
    [string]$LocalVoice = 'Microsoft Hanhan Desktop',
    [int]$Port = 8799,
    [switch]$SkipCapture,   # reuse the screenshots from the last run
    [switch]$FramesOnly     # only draw the frames (work\frames\*_preview.png) to check the look
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Speech

$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path $PSScriptRoot 'work'
$shots = Join-Path $work 'shots'; $frames = Join-Path $work 'frames'; $audio = Join-Path $work 'audio'; $clips = Join-Path $work 'clips'
foreach ($d in $work, $shots, $frames, $audio, $clips) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
$ffmpeg = Join-Path $root 'tools\ffmpeg.exe'
if (-not (Test-Path -LiteralPath $ffmpeg)) { throw "找不到 tools\ffmpeg.exe" }
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $edge) { throw "找不到 Microsoft Edge（用來拍示範頁面的畫面）" }
$W = 1920; $H = 1080; $FPS = 30
$fontName = 'Microsoft JhengHei UI'

# Runs a program hidden and returns @{ Code; Err } (ffmpeg reports on stderr).
function Invoke-Tool([string]$exe, [string[]]$argList) {
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = ($argList | ForEach-Object { if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardError = $true; $psi.RedirectStandardOutput = $true
    $p = [Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync(); $outTask = $p.StandardOutput.ReadToEndAsync()
    $p.WaitForExit()
    return @{ Code = $p.ExitCode; Err = $errTask.Result; Out = $outTask.Result }
}
function Get-MediaSeconds([string]$file) {
    $r = Invoke-Tool $ffmpeg @('-hide_banner', '-i', $file)
    if ($r.Err -match 'Duration:\s*(\d+):(\d+):(\d+\.\d+)') { return [double]$Matches[1] * 3600 + [double]$Matches[2] * 60 + [double]$Matches[3] }
    throw "讀不到長度：$file"
}

# ---------------------------------------------------------------- the script
# Kind: card (drawn), launcher (window shot from assets + highlight boxes in
# the shot's own pixels), page (demo page state). Beats are the sentences;
# each is one subtitle and one piece of narration.
$scenes = @(
    @{ Chapter = '簡介'; Kind = 'card'; Title = 'Dr. Cooper EMR　健保附件工具'; Sub = '使用教學'; Lines = @(); Beats = @(
        '這支影片介紹*健保附件工具*怎麼使用。',
        '它會自動找出還缺 X 光片、口內照片或牙周記錄表的就診，把找到的圖列出來讓你確認，*確認之後*才寫進 Cooper 電子病歷。',
        '需要的 X 光片，程式會自己到 *VATECH* 的環口片資料庫、*ScanX* 的根尖片資料庫裡撈出來，*不用一張一張匯出*。') },
    @{ Chapter = '簡介'; Kind = 'card'; Title = '每天的流程：四個步驟'; Lines = @('在 Cooper 產生昨天的上傳清單', '開啟工具，讓程式找圖', '在審核頁面逐張確認', '按上傳，再看還缺什麼'); Numbered = $true; Beats = @(
        '每天的流程只有*四個步驟*。',
        '先在 Cooper 產生昨天的上傳清單，接著開啟工具讓程式找圖，然後在審核頁面*逐張確認*，最後按上傳。') },
    @{ Chapter = '事前準備'; Kind = 'card'; Title = '先在 Cooper 執行「1.資料轉入選取」'; Lines = @('日期起、日期止都填「昨天」，一次只產生一天', '當天的就診不要產生，等隔天再做', '沒有產生清單的日期，找得到圖也寫不進去'); Beats = @(
        '開始之前，先在 Cooper 執行「資料轉入選取」。日期起和日期止都填*昨天*，一次只產生*一天*。',
        '當天的就診不要產生，要等*隔天*。沒有產生清單的日期，程式就算找到圖，也*寫不進去*。') },
    @{ Chapter = '開啟工具'; Kind = 'launcher'; Shot = 'launcher_start.png'; Boxes = @(, @(44, 180, 650, 34)); Beats = @(
        '在程式資料夾點兩下「健保附件工具」。',
        '最上面選要處理的就診日期，預設是最近七天到昨天，*今天不能選*。') },
    @{ Chapter = '開啟工具'; Kind = 'launcher'; Shot = 'launcher_start.png'; Boxes = @(, @(46, 216, 418, 24)); Beats = @(
        '新手可以先勾「練習模式」。整個流程照走，但*不會真的寫入 Cooper*，可以放心練習。') },
    @{ Chapter = '開啟工具'; Kind = 'launcher'; Shot = 'launcher_ready.png'; Boxes = @(@(46, 246, 237, 42), @(30, 403, 778, 96)); Beats = @(
        '按下「開始找片」，視窗會顯示目前的進度。第一次比較久，因為要辨識相機資料夾裡的照片。',
        '完成後會自動開啟審核頁面。這個視窗要*保持開著*，全部做完再關。') },
    @{ Chapter = '審核頁面'; Kind = 'page'; State = 'notices'; Beats = @(
        '審核頁面最上面是提醒。哪一天的上傳清單還沒產生，或是不完整，會用顏色標出來。',
        '看到*紅色或黃色*的提醒，就回 Cooper 對那一天執行「資料轉入選取」。') },
    @{ Chapter = '審核頁面'; Kind = 'page'; State = 'cards'; Beats = @(
        '下面每一張卡片是*一次就診*，同一次就診找到的圖會排在一起，方便比較。',
        '每張圖下面寫著它會掛在哪個代碼、是怎麼配對到的，還有辨識的*信心高低*。') },
    @{ Chapter = '審核頁面'; Kind = 'page'; State = 'eye'; Beats = @(
        '看久了眼睛累，可以打開左上角的「*護眼模式*」，畫面會調暗、降低對比。牙周填表頁面右上角也有同樣的開關，每台電腦會記住你的選擇。') },
    @{ Chapter = '大圖檢視'; Kind = 'page'; State = 'viewer'; Beats = @(
        '點任何一張圖，或按上方的「開始看大圖」，就進入*大圖檢視*。',
        '右邊是這張圖的說明，下面是同一次就診的其他圖。') },
    @{ Chapter = '大圖檢視'; Kind = 'page'; State = 'viewer2'; Beats = @(
        '用鍵盤的*左右鍵*換張。按 *Enter* 是確認，按 *N* 是配對有誤。',
        '按完會自動跳到下一張還沒看的。全部看完，按 *Esc* 回到清單。') },
    @{ Chapter = '找圖規則'; Kind = 'card'; Title = '程式照診所的規定找圖'; Lines = @('拔牙類：根尖片，或環口片', '根管治療：術前、術後的根尖片', '橡皮障：當天的口內照片，要拍到健保卡', '牙周病：全口根尖片片套或環口片，加三張記錄表'); Beats = @(
        '程式是照診所的規定找圖。拔牙類找*根尖片或環口片*，根管治療要*術前和術後*的根尖片。',
        '橡皮障要當天的口內照片，而且要*拍到健保卡*。牙周病統合治療有 *14 張根尖片的片套*就附整套，沒有才用環口片，再加上*三張記錄表*。') },
    @{ Chapter = '需要人工判斷'; Kind = 'page'; State = 'low'; Beats = @(
        '*信心低*的要特別留意。像這一筆，照片上讀到的姓名跟病患不一樣，程式不敢確定。',
        '所以它把當天的幾組照片都列出來，由你挑出對的那一張，其他的按「有誤」。') },
    @{ Chapter = '需要人工判斷'; Kind = 'page'; State = 'docs'; Beats = @(
        '牙周的記錄表，拍完留在相機資料夾就好，*不用改檔名*。',
        '程式會讀表單上的姓名、身分證字號和病歷號碼。*兩項資料*都對得上才算確定，只對上姓名的，會標出來請你核對。') },
    @{ Chapter = '自己選檔案'; Kind = 'page'; State = 'pick'; Beats = @(
        '如果程式找到的都不對，或是根本沒找到，先選好種類，再按「自己選檔案」。',
        '電腦會跳出視窗，讓你從資料夾裡挑檔案。') },
    @{ Chapter = '自己選檔案'; Kind = 'page'; State = 'picked'; Beats = @(
        '挑好的圖會出現在這次就診的卡片裡，並且標成「人工選的」。它一樣要*按上傳*，才會寫進 Cooper。') },
    @{ Chapter = '上傳'; Kind = 'page'; State = 'ready'; Beats = @(
        '全部看完之後，按右上角的「上傳已確認的項目到 Cooper」。',
        '程式會*先備份*，再把圖寫進去。只有按了*確認*的才會上傳，標示有誤和還沒看的都不會。') },
    @{ Chapter = '撤回與缺件'; Kind = 'page'; State = 'uploaded'; Beats = @(
        '上傳完成的圖會移到最上面。如果發現有錯，按「撤回」，就會從 Cooper 拿掉。') },
    @{ Chapter = '撤回與缺件'; Kind = 'page'; State = 'gaps'; Beats = @(
        '頁面下方會列出上傳之後*還缺圖*的就診，以及缺的是什麼。',
        '這些要請醫師補拍，或是用右邊的「自己選檔案」補上。') },
    @{ Chapter = '撤回與缺件'; Kind = 'page'; State = 'history'; Beats = @(
        '最下面是*最近三十天*由程式上傳的圖。就算程式已經關掉，之後才發現有錯，也可以在這裡撤回。',
        '已經送過健保上傳的圖，就*不能撤回*了。') },
    @{ Chapter = '回 Cooper 確認'; Kind = 'card'; Title = '上傳後，回 Cooper 看一下'; Lines = @('開啟「3.依功能選取圖片」', '按右下角的「重新讀取」', '剛寫進去的圖和牙位會出現在清單裡'); Beats = @(
        '上傳之後，回到 Cooper 的「依功能選取圖片」，按右下角的「重新讀取」，就能看到剛剛寫進去的圖。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'launcher'; Shot = 'launcher_start.png'; Boxes = @(, @(614, 330, 177, 42)); Beats = @(
        '接下來介紹牙周病統合治療的*填表頁面*。在健保附件工具的視窗按「牙周病填表」，就會開啟。',
        '它跟找片審核是分開的，兩個可以*同時開著*。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'card'; Title = '牙周病統合治療：填表頁面'; Lines = @('選醫師，點病患', '填術前、術後囊袋深度', '填牙菌斑（最多三次）', '按「完成」，交給附件工具上傳'); Numbered = $true; Beats = @(
        '流程是：選醫師、點病患、填囊袋深度和牙菌斑，最後按*完成*，交給附件工具上傳。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_list'; Beats = @(
        '先在上面*選醫師*，下面會列出這位醫師正在做牙周病統合治療的病患，還有每個療程在 Cooper 的就診日期和*填表進度*。',
        '點一下病患就開始填。檢查日期和醫師會*自動帶入*，填的內容會自動存在診所的共用資料夾，*換一台電腦也能接著填*。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_pano'; Beats = @(
        '頁面上會直接從 EzDent-i 取出這位病患的*環口片*，點一下可以放大，方便對照著填。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_pre'; Beats = @(
        '先填術前檢查日期和醫師。每顆牙的頰側，和顎側或舌側，各有*三個部位*。',
        '游標放在格子上，直接按數字鍵輸入囊袋深度，游標會*自動跳到下一格*，不用按 Enter。',
        '4 毫米會標成*黃色*，5 毫米以上標成*紅色*。10 毫米以上按 *Shift 加數字*，例如 Shift 加 0 就是 10。打錯了按 *Backspace*，會清除並退回一格。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_teeth'; Beats = @(
        '點一下牙位號碼，可以切換*正常、缺牙、植牙*。',
        '缺牙和植牙*不算進總齒數*，那幾格也不能填。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_more'; Beats = @(
        '勾選右上角的「顯示動搖度、根叉」，會多出兩排，可以記錄*動搖度*和*根叉侵犯*的等級。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_post'; Beats = @(
        '術後那一頁的填法一樣。格子裡*淡色的數字*，是同一個部位術前的值，方便對照。',
        '比術前*改善 2 毫米以上*的部位，格子底部會出現綠線。') },
    @{ Chapter = '牙周囊袋紀錄表'; Kind = 'page'; State = 'pf_stats'; Beats = @(
        '下面會自動算出總齒數、5 毫米以上的齒數，還有*改善率*。',
        '收案要總齒數 *16 顆以上*、5 毫米以上至少 *6 顆*；第三階段改善率要達到 *70%*。沒達到或還沒填完的，會用紅字提醒。') },
    @{ Chapter = '牙菌斑顯示表'; Kind = 'page'; State = 'pf_plaque'; Beats = @(
        '牙菌斑顯示表*最多記三次*，至少術前、術後各一次。先在上面選第幾次，再填執行日期和醫師。',
        '牙菌斑染色之後，有染到的部位*點一下變紅色*。也可以用鍵盤，按 *1* 是有、按 *0* 是無，連續往下輸入。',
        '下面會自動算出這一次的*牙菌斑指數*。') },
    @{ Chapter = '輸出表單'; Kind = 'page'; State = 'pf_out'; Beats = @(
        '全部填好之後，到「預覽輸出表單」，就會產生*牙周病檢查紀錄表*和*牙菌斑控制紀錄表*兩張圖，版面照官方的表單排。',
        '資料如果還有缺，例如部位沒填完、改善率不到，切到這一頁時會*跳出提醒*。') },
    @{ Chapter = '輸出表單'; Kind = 'page'; State = 'pf_finish'; Beats = @(
        '確認沒問題，就按「完成，交給健保附件工具上傳」。',
        '下次執行健保附件工具時，這兩張表會自動出現在*第三階段那次就診*的審核頁面，因為是打字產生的，*不用再核對身分*，確認後就跟 X 光片一起上傳。',
        '之後如果又修改，記得再按一次完成。') },
    @{ Chapter = '換電腦與排除問題'; Kind = 'launcher'; Shot = 'launcher_check.png'; Boxes = @(, @(630, 60, 178, 34)); Beats = @(
        '換一台電腦使用，或是程式出現錯誤的時候，按「檢查這台電腦的設定」。',
        '它會逐項列出哪些已經準備好、*哪一項還缺*，以及要怎麼處理。') },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒三件事'; Lines = @('當天的就診，隔天再處理', '每一張圖都要親眼確認', '全部做完，再關掉工具的視窗'); Numbered = $true; Beats = @(
        '最後提醒三件事。當天的就診*隔天再處理*，每一張圖都要*親眼確認*，全部做完*再關掉*工具的視窗。',
        '以上就是健保附件工具的使用方式。') }
)

# ---------------------------------------------------------------- 1. screenshots of the demo page
# Every shot is 1920x1080 pixels; a narrower window with a bigger scale makes
# the page's text larger (used for the perio chart, which is small print).
function Save-PageShot([string]$state, [string]$out, [string]$url, [int]$cssWidth = 1536) {
    $profile = Join-Path $work 'edge_profile'
    if (-not $url) { $url = "http://localhost:$Port/#s=$state" }
    if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
    $scale = [Math]::Round(1920.0 / $cssWidth, 4)
    $r = Invoke-Tool $edge @('--headless=new', '--disable-gpu', '--hide-scrollbars', '--no-first-run', '--no-default-browser-check', "--user-data-dir=$profile", "--window-size=$cssWidth,$([int]($cssWidth * 9 / 16))", "--force-device-scale-factor=$scale", '--virtual-time-budget=9000', "--screenshot=$out", $url)
    # The launcher can return before the browser has written the file.
    for ($i = 0; $i -lt 60 -and -not (Test-Path -LiteralPath $out); $i++) { Start-Sleep -Milliseconds 500 }
    if (-not (Test-Path -LiteralPath $out)) { throw "拍不到畫面 $state：$($r.Err)" }
    Start-Sleep -Milliseconds 300
}
if (-not $SkipCapture) {
    Write-Host '啟動示範頁面並拍畫面…'
    $demo = Start-Process "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSScriptRoot\demo_review.ps1`"", '-Port', $Port, '-NoAutoOpen' -WindowStyle Hidden -PassThru
    try {
        $up = $false
        for ($i = 0; $i -lt 60; $i++) { Start-Sleep -Milliseconds 500; try { $null = Invoke-RestMethod "http://localhost:$Port/status" -TimeoutSec 2; $up = $true; break } catch {} }
        if (-not $up) { throw '示範頁面沒有啟動' }
        $html = (Invoke-WebRequest "http://localhost:$Port/" -UseBasicParsing).Content
        $token = [regex]::Match($html, 'REVIEW_TOKEN = "([0-9a-f]+)"').Groups[1].Value
        $hdr = @{ 'X-Review-Token' = $token }
        function Wait-DemoIdle { for ($j = 0; $j -lt 40; $j++) { Start-Sleep -Milliseconds 300; $s = Invoke-RestMethod "http://localhost:$Port/status"; if ($s.phase -notin 'queued', 'running' -and -not $s.pickBusy) { return } } }
        foreach ($s in 'notices', 'cards', 'eye', 'viewer', 'viewer2', 'low', 'docs', 'pick') { Save-PageShot $s (Join-Path $shots "$s.png") }
        $null = Invoke-RestMethod "http://localhost:$Port/pick" -Method Post -Headers $hdr -ContentType 'application/json' -Body '{"pid":"000034567","visitNo":3,"kind":"photo"}'; Wait-DemoIdle
        foreach ($s in 'picked', 'ready') { Save-PageShot $s (Join-Path $shots "$s.png") }
        $ids = @([regex]::Matches($html, 'id: "(\d{9}_\d{7}_\d{3}[^"]*)"') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -notmatch '_g[13]$' }) + '000034567_1151126_003_m1'
        $null = Invoke-RestMethod "http://localhost:$Port/upload" -Method Post -Headers $hdr -ContentType 'application/json' -Body (@{ ids = $ids } | ConvertTo-Json); Wait-DemoIdle
        foreach ($s in 'uploaded', 'gaps', 'history') { Save-PageShot $s (Join-Path $shots "$s.png") }
    } finally {
        if (-not $demo.HasExited) { Stop-Process -Id $demo.Id -Force }
    }
    # The perio form (perio_form.html) with a made-up chart from perio_hook.js.
    $hook = [IO.File]::ReadAllText("$PSScriptRoot\perio_hook.js", [Text.Encoding]::UTF8)
    $page = [IO.File]::ReadAllText((Join-Path $root 'perio_form.html'), [Text.Encoding]::UTF8).Replace('</body>', "<script>`n$hook`n</script>`n</body>")
    $perioPage = Join-Path $work 'perio_demo.html'
    [IO.File]::WriteAllText($perioPage, $page, (New-Object Text.UTF8Encoding($false)))
    $perioUrl = 'file:///' + (($perioPage -replace '\\', '/') -replace ' ', '%20')
    # A real panoramic film for the form's pano panel (no patient name on it; the patient shown is made up).
    # Which one: "perio_pano" in video\real_xrays.local.json (not in the repo); without it the panel stays empty.
    $pf = $null; $mapFile = Join-Path $PSScriptRoot 'real_xrays.local.json'
    if (Test-Path -LiteralPath $mapFile) { $pat = ([IO.File]::ReadAllText($mapFile, [Text.Encoding]::UTF8) | ConvertFrom-Json).perio_pano; if ($pat) { $pf = Get-ChildItem -LiteralPath (Join-Path $root 'xray_staging') -Recurse -File -Filter $pat -ErrorAction SilentlyContinue | Select-Object -First 1 } }
    if ($pf) { Copy-Item -LiteralPath $pf.FullName -Destination (Join-Path $work 'perio_pano.jpg') -Force }
    foreach ($s in 'list', 'pano', 'pre', 'teeth', 'more', 'post', 'stats', 'plaque', 'out', 'finish') { Save-PageShot "pf_$s" (Join-Path $shots "pf_$s.png") "$perioUrl#s=$s" 1152 }
}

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
    $g.DrawString('示範牙醫診所．健保附件工具', (New-Font 20), (New-Brush $greyHex), 126, 64, $typo)
    Add-Pill $g '附件工具 小教室' 1876 36 22 $pal.Accent 'FFFFFF' -Right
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

if ($FramesOnly) {
    # Each scene's frame with its first subtitle on top, as it will look.
    for ($si = 0; $si -lt $scenes.Count; $si++) {
        $scene = $scenes[$si]; $tag = '{0:D2}' -f ($si + 1)
        $content = Join-Path $frames "$tag.png"; $strip = Join-Path $frames "$tag`_s0.png"
        switch ($scene.Kind) { 'card' { New-CardFrame $scene $content } 'launcher' { New-LauncherFrame $scene $content } 'page' { New-PageFrame $scene $content } }
        $null = New-SubtitleStrip (Get-Palette $scene.Chapter) @($scene.Beats)[-1] $strip
        $r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-i', $content, '-i', $strip, '-filter_complex', 'overlay=0:0', (Join-Path $frames "$tag`_preview.png"))
        if ($r.Code -ne 0) { throw $r.Err }
    }
    Write-Host "畫面預覽：$frames\*_preview.png"
    return
}

# ---------------------------------------------------------------- 3. narration
# edge-tts sends only the narration text (this script's own sentences, no
# patient data) to Microsoft's online speech service. `pip install --user`
# puts it outside PATH, so look there too.
$edgeTts = $null
if ($Voice -ne 'local') {
    $c = Get-Command edge-tts -ErrorAction SilentlyContinue
    if ($c) { $edgeTts = $c.Source }
    else { $edgeTts = @(Get-ChildItem "$env:APPDATA\Python\Python3*\Scripts\edge-tts.exe", "$env:LOCALAPPDATA\Programs\Python\Python3*\Scripts\edge-tts.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName)[0] }
    if ($Voice -eq 'hsiaochen' -and -not $edgeTts) { throw "找不到 edge-tts 指令，沒辦法用曉臻（zh-TW-HsiaoChenNeural）。安裝後再執行，或改用 -Voice local。" }
}
$useEdge = [bool]$edgeTts
Write-Host ("旁白語音：" + $(if ($useEdge) { 'zh-TW-HsiaoChenNeural（edge-tts）' } else { "$LocalVoice（這台電腦內建的語音，暫代）" }))
function New-Narration([string]$text, [string]$outBase) {
    $text = $text -replace '\*', ''
    if ($useEdge) {
        $mp3 = "$outBase.mp3"
        $r = Invoke-Tool $edgeTts @('--voice', 'zh-TW-HsiaoChenNeural', '--rate=+4%', '--text', $text, '--write-media', $mp3)
        if (-not (Test-Path -LiteralPath $mp3)) { throw "edge-tts 失敗：$($r.Err)" }
        return $mp3
    }
    $wav = "$outBase.wav"
    $syn = New-Object System.Speech.Synthesis.SpeechSynthesizer
    try {
        $syn.SelectVoice($LocalVoice); $syn.Rate = 1
        $syn.SetOutputToWaveFile($wav, (New-Object System.Speech.AudioFormat.SpeechAudioFormatInfo(44100, [System.Speech.AudioFormat.AudioBitsPerSample]::Sixteen, [System.Speech.AudioFormat.AudioChannel]::Mono)))
        # Read the keyboard keys and product name the way a person would say them.
        $syn.Speak(($text -replace 'Esc', ' E S C ' -replace 'X 光', 'X光'))
    } finally { $syn.Dispose() }
    return $wav
}

# ---------------------------------------------------------------- 4. one clip per scene, then join
$clipList = New-Object System.Collections.ArrayList
$total = 0.0
for ($si = 0; $si -lt $scenes.Count; $si++) {
    $scene = $scenes[$si]; $tag = '{0:D2}' -f ($si + 1)
    $pal = Get-Palette $scene.Chapter
    $content = Join-Path $frames "$tag.png"
    switch ($scene.Kind) { 'card' { New-CardFrame $scene $content } 'launcher' { New-LauncherFrame $scene $content } 'page' { New-PageFrame $scene $content } }
    $beats = @($scene.Beats)
    $t = 0.45; $marks = @()
    for ($bi = 0; $bi -lt $beats.Count; $bi++) {
        $strip = Join-Path $frames "$tag`_s$bi.png"
        $bar = New-SubtitleStrip $pal $beats[$bi] $strip
        $a = New-Narration $beats[$bi] (Join-Path $audio "$tag`_$bi")
        $len = Get-MediaSeconds $a
        $marks += [pscustomobject]@{ Strip = $strip; Audio = $a; Start = $t; Len = $len; End = ($t + $len + 0.25); Bar = $bar }
        $t += $len + 0.45
    }
    $D = [Math]::Round($t + 0.45, 2)
    $N = [int]($D * $FPS)
    $zoom = if ($si % 2 -eq 0) { "1+0.02*on/$N" } else { "1.02-0.02*on/$N" }
    $argList = @('-y', '-hide_banner', '-loglevel', 'error', '-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $content)
    foreach ($m in $marks) { $argList += @('-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $m.Strip) }
    foreach ($m in $marks) { $argList += @('-i', $m.Audio) }
    $fc = "[0:v]scale=2496:1404,zoompan=z='$zoom':x='(iw-iw/zoom)/2':y='(ih-ih/zoom)/2':d=1:s=${W}x${H}:fps=$FPS[v0];"
    for ($k = 0; $k -lt $marks.Count; $k++) {
        $m = $marks[$k]; $b = $m.Bar
        $on = "between(t,$([Math]::Round($m.Start - 0.15, 2)),$([Math]::Round($m.End, 2)))"
        $fc += "[v$k][$($k + 1):v]overlay=0:0:enable='$on'[w$k];"
        # The progress line: a bar slides into a track of the same size, so the
        # part not yet reached is cut off by the track's own edge.
        $fc += "color=c=0x$($pal.Track):s=$($b.W)x6:r=${FPS}:d=$D[t$k];color=c=0x$($pal.Bar):s=$($b.W)x6:r=${FPS}:d=$D[b$k];"
        $fc += "[t$k][b$k]overlay=x='-$($b.W)+$($b.W)*clip((t-$([Math]::Round($m.Start, 2)))/$([Math]::Round($m.Len, 2)),0,1)':y=0:eval=frame[p$k];"
        $fc += "[w$k][p$k]overlay=$($b.X):$($b.Y):enable='$on'[v$($k + 1)];"
    }
    $fc += "[v$($marks.Count)]fade=t=in:st=0:d=0.35:color=white,fade=t=out:st=$([Math]::Round($D - 0.35, 2)):d=0.35:color=white,format=yuv420p[v];"
    for ($k = 0; $k -lt $marks.Count; $k++) { $ms = [int]($marks[$k].Start * 1000); $fc += "[$($marks.Count + 1 + $k):a]aresample=44100,aformat=channel_layouts=stereo,adelay=$ms|$ms[a$k];" }
    if ($marks.Count -gt 1) { $fc += (($marks | ForEach-Object -Begin { $q = 0 } -Process { "[a$q]"; $q++ }) -join '') + "amix=inputs=$($marks.Count):normalize=0,apad[a]" } else { $fc += "[a0]apad[a]" }
    $clip = Join-Path $clips "$tag.mp4"
    $argList += @('-filter_complex', $fc, '-map', '[v]', '-map', '[a]', '-t', "$D", '-r', "$FPS", '-c:v', 'libx264', '-preset', 'medium', '-crf', '20', '-c:a', 'aac', '-b:a', '160k', '-ar', '44100', $clip)
    $r = Invoke-Tool $ffmpeg $argList
    if ($r.Code -ne 0 -or -not (Test-Path -LiteralPath $clip)) { throw "第 $tag 段製作失敗：$($r.Err)" }
    [void]$clipList.Add($clip); $total += $D
    Write-Host ("  {0}/{1} {2}（{3:N1} 秒）" -f ($si + 1), $scenes.Count, $scene.Chapter, $D)
}
$listFile = Join-Path $work 'clips.txt'
[IO.File]::WriteAllLines($listFile, @($clipList | ForEach-Object { "file '" + ($_ -replace '\\', '/') + "'" }), (New-Object Text.UTF8Encoding($false)))
$final = Join-Path $PSScriptRoot '健保附件工具_使用教學.mp4'
$r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-f', 'concat', '-safe', '0', '-i', $listFile, '-c', 'copy', '-movflags', '+faststart', $final)
if ($r.Code -ne 0) { throw "合併失敗：$($r.Err)" }
Write-Host ("完成：{0}（{1:N0} 秒，{2:N1} MB）" -f $final, $total, ((Get-Item -LiteralPath $final).Length / 1MB))
