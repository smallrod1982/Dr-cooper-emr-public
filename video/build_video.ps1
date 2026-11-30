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
# -Video main       the assistants' video: video\健保附件工具_使用教學.mp4
# -Video perio      the doctors' video on the 牙周病統合治療 form (AI drafts,
#                   locking, post-op tools): video\牙周填表_醫師教學.mp4. Its
#                   pictures come from docs\perio_guide_hook.js (made-up
#                   patients, a drawn placeholder pano, a fixed AI reading).

param(
    [ValidateSet('main', 'perio')][string]$Video = 'main',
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
        '用鍵盤的*左右鍵*換張。按 *Enter* 是確認，按 *Delete* 是配對有誤。片子方向不對時，按 *4* 順時鐘旋轉、按 *6* 水平翻轉。',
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
        '如果程式找到的都不對，或是根本沒找到，按「自己選檔案」。不用選種類，程式會判斷要掛在哪個代碼。',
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
        '下次執行健保附件工具時，這兩張表會自動出現在*第二、第三階段那次就診*的審核頁面，因為是打字產生的，*不用再核對身分*，確認後就跟 X 光片一起上傳。',
        '第一階段填完術前囊袋和第一次牙菌斑，*當天就先按一次完成*，第二階段才附得上；第三階段填完術後的部分，再按一次。',
        '之後如果又修改，記得再按一次完成。') },
    @{ Chapter = '換電腦與排除問題'; Kind = 'launcher'; Shot = 'launcher_check.png'; Boxes = @(, @(630, 60, 178, 34)); Beats = @(
        '換一台電腦使用，或是程式出現錯誤的時候，按「檢查這台電腦的設定」。',
        '它會逐項列出哪些已經準備好、*哪一項還缺*，以及要怎麼處理。') },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒三件事'; Lines = @('當天的就診，隔天再處理', '每一張圖都要親眼確認', '全部做完，再關掉工具的視窗'); Numbered = $true; Beats = @(
        '最後提醒三件事。當天的就診*隔天再處理*，每一張圖都要*親眼確認*，全部做完*再關掉*工具的視窗。',
        '以上就是健保附件工具的使用方式。') }
)

# The doctors' video. Same rule as docs\perio_guide.html: AI reads film facts
# only, every pre-fill is a draft, nothing is finished until the doctor locks it.
if ($Video -eq 'perio') { $scenes = @(
    @{ Chapter = '簡介'; Kind = 'card'; Title = '牙周病統合治療　填表教學'; Sub = '給醫師看的操作說明'; Lines = @(); Beats = @(
        '這支影片介紹*牙周病統合治療*的填表頁面：怎麼用 AI 初稿少打字，同時讓每個數字都是*實際檢查*的結果。') },
    @{ Chapter = '簡介'; Kind = 'card'; Title = '先記住三件事'; Lines = @('AI 只看環口片：牙位狀態、骨吸收分級', '預填的格子都是草稿（虛線框）', '醫師確認並鎖定後，才能完成、上傳'); Numbered = $true; Beats = @(
        'AI 只看環口片，判讀每顆牙是*正常、缺牙、植牙還是殘根*，以及近心、遠心的*骨吸收分級*。它*不會*給囊袋深度，也不會給牙菌斑。',
        '程式依骨吸收分級預填的數字，一律是*草稿*，用虛線框標出來。',
        '每一部分都要醫師核對後按「醫師確認並鎖定」，才能完成、交給健保附件工具上傳。') },
    @{ Chapter = '批次產生草稿'; Kind = 'page'; State = 'pg_list'; Beats = @(
        '在健保附件工具的視窗按「牙周病填表」，先在上面*選醫師*，下面會列出這位醫師正在做牙周病統合治療的病患。',
        'AI 看一張片子大約要*半分鐘*，所以可以在看診前先勾選病患，或勾最上面的格子*全選*，再按「批次 AI 產生草稿」。') },
    @{ Chapter = '批次產生草稿'; Kind = 'page'; State = 'pg_batch'; Beats = @(
        '程式會一位一位處理：遮起缺牙和植牙，術前囊袋的空格依規則預填，第一次牙菌斑依風險區預填。',
        '*術後囊袋不會填*，已經鎖定的部分也*不會動*。處理時不要關掉這個頁面，做完清單上會寫著每位有幾格草稿待確認。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_ai'; Beats = @(
        '打開病患，術前囊袋上方是 AI 的區塊。沒跑過批次的，也可以在這裡按「AI 判讀並產生初稿」。',
        '環口片會送到審核頁面「設定」裡選的 AI 服務，送出前會先跟你確認。判讀結果和預填了幾格，會寫在按鈕下面。') },
    @{ Chapter = '術前囊袋'; Kind = 'card'; Title = '草稿的預填規則'; Lines = @('沒有骨吸收：中間 2 mm、鄰接面 3 mm', '輕度：中間 3 mm、鄰接面 4 mm', '中度：5 mm', '重度：中間 6 mm、鄰接面 7 mm'); Beats = @(
        '預填的規則是固定的：沒有骨吸收，中間 2 毫米、鄰接面 3 毫米；輕度 3 和 4；中度 5；重度 6 和 7。',
        '鄰接面看*那一側*的骨吸收，中間取兩側比較輕的那一級。這只是讓你*少打字*的起點，不是診斷。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_edit'; Beats = @(
        '接著照探診結果修改。游標放在格子上直接按數字，打過的格子*虛線就消失*，代表這是醫師輸入的實測值。',
        '量到的數字跟草稿一樣，也可以再打一次，這樣就分得清哪些是*真的量過*的。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_lock'; Beats = @(
        '核對完，確認上面的檢查日期和醫師，按「醫師確認並鎖定」。',
        '如果還有沒改過的草稿，確認視窗會*提醒有幾格*，按確定就當成實測值，鎖定紀錄上也會寫出來。要修改，按「解除鎖定修改」。') },
    @{ Chapter = '牙菌斑'; Kind = 'page'; State = 'pg_plaque'; Beats = @(
        '牙菌斑顯示表的缺牙和植牙，跟囊袋表*自動同步*。先選第幾次，填日期和醫師。',
        '上方有快捷按鈕：「全部設為 0」、「全部設為 1」，或是「依風險區預填草稿」，把大臼齒、下顎前牙舌側，和骨吸收中度以上那一側的鄰接面設為 1。',
        '也可以按「AI 判讀染色照片」，一次選*最多八張*染色後拍的口內照片。AI 只填照片看得到、而且還空著的格子。',
        '填進去的一樣是草稿。對照染色結果改好，再按「醫師確認並鎖定」。') },
    @{ Chapter = '術後囊袋'; Kind = 'page'; State = 'pg_post'; Beats = @(
        '術後囊袋沒有 AI。按「產生術後編輯底稿」，會把術前的數值複製到術後空著的格子，等於*沒有改善*的起點。',
        '探診後只改有變化的點。好幾顆牙一樣時，點牙位號碼選取，再按上面的數字，六個點一次設好；這是*實測值*，不是草稿。') },
    @{ Chapter = '術後囊袋'; Kind = 'page'; State = 'pg_post'; Beats = @(
        '下面的進度條會即時算出：術前 5 毫米以上的牙，術後有幾顆至少一個點改善 2 毫米以上。第三階段要達到 *70%*。') },
    @{ Chapter = '術後囊袋'; Kind = 'card'; Title = '為什麼沒有「健康預設值」'; Lines = @('第三階段的給付看術後改善率', '預設成健康值，等於替病人產生改善', '改善的數字一定要醫師實際量'); Beats = @(
        '你可能會想，術後能不能直接預設成健康的 2、3 毫米？這個功能*刻意不做*。',
        '第三階段的健保給付看的就是改善率，預設成健康值，等於讓程式替病人*產生改善*。所以底稿只複製術前，改善的數字一定要醫師*實際量*了再填。') },
    @{ Chapter = '完成與上傳'; Kind = 'page'; State = 'pg_out_draft'; Beats = @(
        '到「預覽輸出表單」，會產生牙周病檢查紀錄表和牙菌斑控制紀錄表。',
        '還有草稿或沒鎖定的部分時，表單上會印著「*草稿　未經醫師確認*」，上面列出還缺什麼，這時*不能完成*，也不能下載。') },
    @{ Chapter = '完成與上傳'; Kind = 'page'; State = 'pg_out_ready'; Beats = @(
        '每一部分都鎖定之後，浮水印就消失了，按「完成，交給健保附件工具上傳」。') },
    @{ Chapter = '完成與上傳'; Kind = 'page'; State = 'pg_finish'; Beats = @(
        '第一階段填完術前囊袋和第一次牙菌斑，*當天就先按一次完成*，第二階段才附得上。',
        '第三階段填完術後囊袋和術後的牙菌斑，再按一次完成。之後如果解除鎖定修改過，記得*重新鎖定、重新完成*。') },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒'; Lines = @('AI 初稿只是起點，數字以探診為準', '虛線框的草稿，要逐格核對', '每一部分都要醫師確認並鎖定', 'AI 的準確度還在實際使用中驗證'); Numbered = $true; Beats = @(
        '最後提醒：AI 初稿只是*少打字的起點*，數字一定以探診為準。虛線框的草稿要逐格核對，每一部分都要醫師確認並鎖定。',
        'AI 判讀的準確度還在實際使用中驗證，發現常判錯的地方，請記下來回報。填表頁面右上角的「操作教學」，有同樣內容的圖文說明。') }
) }

# ---------------------------------------------------------------- 1. screenshots of the demo page
# Every shot is 1920x1080 pixels; a narrower window with a bigger scale makes
# the page's text larger (used for the perio chart, which is small print).
function Save-PageShot([string]$state, [string]$out, [string]$url, [int]$cssWidth = 1536, [int]$budget = 9000) {
    $profile = Join-Path $work 'edge_profile'
    if (-not $url) { $url = "http://localhost:$Port/#s=$state" }
    if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
    $scale = [Math]::Round(1920.0 / $cssWidth, 4)
    $r = Invoke-Tool $edge @('--headless=new', '--disable-gpu', '--hide-scrollbars', '--no-first-run', '--no-default-browser-check', "--user-data-dir=$profile", "--window-size=$cssWidth,$([int]($cssWidth * 9 / 16))", "--force-device-scale-factor=$scale", "--virtual-time-budget=$budget", "--screenshot=$out", $url)
    # The launcher can return before the browser has written the file.
    for ($i = 0; $i -lt 60 -and -not (Test-Path -LiteralPath $out); $i++) { Start-Sleep -Milliseconds 500 }
    if (-not (Test-Path -LiteralPath $out)) { throw "拍不到畫面 $state：$($r.Err)" }
    Start-Sleep -Milliseconds 300
}
if (-not $SkipCapture -and $Video -eq 'perio') {
    # The form with the guide's made-up server inside (docs\perio_guide_hook.js).
    # The window is 16:9, so for the chart pages the panoramic film is hidden
    # (p=0) to make room; f=<selector> scrolls that part into view.
    Write-Host '拍牙周填表的示範畫面…'
    $hook = [IO.File]::ReadAllText((Join-Path $root 'docs\perio_guide_hook.js'), [Text.Encoding]::UTF8)
    $backend = [regex]::Match($hook, '(?s)//__BACKEND__(.*?)//__END_BACKEND__').Groups[1].Value
    $sceneJs = [regex]::Match($hook, '(?s)//__SCENE__(.*?)//__END_SCENE__').Groups[1].Value
    $focusJs = @'
setTimeout(function () {
  var h = new URLSearchParams(location.hash.slice(1));
  if (h.get('p') === '0') { var pn = document.querySelector('.pano'); if (pn) pn.style.display = 'none'; }
  var e = h.get('f') && document.querySelector(h.get('f'));
  if (e) window.scrollTo(0, Math.max(0, e.getBoundingClientRect().top + window.scrollY - 220));
}, 6000);
'@
    $page = [IO.File]::ReadAllText((Join-Path $root 'perio_form.html'), [Text.Encoding]::UTF8)
    if ($page -notmatch '/\*__PERIO_API__\*/') { throw 'perio_form.html 裡找不到 /*__PERIO_API__*/' }
    $page = $page.Replace('/*__PERIO_API__*/', $backend).Replace('</body>', "<script>`n$sceneJs`n</script>`n<script>`n$focusJs`n</script>`n</body>")
    $perioPage = Join-Path $work 'perio_guide_demo.html'
    [IO.File]::WriteAllText($perioPage, $page, (New-Object Text.UTF8Encoding($false)))
    $perioUrl = 'file:///' + (($perioPage -replace '\\', '/') -replace ' ', '%20')
    $pgShots = [ordered]@{
        pg_list = 's=list'; pg_batch = 's=batch'; pg_pre_ai = 's=pre_ai'; pg_pre_edit = 's=pre_edit&p=0'
        pg_pre_lock = 's=pre_lock&p=0'; pg_plaque = 's=plaque&p=0'; pg_post = 's=post&p=0'
        pg_out_draft = 's=out_draft'; pg_out_ready = 's=out_ready'; pg_finish = 's=finish'
    }
    foreach ($k in $pgShots.Keys) { Save-PageShot $k (Join-Path $shots "$k.png") "$perioUrl#$($pgShots[$k])" 1280 16000; Write-Host "  $k" }
} elseif (-not $SkipCapture) {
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
# (drawing code shared with record_video.ps1)
. "$PSScriptRoot\video_draw.ps1"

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
$final = Join-Path $PSScriptRoot $(if ($Video -eq 'perio') { '牙周填表_醫師教學.mp4' } else { '健保附件工具_使用教學.mp4' })
$r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-f', 'concat', '-safe', '0', '-i', $listFile, '-c', 'copy', '-movflags', '+faststart', $final)
if ($r.Code -ne 0) { throw "合併失敗：$($r.Err)" }
Write-Host ("完成：{0}（{1:N0} 秒，{2:N1} MB）" -f $final, $total, ((Get-Item -LiteralPath $final).Length / 1MB))
