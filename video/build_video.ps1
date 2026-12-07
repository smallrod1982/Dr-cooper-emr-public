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
# -Video finding    the doctors' video on the X-ray finding page (list, filling
#                   the template, writing to Cooper, films side by side, keys):
#                   video\X光finding填寫_醫師教學.mp4. Its pictures come from
#                   video\finding_hook.js (made-up patients, drawn placeholder
#                   films, a write that goes nowhere).
#
# All three share video\work, so build one at a time.

param(
    [ValidateSet('main', 'perio', 'finding')][string]$Video = 'main',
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
$FindingWidth = 1536    # CSS width of the finding page's shots: at 1440 the pano form's last lines fall below the picture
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
    @{ Chapter = '送出表單'; Kind = 'page'; State = 'pf_list'; Beats = @(
        '每一部分都由醫師確認並鎖定之後，回到「病患清單」，勾選病患，按「批次送出給助理審核」，就會產生*牙周病檢查紀錄表*和*牙菌斑控制紀錄表*兩張圖。',
        '下次執行健保附件工具時，這兩張表會自動出現在*第二、第三階段那次就診*的審核頁面，因為是打字產生的，*不用再核對身分*，確認後就跟 X 光片一起上傳。',
        '第一階段鎖定術前囊袋和第一次牙菌斑，*當天就先送一次*，第二階段才附得上；第三階段填完術後的部分，再送一次。',
        '之後如果又修改，記得重新鎖定、再送一次。') },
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
    @{ Chapter = '簡介'; Kind = 'card'; Title = '先記住三件事'; Lines = @('AI 只看環口片：牙位狀態、骨吸收分級', '預填的格子都是草稿（虛線框）', '醫師確認並鎖定後，才能送出給助理上傳'); Numbered = $true; Beats = @(
        'AI 只看環口片，判讀每顆牙是*正常、缺牙、植牙還是殘根*，以及近心、遠心的*骨吸收分級*。它*不會*給囊袋深度，也不會給牙菌斑。',
        '程式依骨吸收分級預填的數字，一律是*草稿*，用虛線框標出來。',
        '每一部分都要醫師核對後按「醫師確認並鎖定」，才能送出，交給助理用健保附件工具上傳。') },
    @{ Chapter = '批次產生草稿'; Kind = 'page'; State = 'pg_list'; Beats = @(
        '在健保附件工具的視窗按「牙周病填表」，先在上面*選醫師*，下面會列出這位醫師正在做牙周病統合治療的病患。',
        'AI 看一張片子大約要*半分鐘*，所以可以在看診前先勾選病患，或勾最上面的格子*全選*，再按「批次 AI 產生草稿」。') },
    @{ Chapter = '批次產生草稿'; Kind = 'page'; State = 'pg_batch'; Beats = @(
        '程式會一位一位處理：遮起缺牙和植牙，術前囊袋的空格依規則預填，第一次牙菌斑依風險區預填。',
        '*術後囊袋不會填*，已經鎖定的部分也*不會動*。處理時不要關掉這個頁面，做完清單上會寫著每位有幾格草稿待確認。',
        '處理的時候，清單上方會顯示*進度*：完成幾位、正在處理誰、大約還要多久。想中途停下來，按「做完這一位就停」。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_ai'; Beats = @(
        '打開病患，術前囊袋上方是 AI 的區塊。沒跑過批次的，也可以在這裡按「AI 判讀並產生初稿」。',
        '環口片會送到審核頁面「設定」裡選的 AI 服務，送出前會先跟你確認。判讀結果和預填了幾格，會寫在按鈕下面。') },
    @{ Chapter = '術前囊袋'; Kind = 'card'; Title = '草稿的預填規則'; Lines = @('沒有骨吸收：中間 2 mm、鄰接面 3 mm', '輕度：中間 3 mm、鄰接面 4 mm', '中度：5 mm', '重度：中間 6 mm、鄰接面 7 mm'); Beats = @(
        '預填的規則是固定的：沒有骨吸收，中間 2 毫米、鄰接面 3 毫米；輕度 3 和 4；中度 5；重度 6 和 7。',
        '鄰接面看*那一側*的骨吸收，中間取兩側比較輕的那一級。這只是讓你*少打字*的起點，不是診斷。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_edit'; Beats = @(
        '接著照探診結果修改。游標放在格子上直接按數字，打過的格子*虛線就消失*，代表這是醫師輸入的實測值。',
        '量到的數字跟草稿一樣，也可以再打一次，這樣就分得清哪些是*真的量過*的。',
        '要一次改很多格，按住格子*拖曳*，或開「選取模式」再點，選到的格子會變*藍色*，再按數字就一次設好。') },
    @{ Chapter = '術前囊袋'; Kind = 'page'; State = 'pg_pre_lock'; Beats = @(
        '核對完，確認上面的檢查日期和醫師，按「醫師確認並鎖定」。',
        '如果還有沒改過的草稿，確認視窗會*提醒有幾格*，按確定就當成實測值，鎖定紀錄上也會寫出來。') },
    @{ Chapter = '術前囊袋'; Kind = 'card'; Title = '鎖定之後'; Lines = @('還能改：按「解除鎖定修改」，改完再鎖一次', '鎖定不會上傳，只是記下醫師確認過', '有任何一部分鎖定時，缺牙、植牙的設定不能改'); Beats = @(
        '鎖定之後*還能改*。那一頁上方有「解除鎖定修改」，按下去就能改，改完再按一次「醫師確認並鎖定」。',
        '鎖定*不會上傳*任何東西，它只是記下這一頁的數字是醫師確認過的。',
        '另外，只要有任何一部分是鎖定的，缺牙、植牙這些牙位設定就不能改，要先解除鎖定。') },
    @{ Chapter = '牙菌斑'; Kind = 'page'; State = 'pg_plaque'; Beats = @(
        '牙菌斑顯示表的缺牙和植牙，跟囊袋表*自動同步*。先選第幾次，填日期和醫師。',
        '上方有快捷按鈕：「全部設為 0」、「全部設為 1」，或是「依風險區預填草稿」，把大臼齒、下顎前牙舌側，和骨吸收中度以上那一側的鄰接面設為 1。',
        '也可以按「AI 判讀染色照片」，一次選*最多八張*染色後拍的口內照片。AI 只填照片看得到、而且還空著的格子。',
        '填進去的一樣是草稿。對照染色結果改好，再按「醫師確認並鎖定」。') },
    @{ Chapter = '術後囊袋'; Kind = 'page'; State = 'pg_post'; Beats = @(
        '術後囊袋沒有 AI。按「產生術後編輯底稿」，會把術前的數值複製到術後空著的格子，等於*沒有改善*的起點。',
        '探診後只改有變化的點。好幾顆牙一樣時，點牙位號碼選*整顆*，或拖曳選*個別的點*，再按上面的數字，一次設好；這是*實測值*，不是草稿。') },
    @{ Chapter = '術後囊袋'; Kind = 'page'; State = 'pg_post'; Beats = @(
        '下面的進度條會即時算出：術前 5 毫米以上的牙，術後有幾顆至少一個點改善 2 毫米以上。第三階段要達到 *70%*。') },
    @{ Chapter = '術後囊袋'; Kind = 'card'; Title = '為什麼沒有「健康預設值」'; Lines = @('第三階段的給付看術後改善率', '預設成健康值，等於替病人產生改善', '改善的數字一定要醫師實際量'); Beats = @(
        '你可能會想，術後能不能直接預設成健康的 2、3 毫米？這個功能*刻意不做*。',
        '第三階段的健保給付看的就是改善率，預設成健康值，等於讓程式替病人*產生改善*。所以底稿只複製術前，改善的數字一定要醫師*實際量*了再填。') },
    @{ Chapter = '送出給助理'; Kind = 'card'; Title = '從填表到進 Cooper，一共三步'; Lines = @('醫師確認並鎖定：只記錄確認，不產生圖、不上傳', '回病患清單按「批次送出給助理審核」：這時才轉成圖檔', '助理用健保附件工具找片、確認、上傳：才寫進 Cooper'); Numbered = $true; Beats = @(
        '填好的表要進到 Cooper 的電子病歷，一共有*三步*，每一步都要有人按。',
        '第一步，醫師確認並鎖定。這一步*不產生圖，也不上傳*。',
        '第二步，回到病患清單，按「批次送出給助理審核」，這時才把表單*轉成圖檔*，存到診所的共用資料夾。',
        '第三步，助理用健保附件工具找片，這張表會出現在審核頁面，助理確認、按上傳之後，*才寫進 Cooper*。') },
    @{ Chapter = '送出給助理'; Kind = 'page'; State = 'pg_send_ready'; Beats = @(
        '鎖定之後，按左上角的「病患清單」回到清單。鎖定好的病患，會標著「*已鎖定，可以送出*」。',
        '勾選要送的病患，也可以*全選*，再按「批次送出給助理審核」。原本的第四頁「預覽輸出表單」已經拿掉了，不用再一位一位打開。') },
    @{ Chapter = '送出給助理'; Kind = 'page'; State = 'pg_send_done'; Beats = @(
        '程式*只送*醫師已經確認並鎖定的。還有草稿、或有填了卻沒鎖定的，會*跳過*，原因寫在那一位的下面。',
        '第一階段鎖定術前囊袋和第一次牙菌斑之後，*當天就先送一次*，第二階段才附得上。',
        '第三階段填完術後囊袋和術後的牙菌斑，鎖定之後*再送一次*。') },
    @{ Chapter = '送出給助理'; Kind = 'card'; Title = '送出之後又修改'; Lines = @('改完要重新鎖定，再送出一次，新的會蓋掉舊的', '忘了再送：助理的審核頁面會提醒「這張圖是舊的」', '舊的已經附進 Cooper：請助理撤回，再上傳新的'); Beats = @(
        '送出之後如果又解除鎖定修改，改完要*重新鎖定*，再回病患清單*送出一次*，新的會蓋掉舊的。清單上也會提醒你要再送一次。',
        '如果忘了再送，助理找片的時候，審核頁面會提醒*這張圖是舊的*。',
        '如果舊的那張已經附進 Cooper，Cooper 裡的*不會自動換*，要請助理在審核頁面撤回，再上傳新的。') },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒'; Lines = @('AI 初稿只是起點，數字以探診為準', '虛線框的草稿，要逐格核對', '每一部分都要醫師確認並鎖定', 'AI 的準確度還在實際使用中驗證'); Numbered = $true; Beats = @(
        '最後提醒：AI 初稿只是*少打字的起點*，數字一定以探診為準。虛線框的草稿要逐格核對，每一部分都要醫師確認並鎖定，鎖定之後記得回清單*送出*。',
        'AI 判讀的準確度還在實際使用中驗證，發現常判錯的地方，請記下來回報。填表頁面右上角的「操作教學」，有同樣內容的圖文說明。') }
) }

# The doctors' video on the X-ray finding page (2026-12-07, the clinic: 「再製作 pano 填
# finding 教學影片」). What it says about writing follows cooper_chart_write.ps1: only a line
# that is still the bare template (or the tool's own last text), not while the visit is open
# in Cooper, not once it went for signing.
if ($Video -eq 'finding') { $scenes = @(
    @{ Chapter = '簡介'; Kind = 'card'; Title = 'X 光 finding　填寫教學'; Sub = '給醫師看的操作說明'; Lines = @(); Beats = @(
        '這支影片介紹 *X 光 finding* 的填寫頁面：左邊看片子，右邊填範本，按一下就寫進 Cooper 的病歷。') },
    @{ Chapter = '簡介'; Kind = 'card'; Title = '這個頁面做三件事'; Lines = @('列出申報了 X 光、finding 還只有範本的就診', '左邊顯示那次就診的 X 光片，右邊把範本變成格子', '填好按「寫入」，直接寫進 Cooper 的「檢查項目及結果」'); Numbered = $true; Beats = @(
        '申報環口片、根尖片、咬翼片的時候，Cooper 會帶出 finding 的*範本*，醫師要再把內容填進去。',
        '這個頁面會找出*還只有範本、沒有填*的那幾筆，把那次就診的 X 光片和範本放在同一個畫面。',
        '填好按「寫入」，內容就直接寫進 Cooper 病歷的「檢查項目及結果」，*不用再開 Cooper 一筆一筆找*。') },
    @{ Chapter = '開啟頁面'; Kind = 'card'; Title = '從健保附件工具打開'; Lines = @('打開桌面的「健保附件工具」', '找到「X 光 finding 還沒填」那一塊', '「填寫 finding」：開這個頁面', '「列出還沒填的」：依醫師、日期列成清單，可以列印'); Beats = @(
        '打開桌面的「健保附件工具」，視窗裡有一塊「X 光 finding 還沒填」，會寫出還有*哪幾天*沒填完。',
        '按「填寫 finding」，瀏覽器就會打開這個頁面。',
        '旁邊的「列出還沒填的」，會依*醫師、日期*列成一張清單，可以印出來對。') },
    @{ Chapter = '病人清單'; Kind = 'page'; State = 'fd_list'; Beats = @(
        '先在上面*選醫師*。左邊會列出這位醫師還沒填 finding 的病人，*一天一組*，上面也會寫還有幾筆沒填。',
        '日期預設從*上個月一號*到今天，可以自己改。選好醫師之後，會自動打開第一位。',
        '中間是這次就診的 X 光片，右邊是這位病人的範本。') },
    @{ Chapter = '填寫範本'; Kind = 'page'; State = 'fd_fill'; Beats = @(
        '範本裡每一行變成*一個格子*：missing、crown and bridge、impaction、residual root，直接打牙位，按 *Tab* 跳下一格。',
        '牙周狀況是*勾選*的，用滑鼠點一下。沒有的項目*留空*就好。',
        '還有要補充的，寫在「其他補充」，會加在最後面。',
        '最下面那一塊，是*真正會寫進 Cooper 的內容*，邊打邊更新，寫入之前可以先看一眼。') },
    @{ Chapter = '寫入'; Kind = 'page'; State = 'fd_written'; Beats = @(
        '填好之後，按右上角的「寫入」。游標不在格子裡的時候，也可以直接按鍵盤的 *X*；在格子裡就按 *Ctrl 加 Enter*。',
        '寫入之後，會*自動跳到下一位*還沒填的病人，剛寫好的那一位在清單上會*打勾*。',
        '寫完才發現打錯，點回那一位，改好*再按一次寫入*，新的內容會蓋掉剛才寫的。') },
    @{ Chapter = '看 X 光片'; Kind = 'page'; State = 'fd_grid'; Beats = @(
        '這次就診如果有*好幾張片子*，會一次*全部並排*在上面。',
        '下面那一排可以調*亮度、對比、銳利*，也可以*反白*。按「還原」就回到原來的樣子。') },
    @{ Chapter = '看 X 光片'; Kind = 'page'; State = 'fd_grid_hide'; Beats = @(
        '不想看的那一張，*點一下*就拿掉，剩下的會變大。要加回來，點下面的*縮圖*。',
        '按「一次看一張」可以只看單張：*滾輪*放大縮小，按住*拖曳*移動，鍵盤的*上下鍵*換下一張。') },
    @{ Chapter = '快捷鍵'; Kind = 'card'; Title = '只用鍵盤也可以'; Lines = @('← →：上一位、下一位病人', 'X：寫入（游標不在格子裡的時候）', 'Ctrl＋Enter：寫入（任何時候）', 'Tab：下一格　↑ ↓：換 X 光片'); Beats = @(
        '習慣之後可以*只用鍵盤*。左右方向鍵換*上一位、下一位*病人；游標在格子裡的時候，要先移到文字的最前面或最後面，再按才會換。',
        '按 *X* 寫入，或是 *Ctrl 加 Enter*。*Tab* 跳下一格，*上下鍵*換 X 光片。這些在填寫區的最下面都有寫。') },
    @{ Chapter = '快捷鍵'; Kind = 'page'; State = 'fd_ask'; Beats = @(
        '如果已經填了東西、*還沒寫入*就換病人，程式會先問你。',
        '按 *Enter* 是寫入再換，按 *N* 是不寫入直接換，按 *Esc* 是留在這一位繼續填。') },
    @{ Chapter = '寫入的規則'; Kind = 'card'; Title = '程式什麼時候不會寫'; Lines = @('只填「還沒寫」的：醫師在 Cooper 寫過的不會蓋掉', 'Cooper 的看診畫面還開著這位病人：要先關掉', '這次就診已經送到待簽區：不會再改，請在 Cooper 處理', '每一次寫入前後的內容，這台電腦都有紀錄'); Beats = @(
        '為了不弄壞病歷，程式有幾條規則。第一，它只填*還只有範本*的那幾筆；醫師已經在 Cooper 寫過的，*不會蓋掉*。自己用這個頁面寫的，才可以再改再寫。',
        '第二，Cooper 的看診畫面如果*還開著這位病人*，要先關掉才能寫入。',
        '第三，這次就診的電子病歷如果*已經送到待簽區*，程式不會再改，要補寫請在 Cooper 處理。',
        '另外，已經產生健保上傳清單的就診，病歷會更新，但清單裡那一份文字*不會自動跟著改*，所以最好在產生清單之前就填完。') },
    @{ Chapter = '寫入的規則'; Kind = 'page'; State = 'fd_live'; Beats = @(
        '右上角會寫現在是*練習模式*還是*正式模式*。練習模式只寫到一份複本，*Cooper 不會變*，可以放心試。',
        '正式模式是紅色的，按鈕會寫「寫入 Cooper」，按下去就*真的寫進病歷*。要切換，按旁邊的按鈕。') },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒'; Lines = @('寫入之前，看一眼最下面的內容', '看到紅色的正式模式，寫的就是真的病歷', '填完回 Cooper 抽看一兩筆', '片子找不到或不對，請回報'); Numbered = $true; Beats = @(
        '最後提醒：寫入之前，*看一眼*最下面要寫進去的內容。看到紅色的正式模式，寫的就是*真的病歷*。',
        '剛開始用的時候，填完回 Cooper *抽看一兩筆*。如果片子找不到、或顯示的不是這次就診的片子，請記下來回報。') }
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
if (-not $SkipCapture -and $Video -eq 'finding') {
    # The finding page with a made-up server inside (video\finding_hook.js).
    Write-Host '拍 X 光 finding 填寫頁面的示範畫面…'
    $hook = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'finding_hook.js'), [Text.Encoding]::UTF8)
    $backend = [regex]::Match($hook, '(?s)//__BACKEND__(.*?)//__END_BACKEND__').Groups[1].Value
    $sceneJs = [regex]::Match($hook, '(?s)//__SCENE__(.*?)//__END_SCENE__').Groups[1].Value
    $page = [IO.File]::ReadAllText((Join-Path $root 'finding_form.html'), [Text.Encoding]::UTF8)
    if ($page -notmatch '/\*__FINDING_API__\*/') { throw 'finding_form.html 裡找不到 /*__FINDING_API__*/' }
    $page = $page.Replace('/*__FINDING_API__*/', $backend).Replace('</body>', "<script>`n$sceneJs`n</script>`n</body>")
    $fdPage = Join-Path $work 'finding_demo.html'
    [IO.File]::WriteAllText($fdPage, $page, (New-Object Text.UTF8Encoding($false)))
    $fdUrl = 'file:///' + (($fdPage -replace '\\', '/') -replace ' ', '%20')
    foreach ($s in 'list', 'fill', 'written', 'grid', 'grid_hide', 'ask', 'live') { Save-PageShot "fd_$s" (Join-Path $shots "fd_$s.png") "$fdUrl#s=$s" $FindingWidth 12000; Write-Host "  fd_$s" }
} elseif (-not $SkipCapture -and $Video -eq 'perio') {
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
        pg_send_ready = 's=send_ready'; pg_send_done = 's=send_done'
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
    foreach ($s in 'list', 'pano', 'pre', 'teeth', 'more', 'post', 'stats', 'plaque') { Save-PageShot "pf_$s" (Join-Path $shots "pf_$s.png") "$perioUrl#s=$s" 1152 }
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
$final = Join-Path $PSScriptRoot $(switch ($Video) { 'perio' { '牙周填表_醫師教學.mp4' } 'finding' { 'X光finding填寫_醫師教學.mp4' } default { '健保附件工具_使用教學.mp4' } })
$r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-f', 'concat', '-safe', '0', '-i', $listFile, '-c', 'copy', '-movflags', '+faststart', $final)
if ($r.Code -ne 0) { throw "合併失敗：$($r.Err)" }
Write-Host ("完成：{0}（{1:N0} 秒，{2:N1} MB）" -f $final, $total, ((Get-Item -LiteralPath $final).Length / 1MB))
