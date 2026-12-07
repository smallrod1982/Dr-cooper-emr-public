# record_video.ps1
# The assistants' how-to video, made from a real screen recording: the real
# 健保附件工具 window and the real review / perio pages are opened and used
# (pointer moves, clicks, keys) while ffmpeg records the screen. Only the data
# behind them is made up:
#   - a copy of 健保附件工具.exe runs from video\work\demo_app next to stand-ins
#     for its scripts (video\demo_stubs): they print made-up progress and serve
#     the demo pages (video\demo_review.ps1, perio_form.html with the made-up
#     server of docs\perio_guide_hook.js). Nothing touches Cooper, the imaging
#     databases, the camera folder or the real review session.
#   - X-rays are real films with no names on them (video\real_xrays.local.json),
#     photos and record sheets are drawn.
# Then each scene is cut: narration (edge-tts, HsiaoChen), subtitles, a zoom
# that follows the action, key labels and click rings.
#
#   powershell -ExecutionPolicy Bypass -File video\record_video.ps1
#
# While it records (about 10 minutes) it moves the mouse and opens windows:
# do not use the PC. -Fast runs the actions without recording (to try them),
# -ComposeOnly rebuilds the video from the last recording.
# Output: video\健保附件工具_使用教學.mp4 and _手機版.mp4.

param(
    [switch]$Fast,
    [switch]$ComposeOnly,
    [int]$StopAfter = 999,
    # Keep the earlier recordings of the scenes not recorded this time (with -StopAfter: re-record the first ones only).
    [switch]$KeepRecordings,
    [int]$Port = 8788
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path $PSScriptRoot -Parent
$work = Join-Path $PSScriptRoot 'work'
$recDir = Join-Path $work 'rec'; $audioDir = Join-Path $work 'rec_audio'; $frames = Join-Path $work 'rec_frames'; $clips = Join-Path $work 'rec_clips'
foreach ($d in $work, $recDir, $audioDir, $frames, $clips) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
$ffmpeg = Join-Path $root 'tools\ffmpeg.exe'
if (-not (Test-Path -LiteralPath $ffmpeg)) { throw '找不到 tools\ffmpeg.exe' }
$script:FfmpegExe = $ffmpeg
. "$PSScriptRoot\rec_lib.ps1"
$W = 1920; $H = 1080; $FPS = 30; $fontName = 'Microsoft JhengHei UI'; $Video = 'main'
# The part of the screen that becomes the video: 16:9, above the taskbar.
$Region = @(43, 0, 1834, 1032)
$demoApp = Join-Path $work 'demo_app'
$demoForms = Join-Path $work 'demo_forms'
$edgeProfile = Join-Path $work 'edge_rec'
$exeName = '健保附件工具.exe'

# ---------------------------------------------------------------- actions used by the scenes
function At([double]$s) { if ($Fast) { return }; $t = $script:BeatT0 + $s; while ((Get-Now) -lt $t) { Start-Sleep -Milliseconds 25 } }
function Pause-Sec([double]$s) { if ($Fast) { Start-Sleep -Milliseconds ([int]([Math]::Min($s, 0.4) * 1000)) } else { Wait-Sec $s } }
# The camera: a 16:9 part of $Region that holds the rectangle (plus a margin),
# with the rectangle's centre at $fy of the height (subtitles cover the bottom).
function Cam([double]$x, [double]$y, [double]$w, [double]$h, [double]$pad = 50, [double]$fy = 0.44, [double]$dur = 0.9, [double]$minW = 900) {
    $A = $Region[2] / $Region[3]
    $cw = [Math]::Max([Math]::Max($w + 2 * $pad, ($h + 2 * $pad) * $A / 0.78), $minW); $cw = [Math]::Min($cw, $Region[2]); $ch = $cw / $A
    $cx = $x + $w / 2 - $cw / 2; $cy = $y + $h / 2 - $ch * $fy
    $cx = [Math]::Max($Region[0], [Math]::Min($cx, $Region[0] + $Region[2] - $cw)); $cy = [Math]::Max($Region[1], [Math]::Min($cy, $Region[1] + $Region[3] - $ch))
    Add-RecEvent @{ type = 'cam'; x = [Math]::Round($cx - $Region[0], 1); y = [Math]::Round($cy - $Region[1], 1); w = [Math]::Round($cw, 1); d = $dur }
}
function Cam-Full([double]$dur = 0.9) { Add-RecEvent @{ type = 'cam'; x = 0; y = 0; w = $Region[2]; d = $dur } }
function Cam-El($page, [string]$sel, [double]$pad = 50, [double]$fy = 0.44, [double]$minW = 900, [double]$dur = 0.9) { $r = Get-ElRect $page $sel; Cam $r.X $r.Y $r.W $r.H $pad $fy $dur $minW }
# The launcher's upper part (buttons and status); its message box may sit under the subtitles.
function Cam-Launcher([double]$dur = 0.9) { $f = [RecNative]::Frame((Get-LauncherHwnd)); Cam $f.Left $f.Top ($f.Right - $f.Left) 470 24 0.42 $dur }
function Hover-El($page, [string]$sel, [double]$fx = 0.5, [double]$fy = 0.5, [switch]$NoScroll) { $r = if ($NoScroll) { Get-ElRect $page $sel } else { Show-El $page $sel }; Move-Pointer ($r.X + $r.W * $fx) ($r.Y + $r.H * $fy) }
function Get-LauncherHwnd {
    $p = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path -eq (Join-Path $demoApp $exeName) } | Select-Object -First 1
    if (-not $p -or $p.MainWindowHandle -eq [IntPtr]::Zero) { throw '找不到健保附件工具的視窗' }
    return $p.MainWindowHandle
}
# A control in the launcher (WinForms), found by its text through UI Automation.
function Get-UiRect([IntPtr]$hwnd, [string]$like) {
    $ae = [Windows.Automation.AutomationElement]::FromHandle($hwnd)
    foreach ($e in $ae.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)) {
        if ($e.Current.Name -like $like) { $r = $e.Current.BoundingRectangle; if ($r.Width -gt 0) { return @{ X = $r.X; Y = $r.Y; W = $r.Width; H = $r.Height } } }
    }
    throw "視窗裡找不到「$like」"
}
function Click-Ui([IntPtr]$hwnd, [string]$like, [double]$fx = 0.5, [double]$fy = 0.5) {
    $r = Get-UiRect $hwnd $like; $x = $r.X + $r.W * $fx; $y = $r.Y + $r.H * $fy
    Move-Pointer $x $y; Start-Sleep -Milliseconds 150
    Add-RecEvent @{ type = 'click'; x = [int]$x; y = [int]$y }
    [RecNative]::Click([int]$x, [int]$y)
}
function Hover-Ui([IntPtr]$hwnd, [string]$like, [double]$fx = 0.5, [double]$fy = 0.5, [double]$dx = 0) { $r = Get-UiRect $hwnd $like; Move-Pointer ($r.X + $r.W * $fx + $dx) ($r.Y + $r.H * $fy) }
function Wait-For([scriptblock]$cond, [int]$sec = 60, [string]$what = '') {
    $end = (Get-Now) + $sec
    while ((Get-Now) -lt $end) { try { if (& $cond) { return } } catch {}; Start-Sleep -Milliseconds 200 }
    throw "等不到：$what"
}
function Wait-ReviewIdle { Wait-For { $s = Invoke-RestMethod "http://localhost:$Port/status" -TimeoutSec 2; $s.phase -notin 'queued', 'running' -and -not $s.pickBusy -and -not $s.editBusy } 60 '審核頁面處理完' }
# The page's decision buttons of one item: ✓ 確認 / ✕ 有誤.
function Tile([string]$id, [string]$part = '') { ".tile[data-id='$id']" + $(if ($part) { " $part" } else { '' }) }
# Ctrl+Z in the page (the review page's 復原).
function Send-CtrlZ($page) {
    Add-RecEvent @{ type = 'key'; label = 'Ctrl+Z' }
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' @{ type = 'rawKeyDown'; key = 'Control'; code = 'ControlLeft'; windowsVirtualKeyCode = 17; modifiers = 2 })
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' @{ type = 'rawKeyDown'; key = 'z'; code = 'KeyZ'; windowsVirtualKeyCode = 90; modifiers = 2 })
    Start-Sleep -Milliseconds 50
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' @{ type = 'keyUp'; key = 'z'; code = 'KeyZ'; windowsVirtualKeyCode = 90; modifiers = 2 })
    [void](Invoke-Cdp $page 'Input.dispatchKeyEvent' @{ type = 'keyUp'; key = 'Control'; code = 'ControlLeft'; windowsVirtualKeyCode = 17 })
}
# A top-level window (the settings windows are PowerShell WinForms windows) by its title.
function Get-WindowByTitle([string]$like) { [RecNative]::TopWindows() | Where-Object { [RecNative]::IsWindowVisible($_) -and [RecNative]::Title($_) -like $like } | Select-Object -First 1 }
function Cam-Window([IntPtr]$h, [double]$dur = 0.9) { $f = [RecNative]::Frame($h); Cam $f.Left $f.Top ($f.Right - $f.Left) ($f.Bottom - $f.Top) 30 0.42 $dur 1000 }
# The open-file window of 「上傳考評表圖片」: go to the folder, pick every page, 開啟.
function Select-PickFiles([IntPtr]$dlg, [string]$folder, [string[]]$names) {
    # The file-name box (control 1148, a combo box with a text box inside), filled through Win32:
    # UI Automation does not reach into this dialog when a PowerShell window owns it.
    if (-not ('RecWin.RecText' -as [type])) { Add-Type -Name RecText -Namespace RecWin -MemberDefinition '[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, string l);' }
    $box = [RecNative]::GetDlgItem($dlg, 1148)
    $ed = [RecNative]::FindWindowEx($box, [IntPtr]::Zero, 'ComboBox', $null); if ($ed -ne [IntPtr]::Zero) { $ed = [RecNative]::FindWindowEx($ed, [IntPtr]::Zero, 'Edit', $null) }
    if ($ed -eq [IntPtr]::Zero) { $ed = [RecNative]::FindWindowEx($box, [IntPtr]::Zero, 'Edit', $null) }
    if ($ed -eq [IntPtr]::Zero) { $ed = $box }
    $ok = [RecNative]::GetDlgItem($dlg, 1); $b = [RecNative]::Outer($ok); $x = $b.Left + ($b.Right - $b.Left) * 0.45; $y = ($b.Top + $b.Bottom) / 2
    [void][RecWin.RecText]::SendMessage($ed, 0x000C, [IntPtr]::Zero, $folder); Pause-Sec 0.3; [RecNative]::Click([int]$x, [int]$y); Pause-Sec 1.2    # 開啟 on a folder = go into it
    [void][RecWin.RecText]::SendMessage($ed, 0x000C, [IntPtr]::Zero, (($names | ForEach-Object { "`"$_`"" }) -join ' ')); Pause-Sec 1.0
    Move-Pointer $x $y; Start-Sleep -Milliseconds 200; Add-RecEvent @{ type = 'click'; x = [int]$x; y = [int]$y }; [RecNative]::Click([int]$x, [int]$y)
}
function Type-Keys($page, [string[]]$keys, [int]$ms = 230, [string]$label = '') {
    if ($label) { Add-RecEvent @{ type = 'key'; label = $label; long = 1 } }
    foreach ($k in $keys) { Send-Key $page $k -NoLabel; Start-Sleep -Milliseconds $ms }
}

# ---------------------------------------------------------------- the script
# card: drawn title card (as in build_video.ps1). rec: recorded on screen;
# each beat is one sentence of narration, its actions start with it, and the
# next beat waits until both are done. Pre/Post run between recordings.
$R = 'review'; $P = 'perio'
$scenes = @(
    @{ Chapter = '簡介'; Kind = 'card'; Title = 'Dr. Cooper EMR　健保附件工具'; Sub = '使用教學（實際操作畫面）'; Lines = @(); Beats = @(
        '這支影片用*實際的操作畫面*，介紹健保附件工具怎麼使用。畫面上的病患都是*示範用的假資料*。',
        '它會自動找出還缺 X 光片、口內照片、牙周記錄表或 P3601C 考評表的就診，把找到的圖列出來讓你確認，*確認之後*才寫進 Cooper 電子病歷。') },
    @{ Chapter = '簡介'; Kind = 'card'; Title = '每天的流程：四個步驟'; Lines = @('在 Cooper 產生昨天的上傳清單', '開啟工具，讓程式找圖', '在審核頁面逐張確認', '按上傳，再看還缺什麼'); Numbered = $true; Beats = @(
        '每天的流程只有*四個步驟*：先在 Cooper 產生昨天的上傳清單，接著開啟工具讓程式找圖，然後在審核頁面*逐張確認*，最後按上傳。') },
    @{ Chapter = '事前準備'; Kind = 'card'; Title = '先在 Cooper 執行「1.資料轉入選取」'; Lines = @('日期起、日期止都填「昨天」，一次只產生一天', '當天的就診不要產生，等隔天再做', '沒有產生清單的日期，找得到圖也寫不進去'); Beats = @(
        '開始之前，先在 Cooper 執行「資料轉入選取」。日期起和日期止都填*昨天*，一次只產生*一天*。',
        '當天的就診要等*隔天*。沒有產生清單的日期，程式就算找到圖，也*寫不進去*。') },

    @{ Chapter = '開啟工具'; Kind = 'rec'; Pre = { Cam 542 166 836 470 24 0.42 0 }; Beats = @(
        @{ Say = '在程式資料夾點兩下「健保附件工具」，就會打開這個視窗。'; Do = {
            At 0.6; Start-Process (Join-Path $demoApp $exeName) -WorkingDirectory $demoApp
            Wait-For { Get-LauncherHwnd } 20 '健保附件工具的視窗'; Start-Sleep -Milliseconds 500; Cam-Launcher 0.01 } },
        @{ Say = '打開時會先*自動檢查*這台電腦的設定，連資料庫連不連得上都會試；有缺少的會用*紅字*列出來。換電腦或程式出錯時，也可以按右上角的「檢查這台電腦的設定」再檢查一次。'; Do = {
            $h = Get-LauncherHwnd; Pause-Sec 1.2; Hover-Ui $h '檢查這台電腦的設定' } },
        @{ Say = '最上面選要處理的*就診日期*，預設是最近七天到昨天，今天不能選。'; Do = {
            $h = Get-LauncherHwnd; $r = Get-UiRect $h '就診日期：從'; Cam ($r.X - 20) ($r.Y - 20) 780 140 30 0.45 0.9 800
            Hover-Ui $h '就診日期：從' 1 0.5 70; Pause-Sec 1.0; Hover-Ui $h '到' 1 0.5 70 } },
        @{ Say = '新手可以先勾「*練習模式*」。整個流程照走，但*不會真的寫入 Cooper*，可以放心練習。'; Do = {
            $h = Get-LauncherHwnd; At 1.0; Click-Ui $h '練習模式*' 0.03 0.5; Pause-Sec 0.8; Hover-Ui $h '練習模式*不會寫入*' } }
    ) },
    @{ Chapter = '位置設定'; Kind = 'rec'; Pre = { Cam-Launcher 0.01 }; Beats = @(
        @{ Say = '第一次在一台電腦使用時，可以按右上角的「*位置設定*」，看看程式找到的 Cooper、X 光片資料庫和照片資料夾對不對。'; Do = {
            $h = Get-LauncherHwnd; Hover-Ui $h '位置設定'; At 2.4; Click-Ui $h '位置設定'
            Wait-For { $script:SiteWin = Get-WindowByTitle '位置設定'; $script:SiteWin } 30 '位置設定視窗'; Pause-Sec 0.6; Cam-Window $script:SiteWin } },
        @{ Say = '這些位置程式都會*自己找*。找錯或找不到時，按「選擇大概位置」或「選 VATECH 資料夾」，選到*大概的地方*就好，剩下的程式會自己找。'; Do = {
            $w = $script:SiteWin; Pause-Sec 1.0; Hover-Ui $w '自動：Z:\COOPER*' 0.4; At 4.0; Hover-Ui $w '選擇大概位置*'; At 7.0; Hover-Ui $w '選 VATECH 資料夾*' } },
        @{ Say = '根尖片和環口片的資料庫，都可以按「*測試連線*」確認連得上；口內照片的資料夾可以*新增好幾個*。'; Do = {
            $w = $script:SiteWin; At 1.6; Click-Ui $w '測試連線'; Pause-Sec 1.6; Hover-Ui $w '根尖片資料庫連得上*' 0.3; At 6.0; Hover-Ui $w '新增*' } },
        @{ Say = 'P3601C 要附*看診醫師的自我考評表*。按左下角的「*P3601C 考評表*」，'; Do = {
            $w = $script:SiteWin; At 1.2; Click-Ui $w 'P3601C 考評表*'
            Wait-For { $script:EvalWin = Get-WindowByTitle 'P3601C 醫師自我考評表'; $script:EvalWin } 30 'P3601C 考評表視窗'; Pause-Sec 0.6
            [void][RecNative]::SetForegroundWindow($script:EvalWin); Cam-Window $script:EvalWin } },
        @{ Say = '從 Cooper 的醫師名單*選醫師*，按「*上傳考評表圖片*」，一次選好考評表的*每一頁*。'; Do = {
            # The list's rows are not visible to UI Automation: the first row (陳醫師) sits just under the list's title.
            $w = $script:EvalWin; $lt = Get-UiRect $w '醫師（Cooper 的醫師名單）'; $k = $lt.H / 24; $script:FirstDoc = @{ X = $lt.X + 70 * $k; Y = $lt.Y + 38 * $k }
            At 1.4; Move-Pointer $script:FirstDoc.X $script:FirstDoc.Y; Start-Sleep -Milliseconds 150; Add-RecEvent @{ type = 'click'; x = [int]$script:FirstDoc.X; y = [int]$script:FirstDoc.Y }; [RecNative]::Click([int]$script:FirstDoc.X, [int]$script:FirstDoc.Y)
            Pause-Sec 0.8; Click-Ui $w '上傳考評表圖片*'
            Wait-For { $script:PickDlg = [RecNative]::TopWindows() | Where-Object { [RecNative]::Cls($_) -eq '#32770' -and [RecNative]::Title($_) -like '選「陳醫師」*' } | Select-Object -First 1; $script:PickDlg } 20 '選考評表的視窗'
            Cam-Full 0.7; Pause-Sec 0.8; Select-PickFiles $script:PickDlg $demoForms @('01_自我考評表.jpg', '02_自我考評表.jpg', '03_自我考評表.jpg')
            Wait-For { @(Get-ChildItem -LiteralPath (Join-Path $work 'demo_eval\陳醫師') -Filter *.jpg -ErrorAction SilentlyContinue).Count -ge 3 } 20 '考評表存好'; Cam-Window $script:EvalWin } },
        @{ Say = '之後這位醫師申報 P3601C 的就診，找片時就會*自動附上*這些考評表。換了新的考評表，再上傳一次就好。'; Do = {
            $w = $script:EvalWin; Move-Pointer ($script:FirstDoc.X + 60) $script:FirstDoc.Y; At 5.2; Click-Ui $w '關閉'; Pause-Sec 0.8; Click-Ui $script:SiteWin '關閉'; Pause-Sec 0.6; Cam-Launcher } }
    ); Post = {
        # Closing 位置設定 makes the launcher check the PC again; 開始找片 stays greyed out until that is done.
        Start-Sleep -Milliseconds 1500; Wait-For { $null = Get-UiRect (Get-LauncherHwnd) '*檢查完成*'; $true } 60 '重新檢查完成' } },
    @{ Chapter = '開始找片'; Kind = 'rec'; Beats = @(
        @{ Say = '按下「開始找片」，下面會顯示*進度*，以及每一步正在做什麼。'; Do = {
            $h = Get-LauncherHwnd; Cam-Launcher; At 1.2; Click-Ui $h '開始找片*' } },
        @{ Say = '第一次比較久，因為要用 AI 辨識相機資料夾裡的照片；之後只辨識*新拍的*。'; Do = {
            Wait-For { Invoke-RestMethod "http://localhost:$Port/status" -TimeoutSec 2 } 120 '審核頁面啟動'; Start-Sleep -Milliseconds 1200 } },
        @{ Say = '完成後狀態會變成*綠色*。這個視窗要*保持開著*，全部做完再關。'; Do = {
            $h = Get-LauncherHwnd; $r = Get-UiRect $h '*審核頁面已經開啟*'; Cam ($r.X - 20) ($r.Y - 30) 780 300 30 0.45 0.9 900; Hover-Ui $h '*審核頁面已經開啟*' 0.6 0.5 } }
    ); Post = {
        # The browser window is opened (blank, light theme) between recordings and
        # shown at the start of the next scene, as the tool's own page opening.
        $null = Open-RecPage $R "http://localhost:$Port/" $edgeProfile $Region 1.25 "try { localStorage.setItem('ui_theme', 'light'); } catch (e) {}"
        Wait-PageReady $script:Pages[$R] "!!document.querySelector('.tile')"
        [void][RecNative]::ShowWindow($script:Pages[$R].Hwnd, 6) } },

    @{ Chapter = '審核頁面'; Kind = 'rec'; Pre = { Cam-Launcher 0.01 }; Beats = @(
        @{ Say = '接著會自動打開*審核頁面*。最上面是提醒：哪一天的上傳清單還沒產生、或是不完整，會用顏色標出來。'; Do = {
            At 0.4; Show-Page $script:Pages[$R]; Cam-Full 0.6; Pause-Sec 2.2; Cam-El $script:Pages[$R] '#notices' 40 0.42 } },
        @{ Say = '看到*紅色或黃色*的提醒，就回 Cooper 對那一天執行「資料轉入選取」，再回來按上傳。'; Do = {
            Hover-El $script:Pages[$R] '#notices .n-bad' 0.3 0.5; Pause-Sec 1.6; Hover-El $script:Pages[$R] '#notices .n-warn' 0.3 0.5 } },
        @{ Say = '下面每一張卡片是*一次就診*，同一次就診找到的圖排在一起。'; Do = {
            $pg = $script:Pages[$R]; Cam-Full; $null = Show-El $pg '#matchList .card' 0.12; Move-Pointer 900 520 } },
        @{ Say = '每張圖下面寫著它會掛在哪個*代碼*、是怎麼配對到的，還有辨識的*信心高低*。'; Do = {
            $pg = $script:Pages[$R]; $t = Tile '000012345_1151126_012_x1'; Cam-El $pg $t 40 0.42 1000
            Hover-El $pg "$t .tcode"; Pause-Sec 1.2; Hover-El $pg "$t .tvia"; Pause-Sec 1.2; Hover-El $pg "$t .badge" } }
    ) },
    @{ Chapter = '護眼模式'; Kind = 'rec'; Beats = @(
        @{ Say = '看久了眼睛累，可以打開右上角的「*護眼模式*」，畫面會調暗、降低對比。'; Do = {
            $pg = $script:Pages[$R]; $null = Show-El $pg '.eyeSwitch' 0.1; Cam-El $pg '.eyeSwitch' 200 0.3 1100; At 1.5; Click-El $pg '.eyeSwitch'; Cam-Full 1.2 } },
        @{ Say = '再按一次就關掉。每台電腦會*記住*你的選擇。'; Do = { $pg = $script:Pages[$R]; At 1.0; Click-El $pg '.eyeSwitch' } }
    ) },
    @{ Chapter = '大圖檢視'; Kind = 'rec'; Beats = @(
        @{ Say = '點任何一張圖，或按上方的「*從還沒看的開始看大圖*」，就進入大圖檢視。'; Do = {
            $pg = $script:Pages[$R]; Cam-El $pg '#reviewBtn' 260 0.4 1200; At 1.8; Click-El $pg '#reviewBtn'; Cam-Full } },
        @{ Say = '右邊是這張圖的說明：病患、拍攝日期、要掛的代碼和配對依據；下面是同一次就診的其他圖。'; Do = {
            $pg = $script:Pages[$R]; Cam-El $pg '.vside' 20 0.45 900; Hover-El $pg '#vName' 0.3 -NoScroll; Pause-Sec 1.3; Hover-El $pg '#vCode' 0.3 -NoScroll; Pause-Sec 1.3; Hover-El $pg '#vVia' 0.3 -NoScroll; Cam-Full 1.0; Hover-El $pg '#vStrip' 0.3 -NoScroll } },
        @{ Say = '看清楚之後按 *Enter* 確認，會*自動跳到下一張*還沒看的。'; Do = {
            $pg = $script:Pages[$R]; Move-Pointer 1100 520; At 1.2; Send-Key $pg 'Enter'; Pause-Sec 1.4; Send-Key $pg 'Enter'; Pause-Sec 1.4; Send-Key $pg 'Enter'; Pause-Sec 0.8 } },
        @{ Say = '片子方向不對時，按 *4* 順時鐘旋轉、按 *6* 水平翻轉，上傳的就是轉好的樣子。'; Do = {
            $pg = $script:Pages[$R]; At 1.6; Send-Key $pg '6'; Wait-ReviewIdle; Pause-Sec 1.6; Send-Key $pg '4'; Wait-ReviewIdle; Pause-Sec 1.0; Cam-El $pg '#vTools' 30 0.45 900 } },
        @{ Say = '轉錯了按「*還原*」就回到原本的樣子。'; Do = {
            $pg = $script:Pages[$R]; At 0.8; Click-El $pg '#vTools .edited button' -NoScroll; Wait-ReviewIdle; Cam-Full; Pause-Sec 0.6 } },
        @{ Say = '配對有錯的按 *Delete*，圖會*變暗*、不會上傳。按太快刪錯了，按 *Ctrl+Z* 就救回來。'; Do = {
            $pg = $script:Pages[$R]; $id = Invoke-Js $pg 'viewer.ids[viewer.idx]'
            At 1.4; Send-Key $pg 'Delete'; Pause-Sec 0.6; Invoke-Js $pg "viewerGo(viewer.ids.indexOf('$id'))" | Out-Null; Pause-Sec 1.6
            At 6.0; Send-CtrlZ $pg; Pause-Sec 1.4; Send-Key $pg 'Enter'; Pause-Sec 0.6 } },
        @{ Say = '用*左右鍵*可以換張；看完按 *Esc* 回到清單。'; Do = {
            $pg = $script:Pages[$R]; At 0.6; Send-Key $pg 'ArrowLeft'; Pause-Sec 0.9; Send-Key $pg 'ArrowRight'; Pause-Sec 0.9; Send-Key $pg 'Escape'; Pause-Sec 0.5 } }
    ) },
    @{ Chapter = '需要人工判斷'; Kind = 'rec'; Beats = @(
        @{ Say = '*信心低*的要特別留意。像這一位，照片上讀到的姓名跟病患不一樣，程式不敢確定，就把當天的幾張候選照片都列出來。'; Do = {
            $pg = $script:Pages[$R]; $c = "js:document.querySelector(`"$(Tile '000034567_1151126_003_g1')`").closest('.card')"; $null = Show-El $pg $c 0.14; Cam-El $pg $c 30 0.45 1100; Hover-El $pg "$(Tile '000034567_1151126_003_g1') .tvia" } },
        @{ Say = '由你挑出對的那一張按「確認」，不對的按「有誤」。標成有誤的會*變暗*、不會上傳；按錯了，按「*復原*」就回來。'; Do = {
            $pg = $script:Pages[$R]; At 1.4; Click-El $pg (Tile '000034567_1151126_003_g1' 'button.ok'); Pause-Sec 1.0; Click-El $pg (Tile '000034567_1151126_003_g3' 'button.no'); Pause-Sec 1.2
            Hover-El $pg (Tile '000034567_1151126_003_g3' 'button.restore'); At 9.0; Click-El $pg (Tile '000034567_1151126_003_g3' 'button.restore'); Pause-Sec 1.0; Click-El $pg (Tile '000034567_1151126_003_g3' 'button.no') } },
        @{ Say = '同一張照片如果同時列在*兩位病患*下面，例如這張沒拍到健保卡的，在另一位病患這裡按了確認，'; Do = {
            $pg = $script:Pages[$R]; $t = Tile '000091234_1151126_007_g1'; $c = "js:document.querySelector(`"$t`").closest('.card')"; $null = Show-El $pg $c 0.3; Cam-El $pg $c 30 0.45 1100; At 3.4; Click-El $pg "$t button.ok" } },
        @{ Say = '原本那位病患下面的同一張，就會*自動標成有誤*並變暗，一張照片只會附給一個人。'; Do = {
            $pg = $script:Pages[$R]; $c = "js:document.querySelector(`"$(Tile '000034567_1151126_003_g1')`").closest('.card')"; $null = Show-El $pg $c 0.14; Cam-El $pg $c 30 0.45 1100
            Pause-Sec 1.0; Hover-El $pg ".tile[data-id='000034567_1151126_003_g2'] .tauto" } }
    ) },
    @{ Chapter = 'P3601C 考評表'; Kind = 'rec'; Beats = @(
        @{ Say = '申報 *P3601C* 的就診，程式會列出*看診醫師*的自我考評表，每一頁一張。'; Do = {
            $pg = $script:Pages[$R]; $c = "js:document.querySelector(`"$(Tile '000067123_1151126_009_e1')`").closest('.card')"; $null = Show-El $pg $c 0.12; Cam-El $pg $c 30 0.45 1300
            Pause-Sec 1.2; Hover-El $pg "$(Tile '000067123_1151126_009_e1') .tvia" } },
        @{ Say = '同一組考評表會附給這位醫師的*每一位* P3601C 病患，核對是這位醫師的就按*確認*。'; Do = {
            $pg = $script:Pages[$R]; At 1.6; foreach ($i in 1..3) { Click-El $pg (Tile "000067123_1151126_009_e$i" 'button.ok') -moveSec 0.45; Pause-Sec 0.35 } } },
        @{ Say = '醫師還沒上傳考評表的，會列在下面「*找不到圖*」，照說明到「位置設定」上傳就好。'; Do = {
            $pg = $script:Pages[$R]; $null = Show-El $pg '#missingSection' 0.15; Cam-El $pg '#missingSection' 20 0.42 1300
            Hover-El $pg "js:[...document.querySelectorAll('#missingList .card')].find(c => c.textContent.includes('P3601C'))" 0.3 } }
    ) },
    @{ Chapter = '記錄表照片'; Kind = 'rec'; Beats = @(
        @{ Say = '牙周病的記錄表，拍完留在相機資料夾就好，*不用改檔名*。'; Do = {
            $pg = $script:Pages[$R]; $c = "js:document.querySelector(`"$(Tile '000045678_1151125_008_dconsent1')`").closest('.card')"; $null = Show-El $pg $c 0.12; Cam-El $pg $c 30 0.45 1300 } },
        @{ Say = '程式會讀表單上的姓名、身分證字號和病歷號碼，*兩項資料*都對得上才算確定；只對上姓名的，會標出來請你核對。'; Do = {
            $pg = $script:Pages[$R]; Hover-El $pg "$(Tile '000045678_1151125_008_dconsent1') .tvia"; Pause-Sec 2.2; Hover-El $pg "$(Tile '000045678_1151125_008_dplaque1') .tvia" } },
        @{ Say = '核對沒問題，就一張一張按*確認*。'; Do = {
            $pg = $script:Pages[$R]
            foreach ($id in '000045678_1151125_008_x1', '000045678_1151125_008_dconsent1', '000045678_1151125_008_dchart1', '000045678_1151125_008_dplaque1') { Click-El $pg (Tile $id 'button.ok') -moveSec 0.45; Pause-Sec 0.35 } } }
    ) },
    @{ Chapter = '找圖規則'; Kind = 'card'; Title = '程式照診所的規定找圖'; Lines = @('拔牙類：根尖片，或環口片', '根管治療：術前、術後的根尖片', '橡皮障：當天的口內照片，要拍到健保卡', '牙周病：全口根尖片片套或環口片，加三張記錄表', 'P3601C：看診醫師的自我考評表'); Beats = @(
        '程式是照診所的規定找圖。拔牙類找*根尖片或環口片*，根管治療要*術前和術後*的根尖片。',
        '橡皮障要當天的口內照片，而且要*拍到健保卡*。牙周病統合治療有 *14 張根尖片的片套*就附整套，沒有才用環口片，再加上*三張記錄表*。P3601C 附*看診醫師的自我考評表*。') },
    @{ Chapter = '上傳'; Kind = 'rec'; Pre = { $null = Show-El $script:Pages[$R] '#uploadBtn' 0.1 }; Beats = @(
        @{ Say = '全部看完之後，按右上角的「*上傳已確認的項目到 Cooper*」，確認視窗按「確定」。'; Do = {
            $pg = $script:Pages[$R]; Cam-El $pg '#uploadBtn' 240 0.35 1200; At 2.2; Click-El $pg '#uploadBtn' -Dialog } },
        @{ Say = '程式會*先備份*，再把圖寫進去。只有按了確認的才會上傳，標成有誤和還沒看的都不會。'; Do = {
            $pg = $script:Pages[$R]; Wait-ReviewIdle; Cam-Full; Pause-Sec 0.8; $null = Show-El $pg '#uploadedSection' 0.1 } },
        @{ Say = '上傳完成的圖會移到*最上面*。如果發現有錯，按「*撤回*」，就會從 Cooper 拿掉。'; Do = {
            $pg = $script:Pages[$R]; $u = "#uploadedList $(Tile '000023456_1151126_005_x1' 'button.no')"; Cam-El $pg '#uploadedSection' 20 0.45 1300; At 2.6; Click-El $pg $u -Dialog; Wait-ReviewIdle } }
    ) },
    @{ Chapter = '缺件與自己選檔案'; Kind = 'rec'; Beats = @(
        @{ Say = '頁面下方會列出上傳之後*還缺圖*的就診，以及缺的是什麼。'; Do = {
            $pg = $script:Pages[$R]; $null = Show-El $pg '#gapSection' 0.12; Cam-El $pg '#gapSection' 20 0.42 1500 } },
        @{ Say = '程式找不到、或找到的都不對時，按「*自己選檔案*」。電腦會跳出視窗，讓你從資料夾挑檔案。'; Do = {
            $pg = $script:Pages[$R]; $b = "js:[...document.querySelectorAll('#gapTable tr')].find(r => r.textContent.includes('黃國棟')).querySelector('.pick button')"
            At 2.6; Click-El $pg $b; Cam-Full 0.7
            Wait-For { $script:PickDlg = [RecNative]::TopWindows() | Where-Object { [RecNative]::Cls($_) -eq '#32770' -and [RecNative]::Title($_) -like '選 黃國棟*' } | Select-Object -First 1; $script:PickDlg } 20 '選檔案的視窗' } },
        @{ Say = '點一下要的檔案，再按右下角的「*開啟*」。不用選種類，程式會判斷要掛在哪個代碼。'; Do = {
            Pause-Sec 0.6; Select-PickFile $script:PickDlg '20261126_164012*'; Wait-ReviewIdle } },
        @{ Say = '挑好的圖會出現在這次就診的卡片裡，標成「*人工選的*」，一樣要*按上傳*才會寫進 Cooper。'; Do = {
            $pg = $script:Pages[$R]; Wait-For { Invoke-Js $pg "!!document.querySelector(`".tile[data-id^='000056789_1151126_021_m']`")" } 20 '人工選的圖'
            $t = "js:document.querySelector(`".tile[data-id^='000056789_1151126_021_m']`")"; $null = Show-El $pg $t 0.25; Cam-El $pg $t 60 0.45 1100; Hover-El $pg "js:document.querySelector(`".tile[data-id^='000056789_1151126_021_m'] .badge`")" } }
    ) },
    @{ Chapter = '上傳紀錄'; Kind = 'rec'; Beats = @(
        @{ Say = '最下面是*最近三十天*由程式上傳的圖。就算程式已經關掉，之後才發現有錯，也可以在這裡撤回。'; Do = {
            $pg = $script:Pages[$R]; Cam-Full; $null = Show-El $pg '#historyBox' 0.2; Cam-El $pg '#historyBox' 20 0.42 1400 } },
        @{ Say = '已經送過健保上傳的圖，就*不能撤回*了。'; Do = { $pg = $script:Pages[$R]; Hover-El $pg '#historyList .hrow:last-child .upload-msg' } }
    ) },
    @{ Chapter = '回 Cooper 確認'; Kind = 'card'; Title = '上傳後，回 Cooper 看一下'; Lines = @('開啟「3.依功能選取圖片」', '按右下角的「重新讀取」', '剛寫進去的圖和牙位會出現在清單裡'); Beats = @(
        '上傳之後，回到 Cooper 的「依功能選取圖片」，按右下角的「重新讀取」，就能看到剛剛寫進去的圖。') },
    @{ Chapter = '牙周病填表'; Kind = 'rec'; Pre = { $null = Show-El $script:Pages[$R] '#gapSection' 0.1 }; Beats = @(
        @{ Say = '接下來是牙周病統合治療的*填表頁面*。它跟找片審核是分開的，兩個可以*同時開著*。'; Do = {
            At 1.0; [void][RecNative]::ShowWindow($script:Pages[$R].Hwnd, 6); Pause-Sec 0.6; Cam-Launcher } },
        @{ Say = '在健保附件工具的視窗按「*牙周病填表*」，就會打開填表頁面。'; Do = {
            $h = Get-LauncherHwnd; At 1.6; Click-Ui $h '牙周病填表'
            Wait-For { $null = Get-UiRect (Get-LauncherHwnd) '開啟牙周填表頁面'; $true } 60 '牙周填表頁面啟動' } }
    ); Post = {
        $null = Open-RecPage $P 'http://localhost:8789/' $edgeProfile $Region 1.25
        Wait-PageReady $script:Pages[$P] "!!document.querySelector('#courseRows tr.row')"
        [void][RecNative]::ShowWindow($script:Pages[$P].Hwnd, 6) } },
    @{ Chapter = '牙周病填表'; Kind = 'rec'; Pre = { Cam-Launcher 0.01 }; Beats = @(
        @{ Say = '先在上面*選醫師*，下面會列出這位醫師正在做牙周病統合治療的病患，還有每個療程的就診日期和*填表進度*。'; Do = {
            At 0.3; Show-Page $script:Pages[$P]; Cam-Full 0.6; $pg = $script:Pages[$P]; Pause-Sec 1.2
            Click-El $pg '#docSel'; [void](Invoke-Js $pg "(() => { const s = document.getElementById('docSel'); s.value = '陳醫師'; s.dispatchEvent(new Event('change', { bubbles: true })); s.blur(); })()"); Pause-Sec 0.8
            Cam-El $pg '#courseRows' 30 0.45 1200; Hover-El $pg '#courseRows tr.row td:nth-child(3)' 0.3 } },
        @{ Say = '*AI* 可以先幫忙打草稿。AI 看一張環口片大約要*半分鐘*，所以可以在看診前先勾選病患，再按「*批次 AI 產生草稿*」。'; Do = {
            $pg = $script:Pages[$P]; Cam-El $pg '#listView' 20 0.42 1300
            At 2.6; Click-El $pg '#courseRows tr.row:nth-child(1) input[type=checkbox]' -moveSec 0.6; Pause-Sec 0.5; Click-El $pg '#courseRows tr.row:nth-child(2) input[type=checkbox]' -moveSec 0.4
            At 6.4; Click-El $pg '#batchBtn' } },
        @{ Say = 'AI 判讀每顆牙是正常、缺牙還是植牙，以及*骨吸收*的程度；程式再依固定規則，把術前囊袋和第一次牙菌斑預填成*草稿*。做完清單上會寫每位預填了幾格。'; Do = {
            $pg = $script:Pages[$P]; Wait-For { Invoke-Js $pg "document.querySelector('#courseRows tr.row').innerText.includes('草稿')" } 60 'AI 批次草稿'
            Cam-El $pg '#courseRows' 30 0.45 1200; At 3.0; Hover-El $pg '#courseRows tr.row:nth-child(1) td:nth-child(4)' 0.3; Pause-Sec 2.0; Hover-El $pg '#courseRows tr.row:nth-child(2) td:nth-child(4)' 0.3 } },
        @{ Say = '點一下病患就開始填。檢查日期和醫師會*自動帶入*，填的內容會自動存在診所的共用資料夾，*換一台電腦也能接著填*。'; Do = {
            $pg = $script:Pages[$P]; At 1.0; Click-El $pg "#courseRows tr.row" 0.25; Wait-PageReady $pg "getComputedStyle(document.getElementById('formView')).display !== 'none'"; Cam-Full; Pause-Sec 1.0; Hover-El $pg '#panel .meta input[type=date]' } },
        @{ Say = '上方會直接顯示這位病患的*環口片*，可以調整大小，方便對照著填。'; Do = {
            $pg = $script:Pages[$P]; Cam-El $pg '#panoBox' 30 0.4 1300; Hover-El $pg '#panoBox' 0.5; Pause-Sec 1.0
            Click-El $pg "js:[...document.querySelectorAll('button')].find(b => b.getAttribute('onclick') === `"setPanoSize('m')`")"; Pause-Sec 1.4
            Click-El $pg "js:[...document.querySelectorAll('button')].find(b => b.getAttribute('onclick') === `"setPanoSize('s')`")" } }
    ) },
    @{ Chapter = 'AI 填表'; Kind = 'card'; Title = 'AI 填表：只是少打字的起點'; Lines = @('AI 只看環口片：牙位狀態、骨吸收分級', 'AI 判讀只能當參考，醫師依 X 光片和臨床判斷', '預填的數字都是草稿（虛線框）', '照探診結果逐格修改，醫師確認並鎖定後才能完成'); Numbered = $true; Beats = @(
        'AI 只看*環口片*：判斷每顆牙是正常、缺牙、植牙還是殘根，以及*骨吸收分級*；它*不會*給囊袋深度，也不會看牙菌斑。AI 判讀的結果*只能當參考*，實際情況要醫師根據 X 光片和臨床檢查判斷。',
        '預填的數字一律是*草稿*，用虛線框標出來。要照探診結果*逐格修改*，醫師確認並鎖定之後，才能送出給助理上傳。') },
    @{ Chapter = '術前囊袋'; Kind = 'rec'; Beats = @(
        @{ Say = '打開病患，AI 預填的格子是*虛線框*，缺牙和植牙已經自動標好。上方寫著 AI 判讀的結果；沒跑過批次的，也可以在這裡按「*AI 判讀並產生初稿*」。'; Do = {
            $pg = $script:Pages[$P]; $null = Show-El $pg '#panel .aiBox' 0.2; Cam-El $pg '#panel .aiBox' 60 0.35 1200
            Hover-El $pg "#panel input.pd[data-t='16'][data-s='b'][data-i='1']"; Pause-Sec 1.6; Hover-El $pg "js:document.querySelector(`"#panel button[onclick='cycleTooth(18)']`")"; At 7.0; Hover-El $pg '#panel .aiBox button' } },
        @{ Say = '照探診結果修改：每顆牙頰側、舌側各有*三個部位*，點一下格子直接按數字，游標會*自動跳到下一格*。打過的格子*虛線就消失*，代表是實際量的。'; Do = {
            $pg = $script:Pages[$P]; $c = "#panel input.pd[data-t='17'][data-s='b'][data-i='0']"; $null = Show-El $pg '#panel .archWrap' 0.15; Cam-El $pg $c 120 0.42 760
            At 3.0; Click-El $pg $c; At 5.2; Type-Keys $pg @('3', '2', '3', '4', '3', '3', '5', '4', '3') 260 '數字鍵'
            Wait-For { (Invoke-Js $pg "document.querySelector(`"$c`").value") -eq '3' } 5 '囊袋深度打進格子' } },
        @{ Say = '4 毫米標成*黃色*，5 毫米以上標成*紅色*。打錯了按 *Backspace*，會清除並退回一格。'; Do = {
            $pg = $script:Pages[$P]; At 0.8; Type-Keys $pg @('3', '6') 300; Pause-Sec 0.8; Send-Key $pg 'Backspace'; Pause-Sec 0.8; Type-Keys $pg @('5', '3', '2') 300 } },
        @{ Say = '點一下*牙位號碼*，可以切換正常、缺牙、植牙；缺牙和植牙*不算進總齒數*，那幾格也不能填。'; Do = {
            $pg = $script:Pages[$P]; $b = "js:[...document.querySelectorAll('#panel button')].find(b => b.getAttribute('onclick') === 'cycleTooth(18)')"; At 1.2; Click-El $pg $b; Pause-Sec 1.6; Click-El $pg $b; Pause-Sec 1.4; Click-El $pg $b } },
        @{ Say = '下面會自動算出總齒數、5 毫米以上的齒數和*改善率*，收案條件還沒達到的，會用紅字提醒。'; Do = {
            $pg = $script:Pages[$P]; $null = Show-El $pg '#stats' 0.3; Cam-El $pg '#stats' 30 0.42 1300; Hover-El $pg '#stats' 0.2 } },
        @{ Say = '上面會寫還剩幾格草稿。核對完，醫師按「*醫師確認並鎖定*」；還有沒改過的草稿，確認視窗會提醒有幾格。'; Do = {
            $pg = $script:Pages[$P]; $null = Show-El $pg '#panel .lockBar' 0.2; Cam-El $pg '#panel .lockBar' 60 0.42 1200; Hover-El $pg '#panel .lockBar span' 0.3
            At 4.6; Click-El $pg '#panel .lockBar button'; Wait-For { Invoke-Js $pg "document.querySelector('#panel .lockBar').innerText.includes('解除')" } 8 '鎖定' } },
        @{ Say = '鎖定之後就不能再改；要修改時，按「*解除鎖定修改*」。沒有鎖定的部分，*不能送出*。'; Do = {
            $pg = $script:Pages[$P]; $null = Show-El $pg '#panel .lockBar' 0.2; Hover-El $pg '#panel .lockBar button' } }
    ) },
    @{ Chapter = '牙菌斑'; Kind = 'rec'; Pre = { Cam-Full 0.01 }; Beats = @(
        @{ Say = '牙菌斑顯示表最多記*三次*，至少術前、術後各一次。先選第幾次，再填日期和醫師。'; Do = {
            $pg = $script:Pages[$P]; $tab = "js:[...document.querySelectorAll('#tabs button')].find(b => b.getAttribute('onclick') === `"go('plaque')`")"
            At 0.8; Click-El $pg $tab; Wait-For { Invoke-Js $pg "!!document.querySelector('#panel .tabs')" } 5 '切到牙菌斑'; Pause-Sec 0.8; Cam-El $pg '#panel .tabs' 120 0.4 1200; Hover-El $pg '#panel .tabs button:nth-child(2)' } },
        @{ Say = '批次 AI 也把第一次牙菌斑預填成草稿：大臼齒、下顎前牙舌側這些容易堆積的部位先設為有。也可以按「*AI 判讀染色照片*」，選染色後拍的照片讓 AI 填。'; Do = {
            $pg = $script:Pages[$P]; $null = Show-El $pg '#panel .meta' 0.25; Cam-El $pg '#panel .aiBox' 160 0.4 1300
            At 1.5; Hover-El $pg "#panel .meta button[onclick='fillPlaqueRisk()']"; At 7.5; Hover-El $pg '#panel .aiBox button' } },
        @{ Say = '再對照染色結果修改：點一下格子就切換有或無；也可以用鍵盤，按 *1* 是有、按 *0* 是無，連續往下輸入。'; Do = {
            $pg = $script:Pages[$P]; $c0 = "#panel button.pl[data-t='16'][data-s='b'][data-i='0']"; $null = Show-El $pg '#panel .archWrap' 0.15; Cam-El $pg $c0 120 0.42 760
            At 1.4; Click-El $pg $c0 -moveSec 0.5; Pause-Sec 0.5; Click-El $pg "#panel button.pl[data-t='16'][data-s='b'][data-i='2']" -moveSec 0.4; Pause-Sec 0.5
            Click-El $pg "#panel button.pl[data-t='15'][data-s='b'][data-i='0']" -moveSec 0.4; Pause-Sec 0.4; At 5.2; Type-Keys $pg @('1', '0', '1', '1', '0', '0') 300 '1 有　0 無' } },
        @{ Say = '下面會自動算出這一次的*牙菌斑指數*。'; Do = {
            $pg = $script:Pages[$P]; $ix = "js:[...document.querySelectorAll('#panel .legend span')].filter(e => e.innerText.includes('牙菌斑指數')).pop()"; $null = Show-El $pg $ix 0.4; Cam-El $pg $ix 160 0.42 900; Hover-El $pg $ix 0.8 } }
    ) },
    # 2026-12-07: the form's fourth step is gone; a locked chart is sent from the patient list.
    # (Written with the new page; this chapter has not been recorded again yet -- try with -Fast first.)
    @{ Chapter = '送出表單'; Kind = 'rec'; Pre = { Cam-Full 0.01 }; Beats = @(
        @{ Say = '每一部分都由醫師*確認並鎖定*之後，回到「*病患清單*」。'; Do = {
            $pg = $script:Pages[$P]; At 1.4; Click-El $pg '#backBtn'; Wait-For { Invoke-Js $pg "!document.getElementById('listView').classList.contains('hide')" } 8 '回到病患清單'; Pause-Sec 1.2 } },
        @{ Say = '勾選病患，按「*批次送出給助理審核*」，就會產生*牙周病檢查紀錄表*和*牙菌斑控制紀錄表*兩張圖。還有草稿或沒鎖定的，*不會送出*。'; Do = {
            $pg = $script:Pages[$P]; $cb = "#courseRows tr input[type=checkbox]"; At 0.8; Click-El $pg $cb -moveSec 0.5; Pause-Sec 0.6; $null = Show-El $pg '#sendBtn' 0.3; Cam-El $pg '#sendBtn' 200 0.42 1100; Hover-El $pg '#sendBtn' } },
        @{ Say = '下次執行健保附件工具時，這兩張表會出現在*第二、第三階段那次就診*的審核頁面，確認後跟 X 光片一起上傳。'; Do = { Cam-Full 1.2 } }
    ) },
    @{ Chapter = '提醒'; Kind = 'card'; Title = '最後提醒三件事'; Lines = @('當天的就診，隔天再處理', '每一張圖都要親眼確認', '全部做完，再關掉工具的視窗'); Numbered = $true; Beats = @(
        '最後提醒三件事。當天的就診*隔天再處理*，每一張圖都要*親眼確認*，全部做完*再關掉*工具的視窗。',
        '以上就是健保附件工具的使用方式。') }
)

# The file window of 「自己選檔案」 (a Windows open-file dialog): point at the
# file, click it, then 「開啟」.
function Select-PickFile([IntPtr]$dlg, [string]$like) {
    $ae = [Windows.Automation.AutomationElement]::FromHandle($dlg)
    $item = $null
    for ($i = 0; $i -lt 30 -and -not $item; $i++) {
        foreach ($e in $ae.FindAll([Windows.Automation.TreeScope]::Descendants, (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::ListItem)))) {
            if ($e.Current.Name -like $like -and $e.Current.BoundingRectangle.Width -gt 0) { $item = $e; break }
        }
        if (-not $item) { Start-Sleep -Milliseconds 300 }
    }
    if ($item) {
        $r = $item.Current.BoundingRectangle; $x = $r.X + [Math]::Min(80, $r.Width / 2); $y = $r.Y + $r.Height / 2
        Move-Pointer $x $y; Start-Sleep -Milliseconds 200; Add-RecEvent @{ type = 'click'; x = [int]$x; y = [int]$y }; [RecNative]::Click([int]$x, [int]$y); Pause-Sec 1.0
    } else {
        # Not shown as a list (or scrolled away): type the name instead.
        $edit = $ae.FindFirst([Windows.Automation.TreeScope]::Descendants, (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::AutomationIdProperty, '1148')))
        $edit.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue(($like.TrimEnd('*') + '.jpg')); Pause-Sec 0.8
    }
    # 「開啟」 is the dialog's OK button (control id 1); its label follows the Windows language.
    $ok = [RecNative]::GetDlgItem($dlg, 1)
    if ($ok -eq [IntPtr]::Zero) { throw '選檔案的視窗裡找不到「開啟」' }
    $b = [RecNative]::Outer($ok); $x = $b.Left + ($b.Right - $b.Left) * 0.45; $y = ($b.Top + $b.Bottom) / 2
    Move-Pointer $x $y; Start-Sleep -Milliseconds 200; Add-RecEvent @{ type = 'click'; x = [int]$x; y = [int]$y }; [RecNative]::Click([int]$x, [int]$y)
}

# ---------------------------------------------------------------- narration
$edgeTts = $null
$c = Get-Command edge-tts -ErrorAction SilentlyContinue
if ($c) { $edgeTts = $c.Source } else { $edgeTts = @(Get-ChildItem "$env:APPDATA\Python\Python3*\Scripts\edge-tts.exe", "$env:LOCALAPPDATA\Programs\Python\Python3*\Scripts\edge-tts.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName)[0] }
if (-not $edgeTts) { throw '找不到 edge-tts（旁白用 zh-TW-HsiaoChenNeural）。' }
function Invoke-Tool([string]$exe, [string[]]$argList) {
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $exe
    $psi.Arguments = ($argList | ForEach-Object { if ($_ -match '[\s"]' -or $_ -eq '') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ } }) -join ' '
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
# One mp3 per sentence, kept by the sentence's hash (only new sentences are sent;
# edge-tts sends just the narration text, which has no patient data).
function Get-Narration([string]$text) {
    $plain = $text -replace '\*', ''
    $sha = [BitConverter]::ToString([Security.Cryptography.SHA1]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($plain))).Replace('-', '').Substring(0, 16)
    $mp3 = Join-Path $audioDir "$sha.mp3"
    if (-not (Test-Path -LiteralPath $mp3)) {
        $r = Invoke-Tool $edgeTts @('--voice', 'zh-TW-HsiaoChenNeural', '--rate=+4%', '--text', $plain, '--write-media', $mp3)
        if (-not (Test-Path -LiteralPath $mp3)) { throw "edge-tts 失敗：$($r.Err)" }
    }
    return @{ File = $mp3; Len = (Get-MediaSeconds $mp3) }
}

# ---------------------------------------------------------------- 1. record
function Stop-Demo {
    foreach ($pg in @($script:Pages.Values)) { try { [void](Invoke-Cdp $pg 'Browser.close' -NoWait) } catch {} }
    $script:Pages.Clear()
    $l = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path -eq (Join-Path $demoApp $exeName) }
    foreach ($p in $l) { & taskkill.exe /PID $p.Id /T /F 2>$null | Out-Null }
    if ($script:Stage -and -not $script:Stage.HasExited) { Stop-Process -Id $script:Stage.Id -Force -ErrorAction SilentlyContinue }
}
if (-not $ComposeOnly) {
    Write-Host '準備旁白…'
    foreach ($s in $scenes) { foreach ($b in $s.Beats) { $t = if ($b -is [string]) { $b } else { $b.Say }; $null = Get-Narration $t } }

    # The launcher copy and its stand-in scripts.
    if (Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -and (Split-Path $_.Path -Leaf) -eq $exeName }) { throw '健保附件工具正在執行，請先關掉再錄影（同時只能開一個）。' }
    if (Test-Path -LiteralPath $demoApp) { Remove-Item -LiteralPath $demoApp -Recurse -Force }
    New-Item -ItemType Directory -Path $demoApp -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $root $exeName) -Destination $demoApp
    Copy-Item -Path (Join-Path $PSScriptRoot 'demo_stubs\*.ps1') -Destination $demoApp
    # The 「P3601C 考評表」 scene: drawn form pages to pick, and an empty demo store (demo_stubs\self_eval_settings.ps1).
    foreach ($d in $demoForms, (Join-Path $work 'demo_eval')) { if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force } }
    New-Item -ItemType Directory -Path $demoForms -Force | Out-Null
    Add-Type -AssemblyName System.Drawing
    foreach ($n in 1..3) {
        $bmp = New-Object Drawing.Bitmap(760, 1000); $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::FromArgb(250, 250, 246))
        $g.DrawString("醫師自我考評表（第 $n 頁）", (New-Object Drawing.Font('Microsoft JhengHei UI', 24, [Drawing.FontStyle]::Bold)), [Drawing.Brushes]::Black, 60, 60)
        $g.DrawString('示意圖　醫師：陳醫師', (New-Object Drawing.Font('Microsoft JhengHei UI', 16)), [Drawing.Brushes]::DarkBlue, 60, 120)
        $g.Dispose(); $bmp.Save((Join-Path $demoForms ('{0:D2}_自我考評表.jpg' -f $n)), [Drawing.Imaging.ImageFormat]::Jpeg); $bmp.Dispose()
    }
    if (Test-Path -LiteralPath $edgeProfile) { Remove-Item -LiteralPath $edgeProfile -Recurse -Force -ErrorAction SilentlyContinue }
    $pf = $null; $mapFile = Join-Path $PSScriptRoot 'real_xrays.local.json'
    if (Test-Path -LiteralPath $mapFile) { $pat = ([IO.File]::ReadAllText($mapFile, [Text.Encoding]::UTF8) | ConvertFrom-Json).perio_pano; if ($pat) { $pf = Get-ChildItem -LiteralPath (Join-Path $root 'xray_staging') -Recurse -File -Filter $pat -ErrorAction SilentlyContinue | Select-Object -First 1 } }
    if ($pf) { Copy-Item -LiteralPath $pf.FullName -Destination (Join-Path $work 'perio_pano.jpg') -Force }

    if (-not $Fast -and -not $KeepRecordings) { Get-ChildItem -LiteralPath $recDir -File -ErrorAction SilentlyContinue | Remove-Item -Force }
    $script:Stage = Start-Process "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$PSScriptRoot\rec_stage.ps1`"" -PassThru
    Start-Sleep -Seconds 2
    Move-Pointer 1500 900 0.3
    try {
        for ($si = 0; $si -lt [Math]::Min($scenes.Count, $StopAfter); $si++) {
            $scene = $scenes[$si]; if ($scene.Kind -ne 'rec') { continue }
            $tag = '{0:D2}' -f ($si + 1)
            Write-Host "錄 $tag $($scene.Chapter)…"
            if ($script:Pages.Count) { Close-StrayPages }
            if ($env:REC_DEBUG) { & $ffmpeg -hide_banner -loglevel error -y -f gdigrab -framerate 1 -i desktop -frames:v 1 -vf scale=960:-1 (Join-Path $recDir "debug_$tag.png"); Write-Host ("  top windows: " + ((@([RecNative]::TopWindows()) | Select-Object -First 6 | ForEach-Object { [RecNative]::Cls($_) + '/' + [RecNative]::Title($_) }) -join ' | ')); if ($script:Pages[$R]) { Write-Host ('  review visibility: ' + (Invoke-Js $script:Pages[$R] 'document.visibilityState')) } }
            if ($Fast) { $script:Rec = $null } else { Start-ScreenRecording (Join-Path $recDir "$tag.mkv") 0 0 1920 1032 }
            if ($scene.Pre) { & $scene.Pre }
            Pause-Sec 0.5
            foreach ($b in $scene.Beats) {
                $n = Get-Narration $b.Say
                $len = if ($Fast) { 0 } else { $n.Len }
                if ($script:Rec) { [void]$script:Rec.Beats.Add(@{ Start = (Get-RecTime); Len = $n.Len; Audio = $n.File; Text = $b.Say }) }
                $script:BeatT0 = Get-Now
                if ($Fast) { Write-Host ('   ' + $b.Say.Substring(0, [Math]::Min(24, $b.Say.Length))) }
                if ($b.Do) { & $b.Do }
                $end = $script:BeatT0 + $len + 0.5
                while ((Get-Now) -lt $end) { Start-Sleep -Milliseconds 25 }
            }
            Pause-Sec 0.6
            if (-not $Fast) {
                $rec = Stop-ScreenRecording
                $log = [ordered]@{ duration = $rec.Duration; beats = @($rec.Beats | ForEach-Object { [ordered]@{ start = $_.Start; len = $_.Len; audio = $_.Audio; text = $_.Text } }); events = @($rec.Events) }
                [IO.File]::WriteAllText((Join-Path $recDir "$tag.json"), ($log | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding($false)))
            }
            if ($scene.Post) { & $scene.Post }
        }
    } catch {
        # What the review page looked like when it went wrong (ids and states only).
        try { if ($script:Pages[$R]) { Write-Host (Invoke-Js $script:Pages[$R] "JSON.stringify({ viewer: document.getElementById('viewer').className, scrollY, tiles: [...document.querySelectorAll('.tile')].map(t => t.dataset.id.slice(-6) + ':' + t.className.replace('tile','').trim()) })") } } catch {}
        throw
    } finally {
        if ($script:Rec) { try { $null = Stop-ScreenRecording } catch {} }
        Stop-Demo
    }
    if ($Fast) { Write-Host '試跑完成（沒有錄影）。'; return }
}

# ---------------------------------------------------------------- 2. cut
. "$PSScriptRoot\video_draw.ps1"
Write-Host '剪輯…'
function Get-Ease([string]$v0, $keys, [string]$prop, [string]$tv) {
    # v(t) = v0 + sum over keyframes of (v_k - v_{k-1}) * smoothstep((t - t_k) / d_k)
    $e = $v0; $prev = [double]$v0
    foreach ($k in $keys) {
        $d = [Math]::Max(0.05, [double]$k.d); $dv = [double]$k.$prop - $prev; $prev = [double]$k.$prop
        if ([Math]::Abs($dv) -lt 0.01) { continue }
        $u = "clip(($tv-$([Math]::Round($k.t, 3)))/$d,0,1)"
        $e += "+($([Math]::Round($dv, 2)))*$u*$u*(3-2*$u)"
    }
    return $e
}
# A small dark label with white text (a key that was pressed).
function New-KeyCap([string]$label, [string]$out) {
    $c = New-Bitmap 10 10; $f = New-Font 44 -Bold
    $tw = Measure-Text $c.G $label $f; $c.G.Dispose(); $c.Bmp.Dispose()
    $w = [int]([Math]::Max(96, $tw + 56)); $h = 84
    $c = New-Bitmap ($w + 12) ($h + 16); $g = $c.G; $g.Clear([Drawing.Color]::Transparent)
    $g.FillPath((New-Brush '000000' 70), (New-RoundRect 3 9 $w $h 18))
    $g.FillPath((New-Brush '1E293B' 238), (New-RoundRect 0 0 $w $h 18))
    $g.DrawPath((New-Object Drawing.Pen((ConvertTo-Color 'FFC15E'), 3)), (New-RoundRect 1.5 1.5 ($w - 3) ($h - 3) 17))
    $g.DrawString($label, $f, [Drawing.Brushes]::White, (($w - $tw) / 2), 15, $typo)
    Save-Png $c $out
    return @{ W = $w + 12; H = $h + 16 }
}
function New-Ring([string]$out) {
    $c = New-Bitmap 90 90; $g = $c.G; $g.Clear([Drawing.Color]::Transparent)
    $g.FillEllipse((New-Brush 'F97316' 70), 9, 9, 72, 72)
    $g.DrawEllipse((New-Object Drawing.Pen((ConvertTo-Color 'F97316'), 5)), 9, 9, 72, 72)
    Save-Png $c $out
}
function New-ChapterTag($pal, [string]$text, [string]$out) {
    $c = New-Bitmap $W $H; $g = $c.G; $g.Clear([Drawing.Color]::Transparent)
    Add-Pill $g $text ($W - 36) 30 24 $pal.Accent 'FFFFFF' -Right
    Save-Png $c $out
}
$ring = Join-Path $frames 'ring.png'; New-Ring $ring

$clipList = New-Object Collections.ArrayList
for ($si = 0; $si -lt $scenes.Count; $si++) {
    $scene = $scenes[$si]; $tag = '{0:D2}' -f ($si + 1); $pal = Get-Palette $scene.Chapter
    $clip = Join-Path $clips "$tag.mp4"
    if ($scene.Kind -eq 'card') {
        $content = Join-Path $frames "$tag.png"; New-CardFrame $scene $content
        $t = 0.45; $marks = @()
        foreach ($b in $scene.Beats) { $n = Get-Narration $b; $marks += [pscustomobject]@{ Start = $t; Len = $n.Len; Audio = $n.File; Text = $b }; $t += $n.Len + 0.45 }
        $D = [Math]::Round($t + 0.45, 2)
        $vin = @('-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $content)
        $N = [int]($D * $FPS); $z = if ($si % 2 -eq 0) { "1+0.02*on/$N" } else { "1.02-0.02*on/$N" }
        $fc = "[0:v]scale=2496:1404,zoompan=z='$z':x='(iw-iw/zoom)/2':y='(ih-ih/zoom)/2':d=1:s=${W}x${H}:fps=$FPS[base];"
        $overlays = @()
    } else {
        $logFile = Join-Path $recDir "$tag.json"
        if (-not (Test-Path -LiteralPath $logFile)) { Write-Warning "沒有第 $tag 段的錄影，略過"; continue }
        $log = [IO.File]::ReadAllText($logFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
        $marks = @($log.beats | ForEach-Object { [pscustomobject]@{ Start = [double]$_.start; Len = [double]$_.len; Audio = $_.audio; Text = $_.text } })
        $D = [Math]::Round([double]$log.duration, 2)
        $vin = @('-i', (Join-Path $recDir "$tag.mkv"))
        $events = @($log.events)
        # Click rings go on the recording itself, so the zoom carries them along.
        $fc = "[0:v]crop=$($Region[2]):$($Region[3]):$($Region[0]):$($Region[1]),setpts=PTS-STARTPTS[r0];"
        $clicks = @($events | Where-Object { $_.type -eq 'click' })
        $overlays = @()
        $k = 0
        foreach ($cl in $clicks) {
            $overlays += @{ File = $ring; Pre = $true; X = ([int]$cl.x - $Region[0] - 45); Y = ([int]$cl.y - $Region[1] - 45); From = [double]$cl.t - 0.05; To = [double]$cl.t + 0.45 }
        }
        $cams = @($events | Where-Object { $_.type -eq 'cam' } | Sort-Object { [double]$_.t })
        $c0 = if ($cams.Count) { $cams[0] } else { @{ x = 0; y = 0; w = $Region[2] } }
        $rest = @($cams | Select-Object -Skip 1)
        $wExpr = Get-Ease ([string]$c0.w) $rest 'w' 'in/30'; $xExpr = Get-Ease ([string]$c0.x) $rest 'x' 'in/30'; $yExpr = Get-Ease ([string]$c0.y) $rest 'y' 'in/30'
        $script:ZoomFilter = "zoompan=z='$($Region[2])/($wExpr)':x='$xExpr':y='$yExpr':d=1:s=${W}x${H}:fps=$FPS"
        # Keys pressed: a label at the lower right, above the subtitles.
        $kn = 0
        foreach ($ke in @($events | Where-Object { $_.type -eq 'key' })) {
            $kn++; $kp = Join-Path $frames "$tag`_k$kn.png"; $sz = New-KeyCap ([string]$ke.label) $kp
            $overlays += @{ File = $kp; Pre = $false; X = ($W - 70 - $sz.W); Y = 120; From = [double]$ke.t; To = [double]$ke.t + $(if ($ke.long) { 2.2 } else { 1.0 }) }
        }
    }
    # Inputs: [0] picture, [1..] overlay pictures, then subtitle strips, then audio.
    $argList = @('-y', '-hide_banner', '-loglevel', 'error') + $vin
    $inputs = 1
    $preO = @($overlays | Where-Object { $_.Pre }); $postO = @($overlays | Where-Object { -not $_.Pre })
    foreach ($o in $preO + $postO) { $argList += @('-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $o.File); $o.In = $inputs; $inputs++ }
    $strips = @()
    for ($k = 0; $k -lt $marks.Count; $k++) { $sp = Join-Path $frames "$tag`_s$k.png"; $bar = New-SubtitleStrip $pal $marks[$k].Text $sp; $strips += @{ File = $sp; Bar = $bar; In = $inputs }; $argList += @('-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $sp); $inputs++ }
    $tagPng = Join-Path $frames "$tag`_tag.png"; New-ChapterTag $pal $scene.Chapter $tagPng; $argList += @('-loop', '1', '-framerate', "$FPS", '-t', "$D", '-i', $tagPng); $tagIn = $inputs; $inputs++
    $audIn = $inputs; foreach ($m in $marks) { $argList += @('-i', $m.Audio); $inputs++ }

    if ($scene.Kind -ne 'card') {
        $cur = 'r0'; $q = 0
        foreach ($o in $preO) { $q++; $fc += "[$cur][$($o.In):v]overlay=$($o.X):$($o.Y):enable='between(t,$([Math]::Round($o.From, 2)),$([Math]::Round($o.To, 2)))'[ra$q];"; $cur = "ra$q" }
        $fc += "[$cur]$($script:ZoomFilter)[base];"
    }
    $cur = 'base'; $q = 0
    foreach ($o in $postO) { $q++; $fc += "[$cur][$($o.In):v]overlay=$($o.X):$($o.Y):enable='between(t,$([Math]::Round($o.From, 2)),$([Math]::Round($o.To, 2)))'[pa$q];"; $cur = "pa$q" }
    if ($scene.Kind -ne 'card') { $fc += "[$cur][$($tagIn):v]overlay=0:0[tg];"; $cur = 'tg' }
    for ($k = 0; $k -lt $marks.Count; $k++) {
        $m = $marks[$k]; $b = $strips[$k].Bar
        $endT = if ($k + 1 -lt $marks.Count) { [Math]::Min($m.Start + $m.Len + 0.3, $marks[$k + 1].Start - 0.05) } else { $m.Start + $m.Len + 0.3 }
        $on = "between(t,$([Math]::Round($m.Start - 0.15, 2)),$([Math]::Round($endT, 2)))"
        $fc += "[$cur][$($strips[$k].In):v]overlay=0:0:enable='$on'[w$k];"
        $fc += "color=c=0x$($pal.Track):s=$($b.W)x6:r=${FPS}:d=$D[t$k];color=c=0x$($pal.Bar):s=$($b.W)x6:r=${FPS}:d=$D[b$k];"
        $fc += "[t$k][b$k]overlay=x='-$($b.W)+$($b.W)*clip((t-$([Math]::Round($m.Start, 2)))/$([Math]::Round($m.Len, 2)),0,1)':y=0:eval=frame[p$k];"
        $fc += "[w$k][p$k]overlay=$($b.X):$($b.Y):enable='$on'[v$k];"
        $cur = "v$k"
    }
    $fc += "[$cur]fade=t=in:st=0:d=0.3:color=white,fade=t=out:st=$([Math]::Round($D - 0.3, 2)):d=0.3:color=white,format=yuv420p[v];"
    for ($k = 0; $k -lt $marks.Count; $k++) { $ms = [int]([Math]::Max(0, $marks[$k].Start) * 1000); $fc += "[$($audIn + $k):a]aresample=44100,aformat=channel_layouts=stereo,adelay=$ms|$ms[a$k];" }
    if ($marks.Count -gt 1) { $fc += ((0..($marks.Count - 1) | ForEach-Object { "[a$_]" }) -join '') + "amix=inputs=$($marks.Count):normalize=0,apad[a]" } else { $fc += '[a0]apad[a]' }
    $fcFile = Join-Path $frames "$tag`_filter.txt"
    [IO.File]::WriteAllText($fcFile, $fc, (New-Object Text.UTF8Encoding($false)))
    $argList += @('-/filter_complex', $fcFile, '-map', '[v]', '-map', '[a]', '-t', "$D", '-r', "$FPS", '-c:v', 'libx264', '-preset', 'medium', '-crf', '19', '-c:a', 'aac', '-b:a', '160k', '-ar', '44100', $clip)
    $r = Invoke-Tool $ffmpeg $argList
    if ($r.Code -ne 0 -or -not (Test-Path -LiteralPath $clip)) { throw "第 $tag 段剪輯失敗：$($r.Err)" }
    [void]$clipList.Add($clip)
    Write-Host ("  {0} {1}（{2:N1} 秒）" -f $tag, $scene.Chapter, $D)
}
$listFile = Join-Path $work 'rec_clips.txt'
[IO.File]::WriteAllLines($listFile, @($clipList | ForEach-Object { "file '" + ($_ -replace '\\', '/') + "'" }), (New-Object Text.UTF8Encoding($false)))
$final = Join-Path $PSScriptRoot '健保附件工具_使用教學.mp4'
$r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-f', 'concat', '-safe', '0', '-i', $listFile, '-c', 'copy', '-movflags', '+faststart', $final)
if ($r.Code -ne 0) { throw "合併失敗：$($r.Err)" }
$phone = Join-Path $PSScriptRoot '健保附件工具_使用教學_手機版.mp4'
$r = Invoke-Tool $ffmpeg @('-y', '-hide_banner', '-loglevel', 'error', '-i', $final, '-vf', 'scale=1280:720:flags=lanczos', '-c:v', 'libx264', '-preset', 'medium', '-crf', '24', '-c:a', 'aac', '-b:a', '96k', '-movflags', '+faststart', $phone)
if ($r.Code -ne 0) { throw "手機版失敗：$($r.Err)" }
Write-Host ("完成：{0}（{1:N0} 秒，{2:N1} MB）；手機版 {3:N1} MB" -f $final, (Get-MediaSeconds $final), ((Get-Item -LiteralPath $final).Length / 1MB), ((Get-Item -LiteralPath $phone).Length / 1MB))
