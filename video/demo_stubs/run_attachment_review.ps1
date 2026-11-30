# Stand-in for run_attachment_review.ps1, only for the screen-recorded how-to
# video (video\record_video.ps1 copies it next to a copy of 健保附件工具.exe in
# video\work\demo_app). The real launcher starts it exactly like the real one;
# it prints the same kind of progress with made-up numbers, then serves the
# demo review page (video\demo_review.ps1: made-up patients). It never touches
# Cooper, the imaging databases or the camera folder.
param([string]$StartDate, [string]$EndDate, [switch]$SimulateUpload, [switch]$Resume)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$video = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent    # ...\video (this copy runs from video\work\demo_app)

function Out-Line([string]$s, [int]$ms = 0) { Write-Host $s; if ($ms) { Start-Sleep -Milliseconds $ms } }
function Out-Progress([int]$step, [int]$done, [int]$total, [string]$text) { Write-Host "##progress $step $done $total $text" }

$s = if ($StartDate) { [datetime]$StartDate } else { (Get-Date).Date.AddDays(-7) }
$e = if ($EndDate) { [datetime]$EndDate } else { (Get-Date).Date.AddDays(-1) }
Out-Line ("處理日期：{0} ~ {1}" -f $s.ToString('yyyy/MM/dd'), $e.ToString('yyyy/MM/dd')) 500
Out-Line '=== 找 X 光片 ===' 400
Out-Line '已連線至 Dimaxis 資料庫' 300
for ($i = 1; $i -le 12; $i++) { Out-Progress 1 $i 12 "就診 $i/12"; Start-Sleep -Milliseconds 170 }
Out-Line '已連線至 EzDent-i 資料庫（環口片備援）' 300
Out-Line '找到 X 光片 4 張（根尖片 2、環口片 2）' 400
Out-Line ''
Out-Line '=== 找 90012C 口內照片 ===' 300
for ($i = 1; $i -le 24; $i++) { Out-Progress 2 $i 24 "照片 $i/24"; Start-Sleep -Milliseconds 70 }
Out-Line 'AI 辨識：這次實際送出 3 張，沿用之前的辨識紀錄 21 張' 400
Out-Line ''
Out-Line '=== 找記錄表照片（牙周確認單、囊袋記錄表、牙菌斑記錄表）===' 300
for ($i = 1; $i -le 6; $i++) { Out-Progress 3 $i 6 "照片 $i/6"; Start-Sleep -Milliseconds 220 }
Out-Line ''
Out-Line '待確認項目：12（X 光片 4、口內照片候選 5、記錄表照片 3）' 300
Out-Progress 4 1 2 ''
Out-Line '[提醒] 2026/11/27：Cooper 還沒有這天的上傳清單（看診 44 筆）。' 200
Out-Line '仍缺 X 光片或照片的就診：3 筆（明細在審核頁面最下面）' 200

$ready = "`n審核頁面已就緒。逐筆確認後按「上傳已確認的項目到 Cooper」。期間請不要關這個視窗；全部做完後關閉視窗就結束。"
$pick = Join-Path $video 'work\demo_pick\1F camera'
& (Join-Path $video 'demo_review.ps1') -Port 8788 -NoAutoOpen -PickDir $pick -ReadyText $ready
