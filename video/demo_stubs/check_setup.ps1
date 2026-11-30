# Stand-in for check_setup.ps1 in the screen-recorded how-to video (see
# demo_stubs\run_attachment_review.ps1): prints what a ready PC shows, one line
# at a time, and checks nothing.
param([switch]$TextOnly)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$lines = @(
    '[ OK ] 32-bit PowerShell：目前是 32-bit',
    '[ OK ] Cooper 資料夾：Z:\COOPER（從執行中的 Cooper 找到）',
    '[ OK ] Cooper 資料表結構：跟上次一樣',
    '[ OK ] 相機照片資料夾：2 個都連得到',
    '[ OK ] Dimaxis 資料來源（根尖片）：32-bit ODBC DSN',
    '[ OK ] Dimaxis 資料庫連線（根尖片）：連得上',
    '[ OK ] EzDent-i 資料庫主機（環口片）：從 EzDent-i 的設定檔找到',
    '[ OK ] EzDent-i 影像資料夾（環口片）：自動找到',
    '[ OK ] EzDent-i 資料庫驅動：32-bit psqlODBC',
    '[ OK ] EzDent-i 資料庫連線（環口片）：連得上',
    '[ OK ] Cooper 寫入驅動（VFP OLE DB）：VFPOLEDB.1 可用',
    '[ OK ] ffmpeg（環口片轉檔）',
    '[ OK ] AI 辨識的 API key',
    '[ OK ] 辨識紀錄檔的位置：共用資料夾',
    '[ OK ] 牙周填表資料的位置：共用資料夾',
    '',
    '這台電腦可以使用。'
)
foreach ($l in $lines) { Write-Host $l; Start-Sleep -Milliseconds 230 }
