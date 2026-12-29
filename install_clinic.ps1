# install_clinic.ps1
# Sets the tool up on another PC of the same clinic, from a package made by
# make_clinic_package.ps1. Started by 安裝健保附件工具.cmd (32-bit PowerShell).
# Can be run again: what is already there is left alone, settings included.
# Writes nothing to Cooper.
#   -Quiet       ask nothing, open no windows, install nothing (testing)
#   -NoShortcut  no desktop shortcut

#   -NoAsk       install as usual but never stop to ask; what could not be opened is listed at the end
param([switch]$Quiet, [switch]$NoShortcut, [switch]$NoAsk)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = $PSScriptRoot.TrimEnd('\')
$ps32 = "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
function Step([string]$t) { Write-Host ''; Write-Host "== $t ==" -ForegroundColor Cyan }
$todo = New-Object System.Collections.ArrayList
function Warn([string]$t) { Write-Host "[注意] $t" -ForegroundColor Yellow; [void]$todo.Add($t) }

Write-Host '安裝健保附件工具'
if ($PSVersionTable.PSVersion.Major -lt 5) { Write-Host '這台電腦的 Windows 太舊（要 Windows 10 或 11；Windows 7 要先更新到 PowerShell 5.1），沒有安裝。' -ForegroundColor Red; exit 1 }
Step '1. 程式位置'
if ($root -like '\\*' -or ([IO.DriveInfo][IO.Path]::GetPathRoot($root)).DriveType -eq 'Network') { Write-Host '這個資料夾在網路上。請先把整個資料夾複製到這台電腦的硬碟，再從那裡安裝。' -ForegroundColor Red; exit 1 }
if ($root -like "$($env:TEMP.TrimEnd('\'))\*.zip*" -or -not (Test-Path -LiteralPath "$root\健保附件工具.exe")) { Write-Host '還沒有解壓縮。請在壓縮檔上按右鍵 →「解壓縮全部」，再從解出來的資料夾安裝。' -ForegroundColor Red; exit 1 }
Get-ChildItem -LiteralPath $root -Recurse -File | Unblock-File
Write-Host "[OK]   $root" -ForegroundColor Green

Step '2. 位置設定和 AI 設定'
$mine = "$root\attachment_settings.json"; $given = "$root\clinic_settings.json"
if (Test-Path -LiteralPath $mine) { Write-Host '[OK]   這台電腦已經有設定，沒有更動' -ForegroundColor Green }
elseif (Test-Path -LiteralPath $given) { Copy-Item -LiteralPath $given -Destination $mine; Write-Host '[OK]   已套用診所的位置設定和 AI 設定' -ForegroundColor Green }
else { Warn '安裝包裡沒有診所的設定，請開啟程式後在「位置設定」自己選' }

Step '3. 網路資料夾'
# Each is on another PC: a PC that never signed in to that host has to, once.
$raw = $null; if (Test-Path -LiteralPath $mine) { $raw = ([IO.File]::ReadAllText($mine, [Text.Encoding]::UTF8) | ConvertFrom-Json).site }
$want = New-Object System.Collections.ArrayList
if ($raw) {
    foreach ($c in @($raw.cameraFolders)) { if ($c) { [void]$want.Add(@('口內照片', [string]$c)) } }
    if ($raw.photoCachePath -like '\\*') { [void]$want.Add(@('AI 辨識紀錄', (Split-Path $raw.photoCachePath -Parent))) }
    if ($raw.perioFormsPath -like '\\*') { [void]$want.Add(@('牙周填表', (Split-Path $raw.perioFormsPath -Parent))) }
    if ($raw.xraySystem -eq 'idixel') {
        $ix = [string]$raw.idixelPhotoPath; if ($ix -in '', 'auto') { $ix = $(if ($raw.idixelHost -and $raw.idixelHost -ne 'auto') { "\\$($raw.idixelHost)\user_net.3dxdb\Photo" } else { '' }) }
        if ($ix) { [void]$want.Add(@('TROPHY（i-Dixel）的片子', $ix)) }
        if ($raw.rayPano -ne 'none' -and $raw.rayIndexPath) { [void]$want.Add(@('RAY 的清單', [string]$raw.rayIndexPath)); [void]$want.Add(@('RAY 的影像', [string]$raw.rayImagePath)) }
    }
}
$asked = @{}
foreach ($x in $want) {
    $ok = $false; try { $ok = [IO.Directory]::Exists($x[1]) } catch {}
    $pc = $(if ($x[1] -like '\\*') { ($x[1] -split '\\')[2] } else { '' })
    if (-not $ok -and $pc -and -not $Quiet -and -not $NoAsk -and -not $asked[$pc]) {
        $asked[$pc] = $true
        Write-Host "打不開$($x[0])：$($x[1])" -ForegroundColor Yellow
        Write-Host "現在幫你打開。請用在 $pc 那台有權限的帳號登入，並勾選「記住我的認證」。"
        Start-Process explorer.exe "`"$($x[1])`""
        [void](Read-Host '看得到裡面的東西之後，回到這裡按 Enter（現在不處理也按 Enter）')
        try { $ok = [IO.Directory]::Exists($x[1]) } catch {}
    }
    if ($ok) { Write-Host "[OK]   $($x[0])：$($x[1])" -ForegroundColor Green } else { Warn "打不開$($x[0])（$($x[1])）。請確認 $(if ($pc) { "$pc 那台" } else { '那個位置' })開著、已經分享，這台電腦也登入過它，再執行一次這個安裝" }
}

Step '4. 缺少的元件'
if ($Quiet) { & $ps32 -NoProfile -ExecutionPolicy Bypass -File "$root\install_prereqs.ps1" -ListOnly }
else {
    # Only asks when Cooper's folder is not found by itself (it is, wherever Cooper was ever opened).
    & $ps32 -NoProfile -ExecutionPolicy Bypass -Command ". '$($root.Replace("'", "''"))\site_config.ps1'; if (-not `$script:Site.CooperRoot) { exit 7 }"
    if ($LASTEXITCODE -eq 7 -and $NoAsk) { Warn '找不到酷博士的資料夾。在這台電腦打開一次酷博士之後，程式就會自己找到' }
    elseif ($LASTEXITCODE -eq 7) { Write-Host '找不到酷博士的資料夾。請先在這台電腦打開酷博士，程式才找得到。'; [void](Read-Host '酷博士開好之後按 Enter') }
    & $ps32 -NoProfile -ExecutionPolicy Bypass -STA -File "$root\install_prereqs.ps1" $(if ($NoAsk) { '-NoPrompt' } else { '-Yes' })
}

Step '5. 桌面捷徑'
if ($NoShortcut -or $Quiet) { Write-Host '（略過）' }
else {
    try {
        $s = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) '健保附件工具.lnk'))
        $s.TargetPath = "$root\健保附件工具.exe"; $s.WorkingDirectory = $root; $s.Save(); Write-Host '[OK]   已在桌面建立「健保附件工具」' -ForegroundColor Green
    } catch { Warn "桌面捷徑沒有建成：$($_.Exception.Message)" }
}

Step '6. 總檢查'
& $ps32 -NoProfile -ExecutionPolicy Bypass -File "$root\check_setup.ps1" -TextOnly

Write-Host ''
if ($todo.Count) { Write-Host '還有這些要注意：' -ForegroundColor Yellow; $todo | ForEach-Object { Write-Host "  - $_" }; Write-Host '處理好之後，可以再執行一次這個安裝。' }
# This package never holds a key; a clinic's own installer may have saved one in this Windows account already.
$hasKey = $false; try { . "$root\vision_providers.ps1"; $hasKey = Test-VisionReady } catch {}
if ($hasKey) { Write-Host '[OK]   這台電腦已經有 AI 辨識的 API key' -ForegroundColor Green }
else { Write-Host '這台電腦還沒有 API key。要用 AI 辨識的話，開啟程式後按「AI 設定」，自己輸入一次。' }
Write-Host '第一次上傳請先傳一張，到酷博士確認看得到，再傳其他的。'
