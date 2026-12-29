# make_clinic_package.ps1
# Packs this program WITH this PC's settings, for the other PCs of the SAME
# clinic (2026-12-25, the clinic: 「要拿到區網其他電腦可以用的，把 AI 設定、位置設定等等
# 都打包進去」). On the other PC: unzip to its disk, double-click 安裝健保附件工具.cmd
# (install_clinic.ps1).
#
#   powershell -ExecutionPolicy Bypass -File .\make_clinic_package.ps1 [-Out <folder>]
#
# In the package:
#   - the program files (only what is listed below, so nothing new slips in)
#   - clinic_settings.json: 位置設定 and AI 設定 of this PC. A mapped drive (Z:\...)
#     becomes its network path (\\server\share\...), because another PC may use
#     another letter. Cooper's folder stays "auto": each PC's Cooper writes its
#     own drive letter into its records.
# Not in the package:
#   - passwords and API keys (they are in this Windows account's Credential
#     Manager; every PC is asked for its own)
#   - patients' data: films, lists, backups, the last review
#   - the switches that let a PC write to Cooper without asking again
#     (autoUpload, findingWriteLive): turned on per PC, after trying it there
# The package names the clinic's servers: never give it to another clinic.

param([string]$Out = (Join-Path $PSScriptRoot '安裝包'))
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
. "$PSScriptRoot\site_config.ps1"
$root = $PSScriptRoot.TrimEnd('\')
$site = $script:Site

# ---- settings ----
$raw = New-Object psobject
$settingsPath = Join-Path $root 'attachment_settings.json'
if (Test-Path -LiteralPath $settingsPath) { $raw = [IO.File]::ReadAllText($settingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json }
$unresolved = New-Object System.Collections.ArrayList
# Z:\folder -> \\server\share\folder. A folder on this PC's own disk cannot be reached from another PC.
function ConvertTo-SharedPath([string]$Path) {
    if ($Path -in '', 'auto', 'local' -or $Path -like '\\*') { return $Path }
    if ($Path -match '^([A-Za-z]):(\\.*)?$') {
        $rest = [string]$Matches[2]
        $remote = [string](Get-ItemProperty -LiteralPath "HKCU:\Network\$($Matches[1])" -ErrorAction SilentlyContinue).RemotePath
        if (-not $remote) { $remote = [string](Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='$($Matches[1]):'" -ErrorAction SilentlyContinue).ProviderName }
        if ($remote) { return $remote.TrimEnd('\') + $rest }
    }
    [void]$unresolved.Add($Path)
    return ''
}
$out0 = [ordered]@{}
if ($raw.site) {
    foreach ($q in $raw.site.PSObject.Properties) {
        if ($q.Name -eq 'cooperRoot') { continue }
        $v = @($q.Value | ForEach-Object { if ($_ -is [string] -and $q.Name -match 'Path$|Folders$') { ConvertTo-SharedPath $_ } else { $_ } } | Where-Object { "$_" -ne '' })
        if (-not $v.Count) { continue }
        $out0[$q.Name] = $(if ($q.Name -eq 'cameraFolders') { , $v } else { $v[0] })
    }
}
$out0['cooperRoot'] = 'auto'
# What "auto" found here is written down: another PC may not have the imaging software it was found with.
$out0['xraySystem'] = $site.XraySystem
if ($site.XraySystem -eq 'idixel') {
    if ($site.IDixelHost) { $out0['idixelHost'] = $site.IDixelHost }
    if ($site.RayPano -ne 'none' -and -not $out0['rayIndexPath']) {
        # The shares setup_ray_share.ps1 (RapidCT viewer) makes on the PC with RAY's database, this one.
        $out0['rayIndexPath'] = "\\$env:COMPUTERNAME\RapidCT_RAY$"; $out0['rayImagePath'] = "\\$env:COMPUTERNAME\RapidCT_RAYIMG$"
    }
}
$settings = [ordered]@{ site = $out0 }
foreach ($q in $raw.PSObject.Properties) { if ($q.Name -notin 'site', 'autoUpload', 'findingWriteLive') { $settings[$q.Name] = $q.Value } }
$json = $settings | ConvertTo-Json -Depth 10
if ($json -match '(?i)"[^"]*(password|passwd|pwd|secret|api_?key|token)[^"]*"\s*:') { throw '設定檔裡有看起來像密碼或 API key 的欄位，沒有做成安裝包。' }

# ---- files ----
$files = @(Get-ChildItem -LiteralPath $root -File | Where-Object { $_.Extension -in '.ps1', '.md', '.ahk', '.cmd' -or $_.Name -in 'LICENSE', '.gitignore', 'installed_version.json', '健保附件工具.exe', 'finding_form.html', 'perio_form.html', 'review_tool_shell.html', 'sampling_view.html', 'chart_changes.html' })
$files += @('docs', 'launcher', 'tools' | ForEach-Object { Get-ChildItem -LiteralPath (Join-Path $root $_) -Recurse -File -ErrorAction SilentlyContinue })
$files = @($files | Where-Object { $_.FullName.Substring($root.Length + 1) -notmatch '^(docs\\work|tools\\installers)\\' -and $_.Name -notmatch '(\.csv|\.jpe?g|\.bmp|\.dcm|\.DBF|\.FPT|\.old|\.part|password.*\.txt|pgpass\.conf)$' -and $_.Name -notmatch '^待確認清單_' })
foreach ($need in '健保附件工具.exe', 'site_config.ps1', 'sampling_view.html', 'chart_changes.html', 'run_attachment_review.ps1', 'install_clinic.ps1', '安裝健保附件工具.cmd', 'review_tool_shell.html') {
    if (-not ($files | Where-Object { $_.FullName -eq (Join-Path $root $need) })) { throw "少了 $need，沒有做成安裝包。" }
}

if (-not (Test-Path -LiteralPath $Out)) { New-Item -ItemType Directory -Path $Out -Force | Out-Null }
$zipPath = Join-Path $Out "健保附件工具-本院-$((Get-Date).ToString('yyyyMMdd')).zip"
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
$zip = [IO.Compression.ZipFile]::Open($zipPath, [IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($f in $files) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $f.FullName, '健保附件工具/' + $f.FullName.Substring($root.Length + 1).Replace('\', '/')) }
    # Microsoft's VFP driver, when this PC downloaded it: the other PC then needs no internet for it.
    $vfp = Join-Path $root 'tools\installers\vfpoledb.exe'
    if ((Test-Path -LiteralPath $vfp) -and -not (Test-Path -LiteralPath (Join-Path $root 'tools\vfpoledb.exe'))) { [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $vfp, '健保附件工具/tools/vfpoledb.exe') }
    $w = New-Object IO.StreamWriter($zip.CreateEntry('健保附件工具/clinic_settings.json').Open(), (New-Object Text.UTF8Encoding($true))); $w.Write($json); $w.Close()
} finally { $zip.Dispose() }
Write-Host "已產生：$zipPath（$([Math]::Round((Get-Item -LiteralPath $zipPath).Length / 1MB, 1)) MB，$($files.Count) 個程式檔）"
if ($unresolved.Count) { Write-Host "注意：這些位置在這台電腦自己的硬碟，其他電腦用不到，沒有放進去：$($unresolved -join '、')" -ForegroundColor Yellow }
Write-Host '裡面有位置設定和 AI 設定，沒有密碼、API key 和病患資料。裡面有這間診所的主機名稱，不要給別間診所。'
Write-Host '到其他電腦：解壓縮到硬碟（例如 D:\），點兩下「安裝健保附件工具.cmd」。'
