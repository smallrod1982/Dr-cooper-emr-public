# update_program.ps1
# The launcher's 「更新程式」 (2026-11-30): replaces this PC's program files with
# the newest version of the public repo -- no git, no password needed.
#
#   powershell -ExecutionPolicy Bypass -File update_program.ps1 [-CheckOnly] [-Yes]
#
# What it never touches: this PC's settings (attachment_settings.json), the
# database password file, the AI reading record, the review session, the perio
# forms, Cooper backups, X-ray copies -- none of them is in the repo, and the
# copy below skips them by name as well. Files that are only here (for
# example tools\ffmpeg.exe) are left as they are.
#
# Before anything changes, this PC's settings file is copied to
# update_backup\<time>\_settings\. Then the locations this PC was using from the
# old code's own defaults (camera folders, Dimaxis data source, the shared AI
# reading record, perio and P3601C folders) are written into
# attachment_settings.json, so the PC carries on exactly as it was set up: the
# public code has no clinic's values in it, and its own defaults (program
# folder, auto) are for new PCs only.
#
# The files it replaces are kept in update_backup\<time>\ (the newest 3).
# THIS IS THE idixel-ray VERSION (i-Dixel + RAY clinics, 2026-12-25). It only
# follows the branch of the same name. The main version replaces every program
# file and has no i-Dixel/RAY support, so a download without those two files is
# refused; clinics on main have their own updater, which only follows main.
#
# A git working copy (the developer's) is refused: that one is updated with git.

param(
    [switch]$CheckOnly,    # only say whether a newer version exists
    [switch]$Yes,          # no confirmation window
    [string]$Repo = 'smallrod1982/Dr-cooper-emr-public',
    [string]$Branch = 'idixel-ray'
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.IO.Compression.FileSystem
$root = $PSScriptRoot
$ua = @{ 'User-Agent' = 'dr-cooper-attachment-tool-updater' }

try {
    $git = @((Get-Command git -ErrorAction SilentlyContinue).Source, 'C:\Program Files\Git\cmd\git.exe') | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
    if ((Test-Path -LiteralPath (Join-Path $root '.git')) -and $git) {
        throw '這個資料夾是開發用的 git 資料夾，請用 git 更新，「更新程式」不會動它。'
    }

    # ---- 1. installed vs newest ----
    $verFile = Join-Path $root 'installed_version.json'
    $installed = $null
    if (Test-Path -LiteralPath $verFile) { try { $installed = [IO.File]::ReadAllText($verFile, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch {} }
    Write-Host '查詢最新版本…'
    $c = Invoke-RestMethod -Uri "https://api.github.com/repos/$Repo/commits/$Branch" -Headers $ua -TimeoutSec 30
    $sha = [string]$c.sha; $when = ([datetime]$c.commit.committer.date).ToLocalTime()
    $whenText = $when.ToString('yyyy/MM/dd HH:mm')
    if ($installed -and $installed.sha -eq $sha) { Write-Host "已經是最新版（$whenText）。"; return }
    Write-Host ("最新版本：{0}{1}" -f $whenText, $(if ($installed) { "（這台電腦目前是 $(([datetime]$installed.date).ToLocalTime().ToString('yyyy/MM/dd HH:mm'))）" } else { '' }))
    if ($CheckOnly) { Write-Host "##update-available $whenText"; return }    # read by the launcher on start (2026-12-02)
    if (-not $Yes) {
        $owner = New-Object Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false }
        $a = [Windows.Forms.MessageBox]::Show($owner, "要把健保附件工具更新到 $whenText 的版本嗎？`n`n只會換掉程式檔；這台電腦的設定、密碼、辨識紀錄、牙周表單和其他資料都不會動。換下來的舊檔會留一份備份。", '健保附件工具：更新程式', 'YesNo', 'Question')
        $owner.Dispose()
        if ($a -ne 'Yes') { Write-Host '已取消，沒有更新。'; return }
    }

    # ---- 2. keep the clinic values this PC got from the old code's defaults ----
    $settingsPath = Join-Path $root 'attachment_settings.json'
    $settings = New-Object psobject
    if (Test-Path -LiteralPath $settingsPath) { $settings = [IO.File]::ReadAllText($settingsPath, [Text.Encoding]::UTF8) | ConvertFrom-Json }
    if (-not $settings.PSObject.Properties['site']) { $settings | Add-Member -NotePropertyName site -NotePropertyValue (New-Object psobject) }
    # Every location the old code gave this PC by default is kept as this PC's own
    # setting (the clinic, 2026-11-30: 「將診所目前的版本設定備份…然後直接回覆原本設置」).
    # The new code's own defaults (program folder, auto) only apply to new PCs.
    $neutral = @{ cameraFolders = ''; dimaxisDsn = 'auto'; photoCachePath = 'local'; perioFormsPath = 'local'; selfEvalPath = 'local' }
    # A copy of this PC's settings as they were, next to the replaced program files.
    $backupRoot = Join-Path $root 'update_backup'
    $backup = Join-Path $backupRoot (Get-Date -Format 'yyyyMMdd_HHmmss')
    New-Item -ItemType Directory -Path (Join-Path $backup '_settings') -Force | Out-Null
    foreach ($n in 'attachment_settings.json', 'installed_version.json') { $f0 = Join-Path $root $n; if (Test-Path -LiteralPath $f0) { Copy-Item -LiteralPath $f0 -Destination (Join-Path $backup "_settings\$n") } }
    $oldDefaults = $null
    try {
        $text = [IO.File]::ReadAllText((Join-Path $root 'site_config.ps1'), [Text.Encoding]::UTF8)
        $m = [regex]::Match($text, '(?s)\$script:SiteDefaults\s*=\s*\[ordered\]@\{.*?\n\}')
        if ($m.Success) { $oldDefaults = & ([scriptblock]::Create($m.Value + '; $script:SiteDefaults')) }
    } catch { Write-Host "[提醒] 讀不到目前的預設位置（$($_.Exception.Message)），更新後請到「位置設定」確認。" }
    $kept = @()
    if ($oldDefaults) {
        foreach ($k in $neutral.Keys) {
            if ($settings.site.PSObject.Properties[$k]) { continue }
            $v = $oldDefaults[$k]
            $isNeutral = ($null -eq $v) -or (@($v).Count -eq 0) -or ([string]($v -join '') -eq $neutral[$k])
            if ($isNeutral) { continue }
            $settings.site | Add-Member -NotePropertyName $k -NotePropertyValue $v
            $kept += $k
        }
    }
    if ($kept.Count) {
        [IO.File]::WriteAllText($settingsPath, ($settings | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
        Write-Host "已把這台電腦原本用的位置記到設定檔（$($kept -join '、')），更新後照樣使用。"
    }

    # ---- 3. download and unpack ----
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('drcooper_update_' + $sha.Substring(0, 12))
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force }
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    $zip = Join-Path $tmp 'update.zip'
    Write-Host '下載中…'
    Invoke-WebRequest -Uri "https://codeload.github.com/$Repo/zip/$sha" -OutFile $zip -UseBasicParsing -Headers $ua -TimeoutSec 600
    [IO.Compression.ZipFile]::ExtractToDirectory($zip, (Join-Path $tmp 'x'))
    $src = @(Get-ChildItem -LiteralPath (Join-Path $tmp 'x') -Directory)[0].FullName
    foreach ($must in 'site_config.ps1', 'run_attachment_review.ps1', 'check_setup.ps1', '健保附件工具.exe') {
        if (-not (Test-Path -LiteralPath (Join-Path $src $must))) { throw "下載的檔案不完整（少了 $must），沒有更新。" }
    }

    # Never mix versions: main (Dimaxis, EzDent-i, Will-Master clinics) must not land here.
    foreach ($must in 'idixel_export.ps1', 'ray_pano_export.ps1') {
        if (-not (Test-Path -LiteralPath (Join-Path $src $must))) { throw "這不是 i-Dixel ＋ RAY 診所用的版本（少了 $must），沒有更新。" }
    }

    # ---- 4. replace the program files, keeping a copy of the old ones ----
    $never = 'attachment_settings.json', 'ezdent_password.txt', 'photo_cache.json', 'film_cache.json', 'review_session.json', 'installed_version.json', 'cooper_fingerprint.json', 'cooper_import_log.txt'
    $changed = 0; $exeChanged = $false
    foreach ($f in (Get-ChildItem -LiteralPath $src -Recurse -File)) {
        $rel = $f.FullName.Substring($src.Length + 1)
        if (($rel -in $never) -or (($rel -like '.git*') -and ($rel -ne '.gitignore'))) { continue }
        $dst = Join-Path $root $rel
        if (Test-Path -LiteralPath $dst) {
            if ((Get-FileHash -LiteralPath $dst).Hash -eq (Get-FileHash -LiteralPath $f.FullName).Hash) { continue }
            $bk = Join-Path $backup $rel; New-Item -ItemType Directory -Path (Split-Path $bk -Parent) -Force | Out-Null
            Copy-Item -LiteralPath $dst -Destination $bk -Force
        } else { New-Item -ItemType Directory -Path (Split-Path $dst -Parent) -Force | Out-Null }
        try { Copy-Item -LiteralPath $f.FullName -Destination $dst -Force }
        catch {
            # A running program (the launcher itself) cannot be overwritten, but it can be renamed.
            $old = "$dst.old"; if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force -ErrorAction SilentlyContinue }
            Rename-Item -LiteralPath $dst -NewName (Split-Path $old -Leaf)
            Copy-Item -LiteralPath $f.FullName -Destination $dst -Force
        }
        if ($rel -like '*.exe') { $exeChanged = $true }
        $changed++
    }
    # Old backups: the newest 3 stay.
    if (Test-Path -LiteralPath $backupRoot) { Get-ChildItem -LiteralPath $backupRoot -Directory | Sort-Object Name -Descending | Select-Object -Skip 3 | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue }
    [IO.File]::WriteAllText($verFile, ([ordered]@{ sha = $sha; date = $c.commit.committer.date; repo = $Repo; installedAt = (Get-Date).ToString('s') } | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "更新完成：$whenText 的版本（換了 $changed 個檔案$(if ($changed) { "，舊檔備份在 update_backup" })）。"
    if ($exeChanged) { Write-Host '##restart' }
} catch {
    Write-Host "執行中斷：更新沒有完成：$($_.Exception.Message)"
    exit 1
}
