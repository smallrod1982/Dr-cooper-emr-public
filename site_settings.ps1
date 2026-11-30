# site_settings.ps1
# The 「位置設定」 window (the launcher's header button, 2026-11-30): where this
# PC finds Cooper, the periapical database (Dimaxis DSN), the pano database and
# image folder (EzDent-i), and the camera folders. Everything is per PC, saved
# into attachment_settings.json "site" (site_config.ps1). 「自動」 = the program
# looks for it itself (Find-CooperRoot, EzDent-i's VTDBConfig.ini, ...).
# Passwords are not handled here: they go through the usual entry popup into
# Windows Credential Manager, never into this window or the settings file.
#
#   powershell -ExecutionPolicy Bypass -STA -File site_settings.ps1

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\ezdent_pano_sql.ps1"    # site_config, credmgr, credprompt, Connect-EzDentPanoDb
Add-Type -AssemblyName System.Windows.Forms
[Windows.Forms.Application]::EnableVisualStyles()

$font = New-Object Drawing.Font('Microsoft JhengHei UI', 10)
$ink = [Drawing.Color]::FromArgb(30, 41, 59); $muted = [Drawing.Color]::FromArgb(100, 116, 139)
$good = [Drawing.Color]::FromArgb(26, 127, 55); $bad = [Drawing.Color]::FromArgb(190, 40, 46)

# What attachment_settings.json says now ('auto' when it says nothing).
function Read-RawSite {
    $raw = @{}
    $path = "$PSScriptRoot\attachment_settings.json"
    if (Test-Path -LiteralPath $path) { try { $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ($s.site) { foreach ($p in $s.site.PSObject.Properties) { $raw[$p.Name] = $p.Value } } } catch {} }
    return $raw
}
$raw = Read-RawSite
$state = @{
    cooperRoot      = $(if ($raw.cooperRoot) { [string]$raw.cooperRoot } else { 'auto' })
    dimaxisDsn      = [string]$script:Site.DimaxisDsn
    ezdentHost      = $(if ($raw.ezdentHost) { [string]$raw.ezdentHost } else { 'auto' })
    ezdentFilesPath = $(if ($raw.ezdentFilesPath) { [string]$raw.ezdentFilesPath } else { 'auto' })
    cameraFolders   = [System.Collections.ArrayList]@($script:Site.CameraFolders)
    photoCachePath  = $(if ($raw.photoCachePath) { [string]$raw.photoCachePath } else { 'local' })
    perioFormsPath  = $(if ($raw.perioFormsPath) { [string]$raw.perioFormsPath } else { 'local' })
}
$script:dirty = $false

$f = New-Object Windows.Forms.Form
$f.Text = '位置設定'; $f.Font = $font; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ClientSize = New-Object Drawing.Size(700, 800); $f.BackColor = [Drawing.Color]::White; $f.TopMost = $true
try { $f.Icon = [Drawing.Icon]::ExtractAssociatedIcon("$PSScriptRoot\健保附件工具.exe") } catch {}
function Add-Label([string]$text, [int]$x, [int]$y, [int]$w = 660, [int]$h = 24, $color = $ink, [switch]$Bold) {
    $l = New-Object Windows.Forms.Label; $l.Text = $text; $l.Location = New-Object Drawing.Point($x, $y); $l.Size = New-Object Drawing.Size($w, $h); $l.ForeColor = $color; $l.AutoEllipsis = $true
    if ($Bold) { $l.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 11, [Drawing.FontStyle]::Bold) }
    $f.Controls.Add($l); return $l
}
function Add-Button([string]$text, [int]$x, [int]$y, [int]$w) {
    $b = New-Object Windows.Forms.Button; $b.Text = $text; $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 32)
    $f.Controls.Add($b); return $b
}
function Select-Folder([string]$Description) {
    $f.TopMost = $false
    try {
        $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = $Description; $dlg.ShowNewFolderButton = $false
        if ($dlg.ShowDialog($f) -ne 'OK') { return $null }
        return $dlg.SelectedPath.TrimEnd('\')
    } finally { $f.TopMost = $true }
}
function Set-Msg([string]$t, [bool]$ok = $true) { $msg.Text = $t; $msg.ForeColor = $(if ($ok) { $good } else { $bad }) }
function Invoke-Busy([scriptblock]$work) {
    $f.Cursor = [Windows.Forms.Cursors]::WaitCursor; $f.Enabled = $false; [Windows.Forms.Application]::DoEvents()
    try { & $work } catch { Set-Msg "失敗：$($_.Exception.Message)" $false } finally { $f.Enabled = $true; $f.Cursor = [Windows.Forms.Cursors]::Default }
}

$null = Add-Label '這台電腦自己的設定。「自動」＝程式自己找；找錯或找不到時再自己選。密碼不在這裡，會另外跳出 Windows 的輸入視窗。' 20 12 660 44 $muted

# ---- Cooper ----
$null = Add-Label 'Cooper 資料夾' 20 62 300 26 -Bold
$cooperVal = Add-Label '' 40 90 640 24
$cooperPick = Add-Button '選擇大概位置…' 40 118 150
$cooperAuto = Add-Button '自動' 200 118 80

# ---- Dimaxis ----
$null = Add-Label '根尖片資料庫（Dimaxis）' 20 168 300 26 -Bold
$null = Add-Label '資料來源' 40 200 80
$dsnBox = New-Object Windows.Forms.ComboBox; $dsnBox.DropDownStyle = 'DropDownList'; $dsnBox.Location = New-Object Drawing.Point(120, 197); $dsnBox.Size = New-Object Drawing.Size(330, 28); $f.Controls.Add($dsnBox)
$odbcBtn = Add-Button 'ODBC 設定…' 460 195 110
$dimTest = Add-Button '測試連線' 580 195 100

# ---- EzDent ----
$null = Add-Label '環口片資料庫（EzDent-i）' 20 248 300 26 -Bold
$null = Add-Label '資料庫主機' 40 280 96
$hostBox = New-Object Windows.Forms.TextBox; $hostBox.Location = New-Object Drawing.Point(140, 277); $hostBox.Size = New-Object Drawing.Size(200, 28); $f.Controls.Add($hostBox)
$hostAuto = Add-Button '自動' 350 275 70
$ezTest = Add-Button '測試連線' 580 275 100
$hostHint = Add-Label '' 140 308 540 22 $muted
$null = Add-Label '影像資料夾' 40 338 96
$filesVal = Add-Label '' 140 338 540 24
$filesPick = Add-Button '選 VATECH 資料夾…' 140 366 180
$filesAuto = Add-Button '自動' 330 366 70

# ---- camera folders ----
$null = Add-Label '口內照片資料夾（相機存照片的地方，可以好幾個）' 20 418 600 26 -Bold
$camList = New-Object Windows.Forms.ListBox; $camList.Location = New-Object Drawing.Point(40, 448); $camList.Size = New-Object Drawing.Size(520, 104); $camList.HorizontalScrollbar = $true; $f.Controls.Add($camList)
$camAdd = Add-Button '新增…' 570 448 110
$camDel = Add-Button '移除' 570 486 110

# ---- shared data (2026-11-30: settable here, no longer only in the settings file) ----
$null = Add-Label '多台電腦共用的資料（建議選 NAS 上的資料夾）' 20 566 660 26 -Bold
$null = Add-Label 'AI 辨識紀錄' 40 600 110
$cacheVal = Add-Label '' 150 600 330 24
$cachePick = Add-Button '選擇…' 490 596 80
$cacheLocal = Add-Button '只用這台' 576 596 104
$null = Add-Label '牙周填表資料' 40 640 110
$perioVal = Add-Label '' 150 640 330 24
$perioPick = Add-Button '選擇…' 490 636 80
$perioLocal = Add-Button '只用這台' 576 636 104

$msg = Add-Label '' 20 680 660 56
$evalBtn = Add-Button 'P3601C 考評表…' 20 750 170
$evalBtn.Add_Click({
    # No console window, the way the launcher starts these windows. (Not -WindowStyle Hidden:
    # that hides the first window the new process shows -- the form itself.)
    try {
        $psi = New-Object Diagnostics.ProcessStartInfo((Get-Process -Id $PID).Path, "-NoProfile -ExecutionPolicy Bypass -STA -File `"$PSScriptRoot\self_eval_settings.ps1`"")
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.WorkingDirectory = $PSScriptRoot
        [void][Diagnostics.Process]::Start($psi)
        # This window stays on top otherwise, and the new one opened behind it (seen in the how-to video, 2026-11-30).
        $f.TopMost = $false
    }
    catch { Set-Msg "打不開 P3601C 考評表視窗：$($_.Exception.Message)" $false }
})
$saveBtn = Add-Button '儲存' 470 750 100; $saveBtn.BackColor = [Drawing.Color]::FromArgb(43, 123, 185); $saveBtn.ForeColor = [Drawing.Color]::White; $saveBtn.FlatStyle = 'Flat'
$closeBtn = Add-Button '關閉' 580 750 100
$f.AcceptButton = $saveBtn; $f.CancelButton = $closeBtn

# 32-bit ODBC data sources (system and this user's): name -> driver.
function Get-Dsn32 {
    $out = [ordered]@{}
    foreach ($k in 'HKLM:\SOFTWARE\WOW6432Node\ODBC\ODBC.INI\ODBC Data Sources', 'HKCU:\Software\ODBC\ODBC.INI\ODBC Data Sources') {
        if (-not (Test-Path $k)) { continue }
        $p = Get-ItemProperty $k
        foreach ($n in $p.PSObject.Properties) { if ($n.Name -notlike 'PS*') { $out[$n.Name] = [string]$n.Value } }
    }
    return $out
}
function Update-DsnList {
    $keep = $state.dimaxisDsn    # clearing the list fires the selection event; keep the choice whatever it does
    $script:dsns = Get-Dsn32
    $dsnBox.Items.Clear()
    foreach ($n in $script:dsns.Keys) { [void]$dsnBox.Items.Add($n) }
    if ($keep -and -not $script:dsns.Contains($keep)) { [void]$dsnBox.Items.Add($keep) }
    $state.dimaxisDsn = $keep
    $i = $dsnBox.Items.IndexOf($keep); if ($i -ge 0) { $dsnBox.SelectedIndex = $i }
}

function Update-View {
    # Filling the boxes is not an edit (the host box's change event would turn "auto" into a fixed value).
    $was = $script:loading; $script:loading = $true
    try { Update-ViewInner } finally { $script:loading = $was }
}
function Update-ViewInner {
    if ($state.cooperRoot -eq 'auto') {
        $found = Find-CooperRoot
        $cooperVal.Text = $(if ($found.Path) { "自動：$($found.Path)（$($found.How)）" } else { "自動：$($found.Problem)" })
        $cooperVal.ForeColor = $(if ($found.Path) { $ink } else { $bad })
    } else {
        $ok = Test-CooperFolder $state.cooperRoot
        $cooperVal.Text = "$($state.cooperRoot)$(if (-not $ok) { '（連不到，或不是 Cooper 的資料夾）' })"; $cooperVal.ForeColor = $(if ($ok) { $ink } else { $bad })
    }
    if ($state.ezdentHost -eq 'auto') {
        $db = Find-EzDentDbConfig
        $hostBox.Text = $(if ($db) { $db.Host } else { '' }); $hostBox.ReadOnly = $false
        $hostHint.Text = $(if ($db) { '自動：從這台電腦 EzDent-i 的設定檔讀到' } else { '自動：這台電腦沒有安裝 EzDent-i，請自己填主機位址' })
    } else { $hostBox.Text = $state.ezdentHost; $hostHint.Text = '自己填的' }
    if ($state.ezdentFilesPath -eq 'auto') { $filesVal.Text = '自動（按「測試連線」看找到哪裡）'; $filesVal.ForeColor = $ink }
    else { $ok = $false; try { $ok = Test-Path -LiteralPath $state.ezdentFilesPath } catch {}; $filesVal.Text = "$($state.ezdentFilesPath)$(if (-not $ok) { '（連不到）' })"; $filesVal.ForeColor = $(if ($ok) { $ink } else { $bad }) }
    $camList.Items.Clear()
    foreach ($c in $state.cameraFolders) { $ok = $false; try { $ok = Test-Path -LiteralPath $c } catch {}; [void]$camList.Items.Add("$c$(if (-not $ok) { '　（連不到）' })") }
    foreach ($row in @(@($cacheVal, $state.photoCachePath, $true), @($perioVal, $state.perioFormsPath, $false))) {
        $lbl, $v, $isFile = $row
        if ($v -eq 'local') { $lbl.Text = '只用這台電腦（存在程式資料夾裡）'; $lbl.ForeColor = $ink; continue }
        $dir = $(if ($isFile) { Split-Path $v -Parent } else { $v }); $ok = $false; try { $ok = Test-Path -LiteralPath $dir } catch {}
        $lbl.Text = "$(if ($isFile) { $dir } else { $v })$(if (-not $ok) { '（連不到）' })"; $lbl.ForeColor = $(if ($ok) { $ink } else { $bad })
    }
}
$script:loading = $true

$cooperPick.Add_Click({
    $p = Select-Folder '請選 Cooper 資料大概在哪裡就好（例如連到 Server 的那個磁碟，像 Z:），裡面的 COOPER 資料夾程式會自己找。請從 Cooper 在這台電腦用的磁碟代號選。'
    if (-not $p) { return }
    Invoke-Busy {
        $hits = @(Resolve-CooperFolders $p)
        if ($hits.Count -eq 0) { Set-Msg "$p 底下找不到 Cooper 的資料夾（有 operate.DBF 和 e2_data 的那個）。" $false; return }
        if ($hits.Count -gt 1) { Set-Msg "$p 底下找到不只一個 Cooper 資料夾：$($hits -join '、')。請直接選正在用的那個。" $false; return }
        $state.cooperRoot = $hits[0]; $script:dirty = $true; Update-View
        Set-Msg "找到 Cooper 資料夾：$($hits[0])$(if ($hits[0] -like '\\*') { '。注意：這是網路路徑不是磁碟代號，Cooper 在這台電腦用磁碟代號的話請改從那個磁碟選。' })。按「儲存」生效。" ($hits[0] -notlike '\\*')
    }
})
$cooperAuto.Add_Click({ $state.cooperRoot = 'auto'; $script:dirty = $true; Invoke-Busy { Update-View }; Set-Msg '改回自動。按「儲存」生效。' })

$dsnBox.Add_SelectedIndexChanged({ if ($script:loading -or $dsnBox.SelectedIndex -lt 0) { return }; $state.dimaxisDsn = [string]$dsnBox.SelectedItem; $script:dirty = $true; Set-Msg "根尖片資料來源改成「$($state.dimaxisDsn)」（$($script:dsns[$state.dimaxisDsn])）。建議按「測試連線」。" })
$odbcBtn.Add_Click({
    try { Start-Process "$env:WINDIR\SysWOW64\odbcad32.exe" } catch { Set-Msg "打不開 ODBC 設定：$($_.Exception.Message)" $false; return }
    Set-Msg '已打開「ODBC 資料來源 (32 位元)」。在那裡新增或修改後，關掉它再回來這裡，清單會更新。'
})
# Back from the ODBC window: list the data sources again.
$f.Add_Activated({ if (-not $script:loading) { $script:loading = $true; try { Update-DsnList } finally { $script:loading = $false } } })
$dimTest.Add_Click({
    $dsn = $state.dimaxisDsn
    if (-not $dsn) { Set-Msg '請先選資料來源。' $false; return }
    $f.TopMost = $false
    try {
        Invoke-Busy {
            $cred = Get-OrPromptWindowsCredential -Target 'DimaxisSolidDB' -DefaultUsername 'dba'
            if (-not $cred) { Set-Msg '沒有輸入 Dimaxis 資料庫帳密。' $false; return }
            $c = New-Object System.Data.Odbc.OdbcConnection("DSN=$dsn;Uid=$($cred.Username);Pwd=$($cred.Password);"); $cred.Password = $null
            $c.ConnectionTimeout = 8
            try { $c.Open(); $c.Close(); Set-Msg "根尖片資料庫連得上（$dsn）。" } catch { Set-Msg "根尖片資料庫連不上（$dsn）：$($_.Exception.Message)" $false }
        }
    } finally { $f.TopMost = $true }
})

$hostBox.Add_TextChanged({ if ($script:loading) { return }; $state.ezdentHost = $hostBox.Text.Trim(); $script:dirty = $true; $hostHint.Text = '自己填的' })
$hostAuto.Add_Click({ $state.ezdentHost = 'auto'; $script:dirty = $true; Update-View; Set-Msg '資料庫主機改回自動。按「儲存」生效。' })
$filesPick.Add_Click({
    $p = Select-Folder '請選 EzDent-i 的 VATECH 資料夾（在資料庫主機上，例如：網路 → 主機名稱 → d → VATECH）。裡面的影像資料夾程式會自己找。'
    if (-not $p) { return }
    Invoke-Busy {
        $r = Resolve-EzDentFilesFolder $p
        if (-not $r) { Set-Msg "$p 底下找不到 EzDent-i 的影像資料夾（Common\FM\FMData\Files）。請確認選的是 VATECH 資料夾。" $false; return }
        $state.ezdentFilesPath = $r; $script:dirty = $true; Update-View; Set-Msg "找到影像資料夾：$r。按「儲存」生效。"
    }
})
$filesAuto.Add_Click({ $state.ezdentFilesPath = 'auto'; $script:dirty = $true; Update-View; Set-Msg '影像資料夾改回自動。按「儲存」生效。' })
$ezTest.Add_Click({
    $h = $hostBox.Text.Trim()
    if (-not $h) { Set-Msg '請先填資料庫主機。' $false; return }
    $f.TopMost = $false
    try {
        Invoke-Busy {
            $script:EzDentDbHost = $h
            $lines = @()
            try {
                $c = Connect-EzDentPanoDb
                $n = Invoke-EzDentPanoQuery -Conn $c -Sql "SELECT count(*) AS n FROM e2_img WHERE img_modality = 'Panorama'"
                if ($c -is [System.Data.Odbc.OdbcConnection]) { $c.Close() }
                $lines += "資料庫連得上（環口片 $($n.n) 筆）。"; $dbOk = $true
            } catch { $lines += "資料庫連不上：$($_.Exception.Message)"; $dbOk = $false }
            $files = if ($state.ezdentFilesPath -ne 'auto') { [pscustomobject]@{ Path = $state.ezdentFilesPath; How = '自己選的' } } else { Find-EzDentFilesRoot $h }
            $fOk = $false; if ($files.Path) { try { $fOk = Test-Path -LiteralPath $files.Path } catch {} }
            $lines += $(if ($fOk) { "影像資料夾：$($files.Path)（$($files.How)）。" } elseif ($files.Path) { "影像資料夾連不到：$($files.Path)" } else { "影像資料夾：$($files.Problem)" })
            if ($state.ezdentFilesPath -eq 'auto' -and $fOk) { $filesVal.Text = "自動：$($files.Path)" }
            Set-Msg ($lines -join "`n") ($dbOk -and $fOk)
        }
    } finally { $f.TopMost = $true }
})

$camAdd.Add_Click({
    $p = Select-Folder '請選相機存口內照片的資料夾（例如：網路 → NAS → camera → 1F camera）。'
    if (-not $p) { return }
    if ($state.cameraFolders -contains $p) { Set-Msg '這個資料夾已經在清單裡。' $false; return }
    $jpg = @(Get-ChildItem -LiteralPath $p -Filter *.jpg -File -ErrorAction SilentlyContinue | Select-Object -First 1).Count
    [void]$state.cameraFolders.Add($p); $script:dirty = $true; Update-View
    Set-Msg "已加入 $p$(if (-not $jpg) { '（裡面目前沒有 JPG 照片，請確認是相機存照片的資料夾）' })。按「儲存」生效。" ([bool]$jpg)
})
$camDel.Add_Click({
    $i = $camList.SelectedIndex
    if ($i -lt 0) { Set-Msg '請先在清單裡點一個要移除的資料夾。' $false; return }
    $state.cameraFolders.RemoveAt($i); $script:dirty = $true; Update-View; Set-Msg '已移除。按「儲存」生效。'
})

# The AI reading record is one file (photo_cache.json) inside the folder chosen; the perio data is the folder itself.
$cachePick.Add_Click({
    $p = Select-Folder '選放 AI 辨識紀錄的資料夾（建議選各台電腦都連得到的 NAS 資料夾：一張照片只辨識、付費一次）。裡面會有一個 photo_cache.json。'
    if (-not $p) { return }
    $state.photoCachePath = Join-Path $p 'photo_cache.json'; $script:dirty = $true; Update-View
    Set-Msg "AI 辨識紀錄改放在 $p。原本的紀錄不會自動搬過去（之後新照片會重新辨識）；要沿用的話，先把舊的 photo_cache.json 複製過去。按「儲存」生效。"
})
$cacheLocal.Add_Click({ $state.photoCachePath = 'local'; $script:dirty = $true; Update-View; Set-Msg 'AI 辨識紀錄改成只存在這台電腦。按「儲存」生效。' })
$perioPick.Add_Click({
    $p = Select-Folder '選放牙周填表資料的資料夾（建議選各台電腦都連得到的 NAS 資料夾：換一台電腦也能接著填）。'
    if (-not $p) { return }
    $state.perioFormsPath = $p; $script:dirty = $true; Update-View
    Set-Msg "牙周填表資料改放在 $p。原本填的資料不會自動搬過去；要沿用的話，先把舊資料夾裡的檔案複製過去。按「儲存」生效。"
})
$perioLocal.Add_Click({ $state.perioFormsPath = 'local'; $script:dirty = $true; Update-View; Set-Msg '牙周填表資料改成只存在這台電腦。按「儲存」生效。' })

$saveBtn.Add_Click({
    if ($state.cameraFolders.Count -eq 0) { Set-Msg '至少要有一個照片資料夾。' $false; return }
    Set-SiteSetting -Name cooperRoot -Value $state.cooperRoot
    Set-SiteSetting -Name dimaxisDsn -Value $state.dimaxisDsn
    Set-SiteSetting -Name ezdentHost -Value $(if ($state.ezdentHost) { $state.ezdentHost } else { 'auto' })
    Set-SiteSetting -Name ezdentFilesPath -Value $state.ezdentFilesPath
    Set-SiteSetting -Name cameraFolders -Value ([string[]]@($state.cameraFolders))
    Set-SiteSetting -Name photoCachePath -Value $state.photoCachePath
    Set-SiteSetting -Name perioFormsPath -Value $state.perioFormsPath
    $script:dirty = $false
    Set-Msg '已儲存。關閉這個視窗後會自動重新檢查這台電腦。'
})
$f.Add_FormClosing({
    param($s, $e)
    if ($script:dirty -and [Windows.Forms.MessageBox]::Show($f, '有修改還沒儲存，要直接關閉嗎？', '位置設定', 'YesNo', 'Question') -ne 'Yes') { $e.Cancel = $true }
})

Update-DsnList
Update-View
# Auto mode shows the host it found; typing in the box turns it into a setting of its own.
$script:loading = $false
$script:dirty = $false
[void]$f.ShowDialog()
