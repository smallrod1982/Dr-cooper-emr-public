# self_eval_settings.ps1
# The 「P3601C 考評表」 window (2026-11-30; opened from 位置設定): choose a
# doctor from Cooper's own doctor list and give that doctor's 自我考評表 page
# images. They are copied into that doctor's folder (self_eval.ps1), and from
# then on every P3601C visit of that doctor gets them attached in the review
# run. Nothing here writes to Cooper.
#
#   powershell -ExecutionPolicy Bypass -STA -File self_eval_settings.ps1

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\self_eval.ps1"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic
[Windows.Forms.Application]::EnableVisualStyles()

$font = New-Object Drawing.Font('Microsoft JhengHei UI', 10)
$ink = [Drawing.Color]::FromArgb(30, 41, 59); $muted = [Drawing.Color]::FromArgb(100, 116, 139)
$good = [Drawing.Color]::FromArgb(26, 127, 55); $bad = [Drawing.Color]::FromArgb(190, 40, 46)

$f = New-Object Windows.Forms.Form
$f.Text = 'P3601C 醫師自我考評表'; $f.Font = $font; $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ClientSize = New-Object Drawing.Size(640, 588); $f.BackColor = [Drawing.Color]::White; $f.TopMost = $true
try { $f.Icon = [Drawing.Icon]::ExtractAssociatedIcon("$PSScriptRoot\健保附件工具.exe") } catch {}
function Add-Label([string]$text, [int]$x, [int]$y, [int]$w = 600, [int]$h = 24, $color = $ink, [switch]$Bold) {
    $l = New-Object Windows.Forms.Label; $l.Text = $text; $l.Location = New-Object Drawing.Point($x, $y); $l.Size = New-Object Drawing.Size($w, $h); $l.ForeColor = $color; $l.AutoEllipsis = $true
    if ($Bold) { $l.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 11, [Drawing.FontStyle]::Bold) }
    $f.Controls.Add($l); return $l
}
function Add-Button([string]$text, [int]$x, [int]$y, [int]$w) {
    $b = New-Object Windows.Forms.Button; $b.Text = $text; $b.Location = New-Object Drawing.Point($x, $y); $b.Size = New-Object Drawing.Size($w, 32)
    $f.Controls.Add($b); return $b
}
function Set-Msg([string]$t, [bool]$ok = $true) { $msg.Text = $t; $msg.ForeColor = $(if ($ok) { $good } else { $bad }) }

$null = Add-Label '申報 P3601C 時，程式會自動附上「看診醫師」的自我考評表。在這裡選醫師、上傳那位醫師的考評表圖片（每一頁一張 JPG）。' 20 12 600 44 $muted
$null = Add-Label '存放的資料夾' 20 62 120 24 -Bold
$folderVal = Add-Label '' 20 90 600 24
$folderBtn = Add-Button '更改資料夾…' 20 118 130
$openBtn = Add-Button '打開資料夾' 160 118 120

$null = Add-Label '醫師（Cooper 的醫師名單）' 20 168 300 24 -Bold
$list = New-Object Windows.Forms.ListBox; $list.Location = New-Object Drawing.Point(20, 196); $list.Size = New-Object Drawing.Size(400, 240); $f.Controls.Add($list)
$upBtn = Add-Button '上傳考評表圖片…' 432 196 188
$viewBtn = Add-Button '打開這位醫師的資料夾' 432 236 188
$clearBtn = Add-Button '清除這位醫師的考評表' 432 276 188
$null = Add-Label '上傳的圖片依選取的檔名順序編號（01、02…），附到 Cooper 時也照這個順序。只接受 JPG。' 432 318 190 110 $muted

# On by default (the clinic, 2026-12-02): the pages are this doctor's own, picked here on purpose.
$autoBox = New-Object Windows.Forms.CheckBox; $autoBox.Text = '找片時自動附上，不用逐張確認（有錯可以在審核頁面按「撤回」）'
$autoBox.Location = New-Object Drawing.Point(20, 446); $autoBox.Size = New-Object Drawing.Size(600, 26); $f.Controls.Add($autoBox)
try { $autoBox.Checked = Get-SelfEvalAutoUpload } catch { $autoBox.Checked = $true }
$autoBox.Add_CheckedChanged({
    try { Set-SelfEvalAutoUpload $autoBox.Checked; Set-Msg $(if ($autoBox.Checked) { '已設定：之後找片時，P3601C 的考評表會自動附上。' } else { '已設定：之後 P3601C 的考評表要在審核頁面逐張確認後才上傳。' }) }
    catch { Set-Msg "沒有儲存：$($_.Exception.Message)" $false }
})

$msg = Add-Label '' 20 480 600 56
$closeBtn = Add-Button '關閉' 520 540 100
$f.CancelButton = $closeBtn

$script:doctors = @()
function Update-View {
    $p = $script:Site.SelfEvalPath
    $folderVal.Text = $p + $(if ($script:Site.SelfEvalFallback) { '（連不到共用資料夾，暫時用這台電腦的）' } else { '' })
    $folderVal.ForeColor = $(if ($script:Site.SelfEvalFallback) { $bad } else { $ink })
    $sel = $list.SelectedIndex
    $list.Items.Clear()
    foreach ($d in $script:doctors) {
        $n = @(Get-SelfEvalFiles $d).Count
        [void]$list.Items.Add("$d　　$(if ($n) { "$n 張" } else { '（還沒有考評表）' })")
    }
    if ($sel -ge 0 -and $sel -lt $list.Items.Count) { $list.SelectedIndex = $sel }
}
function Get-SelDoctor { if ($list.SelectedIndex -lt 0) { Set-Msg '請先在左邊點一位醫師。' $false; return $null }; return $script:doctors[$list.SelectedIndex] }

$folderBtn.Add_Click({
    $f.TopMost = $false
    try {
        $dlg = New-Object Windows.Forms.FolderBrowserDialog; $dlg.Description = '選放考評表的資料夾（建議選各台電腦都連得到的共用資料夾）。每位醫師會在裡面有一個自己名字的資料夾。'
        if ($dlg.ShowDialog($f) -ne 'OK') { return }
        $p = $dlg.SelectedPath.TrimEnd('\')
    } finally { $f.TopMost = $true }
    Set-SiteSetting -Name selfEvalPath -Value $p
    $global:SiteEvalReachable = $null; $script:Site = Get-SiteConfig
    Update-View; Set-Msg "考評表改放在 $p。原本資料夾裡的考評表不會自動搬過來，需要的話請重新上傳。"
})
$openBtn.Add_Click({ $p = $script:Site.SelfEvalPath; if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }; Start-Process explorer.exe $p })
$viewBtn.Add_Click({ $d = Get-SelDoctor; if (-not $d) { return }; $p = Get-SelfEvalFolder $d; if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }; Start-Process explorer.exe $p })
$upBtn.Add_Click({
    $d = Get-SelDoctor; if (-not $d) { return }
    $f.TopMost = $false
    try {
        $dlg = New-Object Windows.Forms.OpenFileDialog; $dlg.Title = "選「$d」醫師的自我考評表圖片（可以一次選多張）"
        $dlg.Filter = 'JPG 圖片 (*.jpg;*.jpeg)|*.jpg;*.jpeg'; $dlg.Multiselect = $true
        if ($dlg.ShowDialog($f) -ne 'OK') { return }
        # By the numbers in the names ("-5" before "-10"), not as text.
        $picked = @($dlg.FileNames | Sort-Object { Get-NaturalKey ([IO.Path]::GetFileName($_)) })
        $dir = Get-SelfEvalFolder $d
        $old = @(Get-SelfEvalFiles $d)
        if ($old.Count) {
            $a = [Windows.Forms.MessageBox]::Show($f, "「$d」已經有 $($old.Count) 張考評表。`n`n按「是」：換成這次選的 $($picked.Count) 張（舊的移到資源回收筒）`n按「否」：加在原本的後面", 'P3601C 考評表', 'YesNoCancel', 'Question')
            if ($a -eq 'Cancel') { return }
            if ($a -eq 'Yes') { foreach ($o in $old) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($o.FullName, 'OnlyErrorDialogs', 'SendToRecycleBin') }; $old = @() }
        }
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $n = $old.Count
        foreach ($src in $picked) {
            $n++
            $leaf = [IO.Path]::GetFileNameWithoutExtension($src) -replace '[^\w\-]', ''
            if (-not $leaf) { $leaf = 'page' }
            if ($leaf.Length -gt 24) { $leaf = $leaf.Substring(0, 24) }    # Cooper's 檔名 field holds 100 bytes
            Copy-Item -LiteralPath $src -Destination (Join-Path $dir ('{0:D2}_{1}.jpg' -f $n, $leaf))
        }
        Update-View
        Set-Msg "已存好「$d」的考評表，共 $n 張。之後這位醫師申報 P3601C 的就診，找片時會自動列出來附上。"
    } catch { Set-Msg "沒有完成：$($_.Exception.Message)" $false } finally { $f.TopMost = $true }
})
$clearBtn.Add_Click({
    $d = Get-SelDoctor; if (-not $d) { return }
    $old = @(Get-SelfEvalFiles $d)
    if (-not $old.Count) { Set-Msg "「$d」還沒有考評表。" $false; return }
    if ([Windows.Forms.MessageBox]::Show($f, "把「$d」的 $($old.Count) 張考評表移到資源回收筒？（已經附進 Cooper 的不受影響）", 'P3601C 考評表', 'YesNo', 'Question') -ne 'Yes') { return }
    foreach ($o in $old) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($o.FullName, 'OnlyErrorDialogs', 'SendToRecycleBin') }
    Update-View; Set-Msg "已清除「$d」的考評表（在資源回收筒可以找回）。"
})

try {
    Assert-CooperReachable
    $script:doctors = @((Get-SelfEvalDoctors).Keys)
    Update-View
    Set-Msg $(if ($script:doctors.Count) { "Cooper 的醫師名單有 $($script:doctors.Count) 位。點一位醫師，再按「上傳考評表圖片」。" } else { 'Cooper 的醫師名單是空的。' }) ([bool]$script:doctors.Count)
} catch { Update-View; Set-Msg "讀不到 Cooper 的醫師名單：$($_.Exception.Message)" $false }
$f.Add_Shown({ $f.Activate(); $f.BringToFront() })
[void]$f.ShowDialog()
