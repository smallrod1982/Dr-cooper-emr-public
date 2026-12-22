# make_list.ps1
# The 「逐日寫入上傳清單」 window (the launcher's button, 2026-12-22, the clinic: 「希望可以在附件
# 工具產生上傳清單 一天一個清單」; asked for by button, not by itself on opening): the days of
# the last 30 that have visits to claim but no upload list in Cooper yet, all ticked; they
# are written oldest first up to yesterday, one list per day. How a list is worked out:
# cooper_list_make.ps1. What is checked before and after it is written, and backed up:
# cooper_list_write.ps1. A day that was cut short last time is taken out first and made again.
#
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -STA -File make_list.ps1 [-Practice]
#
# -Practice (the launcher's 練習模式): everything is done, on a copy of the three
# tables under xray_staging\list_practice_run; Cooper is not touched.

param([switch]$Practice)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
[Windows.Forms.Application]::EnableVisualStyles()
try {
    . "$PSScriptRoot\site_config.ps1"
    Assert-CooperReachable
    . "$PSScriptRoot\dbflib.ps1"
    . "$PSScriptRoot\fastdbf.ps1"
    . "$PSScriptRoot\cooper_db_attach.ps1"
    . "$PSScriptRoot\cooper_list_make.ps1"
    . "$PSScriptRoot\cooper_list_write.ps1"
} catch {
    [void][Windows.Forms.MessageBox]::Show($_.Exception.Message, '逐日寫入上傳清單', 'OK', 'Warning'); exit 1
}

function New-PracticeCopy {
    $dst = Join-Path $PSScriptRoot 'xray_staging\list_practice_run'
    New-Item -ItemType Directory -Path $dst -Force | Out-Null
    foreach ($x in (Get-ChildItem -LiteralPath $script:Site.CooperDataRoot -File | Where-Object { $_.Name -match '^(e_rc1[012]\.(dbf|cdx|fpt)|cooper_xemr\.(dbc|dct|dcx))$' })) {
        $in = [IO.File]::Open($x.FullName, 'Open', 'Read', 'ReadWrite'); try { $out = [IO.File]::Create((Join-Path $dst $x.Name)); try { $in.CopyTo($out, 4MB) } finally { $out.Close() } } finally { $in.Close() }
    }
    return $dst
}
$ink = [Drawing.Color]::FromArgb(30, 41, 59); $muted = [Drawing.Color]::FromArgb(100, 116, 139)
$good = [Drawing.Color]::FromArgb(26, 127, 55); $bad = [Drawing.Color]::FromArgb(190, 40, 46)
$f = New-Object Windows.Forms.Form
$f.Text = "逐日寫入上傳清單$(if ($Practice) { '（練習模式：不會寫入 Cooper）' })"; $f.Font = New-Object Drawing.Font('Microsoft JhengHei UI', 10); $f.StartPosition = 'CenterScreen'
$f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.ClientSize = New-Object Drawing.Size(560, 480); $f.BackColor = [Drawing.Color]::White
try { $f.Icon = [Drawing.Icon]::ExtractAssociatedIcon("$PSScriptRoot\健保附件工具.exe") } catch {}
$top = New-Object Windows.Forms.Label; $top.Location = New-Object Drawing.Point(20, 14); $top.Size = New-Object Drawing.Size(520, 44); $top.ForeColor = $muted
$top.Text = '這些日子 Cooper 還沒有上傳清單，會從最早的一天寫到昨天，一天一份。寫入後才補的病歷不會進清單，請先確認醫師都寫完了。'
$list = New-Object Windows.Forms.CheckedListBox; $list.Location = New-Object Drawing.Point(20, 62); $list.Size = New-Object Drawing.Size(520, 230); $list.CheckOnClick = $true; $list.ForeColor = $ink; $list.IntegralHeight = $false
$go = New-Object Windows.Forms.Button; $go.Text = '逐日寫入'; $go.Location = New-Object Drawing.Point(20, 304); $go.Size = New-Object Drawing.Size(180, 38)
$close = New-Object Windows.Forms.Button; $close.Text = '關閉'; $close.Location = New-Object Drawing.Point(440, 304); $close.Size = New-Object Drawing.Size(100, 38); $close.Add_Click({ $f.Close() })
$msg = New-Object Windows.Forms.TextBox; $msg.Multiline = $true; $msg.ReadOnly = $true; $msg.ScrollBars = 'Vertical'; $msg.BorderStyle = 'None'; $msg.BackColor = [Drawing.Color]::White; $msg.TabStop = $false
$msg.Location = New-Object Drawing.Point(22, 356); $msg.Size = New-Object Drawing.Size(516, 110)
$f.Controls.AddRange(@($top, $list, $go, $close, $msg))
function Set-Msg([string]$Text, $Color = $ink) { $msg.ForeColor = $Color; $msg.Text = $Text; $msg.SelectionStart = $msg.TextLength; $msg.ScrollToCaret(); [Windows.Forms.Application]::DoEvents() }

$script:days = @(); $script:busy = $false
$week = '日一二三四五六'
function Update-Days {
    $script:days = @(Get-CooperListMissingDays -From (Get-Date).Date.AddDays(-30) -To (Get-Date).Date)
    $list.Items.Clear()
    foreach ($d in $script:days) { [void]$list.Items.Add("$($d.Date.ToString('yyyy/MM/dd'))（$($week[[int]$d.Date.DayOfWeek])）　$($d.Visits) 筆就診", $true) }
    $go.Enabled = $script:days.Count -gt 0
}
$go.Add_Click({
    $pick = @($list.CheckedIndices | ForEach-Object { $script:days[$_] })
    if (-not $pick.Count) { Set-Msg '沒有勾選任何一天。' $bad; return }
    $script:busy = $true; $go.Enabled = $false; $close.Enabled = $false; $list.Enabled = $false; $f.Cursor = [Windows.Forms.Cursors]::WaitCursor
    $done = @(); $failed = $false; $copy = ''
    try {
        if ($Practice) { Set-Msg '正在準備練習用的複本…'; $copy = New-PracticeCopy }
        $i = 0
        foreach ($d in $pick) {
            $i++; $name = $d.Date.ToString('yyyy/MM/dd')
            Set-Msg ((@($done) + "正在寫入 $name（$i／$($pick.Count)）…$(if ($i -eq 1) { '第一天會先備份、比對，要等久一點。' })") -join "`r`n")
            try {
                $plan = Get-CooperListPlan -Date $d.Date
                $r = New-CooperUploadList -Plan $plan -WriteRoot $(if ($Practice) { $copy } else { $script:Site.CooperDataRoot })
                $done += "$name：完成，$($r.Count) 筆就診，讀回核對相同。"
            } catch {
                # Another PC wrote this day a moment ago: that is as good as done.
                if (-not $Practice -and (Get-ListDayState $d.Roc $script:Site.CooperDataRoot).Batches) { $done += "$name：別台電腦剛剛寫好了。"; continue }
                $done += "$name：沒有寫入。$($_.Exception.Message)"; $failed = $true; if ($_.Exception.Message -match '比對沒有通過|退回時|退乾淨|正在產生上傳清單') { break } }
        }
        if (-not $failed) { $done += $(if ($Practice) { '練習完成，Cooper 沒有任何變動。' } else { '在 Cooper 的上傳畫面按「重新讀取」或重開就看得到。' }) }
    } catch { $done += "失敗：$($_.Exception.Message)"; $failed = $true }
    finally {
        if ($copy) { try { Remove-Item -LiteralPath $copy -Recurse -Force } catch {} }
        try { if (-not $Practice) { Update-Days } else { $go.Enabled = $true } } catch { $done += "清單沒有更新：$($_.Exception.Message)" }
        $script:busy = $false; $list.Enabled = $true; $close.Enabled = $true; $f.Cursor = [Windows.Forms.Cursors]::Default
        Set-Msg ($done -join "`r`n") $(if ($failed) { $bad } else { $good })
    }
})
$f.Add_FormClosing({ if ($script:busy) { $_.Cancel = $true } })
$f.Add_Shown({
    Set-Msg '讀取中…' $muted; $go.Enabled = $false
    try { if (-not $Practice) { [void](Repair-CooperListLeftover) }; Update-Days; Set-Msg $(if ($script:days.Count) { '' } else { '最近 30 天的上傳清單都產生了。' }) $good } catch { Set-Msg "讀取失敗：$($_.Exception.Message)" $bad }
})
[void]$f.ShowDialog()