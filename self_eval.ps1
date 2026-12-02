# self_eval.ps1
# P3601C（特定疾病病人牙科就醫安全）的醫師自我考評表 (2026-11-30).
#
# The clinic's rule, in the user's words: 「只要有申報（P3601C），需要上傳醫師
# 的自我考評表」 -- every P3601C visit gets the claiming doctor's own form, all
# its pages (about a dozen images). What Cooper shows is the same habit: of 144
# P3601C visits 115/09/01-11/29, 134 carry 14-17 images, the same ~13 files per
# doctor reused visit after visit, filed under 牙位 FM.
# (The 115 plan text itself asks for the form once a year per doctor, kept with
# the chart and sent when audited -- the clinic attaches it every time; this
# follows the clinic.)
#
# Where the forms are: site_config.ps1 selfEvalPath, one sub-folder per doctor
# named after the doctor as Cooper's DOCTOR.DBF has it (the "-2"/"-3" extra
# codes Cooper keeps for one doctor's other rooms count as the same doctor).
# The 「P3601C 考評表」 window (self_eval_settings.ps1) puts them there.
#
# Find-SelfEvalAttachments: the forms to attach for P3601C visits in a date
# range, as review items (run_attachment_review.ps1 treats them like the record
# sheets, kind 'doc' under code P3601C), plus a note for each visit whose doctor
# has no forms yet.

. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"
. "$PSScriptRoot\site_config.ps1"

$script:SelfEvalCode = 'P3601C'

# Attached without a person confirming each page (the clinic, 2026-12-02:
# 「這個是固定流程不需要審核，不然每次都要審核14張圖片很麻煩」). Whose form
# it is comes from Cooper's own doctor code and the pages were put in that
# doctor's folder on purpose, so there is nothing to compare by eye. On unless
# attachment_settings.json says { "autoUploadSelfEval": false } (the checkbox
# in the 「P3601C 考評表」 window). Separate from "autoUpload" (films and
# photos), which stays off by default. Practice mode writes nothing either way.
function Get-SelfEvalAutoUpload {
    $path = "$PSScriptRoot\attachment_settings.json"
    if (-not (Test-Path -LiteralPath $path)) { return $true }
    try { $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json; if ($s.PSObject.Properties['autoUploadSelfEval']) { return [bool]$s.autoUploadSelfEval } } catch {}
    return $true
}
function Set-SelfEvalAutoUpload([bool]$On) {
    $path = "$PSScriptRoot\attachment_settings.json"
    $s = New-Object psobject
    if (Test-Path -LiteralPath $path) { $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json }
    if ($s.PSObject.Properties['autoUploadSelfEval']) { $s.autoUploadSelfEval = $On } else { $s | Add-Member -NotePropertyName autoUploadSelfEval -NotePropertyValue $On }
    [IO.File]::WriteAllText($path, ($s | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
}

# Doctor name -> codes (Cooper keeps extra codes per doctor, "王醫師-3").
function Get-SelfEvalDoctors {
    $byName = [ordered]@{}
    foreach ($r in (Read-Dbf (Join-Path $script:Site.CooperRoot 'DOCTOR.DBF'))) {
        $code = ([string]$r.醫師代號).Trim(); $name = (([string]$r.醫師姓名).Trim() -replace '-\d+$', '')
        if (-not $code -or -not $name) { continue }
        if (-not $byName.Contains($name)) { $byName[$name] = New-Object System.Collections.ArrayList }
        [void]$byName[$name].Add($code)
    }
    return $byName
}
function Get-SelfEvalFolder([string]$Doctor) { return Join-Path $script:Site.SelfEvalPath ($Doctor -replace '[\\/:*?"<>|]', '_') }
# The form's pages, in file-name order (name them 01.jpg, 02.jpg ... to set the order).
function Get-SelfEvalFiles([string]$Doctor) {
    $dir = Get-SelfEvalFolder $Doctor
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    return @(Get-ChildItem -LiteralPath $dir -File | Where-Object { $_.Extension -match '^\.(jpg|jpeg)$' } | Sort-Object Name)
}

function Find-SelfEvalAttachments {
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate)
    $found = New-Object System.Collections.ArrayList; $missing = New-Object System.Collections.ArrayList
    $empty = [pscustomobject]@{ Matches = @(); Missing = @() }
    $root = $script:Site.CooperRoot
    # Never today's visits (Cooper's upload list for today is made tomorrow).
    $today = (Get-Date).Date
    if ($EndDate.Date -ge $today) { $EndDate = $today.AddDays(-1) }
    if ($EndDate -lt $StartDate) { return $empty }
    $visits = @{}
    $keys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($v in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), '就診日期', (ConvertTo-RocDateString $StartDate), (ConvertTo-RocDateString $EndDate), $null, $null)) {
        $k = "$($v[0].Trim())|$([int]$v[1])"; [void]$keys.Add($k)
        $visits[$k] = [pscustomobject]@{ Pid = $v[0].Trim(); VisitNo = [int]$v[1]; Roc = $v[2].Trim(); DocCode = $v[3].Trim() }
    }
    if ($keys.Count -eq 0) { return $empty }
    $hit = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($o in [FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        if ($o[2].Trim() -eq $script:SelfEvalCode) { [void]$hit.Add("$($o[0].Trim())|$([int]$o[1])") }
    }
    Write-Host "申報 $($script:SelfEvalCode) 的就診：$($hit.Count) 筆"
    if ($hit.Count -eq 0) { return $empty }

    $doctorOf = @{}
    foreach ($e in (Get-SelfEvalDoctors).GetEnumerator()) { foreach ($c in $e.Value) { $doctorOf[$c] = $e.Key } }
    $attached = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $hit)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $attached.ContainsKey($k)) { $attached[$k] = [System.Collections.Generic.HashSet[string]]::new() }
        [void]$attached[$k].Add($r[2].Trim().ToUpper())
    }
    $nameOf = @{}
    $pids = [System.Collections.Generic.HashSet[string]]::new([string[]]@($hit | ForEach-Object { ($_ -split '\|')[0] }))
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) { $nameOf[$r[0].Trim()] = ($r[1] -replace '\s', '') }
    if ($script:Site.SelfEvalFallback) { Write-Warning "連不到共用的考評表資料夾，這次改用這台電腦的 $($script:Site.SelfEvalPath)。" }

    $filesOf = @{}; $done = 0
    foreach ($k in ($hit | Sort-Object { $visits[$_].Roc }, { $_ })) {
        $v = $visits[$k]
        $doctor = $doctorOf[$v.DocCode]
        $name = $(if ($nameOf[$v.Pid]) { $nameOf[$v.Pid] } else { $v.Pid })
        $day = [datetime]::ParseExact(('{0}{1}' -f ([int]$v.Roc.Substring(0, 3) + 1911), $v.Roc.Substring(3)), 'yyyyMMdd', $null)
        $display = $day.ToString('yyyy/MM/dd')
        $baseId = '{0}_{1}_{2:D3}_e' -f $v.Pid, $v.Roc, $v.VisitNo
        if (-not $doctor) {
            [void]$missing.Add([pscustomobject]@{ Id = $baseId; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; Note = "Cooper 的醫師名單裡找不到這次看診醫師（代號 $($v.DocCode)），不知道要附誰的自我考評表。" })
            continue
        }
        if (-not $filesOf.ContainsKey($doctor)) { $filesOf[$doctor] = @(Get-SelfEvalFiles $doctor) }
        $files = $filesOf[$doctor]
        if ($files.Count -eq 0) {
            [void]$missing.Add([pscustomobject]@{ Id = $baseId; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; Note = "還沒有「$doctor」醫師的自我考評表：請在啟動視窗按「位置設定」→「P3601C 考評表」，選這位醫師、上傳考評表的圖片。" })
            continue
        }
        $have = $attached[$k]
        # Already attached by hand (other file names): as many images as the form has pages, or more.
        if ($have -and $have.Count -ge $files.Count) { $done++; continue }
        $i = 0
        foreach ($f in $files) {
            $i++
            if ($have -and $have.Contains($f.Name.ToUpper())) { continue }
            [void]$found.Add([pscustomobject]@{
                Id = "$baseId$i"; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; DocType = 'self_eval'
                Via = "「$doctor」醫師的自我考評表（第 $i／$($files.Count) 張）"
                Confidence = 'high'; Source = $f.FullName; PhotoPath = $f.FullName
                Status = "P3601C 申報：附上看診醫師的自我考評表"
                IdentityVerified = $true
            })
        }
    }
    Write-Host ("自我考評表：要附 {0} 張；已經附過的就診 {1} 筆；還缺考評表的 {2} 筆" -f $found.Count, $done, $missing.Count)
    return [pscustomobject]@{ Matches = $found.ToArray(); Missing = $missing.ToArray() }
}
