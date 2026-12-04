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

# Page order by the numbers in the name, so "x-5" comes before "x-10" (a plain
# text sort puts "-10" first). Leading "NN_" added by the upload window ignored.
function Get-NaturalKey([string]$Name) {
    return [regex]::Replace(($Name -replace '^\d+_', ''), '\d+', { param($m) $m.Value.PadLeft(10, '0') })
}
# The page the doctor signed (the form's first page) -- shown for the folded
# pages on the review page (2026-12-04, the clinic: 「折疊的14張 只要顯示 醫師簽名的
# 那張就好」). The pages here were scanned as ...-5.jpg ... -18.jpg, -5 being the
# signed first page, but the upload window sorted them as text and numbered
# -10 as 01_, so that page is 10_...-5.jpg: take the lowest by the numbers.
# Names without a page number (after the "NN_"): the first page in folder order
# (the clinic, same day: 「如果沒有api key無法辨識哪一張 就預設為第一張」). Read from
# the names only; no AI.
function Get-SelfEvalCoverName($Files) {
    $Files = @($Files)
    if (-not $Files.Count) { return }
    if (@($Files | Where-Object { ($_.Name -replace '^\d+_', '') -notmatch '\d' }).Count) { return $Files[0].Name }
    return (@($Files | Sort-Object { Get-NaturalKey $_.Name }) | Select-Object -First 1).Name
}

function Find-SelfEvalAttachments {
    # LookbackDays (2026-12-02): also go back this many days before StartDate for
    # P3601C visits whose pages never went in -- a run made before Cooper's upload
    # list for that day existed could not attach them (the clinic: 「P3601C 有時候
    # 會沒有附上醫師的考評表」; 115/12/01 was found at 11:45, the list made 15:48).
    # Those earlier visits count only once they are in the upload list, and a
    # doctor without forms is reported for the requested days only.
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate, [int]$LookbackDays = 0)
    $found = New-Object System.Collections.ArrayList; $missing = New-Object System.Collections.ArrayList
    $empty = [pscustomobject]@{ Matches = @(); Missing = @() }
    $root = $script:Site.CooperRoot
    # Never today's visits (Cooper's upload list for today is made tomorrow).
    $today = (Get-Date).Date
    if ($EndDate.Date -ge $today) { $EndDate = $today.AddDays(-1) }
    if ($EndDate -lt $StartDate) { return $empty }
    $visits = @{}
    $keys = [System.Collections.Generic.HashSet[string]]::new()
    $scanFrom = $StartDate.Date.AddDays(-[Math]::Max(0, $LookbackDays))
    $rangeFrom = ConvertTo-RocDateString $StartDate
    foreach ($v in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), '就診日期', (ConvertTo-RocDateString $scanFrom), (ConvertTo-RocDateString $EndDate), $null, $null)) {
        $k = "$($v[0].Trim())|$([int]$v[1])"; [void]$keys.Add($k)
        $visits[$k] = [pscustomobject]@{ Pid = $v[0].Trim(); VisitNo = [int]$v[1]; Roc = $v[2].Trim(); DocCode = $v[3].Trim() }
    }
    if ($keys.Count -eq 0) { return $empty }
    $hit = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($o in [FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        if ($o[2].Trim() -eq $script:SelfEvalCode) { [void]$hit.Add("$($o[0].Trim())|$([int]$o[1])") }
    }
    if ($hit.Count -eq 0) { Write-Host "申報 $($script:SelfEvalCode) 的就診：0 筆"; return $empty }
    # Earlier days: only visits already in Cooper's upload list (E_rc11).
    $early = @($hit | Where-Object { $visits[$_].Roc -lt $rangeFrom })
    if ($early.Count) {
        $listed = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), [System.Collections.Generic.HashSet[string]]::new([string[]]$early))) { [void]$listed.Add("$($r[0].Trim())|$([int]$r[1])") }
        foreach ($k in $early) { if (-not $listed.Contains($k)) { [void]$hit.Remove($k) } }
    }
    if ($hit.Count -eq 0) { Write-Host "申報 $($script:SelfEvalCode) 的就診：0 筆"; return $empty }
    Write-Host "申報 $($script:SelfEvalCode) 的就診：$(@($hit | Where-Object { $visits[$_].Roc -ge $rangeFrom }).Count) 筆$(if ($LookbackDays -gt 0) { "（另外往前 $LookbackDays 天補查沒附到考評表的）" })"

    $doctorOf = @{}
    foreach ($e in (Get-SelfEvalDoctors).GetEnumerator()) { foreach ($c in $e.Value) { $doctorOf[$c] = $e.Key } }
    # What the visit already has: file names and file sizes. A page counts as
    # attached when a row has its name or its exact size -- the assistant's own
    # attachments are the same files under other names (checked 2026-12-02: of
    # 485 P3601C visits 115/01-12/01, every page of the 483 that have the form
    # matched by size, and none of the 2 without it). Counting attachments, as
    # before, also counted films and photos.
    # A doctor who replaces the form's pages: visits that already carry the
    # older pages match none of the new ones. Those older pages are the same
    # files reused visit after visit, so their sizes recur on several visits,
    # which a film or photo never does: a visit with that many recurring-size
    # images counts as done.
    $attached = @{}; $attachedSize = @{}; $sizeVisits = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名', 'FILE_SIZE'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $hit)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $attached.ContainsKey($k)) { $attached[$k] = [System.Collections.Generic.HashSet[string]]::new(); $attachedSize[$k] = [System.Collections.Generic.HashSet[long]]::new() }
        [void]$attached[$k].Add($r[2].Trim().ToUpper())
        $sz = 0L; if ([long]::TryParse("$($r[3])".Trim(), [ref]$sz) -and $attachedSize[$k].Add($sz)) { $sizeVisits[$sz] = 1 + [int]$sizeVisits[$sz] }
    }
    $nameOf = @{}
    $pids = [System.Collections.Generic.HashSet[string]]::new([string[]]@($hit | ForEach-Object { ($_ -split '\|')[0] }))
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) { $nameOf[$r[0].Trim()] = ($r[1] -replace '\s', '') }
    if ($script:Site.SelfEvalFallback) { Write-Warning "連不到共用的考評表資料夾，這次改用這台電腦的 $($script:Site.SelfEvalPath)。" }

    $filesOf = @{}; $done = 0; $late = 0; $older = 0
    foreach ($k in ($hit | Sort-Object { $visits[$_].Roc }, { $_ })) {
        $v = $visits[$k]
        $doctor = $doctorOf[$v.DocCode]
        $name = $(if ($nameOf[$v.Pid]) { $nameOf[$v.Pid] } else { $v.Pid })
        $day = [datetime]::ParseExact(('{0}{1}' -f ([int]$v.Roc.Substring(0, 3) + 1911), $v.Roc.Substring(3)), 'yyyyMMdd', $null)
        $display = $day.ToString('yyyy/MM/dd')
        $baseId = '{0}_{1}_{2:D3}_e' -f $v.Pid, $v.Roc, $v.VisitNo
        $isEarly = $v.Roc -lt $rangeFrom
        if (-not $doctor) {
            if ($isEarly) { continue }
            [void]$missing.Add([pscustomobject]@{ Id = $baseId; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; Note = "Cooper 的醫師名單裡找不到這次看診醫師（代號 $($v.DocCode)），不知道要附誰的自我考評表。" })
            continue
        }
        if (-not $filesOf.ContainsKey($doctor)) { $filesOf[$doctor] = @(Get-SelfEvalFiles $doctor) }
        $files = $filesOf[$doctor]
        if ($files.Count -eq 0) {
            if ($isEarly) { continue }
            [void]$missing.Add([pscustomobject]@{ Id = $baseId; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; Note = "還沒有「$doctor」醫師的自我考評表：請在啟動視窗按「位置設定」→「P3601C 考評表」，選這位醫師、上傳考評表的圖片。" })
            continue
        }
        $have = $attached[$k]; $haveSize = $attachedSize[$k]
        $todo = @($files | Where-Object { -not ($have -and ($have.Contains($_.Name.ToUpper()) -or $haveSize.Contains([long]$_.Length))) })
        if ($todo.Count -eq 0) { $done++; continue }
        if ($todo.Count -eq $files.Count -and $haveSize -and @($haveSize | Where-Object { [int]$sizeVisits[$_] -ge 3 }).Count -ge $files.Count - 1) { $done++; $older++; continue }
        if ($isEarly) { $late++ }
        $cover = Get-SelfEvalCoverName $files
        $i = 0
        foreach ($f in $files) {
            $i++
            if ($todo -notcontains $f) { continue }
            [void]$found.Add([pscustomobject]@{
                Id = "$baseId$i"; Name = $name; VisitDate = $display; Code = $script:SelfEvalCode; DocType = 'self_eval'
                Via = "「$doctor」醫師的自我考評表（第 $i／$($files.Count) 張$(if ($f.Name -eq $cover) { '，醫師簽名頁' })）"
                Confidence = 'high'; Source = $f.FullName; PhotoPath = $f.FullName
                Status = "P3601C 申報：附上看診醫師的自我考評表$(if ($isEarly) { '（補附：之前找片時這次就診還沒進 Cooper 上傳清單）' })"
                IdentityVerified = $true
            })
        }
    }
    Write-Host ("自我考評表：要附 {0} 張{3}；已經附過的就診 {1} 筆；還缺考評表的 {2} 筆" -f $found.Count, $done, $missing.Count, $(if ($late) { "（其中 $late 次是前幾天沒附到的）" } else { '' }))
    if ($older) { Write-Host "  其中 $older 次就診附的是考評表的舊版本（跟資料夾裡現在的圖不同），不重複附。" }
    return [pscustomobject]@{ Matches = $found.ToArray(); Missing = $missing.ToArray() }
}
