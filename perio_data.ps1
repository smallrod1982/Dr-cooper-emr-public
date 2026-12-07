# perio_data.ps1
# The data side of the perio form page (perio_server.ps1 + perio_form.html):
# which patients are in a 牙周病統合治療 course, and where each course's chart
# is kept.
#
# A course is one patient's 91021C -> 91022C -> 91023C. Cooper has no course
# id, so visits are grouped here: a new course starts at each 91021C, or when
# the gap since the previous perio visit is longer than $PerioCourseGapDays.
# A course is named after its first visit: "<chart no>_<ROC date>".
#
# Stored per course under $Site.PerioFormsPath (the NAS by default):
#   <chart no>\<course>.json               what the dentist typed (perio_form.html's state)
#   <chart no>\<course>_perio_chart.jpg    the finished 牙周病檢查紀錄表
#   <chart no>\<course>_plaque_record.jpg  the finished 牙菌斑控制紀錄表
# The JSON keeps no name or ID number (those are read from Cooper each time);
# the two sheet images do, because the official sheets carry them.
# The JSON also says when the sheets were last made (finishedAt) and what the
# chart said then (finishedSummary); a save after that means the images are
# out of date until the chart is sent again (「批次送出給助理審核」 on the patient list).
#
# Read-only towards Cooper. Dot-source after site_config.ps1, dbflib.ps1 and fastdbf.ps1.

$PerioCodes = @('91021C', '91022C', '91023C')
$PerioCourseGapDays = 180

function ConvertFrom-PerioRocDate([string]$roc) {
    $roc = $roc.Trim()
    if ($roc -notmatch '^\d{7}$') { return $null }
    return [datetime]::ParseExact(('{0:D4}{1}' -f ([int]$roc.Substring(0, 3) + 1911), $roc.Substring(3, 4)), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
}

# Doctor code -> display name. Cooper keeps extra codes per doctor for other
# rooms/shifts ("王醫師-3"); they are the same person, so the suffix is dropped.
function Get-PerioDoctorNames {
    $names = @{}
    foreach ($r in (Read-Dbf (Join-Path $script:Site.CooperRoot 'DOCTOR.DBF'))) {
        $code = ([string]$r.醫師代號).Trim()
        if ($code) { $names[$code] = (([string]$r.醫師姓名).Trim() -replace '-\d+$', '') }
    }
    return $names
}

# Every course with a perio visit in the last $SinceDays days (today included:
# the chart is often filled in during the visit itself). Visits are read from
# further back ($GroupDays) so a course whose first visit is older than
# $SinceDays keeps the same name (and so its saved chart).
function Get-PerioCourses {
    param([int]$SinceDays = 240, [int]$GroupDays = 450)
    $today = (Get-Date).Date
    $rocFrom = ConvertTo-RocDateString $today.AddDays(-[Math]::Max($SinceDays, $GroupDays))
    $rocTo = ConvertTo-RocDateString $today
    $root = $script:Site.CooperRoot
    $visits = @{}
    $keys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '醫師代號'), '就診日期', $rocFrom, $rocTo, $null, $null)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        [void]$keys.Add($k)
        $visits[$k] = [pscustomobject]@{ Pid = $r[0].Trim(); VisitNo = [int]$r[1]; RocDate = $r[2].Trim(); Doctor = $r[3].Trim(); Codes = New-Object System.Collections.ArrayList }
    }
    if ($keys.Count -eq 0) { return @() }
    foreach ($o in [FastDbf]::Scan((Join-Path $root 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $c = $o[2].Trim()
        if ($c -in $PerioCodes) { $v = $visits["$($o[0].Trim())|$([int]$o[1])"]; if ($v -and -not $v.Codes.Contains($c)) { [void]$v.Codes.Add($c) } }
    }
    $perioVisits = @($visits.Values | Where-Object { $_.Codes.Count -gt 0 })
    if ($perioVisits.Count -eq 0) { return @() }

    $pids = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($v in $perioVisits) { [void]$pids.Add($v.Pid) }
    $people = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $root 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '性別', '出生日期', '身份證號'), $null, $null, $null, [string[]]@('病歷編號'), $pids)) {
        $people[$r[0].Trim()] = [pscustomobject]@{ Name = ($r[1] -replace '\s', ''); Sex = $r[2].Trim(); Birth = $r[3].Trim(); IdNo = $r[4].Trim().ToUpper() }
    }
    $doctors = Get-PerioDoctorNames

    $courses = New-Object System.Collections.ArrayList
    foreach ($g in ($perioVisits | Group-Object Pid)) {
        $list = @($g.Group | Sort-Object RocDate, VisitNo)
        $cur = $null; $last = $null
        foreach ($v in $list) {
            $d = ConvertFrom-PerioRocDate $v.RocDate
            $startNew = (-not $cur) -or ($v.Codes -contains '91021C' -and @($cur.Visits | Where-Object { $_.Codes -contains '91021C' }).Count -gt 0) -or (($d - $last).TotalDays -gt $PerioCourseGapDays)
            if ($startNew) {
                $p = $people[$v.Pid]
                $age = $null
                $bd = $(if ($p) { ConvertFrom-PerioRocDate $p.Birth } else { $null })
                if ($bd) { $age = $d.Year - $bd.Year; if ($d.DayOfYear -lt $bd.DayOfYear) { $age-- } }
                $cur = [pscustomobject]@{
                    Key = "$($v.Pid)_$($v.RocDate)"; Pid = $v.Pid; StartRoc = $v.RocDate
                    Name = $(if ($p) { $p.Name } else { '' }); Sex = $(if ($p) { $p.Sex } else { '' }); Age = $age; IdNo = $(if ($p) { $p.IdNo } else { '' })
                    DoctorCode = $v.Doctor; Doctor = [string]$doctors[$v.Doctor]
                    Visits = New-Object System.Collections.ArrayList
                }
                [void]$courses.Add($cur)
            }
            [void]$cur.Visits.Add($v)
            $last = $d
        }
    }
    $rocSince = ConvertTo-RocDateString $today.AddDays(-$SinceDays)
    return @($courses | Where-Object { $_.Visits[$_.Visits.Count - 1].RocDate -ge $rocSince })
}

# A course for a patient whose perio code is not in Cooper yet: the chart is
# often begun during the first visit, before the treatment is entered. Named
# after today, which is what the course will be called once 91021C is in.
function New-PerioManualCourse([string]$PatientId) {
    if ($PatientId -notmatch '^\d{9}$') { return $null }
    $set = [System.Collections.Generic.HashSet[string]]::new(); [void]$set.Add($PatientId)
    $r = @([FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名', '性別', '出生日期', '身份證號', '主治醫師'), $null, $null, $null, [string[]]@('病歷編號'), $set))
    if ($r.Count -eq 0) { return $null }
    $r = $r[0]
    $today = (Get-Date).Date
    $age = $null; $bd = ConvertFrom-PerioRocDate $r[3]
    if ($bd) { $age = $today.Year - $bd.Year; if ($today.DayOfYear -lt $bd.DayOfYear) { $age-- } }
    $doctors = Get-PerioDoctorNames
    $roc = ConvertTo-RocDateString $today
    return [pscustomobject]@{
        Key = "${PatientId}_$roc"; Pid = $PatientId; StartRoc = $roc
        Name = ($r[1] -replace '\s', ''); Sex = $r[2].Trim(); Age = $age; IdNo = $r[4].Trim().ToUpper()
        DoctorCode = $r[5].Trim(); Doctor = [string]$doctors[$r[5].Trim()]
        Visits = New-Object System.Collections.ArrayList
    }
}

function Get-PerioCourseFolder([string]$PatientId) {
    if ($PatientId -notmatch '^\d{1,12}$') { throw '病歷編號格式不正確' }
    return Join-Path $script:Site.PerioFormsPath $PatientId
}
function Test-PerioCourseKey([string]$Key) { return ($Key -match '^\d{1,12}_\d{7}$') }
function Get-PerioRecordPath([string]$Key) { if (-not (Test-PerioCourseKey $Key)) { throw '療程代號格式不正確' }; Join-Path (Get-PerioCourseFolder ($Key -split '_')[0]) "$Key.json" }
function Get-PerioSheetPath([string]$Key, [string]$Type) { if (-not (Test-PerioCourseKey $Key)) { throw '療程代號格式不正確' }; Join-Path (Get-PerioCourseFolder ($Key -split '_')[0]) "${Key}_$Type.jpg" }

function Read-PerioRecord([string]$Key) {
    $p = Get-PerioRecordPath $Key
    if (-not [IO.File]::Exists($p)) { return $null }
    return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
}
# Written to a temporary file first, so a PC that drops off the network halfway
# never leaves half a chart behind.
function Write-PerioFileAtomic([string]$Path, [byte[]]$Bytes) {
    $dir = Split-Path $Path -Parent
    if (-not [IO.Directory]::Exists($dir)) { [void][IO.Directory]::CreateDirectory($dir) }
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    [IO.File]::WriteAllBytes($tmp, $Bytes)
    # [NullString]: a plain $null would reach .NET as "" (an invalid backup path).
    if ([IO.File]::Exists($Path)) { [IO.File]::Replace($tmp, $Path, [NullString]::Value) } else { [IO.File]::Move($tmp, $Path) }
}

# The finished sheets a visit can be claimed with, for doc_photo_match.ps1:
# the course this visit belongs to, if its sheets were finished. Returns
# @{ perio_chart = path; plaque_record = path; Info = <record json object> } or $null.
function Get-PerioFinishedSheets([string]$PatientId, [string]$VisitRoc) {
    $dir = $null; try { $dir = Get-PerioCourseFolder $PatientId } catch { return $null }
    if (-not [IO.Directory]::Exists($dir)) { return $null }
    $visitDay = ConvertFrom-PerioRocDate $VisitRoc
    # The course that started on or before this visit, most recent first.
    $best = $null
    foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
        $key = [IO.Path]::GetFileNameWithoutExtension($f)
        if (-not (Test-PerioCourseKey $key)) { continue }
        $start = ConvertFrom-PerioRocDate ($key -split '_')[1]
        # A course can run past $PerioCourseGapDays in total (the gap rule is between visits).
        if (-not $start -or $start -gt $visitDay -or ($visitDay - $start).TotalDays -gt 365) { continue }
        if (-not $best -or $start -gt $best.Start) { $best = [pscustomobject]@{ Key = $key; Start = $start; Path = $f } }
    }
    if (-not $best) { return $null }
    $rec = $null; try { $rec = [IO.File]::ReadAllText($best.Path, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { return $null }
    if (-not $rec.finishedAt) { return $null }
    # What the images show is the chart as it was at finishedAt.
    $summary = $(if ($rec.finishedSummary) { $rec.finishedSummary } else { $rec.summary })
    $out = @{ Info = $rec; Key = $best.Key; Summary = $summary; Stale = ([string]$rec.savedAt -gt [string]$rec.finishedAt) }
    foreach ($t in 'perio_chart', 'plaque_record') { $p = Get-PerioSheetPath $best.Key $t; if ([IO.File]::Exists($p)) { $out[$t] = $p } }
    return $out
}

# Chart numbers whose sheets were finished in the last $Days days, so the
# attachment run can look at their visits even when those fall outside the
# dates it was asked to process (stage-3 charts are often finished a week or
# two after the 91023C visit).
function Get-PerioRecentlyFinished([int]$Days = 60) {
    $root = $script:Site.PerioFormsPath
    if (-not [IO.Directory]::Exists($root)) { return @() }
    $since = (Get-Date).AddDays(-$Days).ToString('yyyy-MM-ddTHH:mm:ss')
    $out = New-Object System.Collections.ArrayList
    foreach ($dir in [IO.Directory]::GetDirectories($root)) {
        foreach ($f in [IO.Directory]::GetFiles($dir, '*.json')) {
            if ([IO.File]::GetLastWriteTime($f) -lt (Get-Date).AddDays(-$Days)) { continue }
            try { $rec = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
            if ($rec.finishedAt -and [string]$rec.finishedAt -ge $since) { [void]$out.Add([IO.Path]::GetFileName($dir)); break }
        }
    }
    return $out.ToArray()
}
