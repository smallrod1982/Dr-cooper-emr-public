# ray_pano_export.ps1
# Panoramic films from RAY's SMARTDent (Cooper's RayBridge button), straight
# from its own database and image files -- RAY does not need to be open.
# Used by idixel_export.ps1, which merges them with the films in Morita's
# i-Dixel: the clinic that uses both takes panoramics on two machines, and most
# of them are here. Only panoramics: RAY has practically no periapicals.
#
# Seen on the PC that holds the database (2026-12-24, SMARTDent V3, PostgreSQL 10):
#   - Database "aprojecttest" (RAY's own name for it) on localhost.
#     patient -> study (patientindex) -> series (studyindex; modalitycode 1 = CT,
#     2 = PX panoramic, 4 = IO, 5 = OT) -> instance (seriesid; path = the whole
#     file name on this PC's disk, written with forward slashes).
#   - patient.patientid is Cooper's 9-digit 病歷編號, and is compared EXACTLY:
#     20 panoramics sit under one-digit numbers (not real patients), which would
#     meet another patient's number if leading zeros were ignored.
#   - Of all 2,810 panoramics (2024-2026), 2,780 have a Cooper visit of that
#     patient on the study date, and 2,788 the same birth date as in Cooper.
#   - No panoramic shares a study with a CT; all but 9 are protocol STANDARD.
#   - The digits in the folder name are a time without leading zeros, not a
#     date to go by; study.studydate is the date the film was taken.
#
# Connecting: psql.exe, PostgreSQL's own client, which reads the password itself
# from this Windows user's %APPDATA%\postgresql\pgpass.conf. This script never
# reads the password. The session is read-only and only SELECTs are sent. The
# database accepts no other PC (pg_hba.conf). Another PC reads a list the RAY PC
# writes every few minutes instead (2026-12-25; ray_index.txt, made and shared by
# the RapidCT viewer's setup_ray_share.ps1) and opens the image files from a
# read-only share: site.rayIndexPath and site.rayImagePath. Without those two,
# or when they cannot be reached, the callers say so on every visit that needed
# a panoramic. A film has the same number either way (study number + film
# number, both in its path), so it gets the same file name on every PC and is
# not attached twice.

. "$PSScriptRoot\dicomlib.ps1"
. "$PSScriptRoot\site_config.ps1"

$script:RayDatabase = 'aprojecttest'
$script:RayUser = 'postgres'
$script:RayPsqlPath = @(@("$env:ProgramW6432\PostgreSQL", "$env:ProgramFiles\PostgreSQL", "${env:ProgramFiles(x86)}\PostgreSQL", 'C:\PostgreSQL') |
    Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique |
    ForEach-Object { Get-ChildItem -LiteralPath $_ -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending } |
    ForEach-Object { Join-Path $_.FullName 'bin\psql.exe' } | Where-Object { Test-Path -LiteralPath $_ }) | Select-Object -First 1

# ---- the list another PC reads ----
#   RAPIDCT-RAY-INDEX|1|<written yyyyMMddHHmmss>|<number of C lines>|<number of F lines>
#   C|... a CT, not used here
#   F|病歷編號|id|pano or intra|yyyy-MM-dd HH:mm|<study>\<series>\PX_<film>.dcm|note|1 = two patients share the number
#   END
# A list that is cut short or has one line of another form is not used at all:
# a film missing from it would read as "never taken".
$script:RayList = @{ Stamp = ''; Checked = [datetime]::MinValue; Written = [datetime]::MinValue; Films = @{}; Count = 0; Newest = '' }
# On the PC that has the database itself the list is not needed, even if the settings were copied there.
function Test-RayUseList {
    $dir = [string]$script:Site.RayIndexPath
    if (-not $dir) { return $false }
    return -not ($script:RayPsqlPath -and $dir -match '^\\\\([^\\]+)\\' -and $Matches[1] -in $env:COMPUTERNAME, 'localhost', '127.0.0.1')
}
# A PC that is switched off would hold up opening its share for a long time: 2.5 seconds at most.
function Test-RayShareHost([string]$Path) {
    if ($Path -notmatch '^\\\\([^\\]+)\\') { return $true }
    $tcp = New-Object Net.Sockets.TcpClient
    try { $a = $tcp.BeginConnect($Matches[1], 445, $null, $null); if (-not $a.AsyncWaitHandle.WaitOne(2500)) { return $false }; $tcp.EndConnect($a); return $true } catch { return $false } finally { $tcp.Close() }
}
function Update-RayList {
    $l = $script:RayList
    if ($l.Stamp -and ((Get-Date) - $l.Checked).TotalSeconds -lt 20) { return }
    $l.Checked = [datetime]::MinValue
    $dir = [string]$script:Site.RayIndexPath; $file = Join-Path $dir 'ray_index.txt'
    if (-not (Test-RayShareHost $dir)) { throw '連不到存放 RAY 的電腦，可能沒開機' }
    $text = $null; $stamp = ''
    foreach ($try in 1, 2) {    # the list may be being replaced at this very moment
        try {
            $i = New-Object IO.FileInfo($file); if (-not $i.Exists) { throw 'missing' }
            $stamp = "$file|$($i.Length)|$($i.LastWriteTimeUtc.Ticks)"
            if ($stamp -eq $l.Stamp) { $l.Checked = Get-Date; return }
            $fs = New-Object IO.FileStream($file, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]'ReadWrite, Delete')
            try { $text = (New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)).ReadToEnd() } finally { $fs.Dispose() }
            break
        } catch { $text = $null; if ($try -eq 1) { Start-Sleep -Milliseconds 300 } }
    }
    if ($null -eq $text) { throw "打不開 RAY 的清單（$dir）。請確認 RAY 那台電腦已經設定分享，這台電腦也登入過它" }
    $bad = 'RAY 的清單不完整或格式不對，沒有使用'
    $lines = $text.TrimEnd("`n").Split("`n"); $written = [datetime]::MinValue
    if ($lines[0] -notmatch '^RAPIDCT-RAY-INDEX\|1\|(\d{14})\|(\d{1,7})\|(\d{1,7})$' -or $lines[-1] -cne 'END' -or $lines.Count -ne [int]$Matches[2] + [int]$Matches[3] + 2) { throw $bad }
    $nCt = [int]$Matches[2]; $nFilm = [int]$Matches[3]
    if (-not [datetime]::TryParseExact($Matches[1], 'yyyyMMddHHmmss', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$written)) { throw $bad }
    $films = @{}; $ct = 0; $all = 0; $count = 0; $newest = ''; $newestAt = ''
    for ($n = 1; $n -lt $lines.Count - 1; $n++) {
        if ($lines[$n].StartsWith('C|')) { $ct++; continue }
        if ($lines[$n] -cnotmatch '^F\|(\d{9})\|\d{1,9}\|(pano|intra)\|(\d{4})-(\d\d)-(\d\d) (\d\d):(\d\d)\|((\d{1,12})\\[A-Za-z0-9_]{1,40}\\(?:PX|IO)_(\d{1,9})\.dcm)?\|[^|]*\|([01])$') { throw $bad }
        $m = $Matches; $all++
        if ($m[2] -ne 'pano') { continue }
        $count++; $ymd = $m[3] + $m[4] + $m[5]
        if (-not $films.ContainsKey($m[1])) { $films[$m[1]] = New-Object System.Collections.ArrayList }
        [void]$films[$m[1]].Add([pscustomobject]@{ Date = $ymd; Time = $m[6] + $m[7] + '00'; Id = $(if ($m[8]) { '{0}{1:D2}' -f $m[9], ([int]$m[10] % 100) } else { '' }); Path = [string]$m[8]; Mixed = $m[11] -eq '1' })
        if ($m[8] -and "$ymd$($m[6])$($m[7])" -gt $newestAt) { $newestAt = "$ymd$($m[6])$($m[7])"; $newest = $m[8] }
    }
    if ($ct -ne $nCt -or $all -ne $nFilm) { throw $bad }
    $script:RayList = @{ Stamp = $stamp; Checked = (Get-Date); Written = $written; Films = $films; Count = $count; Newest = $newest }
}
# What to say when the list has not been renewed for a while ('' = it is current).
function Get-RayListWarning {
    if (-not (Test-RayUseList) -or -not $script:RayList.Stamp) { return '' }
    $w = $script:RayList.Written; $age = ((Get-Date) - $w).TotalMinutes
    if ($age -gt 30) { return "RAY 的清單停在 $($w.ToString('MM/dd HH:mm'))，之後拍的環口片還查不到（RAY 那台電腦要開機並登入）" }
    if ($age -lt -10) { return 'RAY 那台電腦的時鐘跟這台差很多，看不出 RAY 的清單是不是最新的' }
    return ''
}
function Get-RayListFile([string]$Relative) { return ([string]$script:Site.RayImagePath).TrimEnd('\') + '\' + $Relative }
# Can RAY be searched from this PC? Throws the reason when not.
function Test-RaySource {
    if (-not (Test-RayUseList)) { [void]@(Invoke-RayQuery -Sql 'SELECT 1 AS ok'); return }
    Update-RayList
    if (-not $script:Site.RayImagePath -or -not [IO.Directory]::Exists($script:Site.RayImagePath)) { throw "打不開 RAY 的影像資料夾（$($script:Site.RayImagePath)）" }
}

# Runs one SELECT; one object per row, all values strings. The SQL is a
# command-line argument, so it must not contain double quotes.
function Invoke-RayQuery {
    param([Parameter(Mandatory)][string]$Sql)
    if ($Sql -notmatch '^\s*SELECT\b' -or $Sql.Contains('"')) { throw 'Invoke-RayQuery 只執行 SELECT，而且不能有雙引號。' }
    if (-not $script:RayPsqlPath) { throw '這台電腦沒有 RAY 的資料庫，RAY 的環口片只能在存放 RAY 資料庫的那台電腦上查' }
    $keep = @{}; foreach ($n in 'PGOPTIONS', 'PGCONNECT_TIMEOUT', 'PGCLIENTENCODING') { $keep[$n] = [Environment]::GetEnvironmentVariable($n) }
    try {
        $env:PGOPTIONS = '-c default_transaction_read_only=on'; $env:PGCONNECT_TIMEOUT = '10'; $env:PGCLIENTENCODING = 'UTF8'
        # -w: never ask for a password.
        $lines = @(& $script:RayPsqlPath -w -X -q -v ON_ERROR_STOP=1 -h localhost -p 5432 -U $script:RayUser -d $script:RayDatabase -A -F '|' -P footer=off -c $Sql)
        if ($LASTEXITCODE -ne 0) { throw "連不上 RAY 的資料庫，或查詢失敗，psql 結束代碼 $LASTEXITCODE" }
    } finally { foreach ($n in $keep.Keys) { [Environment]::SetEnvironmentVariable($n, $keep[$n]) } }
    if ($lines.Count -lt 2) { return }
    $lines | ConvertFrom-Csv -Delimiter '|'
}

$script:RayPanoFrom = @"
FROM instance i
JOIN series s ON s.seriesid = i.seriesid
JOIN study st ON st.studyindex = s.studyindex
JOIN patient p ON p.patientindex = st.patientindex
WHERE s.modalitycode = 2 AND i.path IS NOT NULL AND st.studydate IS NOT NULL
  AND NOT COALESCE(i.isdelete, false) AND NOT COALESCE(s.isdelete, false)
  AND NOT COALESCE(st.isdelete, false) AND NOT COALESCE(p.isdelete, false)
"@

# The panoramic films of one patient: Kind, Date (yyyyMMdd), Time, Id (digits,
# one per film), Source (the file), From ('R'), Odd -- the same rows
# Get-IDixelFilms makes.
function Get-RayPanoFilms {
    param([Parameter(Mandatory)][string]$PatientID, [string]$DateYmd)
    $id = $PatientID.Trim()
    # Goes into the SQL text, so digits only.
    if ($id -notmatch '^[0-9]{1,16}$') { throw '病歷編號格式不正確（只接受數字）。' }
    if ($DateYmd -and $DateYmd -notmatch '^[0-9]{8}$') { throw '日期格式不正確（要 yyyyMMdd）。' }
    if ($id.Length -ne 9) { return }    # RAY's real patients all have 9 digits
    if (Test-RayUseList) {
        Update-RayList
        if (-not $script:RayList.Films.ContainsKey($id)) { return }
        $mine = @($script:RayList.Films[$id])
        if (@($mine | Where-Object { $_.Mixed }).Count) { throw 'RAY 裡這個病歷編號有不只一位病患（生日不同），無法確定片子是誰的' }
        foreach ($r in $mine) {
            if ($DateYmd -and $r.Date -ne $DateYmd) { continue }
            if (-not $r.Path) { throw 'RAY 有一張環口片的檔案位置不認得' }
            [pscustomobject]@{ Kind = 'PAN'; Date = $r.Date; Time = $r.Time; Id = $r.Id; Source = (Get-RayListFile $r.Path); From = 'R'; Odd = $false }
        }
        return
    }
    $day = $(if ($DateYmd) { "AND to_char(st.studydate, 'YYYYMMDD') = '$DateYmd'" } else { '' })
    $rows = @(Invoke-RayQuery -Sql "SELECT i.path AS path, st.studyindex AS study, COALESCE(i.instancenumber, 0) AS num, to_char(st.studydate, 'YYYYMMDD') AS d, to_char(st.studydate, 'HH24MISS') AS t, to_char(p.patientbirth, 'YYYYMMDD') AS birth $script:RayPanoFrom AND p.patientid = '$id' $day")
    # One number registered for two people: which film is whose cannot be told.
    if (@($rows | ForEach-Object { $_.birth } | Select-Object -Unique).Count -gt 1) { throw 'RAY 裡這個病歷編號有不只一位病患（生日不同），無法確定片子是誰的' }
    foreach ($r in $rows) {
        [pscustomobject]@{
            Kind = 'PAN'; Date = [string]$r.d; Time = [string]$r.t
            Id = '{0}{1:D2}' -f $r.study, ([int]$r.num % 100)
            Source = ([string]$r.path).Replace('/', '\'); From = 'R'; Odd = $false
        }
    }
}

# For the environment check: how many panoramics, and whether the newest file is there.
function Get-RayStatus {
    if (Test-RayUseList) {
        Test-RaySource
        return [pscustomobject]@{ Count = $script:RayList.Count; FileFound = [bool](-not $script:RayList.Newest -or [IO.File]::Exists((Get-RayListFile $script:RayList.Newest))) }
    }
    $n = @(Invoke-RayQuery -Sql "SELECT count(*) AS n $script:RayPanoFrom")[0]
    $last = @(Invoke-RayQuery -Sql "SELECT i.path AS path $script:RayPanoFrom ORDER BY st.studydate DESC LIMIT 1")[0]
    return [pscustomobject]@{ Count = [int]$n.n; FileFound = [bool](-not $last -or [IO.File]::Exists(([string]$last.path).Replace('/', '\'))) }
}
