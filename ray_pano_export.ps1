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
# database accepts no other PC (pg_hba.conf), so on another PC there is no RAY
# to look in, and the callers say so on every visit that needed a panoramic.

. "$PSScriptRoot\dicomlib.ps1"
. "$PSScriptRoot\site_config.ps1"

$script:RayDatabase = 'aprojecttest'
$script:RayUser = 'postgres'
$script:RayPsqlPath = @(@("$env:ProgramW6432\PostgreSQL", "$env:ProgramFiles\PostgreSQL", "${env:ProgramFiles(x86)}\PostgreSQL", 'C:\PostgreSQL') |
    Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique |
    ForEach-Object { Get-ChildItem -LiteralPath $_ -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending } |
    ForEach-Object { Join-Path $_.FullName 'bin\psql.exe' } | Where-Object { Test-Path -LiteralPath $_ }) | Select-Object -First 1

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
    $n = @(Invoke-RayQuery -Sql "SELECT count(*) AS n $script:RayPanoFrom")[0]
    $last = @(Invoke-RayQuery -Sql "SELECT i.path AS path $script:RayPanoFrom ORDER BY st.studydate DESC LIMIT 1")[0]
    return [pscustomobject]@{ Count = [int]$n.n; FileFound = [bool](-not $last -or [IO.File]::Exists(([string]$last.path).Replace('/', '\'))) }
}
