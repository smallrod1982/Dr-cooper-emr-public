# willmaster_export.ps1
# Films from HDX WILL's "Will-Master" (panoramic and intra-oral), straight from
# its own database and image store -- Will-Master does not need to be open. For
# a clinic whose films are all in Will-Master this stands in for both
# dimaxis_sql_export.ps1 (periapicals) and ezdent_pano_sql.ps1 (panoramics);
# xray_export.ps1 uses it when site.xraySystem is "willmaster" (site_config.ps1).
#
# Seen on the database host of the first clinic that uses it (2026-12-10,
# Will-Master 1.8.0.1 with a DENTRI unit):
#   - Microsoft SQL Server, instance HDXWILL, database "willmaster". Table
#     "image" has one row per film: PATIENT_ID is Cooper's 9-digit 病歷編號
#     (11,890 of 11,959 rows), STUDY_DATE yyyyMMdd, STUDY_TIME HHmmss,
#     TYPE_CODE '03' = panoramic (4,592 rows), '05' = intra-oral (6,135 rows;
#     EXAMNAME holds the tooth numbers chosen at capture, e.g. "36" or "36,37",
#     filled on all but one row. TYPE_CODE_SUB, 01-14 and 33-49, is not the
#     tooth -- it equals one in 117 of 6,135 rows -- and is not used.)
#     '01', '02' and '07' are CT
#     volumes, CT projections and CT screenshots: never exported from here.
#     A film deleted in Will-Master moves to table "deleteimage", so "image"
#     holds what Will-Master shows.
#   - The files are not in the database: <storage root>\FILE_PATH\FILE_NAME,
#     e.g. D:\DICOM\<病歷編號>\<yyyyMMdd>\MULTI_2D\<yyyyMMddHHmmssfff>_<nnnn>.dcm.
#     The root of each STORAGE_NUM is in table "storagemgr": STORAGE_LOCALPATH
#     on the host itself, STORAGE_PATH (\\127.0.0.1\dicom) is the same folder
#     as a share.
#   - DICOM, nearly all lossless JPEG (transfer syntax ...1.2.4.57; 12-bit
#     precision, but the values are 0..255 and so is the stored window) -- the
#     picture as Will-Master shows it, nothing to adjust. A few old ones are
#     uncompressed (12-bit gray, or RGB). dicomlib.ps1 reads all of these; its
#     lossless decoder gave the same samples as ffmpeg on 96 of 96 films.
#   - There are no rotation or mirror fields: the pixels are stored upright.
#
# Connecting (Connect-WillMasterDb): Windows sign-in first, which the database
# host accepts from its own administrator. Where that is refused -- another PC
# -- a SQL Server account kept in Windows Credential Manager (target
# "WillMasterDB"), asked for once in a popup; never seen or logged by this
# script. The account meant for this is the read-only one that
# setup_willmaster_reader.ps1 makes on the host (the account Will-Master itself
# uses is in no settings file, and the clinic does not know it). NOT TESTED
# from another PC yet (2026-12-10: only the host itself, with both sign-ins).
# Only SELECT statements are sent.
#
# Usage:
#   . .\willmaster_export.ps1
#   $conn = Connect-WillMasterDb
#   Export-WillMasterVisitFilms -Conn $conn -PatientID "000000000" -VisitDateYmd "20261210" -OutDir "$PWD\xray_staging\test"
#   Export-WillMasterVisitPano  -Conn $conn -PatientID "000000000" -VisitDateYmd "20261210" -OutDir "$PWD\xray_staging\test" -AllowOlder

. "$PSScriptRoot\credmgr.ps1"
. "$PSScriptRoot\credprompt.ps1"
. "$PSScriptRoot\dicomlib.ps1"
. "$PSScriptRoot\site_config.ps1"

$script:WillMasterTypePano = '03'
$script:WillMasterTypeIntra = '05'
# The read-only account setup_willmaster_reader.ps1 makes on the database host
# for the other PCs, and the only tables it may read -- so everything here must
# get by on these two (2026-12-10).
$script:WillMasterReaderLogin = 'drcooper_reader'
$script:WillMasterReaderTables = @('image', 'storagemgr')
# A full-mouth set (Get-WillMasterFmxSet): this many intra-oral films of one
# patient on one day, with teeth of all four quadrants among them. Will-Master
# has no "study" to say a set is one, and the count alone does not: of this
# clinic's 30 days with 8 or more films, 23 were a few teeth taken over and
# over (22 films of one tooth, 33 of five), and the 7 that covered all four
# quadrants had 7 to 19 different teeth (2026-12-10). An assumption until the
# clinic says what their full-mouth series looks like; the note on the visit
# asks for it to be checked.
$script:WillMasterFmxMinFilms = 8

# The PC named in site.willMasterServer ("HOST\INSTANCE", "HOST,port" or "HOST").
function Get-WillMasterServerHost {
    return (([string]$script:Site.WillMasterServer) -split '[\\,]')[0].Trim()
}
function Test-WillMasterOnDbHost {
    return (Get-WillMasterServerHost) -in 'localhost', '127.0.0.1', '.', '(local)', $env:COMPUTERNAME
}

function Connect-WillMasterDb {
    param([switch]$NoPrompt)    # -NoPrompt: use what is saved, never show the entry window
    $server = $script:Site.WillMasterServer
    if (-not $server) { throw '這台電腦找不到 Will-Master 的資料庫（沒有 HDXWILL 這個 SQL Server，也找不到 Will-Master 的設定檔）。請在 attachment_settings.json 的 site.willMasterServer 填資料庫主機，例如「主機名稱\HDXWILL」。' }
    $base = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $base['Data Source'] = $server; $base['Initial Catalog'] = 'willmaster'; $base['Connect Timeout'] = 10; $base['Application Name'] = 'DrCooperAttachment'

    $saved = $null
    try { $saved = Get-WindowsCredential -Target 'WillMasterDB' } catch {}
    if (-not $saved) {
        $winError = ''
        try {
            $base['Integrated Security'] = $true
            $c = New-Object System.Data.SqlClient.SqlConnection($base.ConnectionString)
            $c.Open()
            return $c
        } catch { $winError = $_.Exception.Message }
        if ($NoPrompt) { throw "用這台電腦的 Windows 登入連不上 Will-Master 的資料庫（$server）：$winError 這台電腦也還沒有存資料庫的帳號密碼（Windows 認證管理員 WillMasterDB）。" }
        # Its own wording: the people at the clinic did not set this account up and need to know whom to ask.
        if (-not (Show-CredentialPromptDialog -Target 'WillMasterDB' -Title 'Will-Master 資料庫帳號密碼' -Message '請輸入在資料庫主機「位置設定 → 建立唯讀帳號…」設定的那組帳號密碼。' -DefaultUsername $script:WillMasterReaderLogin)) {
            throw '沒有可用的 Will-Master 資料庫帳密（使用者取消輸入）。'
        }
        $saved = Get-WindowsCredential -Target 'WillMasterDB'
    }
    $base['Integrated Security'] = $false
    $base['User ID'] = $saved.Username; $base['Password'] = $saved.Password
    $saved.Password = $null
    $c = New-Object System.Data.SqlClient.SqlConnection($base.ConnectionString)
    $c.Open()
    return $c
}

# Runs one SELECT; returns its rows (DataRow). Values go in as parameters, never into the SQL text.
function Invoke-WillMasterQuery {
    param([Parameter(Mandatory)][System.Data.SqlClient.SqlConnection]$Conn, [Parameter(Mandatory)][string]$Sql, [hashtable]$Params = @{})
    if ($Sql -notmatch '^\s*SELECT\b') { throw 'Invoke-WillMasterQuery 只執行 SELECT。' }
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = $Sql; $cmd.CommandTimeout = 60
    foreach ($k in $Params.Keys) { [void]$cmd.Parameters.AddWithValue("@$k", $Params[$k]) }
    $t = New-Object System.Data.DataTable
    $r = $cmd.ExecuteReader()
    try { $t.Load($r) } finally { $r.Close() }
    return $t.Rows
}

# Where the films of one STORAGE_NUM are, as this PC can open them; $null when
# it cannot be found. Looked up once per storage.
$script:WillMasterRoots = @{}
function Get-WillMasterStorageRoot {
    param([Parameter(Mandatory)]$Conn, [int]$StorageNum = 0)
    $set = $script:Site.WillMasterFilesSetting
    if ($set -and $set -ne 'auto') { return $set }
    if ($script:WillMasterRoots.ContainsKey($StorageNum)) { return $script:WillMasterRoots[$StorageNum] }
    $root = $null
    $row = @(Invoke-WillMasterQuery -Conn $Conn -Sql 'SELECT STORAGE_PATH, STORAGE_LOCALPATH FROM storagemgr WHERE STORAGE_NO = @n' -Params @{ n = $StorageNum }) | Select-Object -First 1
    if ($row) {
        $local = ([string]$row.STORAGE_LOCALPATH).Trim().Replace('/', '\').TrimEnd('\')
        $share = ([string]$row.STORAGE_PATH).Trim().Replace('/', '\').TrimEnd('\')
        $onHost = Test-WillMasterOnDbHost
        $ok = $false
        if ($onHost -and $local) { try { $ok = Test-Path -LiteralPath $local } catch {}; if ($ok) { $root = $local } }
        if (-not $root -and $share) {
            # The table says \\127.0.0.1\<share>: from another PC that is the database host's share.
            if (-not $onHost) { $share = $share -replace '^\\\\(127\.0\.0\.1|localhost)(?=\\)', ('\\' + (Get-WillMasterServerHost)) }
            $ok = $false; try { $ok = Test-Path -LiteralPath $share } catch {}
            if ($ok) { $root = $share }
        }
    }
    $script:WillMasterRoots[$StorageNum] = $root
    return $root
}

# Can this PC read the films: the image folder opens, and the newest film the
# database lists is in it (a folder that opens but is another one is not).
# Returns Root ('' when none), Reachable, FilmFound. Nothing about the film
# itself is returned -- its path holds the patient's number.
function Test-WillMasterImageFolder {
    param([Parameter(Mandatory)]$Conn)
    $root = Get-WillMasterStorageRoot -Conn $Conn -StorageNum 0
    $out = [pscustomobject]@{ Root = [string]$root; Reachable = $false; FilmFound = $false }
    if (-not $root) { return $out }
    try { $out.Reachable = Test-Path -LiteralPath $root } catch {}
    if (-not $out.Reachable) { return $out }
    $row = @(Invoke-WillMasterQuery -Conn $Conn -Sql "SELECT TOP 1 FILE_PATH, FILE_NAME FROM image WHERE STORAGE_NUM = 0 AND TYPE_CODE IN ('$script:WillMasterTypePano', '$script:WillMasterTypeIntra') ORDER BY STUDY_DATE DESC, STUDY_TIME DESC") | Select-Object -First 1
    if (-not $row) { $out.FilmFound = $true; return $out }    # no films yet: nothing to miss
    $rel = Join-Path ([string]$row.FILE_PATH).Trim().Replace('/', '\') ([string]$row.FILE_NAME).Trim()
    try { $out.FilmFound = [IO.File]::Exists((Join-Path $root $rel)) } catch {}
    return $out
}

# The films of one patient, newest first: panoramic and/or intra-oral
# ($Kinds: 'PAN', 'INTRA'), of one day ($DateYmd) or of all days.
function Get-WillMasterFilms {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [string[]]$Kinds = @('PAN', 'INTRA'),
        [string]$DateYmd
    )
    $id = $PatientID.Trim()
    if ($id -notmatch '^[0-9]{1,16}$') { throw '病歷編號格式不正確（只接受數字）。' }
    if ($DateYmd -and $DateYmd -notmatch '^[0-9]{8}$') { throw '日期格式不正確（要 yyyyMMdd）。' }
    $types = @()
    if ($Kinds -contains 'PAN') { $types += "'$script:WillMasterTypePano'" }
    if ($Kinds -contains 'INTRA') { $types += "'$script:WillMasterTypeIntra'" }
    if ($types.Count -eq 0) { return }
    $sql = "SELECT FILE_PATH, FILE_NAME, STORAGE_NUM, TYPE_CODE, STUDY_DATE, STUDY_TIME, EXAMNAME FROM image WHERE PATIENT_ID = @pid AND TYPE_CODE IN ($($types -join ', '))"
    $p = @{ pid = $id }
    if ($DateYmd) { $sql += ' AND STUDY_DATE = @d'; $p.d = $DateYmd }
    $sql += ' ORDER BY STUDY_DATE DESC, STUDY_TIME DESC, FILE_NAME DESC'
    foreach ($r in @(Invoke-WillMasterQuery -Conn $Conn -Sql $sql -Params $p)) {
        $name = ([string]$r.FILE_NAME).Trim()
        $date = ([string]$r.STUDY_DATE).Trim()
        if ($date -notmatch '^[0-9]{8}$' -or -not $name) { continue }
        # A short number that tells this film from the patient's others of that
        # day, for the exported file's name: the capture time to the millisecond
        # plus the running number, both from Will-Master's own file name.
        if ($name -match '^\d{8}(\d{9})_(\d+)\.') { $fid = '{0}{1:D2}' -f $Matches[1], ([int]$Matches[2] % 100) }
        else {
            $sum = 0L; $i = 0
            foreach ($ch in $name.ToCharArray()) { $i++; $sum = ($sum + [int]$ch * $i) % 100000 }
            $fid = '{0}{1:D5}' -f (([string]$r.STUDY_TIME).Trim() -replace '\D', ''), $sum
        }
        [pscustomobject]@{
            Kind    = $(if (([string]$r.TYPE_CODE).Trim() -eq $script:WillMasterTypePano) { 'PAN' } else { 'INTRA' })
            Date    = $date
            Time    = ([string]$r.STUDY_TIME).Trim()
            Tooth  = (([string]$r.EXAMNAME).Trim() -replace '\s+', '')
            Storage = [int]$r.STORAGE_NUM
            RelPath = (Join-Path ([string]$r.FILE_PATH).Trim() $name)
            Id      = $fid
        }
    }
}

# The tooth numbers Will-Master has for a film this session exported ('' when none).
$script:WillMasterToothByFile = @{}
function Get-WillMasterFilmTooth([string]$File) {
    $leaf = [IO.Path]::GetFileName([string]$File).ToUpper()
    if ($script:WillMasterToothByFile.ContainsKey($leaf)) { return $script:WillMasterToothByFile[$leaf] }
    return ''
}

# Writes the given films (Get-WillMasterFilms rows) into $OutDir as JPEG;
# returns the paths. The name says what the film is and when it was taken:
#   <prefix>_PAN_<yyyyMMdd>_W<number>.jpg     <prefix>_INTRA_<yyyyMMdd>_W<number>.jpg
# (W for Will-Master, as EzDent-i's are _E<id>), so a reused older film is obvious.
function Export-WillMasterFilmRows {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$PatientID, $Films, [Parameter(Mandatory)][string]$OutDir, [string]$NamePrefix)
    $Films = @($Films | Where-Object { $_ })
    if ($Films.Count -eq 0) { return @() }
    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $fullOutDir = (Resolve-Path -LiteralPath $OutDir).ProviderPath
    $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.Trim().TrimStart('0') }

    $exported = @()
    foreach ($f in $Films) {
        $outFile = Join-Path $fullOutDir ('{0}_{1}_{2}_W{3}.jpg' -f $base, $f.Kind, $f.Date, $f.Id)
        if ($f.Kind -eq 'INTRA' -and $f.Tooth) { $script:WillMasterToothByFile[[IO.Path]::GetFileName($outFile).ToUpper()] = $f.Tooth }
        # Converted on an earlier run: a film does not change once taken.
        if ([IO.File]::Exists($outFile) -and (New-Object IO.FileInfo($outFile)).Length -gt 0) { $exported += $outFile; continue }
        $root = Get-WillMasterStorageRoot -Conn $Conn -StorageNum $f.Storage
        if (-not $root) { throw "找不到 Will-Master 的影像資料夾（儲存區 $($f.Storage)）。這台電腦不是資料庫主機時，要先在檔案總管開啟 \\$(Get-WillMasterServerHost) 用有權限的帳號登入並記住；或在 attachment_settings.json 的 site.willMasterFilesPath 填影像資料夾。" }
        $source = Join-Path $root $f.RelPath
        if (-not [IO.File]::Exists($source)) {
            Write-Warning "Will-Master 有一張 $($f.Date) 的$(if ($f.Kind -eq 'PAN') { '環口片' } else { '根尖片' })在資料庫有紀錄，但找不到影像檔。"
            continue
        }
        try {
            ConvertTo-PanoJpeg -SourceFile $source -OutFile $outFile
            $exported += $outFile
        } catch {
            Write-Warning "Will-Master 有一張 $($f.Date) 的$(if ($f.Kind -eq 'PAN') { '環口片' } else { '根尖片' })轉檔失敗：$($_.Exception.Message)"
        }
    }
    return $exported
}

# The panoramic and intra-oral films of $PatientID taken on $VisitDateYmd
# (yyyyMMdd), as JPEG in $OutDir; returns the paths. Same calling convention as
# Export-VisitXraysSql (dimaxis_sql_export.ps1).
function Export-WillMasterVisitFilms {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$VisitDateYmd,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$NamePrefix
    )
    $films = @(Get-WillMasterFilms -Conn $Conn -PatientID $PatientID -DateYmd $VisitDateYmd)
    [Array]::Reverse($films)    # in the order they were taken
    return (Export-WillMasterFilmRows -Conn $Conn -PatientID $PatientID -Films $films -OutDir $OutDir -NamePrefix $NamePrefix)
}

# The panoramic film(s) for a visit; same calling convention and same choice
# as Export-VisitPanoSql (ezdent_pano_sql.ps1): the films of the visit date,
# and with -AllowOlder (a code for which any panoramic film counts) the
# closest earlier date, or failing that the closest later one.
function Export-WillMasterVisitPano {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$VisitDateYmd,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$NamePrefix,
        [switch]$AllowOlder
    )
    $images = @(Get-WillMasterFilms -Conn $Conn -PatientID $PatientID -Kinds 'PAN')    # newest first
    $selected = @($images | Where-Object { $_.Date -eq $VisitDateYmd })
    if ($selected.Count -eq 0 -and $AllowOlder -and $images.Count -gt 0) {
        $pick = $images | Where-Object { $_.Date -lt $VisitDateYmd } | Select-Object -First 1
        if (-not $pick) { $pick = $images[-1] }
        $selected = @($images | Where-Object { $_.Date -eq $pick.Date })
    }
    if ($selected.Count -eq 0) { return @() }
    return (Export-WillMasterFilmRows -Conn $Conn -PatientID $PatientID -Films $selected -OutDir $OutDir -NamePrefix $NamePrefix)
}

# A full-mouth set of periapicals: the newest day, on or before $OnOrBeforeYmd
# and at most $MaxAgeDays before it, on which the patient has
# $script:WillMasterFmxMinFilms or more intra-oral films that between them
# show teeth of all four quadrants (by the tooth numbers Will-Master recorded).
# Returns @{ Date (yyyyMMdd); Films (in the order they were taken) } or $null.
# Stands in for Get-DimaxisFmxSet (which goes by Dimaxis's study template).
function Get-WillMasterFmxSet {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$OnOrBeforeYmd,
        [int]$MaxAgeDays = 365
    )
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $oldest = [datetime]::ParseExact($OnOrBeforeYmd, 'yyyyMMdd', $inv).AddDays(-$MaxAgeDays).ToString('yyyyMMdd')
    $films = @(Get-WillMasterFilms -Conn $Conn -PatientID $PatientID -Kinds 'INTRA' | Where-Object { $_.Date -le $OnOrBeforeYmd -and $_.Date -ge $oldest })
    $day = $films | Group-Object Date | Where-Object {
        $_.Count -ge $script:WillMasterFmxMinFilms -and
        @($_.Group | ForEach-Object { $_.Tooth -split '[,.]' } | Where-Object { $_ -match '^[1-4][1-8]$' } | ForEach-Object { $_.Substring(0, 1) } | Select-Object -Unique).Count -eq 4
    } | Sort-Object Name -Descending | Select-Object -First 1
    if (-not $day) { return $null }
    return @{ Date = $day.Name; Films = @($day.Group | Sort-Object Time, Id) }
}
