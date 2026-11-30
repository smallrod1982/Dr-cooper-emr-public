# dimaxis_sql_export.ps1
# Exports PAN + INTRA (periapical) X-rays directly from Dimaxis's SOLID
# database via SQL -- no Dimaxis process needs to be running.
#
#   1) Credentials come from Windows Credential Manager (target
#      "DimaxisSolidDB"). If missing, a GUI popup asks for them once and
#      saves them -- no terminal needed. Never seen/logged by this script.
#   2) IA_IMAGE_INFO is queried for the patient's images on the given date,
#      filtered to IMAGETYPE starting with 'XI' (intraoral/periapical) or
#      'XP' (panoramic) -- excludes 'XC' (cephalometric) and other types.
#   3) The raw bytes come from IA_IMAGE_DATA. Most are stored as 12-bit
#      precision JPEG, which standard decoders (incl. .NET, Cooper) can't
#      read, so each image is piped through the bundled tools\ffmpeg.exe
#      to re-encode as a normal 8-bit JPEG before saving.

. "$PSScriptRoot\credmgr.ps1"
. "$PSScriptRoot\credprompt.ps1"
. "$PSScriptRoot\site_config.ps1"

$script:FfmpegPath = "$PSScriptRoot\tools\ffmpeg.exe"

function Connect-DimaxisSolidDb {
    $cred = Get-OrPromptWindowsCredential -Target "DimaxisSolidDB" -DefaultUsername "dba"
    if (-not $cred) { throw "沒有可用的 Dimaxis 資料庫帳密（使用者取消輸入）。" }
    $connStr = "DSN=$($script:Site.DimaxisDsn);Uid=$($cred.Username);Pwd=$($cred.Password);"
    $conn = New-Object System.Data.Odbc.OdbcConnection($connStr)
    $conn.ConnectionTimeout = 15
    $conn.Open()
    $cred.Password = $null
    return $conn
}

# Converts 12-bit (or any) source JPEG bytes to a normal 8-bit JPEG file via
# the bundled ffmpeg.exe, applying the same rotation/mirror that Dimaxis
# itself applies for display (IA_IMAGE_INFO.ROTANGLE/MIRRORVERT/MIRRORHORZ --
# the raw bytes in IA_IMAGE_DATA are stored unrotated). Returns $true on
# success.
#
# Rotation direction was confirmed visually: a ROTANGLE=90 sample's corner
# orientation marker reads correctly (upright, not mirrored) only when
# rotated 90 degrees CLOCKWISE (ffmpeg transpose=1); the counter-clockwise
# alternative produced a backwards/garbled marker. Mirror flags are applied
# before rotation (untested against a real MIRRORVERT/MIRRORHORZ=1 sample --
# revisit ordering if a future image looks mirrored wrong).
#
# The raw sensor data is linear and low-contrast (12-bit precision stored in
# a 16-bit gray container); Dimaxis applies its own windowing/contrast curve
# at display/export time that isn't stored per-image in the DB (IMAGEPARAM
# was all-zero on every sample checked), so it can't be read back directly.
# A histogram-equalization pass (per-image, data-driven -- no per-patient
# tuning needed) is applied to approximate that contrast; confirmed visually
# close to a real Dimaxis/PmBridge export on a test sample, though not a
# guaranteed pixel-exact match.
function Convert-DimaxisImageBytes {
    param(
        [byte[]]$SourceBytes,
        [string]$OutFile,
        [int]$RotAngle = 0,
        [bool]$MirrorVert = $false,
        [bool]$MirrorHorz = $false
    )

    if (-not (Test-Path $script:FfmpegPath)) {
        # Carried zipped in the project (tools\ffmpeg.zip); unpacked here on first use.
        if (-not (Install-BundledFfmpeg)) { throw "找不到 ffmpeg.exe，預期位置：$script:FfmpegPath（專案裡也沒有 tools\ffmpeg.zip；按「檢查這台電腦的設定」→「自動安裝缺少的元件」）" }
    }

    $filters = @()
    if ($MirrorHorz) { $filters += "hflip" }
    if ($MirrorVert) { $filters += "vflip" }
    switch (([int]$RotAngle) % 360) {
        90  { $filters += "transpose=1" }
        180 { $filters += "transpose=1"; $filters += "transpose=1" }
        270 { $filters += "transpose=2" }
        default { }
    }
    # Approximate Dimaxis's own display contrast curve (see note above).
    $filters += "histeq=strength=0.2:intensity=0.2"

    $tmpIn = [IO.Path]::GetTempFileName() + ".jpg"
    try {
        [IO.File]::WriteAllBytes($tmpIn, $SourceBytes)
        if (Test-Path $OutFile) { Remove-Item $OutFile -Force }
        $outDir = Split-Path $OutFile -Parent
        if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
        if ($filters.Count -gt 0) {
            $vf = $filters -join ","
            & $script:FfmpegPath -y -v error -i $tmpIn -update 1 -vf $vf $OutFile 2>&1 | Out-Null
        } else {
            & $script:FfmpegPath -y -v error -i $tmpIn -update 1 $OutFile 2>&1 | Out-Null
        }
        return (Test-Path $OutFile) -and ((Get-Item $OutFile).Length -gt 0)
    } finally {
        Remove-Item $tmpIn -Force -ErrorAction SilentlyContinue
    }
}

# Exports PAN+INTRA images for $PatientID taken on $VisitDateYmd (format
# yyyyMMdd, e.g. "20261123") into $OutDir. Returns an array of exported file
# paths. Mirrors the calling convention of the PmBridge-based
# Export-VisitXrays so it can be swapped in directly.
function Export-VisitXraysSql {
    param(
        [System.Data.Odbc.OdbcConnection]$Conn,
        [string]$PatientID,
        [string]$VisitDateYmd,
        [string]$OutDir,
        [string]$NamePrefix
    )

    $y = [int]$VisitDateYmd.Substring(0,4)
    $m = [int]$VisitDateYmd.Substring(4,2)
    $d = [int]$VisitDateYmd.Substring(6,2)

    # NOTE: this SOLID ODBC driver does not bind .NET OdbcCommand parameters
    # correctly (tested: a '?'-parameterized query silently returns 0 rows
    # even when the literal equivalent matches) -- so build the SQL with
    # values embedded directly. PatientID is always our own 9-digit numeric
    # 病歷編號 from the DBF scan (not external input); still strip quotes
    # defensively. Year/month/day are ints we parsed ourselves.
    $safePid = $PatientID -replace "'", ""
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = @"
SELECT IMAGENUMBER, IMAGETYPE, ROTANGLE, MIRRORVERT, MIRRORHORZ
FROM IA_IMAGE_INFO
WHERE PATIENTNUMBER = '$safePid'
  AND EXP_YEAR = $y AND EXP_MONTH = $m AND EXP_DAY = $d
  AND (IMAGETYPE LIKE 'XI%' OR IMAGETYPE LIKE 'XP%')
"@

    $matches = New-Object System.Collections.Generic.List[object]
    $rdr = $cmd.ExecuteReader()
    while ($rdr.Read()) {
        $matches.Add(@{
            ImageNumber = $rdr["IMAGENUMBER"]
            ImageType   = $rdr["IMAGETYPE"].ToString().Trim()
            RotAngle    = [int]$rdr["ROTANGLE"]
            MirrorVert  = ([int]$rdr["MIRRORVERT"] -ne 0)
            MirrorHorz  = ([int]$rdr["MIRRORHORZ"] -ne 0)
        })
    }
    $rdr.Close()

    return (Export-DimaxisImageRows -Conn $Conn -PatientID $PatientID -Rows $matches -OutDir $OutDir -NamePrefix $NamePrefix)
}

# Writes the given IA_IMAGE_INFO rows (ImageNumber, ImageType, RotAngle,
# MirrorVert, MirrorHorz) as JPEG files; returns their paths.
function Export-DimaxisImageRows {
    param([System.Data.Odbc.OdbcConnection]$Conn, [string]$PatientID, $Rows, [string]$OutDir, [string]$NamePrefix)
    $safePid = $PatientID -replace "'", ""
    $exportedFiles = @()
    if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }

    foreach ($m2 in $Rows) {
        $typeTag = if ($m2.ImageType.StartsWith('XP')) { 'PAN' } else { 'INTRA' }
        $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.TrimStart('0') }
        $fname = "{0}_{1}_{2}.jpg" -f $base, $typeTag, $m2.ImageNumber
        $outFile = Join-Path $OutDir $fname

        # Exported on an earlier run: a film does not change once taken, so
        # fetching and converting it again only costs time (the same visits
        # come round every day until their images are uploaded).
        if ([IO.File]::Exists($outFile) -and (New-Object IO.FileInfo($outFile)).Length -gt 0) { $exportedFiles += $outFile; continue }

        $dataCmd = $Conn.CreateCommand()
        $dataCmd.CommandText = "SELECT IMAGEDATA FROM IA_IMAGE_DATA WHERE PATIENTNUMBER = '$safePid' AND IMAGENUMBER = $($m2.ImageNumber)"
        $dataRdr = $dataCmd.ExecuteReader()
        if ($dataRdr.Read()) {
            $bytes = $dataRdr["IMAGEDATA"]
            $dataRdr.Close()
            if (Convert-DimaxisImageBytes -SourceBytes $bytes -OutFile $outFile `
                    -RotAngle $m2.RotAngle -MirrorVert $m2.MirrorVert -MirrorHorz $m2.MirrorHorz) {
                $exportedFiles += $outFile
            }
        } else {
            $dataRdr.Close()
        }
    }

    return $exportedFiles
}

# The clinic's full-mouth periapical set ("片套"): Dimaxis keeps it as a study
# (IA_STUDY) made from a template (IA_STUDY_TEMPLATE) -- here "14 Image FMX",
# template 105, used 535 times by 2026-11-28; the 18- and 20-image FMX
# templates count too. Returns the newest set taken on or before $OnOrBeforeYmd
# and at most $MaxAgeDays before it, as
#   @{ StudyId; Date (yyyyMMdd); Template; Rows (IA_IMAGE_INFO rows in position order) }
# or $null. A set can be incomplete (10 of 14 taken); the caller says so.
function Get-DimaxisFmxSet {
    param(
        [System.Data.Odbc.OdbcConnection]$Conn,
        [string]$PatientID,
        [ValidatePattern('^[0-9]{8}$')][string]$OnOrBeforeYmd,
        [int]$MaxAgeDays = 365
    )
    $safePid = $PatientID -replace "'", ""
    $until = [datetime]::ParseExact($OnOrBeforeYmd, 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
    $from = [int]$until.AddDays(-$MaxAgeDays).ToString('yyyyMMdd'); $to = [int]$OnOrBeforeYmd
    # Literal values: this ODBC driver does not bind parameters (see Export-VisitXraysSql).
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = @"
SELECT s.STUDY_ID, s.SYEAR, s.SMONTH, s.SDAY, t.TDESCRIPTION
FROM IA_STUDY s, IA_STUDY_TEMPLATE t
WHERE s.TEMPLATE_ID = t.TEMPLATE_ID AND s.PATIENTNUMBER = '$safePid'
  AND t.TDESCRIPTION LIKE '%FMX%'
  AND s.SYEAR * 10000 + s.SMONTH * 100 + s.SDAY BETWEEN $from AND $to
ORDER BY s.SYEAR DESC, s.SMONTH DESC, s.SDAY DESC, s.STUDY_ID DESC
"@
    $rdr = $cmd.ExecuteReader()
    $set = $null
    if ($rdr.Read()) { $set = @{ StudyId = [int]$rdr['STUDY_ID']; Date = ('{0:D4}{1:D2}{2:D2}' -f [int]$rdr['SYEAR'], [int]$rdr['SMONTH'], [int]$rdr['SDAY']); Template = $rdr['TDESCRIPTION'].ToString().Trim() } }
    $rdr.Close()
    if (-not $set) { return $null }
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = @"
SELECT i.IMAGENUMBER, i.IMAGETYPE, i.ROTANGLE, i.MIRRORVERT, i.MIRRORHORZ, si.POSITION_ID
FROM IA_STUDY_IMAGE si, IA_IMAGE_INFO i
WHERE si.PATIENTNUMBER = '$safePid' AND si.STUDY_ID = $($set.StudyId)
  AND i.PATIENTNUMBER = si.PATIENTNUMBER AND i.IMAGENUMBER = si.IMAGENUMBER
ORDER BY si.POSITION_ID
"@
    $rows = New-Object System.Collections.Generic.List[object]
    $rdr = $cmd.ExecuteReader()
    while ($rdr.Read()) {
        $rows.Add(@{ ImageNumber = $rdr['IMAGENUMBER']; ImageType = $rdr['IMAGETYPE'].ToString().Trim(); RotAngle = [int]$rdr['ROTANGLE']; MirrorVert = ([int]$rdr['MIRRORVERT'] -ne 0); MirrorHorz = ([int]$rdr['MIRRORHORZ'] -ne 0) })
    }
    $rdr.Close()
    if ($rows.Count -eq 0) { return $null }
    $set.Rows = $rows.ToArray()
    return $set
}
