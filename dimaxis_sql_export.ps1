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
# When this PC started exporting films the new way: written to xray_staging\.dimaxis_hq2_since the
# first time it is asked for. A staged film older than that was made the old way.
$script:DimaxisHqSince = $null
function Get-DimaxisHqSince {
    if ($script:DimaxisHqSince) { return $script:DimaxisHqSince }
    $dir = Join-Path $PSScriptRoot 'xray_staging'; $f = Join-Path $dir '.dimaxis_hq2_since'    # hq2: the rendering that matches Dimaxis's screen
    $t = [datetime]::MinValue
    if ((Test-Path -LiteralPath $f) -and [datetime]::TryParse(([IO.File]::ReadAllText($f)).Trim(), [ref]$t)) { $script:DimaxisHqSince = $t; return $t }
    $t = Get-Date
    try { if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }; [IO.File]::WriteAllText($f, $t.ToString('o')) } catch {}
    $script:DimaxisHqSince = $t; return $t
}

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
        # come round every day until their images are uploaded). Except a film
        # exported the old, rough way (before this PC got the 2026-12-05
        # version, Get-DimaxisHqSince): that one is made again.
        if ([IO.File]::Exists($outFile) -and (New-Object IO.FileInfo($outFile)).Length -gt 0 -and (New-Object IO.FileInfo($outFile)).LastWriteTime -ge (Get-DimaxisHqSince)) { $exportedFiles += $outFile; continue }

        $dataCmd = $Conn.CreateCommand()
        $dataCmd.CommandText = "SELECT IMAGEDATA FROM IA_IMAGE_DATA WHERE PATIENTNUMBER = '$safePid' AND IMAGENUMBER = $($m2.ImageNumber)"
        $dataRdr = $dataCmd.ExecuteReader()
        if ($dataRdr.Read()) {
            $bytes = $dataRdr["IMAGEDATA"]
            $dataRdr.Close()
            # 2026-12-05 (the clinic: 「之前找過的根尖片可以重找嗎？我要高解析度的」): the film as Dimaxis
            # shows it, at its own size, as a high-quality JPEG (Convert-DimaxisImageBytesHq below).
            # Until then: ffmpeg's default quality, a median of 27 KB per film in Cooper, where the
            # films the assistants exported from Dimaxis by hand are about 124 KB. If the new way
            # fails for a film, the old one still gives a picture.
            $ok = $false
            try { $ok = Convert-DimaxisImageBytesHq -SourceBytes $bytes -OutFile $outFile -RotAngle $m2.RotAngle -MirrorVert $m2.MirrorVert -MirrorHorz $m2.MirrorHorz -Steps (Get-DimaxisDisplaySteps $Conn $safePid $m2.ImageNumber) -Upscale 1 } catch { $ok = $false }
            if (-not $ok) { $ok = Convert-DimaxisImageBytes -SourceBytes $bytes -OutFile $outFile -RotAngle $m2.RotAngle -MirrorVert $m2.MirrorVert -MirrorHorz $m2.MirrorHorz }
            if ($ok) { $exportedFiles += $outFile }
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

# ---- films for looking at (the finding page), as Dimaxis itself shows them ----
# 2026-12-05, the clinic: 「資料庫抓到的根尖片顯示在key finding的介面，覺得跟dimaxis顯示的
# 解析度有落差，dimaxis的根尖片比較清晰」. Two reasons, both measured that day on a film
# of 443x683 pixels (a size 0 plate at 50 um, 12 bits, 69 KB in the database):
#   - Convert-DimaxisImageBytes writes a JPEG at ffmpeg's default quality: 15 KB, with
#     visible blocks. (Left as it is: those files are what gets attached in Cooper.)
#   - Dimaxis does not show the stored pixels as they are. IA_IMAGE_VERSION.VERSIONDATA
#     holds the display steps it applies, a short serialized list of "CDxCmd" objects.
#     In all 268 intraoral films of 2026/11-12 it had the same three: command 1 with a
#     low level that differs per film (97..218 of 4095), a high level of 4094 and 0.5;
#     command 8 with nothing; command 16 with 3 and 1.5. Rendering the film as
#     ((v - low) / (high - low)) ^ (1 / 0.5) and then sharpening 3x3 by 1.5 gives the
#     contrast of a normal radiograph; ^0.5 instead gives a washed-out one, so the 0.5
#     is a gamma.
#   - The same day, checked two ways. (a) Against three films the assistants had exported
#     from Dimaxis (attached in Cooper), pixel by pixel: the tone curve is exactly
#     255 * ((v - low) / (4094 - low))^2. (b) Against Dimaxis's own window showing a film
#     at 100 % (its status bar reads 「中值」 「銳利化」): tone identical again (our 104 ->
#     104 on screen, 168 -> 168), and the closest rendering is median 3x3 followed by an
#     unsharp mask of 13x13 at 1.5 (correlation 0.9993, 2.3 grey levels RMS, edge energy
#     1.15 x Dimaxis's) -- so command 8 is the median and the "3" of command 16 a radius.
#     The first try (3x3 sharpening, no median) gave 4.7 RMS and 1.64 x the edge energy:
#     noisier, and without the wide local contrast that makes Dimaxis's picture look crisp.
#     Dimaxis's exported files carry less sharpening than its screen (0.77 x our unsharpened
#     edge energy); the screen is what the doctors compare with, so that is what is matched.
# Export-VisitXraysHq writes PNG (no loss), upright, with those steps, twice the size
# (Lanczos) so the browser's own enlarging starts from a clean picture.
if (-not ('DxTone' -as [type])) {
Add-Type -TypeDefinition @'
using System;
public static class DxTone
{
    // 16-bit gray -> 8-bit: (v - lo) / (hi - lo), clamped, raised to exponent.
    public static byte[] Map(ushort[] px, int lo, int hi, double exponent)
    {
        var lut = new byte[65536];
        double span = Math.Max(1, hi - lo);
        for (int i = 0; i < 65536; i++)
        {
            double v = (i - lo) / span;
            if (v < 0) v = 0; else if (v > 1) v = 1;
            lut[i] = (byte)Math.Round(255 * Math.Pow(v, exponent));
        }
        var o = new byte[px.Length];
        for (int i = 0; i < px.Length; i++) o[i] = lut[px[i]];
        return o;
    }
    // The value below which fraction p of the middle 80% of the picture lies.
    public static int Percentile(ushort[] px, int w, int h, double p)
    {
        var hist = new int[65536]; long n = 0;
        for (int y = (int)(h * 0.1); y < (int)(h * 0.9); y++)
            for (int x = (int)(w * 0.1); x < (int)(w * 0.9); x++) { hist[px[y * w + x]]++; n++; }
        long t = (long)(n * p), acc = 0;
        for (int i = 0; i < 65536; i++) { acc += hist[i]; if (acc >= t) return i; }
        return 65535;
    }
}
'@
}

# Dimaxis's display steps for a film, from IA_IMAGE_VERSION.VERSIONDATA (see above).
# Returns @{ Low; High; Gamma; Sharpen } in the film's own 12-bit units, or $null.
function ConvertFrom-DimaxisVersionData([byte[]]$Data) {
    if (-not $Data -or $Data.Length -lt 20) { return $null }
    $name = [Text.Encoding]::ASCII.GetBytes('CDxCmd'); $at = -1
    for ($i = 0; $i -le $Data.Length - $name.Length; $i++) { $ok = $true; for ($k = 0; $k -lt $name.Length; $k++) { if ($Data[$i + $k] -ne $name[$k]) { $ok = $false; break } }; if ($ok) { $at = $i + $name.Length; break } }
    if ($at -lt 0 -or $at + 11 -gt $Data.Length) { return $null }
    if ([BitConverter]::ToUInt16($Data, $at) -ne 1) { return $null }                      # command 1: levels and gamma
    $low = [BitConverter]::ToUInt16($Data, $at + 3); $high = [BitConverter]::ToUInt16($Data, $at + 5); $gamma = [BitConverter]::ToSingle($Data, $at + 7)
    if ($high -le $low -or $high -gt 4095 -or $gamma -lt 0.1 -or $gamma -gt 10) { return $null }
    $sharpen = 0.0; $size = 3; $median = $false
    for ($i = $at + 11; $i -le $Data.Length - 5; $i++) {
        if ($Data[$i] -ne 0x01 -or $Data[$i + 1] -ne 0x80) { continue }
        $cmd = [BitConverter]::ToUInt16($Data, $i + 2)
        if ($cmd -eq 8) { $median = $true }                                               # command 8: median (Dimaxis's status bar: 「中值」)
        elseif ($cmd -eq 16 -and $i + 11 -le $Data.Length) {                              # command 16: sharpen (size, amount) (「銳利化」)
            $z = [BitConverter]::ToUInt16($Data, $i + 5); $a = [BitConverter]::ToSingle($Data, $i + 7)
            if ($a -gt 0 -and $a -le 5) { $sharpen = $a; if ($z -ge 1 -and $z -le 5) { $size = $z } }
            break
        }
    }
    return @{ Low = [int]$low; High = [int]$high; Gamma = [double]$gamma; Sharpen = [double]$sharpen; SharpenSize = [int]$size; Median = $median }
}

# The newest display steps stored for a film, or $null (the converter then uses what nearly every film has).
function Get-DimaxisDisplaySteps([System.Data.Odbc.OdbcConnection]$Conn, [string]$SafePid, $ImageNumber) {
    $steps = $null
    try {
        $vc = $Conn.CreateCommand(); $vc.CommandText = "SELECT IMAGEVERSION, VERSIONDATA FROM IA_IMAGE_VERSION WHERE PATIENTNUMBER = '$SafePid' AND IMAGENUMBER = $ImageNumber"
        $vr = $vc.ExecuteReader(); $best = -1
        try { while ($vr.Read()) { $ver = [int]$vr.GetValue(0); if ($ver -gt $best) { $x = ConvertFrom-DimaxisVersionData ([byte[]]$vr.GetValue(1)); if ($x) { $steps = $x; $best = $ver } } } } finally { $vr.Close() }
    } catch { $steps = $null }
    return $steps
}

function Convert-DimaxisImageBytesHq {
    # Upscale 2: for looking at on a screen (the finding page). 1: the film at its own size (attachments).
    # A .jpg OutFile is written as a high-quality JPEG, anything else as PNG.
    param([byte[]]$SourceBytes, [string]$OutFile, [int]$RotAngle = 0, [bool]$MirrorVert = $false, [bool]$MirrorHorz = $false, $Steps, [int]$Upscale = 2)
    if (-not (Test-Path $script:FfmpegPath)) { if (-not (Install-BundledFfmpeg)) { throw "找不到 ffmpeg.exe，預期位置：$script:FfmpegPath" } }
    Add-Type -AssemblyName PresentationCore, WindowsBase
    $filters = @()
    if ($MirrorHorz) { $filters += 'hflip' }
    if ($MirrorVert) { $filters += 'vflip' }
    switch (([int]$RotAngle) % 360) { 90 { $filters += 'transpose=1' } 180 { $filters += 'transpose=1'; $filters += 'transpose=1' } 270 { $filters += 'transpose=2' } default { } }
    $tmp = [IO.Path]::GetTempFileName(); $tmpIn = "$tmp.jpg"; $tmp16 = "$tmp.16.png"; $tmp8 = "$tmp.8.png"
    $eap = $ErrorActionPreference; $ErrorActionPreference = 'Continue'    # ffmpeg writes to stderr
    try {
        [IO.File]::WriteAllBytes($tmpIn, $SourceBytes)
        $vf = @($filters + 'format=gray16le') -join ','
        & $script:FfmpegPath -y -v error -i $tmpIn -vf $vf -pix_fmt gray16be -update 1 $tmp16 2>&1 | Out-Null
        if (-not (Test-Path -LiteralPath $tmp16)) { return $false }
        $fs = [IO.File]::OpenRead($tmp16)
        try { $frame = (New-Object System.Windows.Media.Imaging.PngBitmapDecoder($fs, 'PreservePixelFormat', 'OnLoad')).Frames[0] } finally { $fs.Close() }
        $w = $frame.PixelWidth; $h = $frame.PixelHeight
        if ($frame.Format -ne [System.Windows.Media.PixelFormats]::Gray16) { $frame = New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($frame, [System.Windows.Media.PixelFormats]::Gray16, $null, 0) }
        $px = New-Object 'uint16[]' ($w * $h); $frame.CopyPixels($px, $w * 2, 0)
        # The decoder hands the 12-bit values over times 16.
        if ($Steps) { $lo = $Steps.Low * 16; $hi = $Steps.High * 16; $exp = 1.0 / $Steps.Gamma; $sharp = $Steps.Sharpen }
        else { $lo = [DxTone]::Percentile($px, $w, $h, 0.002); $hi = 4094 * 16; $exp = 2.0; $sharp = 1.5 }    # no steps stored: what nearly every film has
        $median = (-not $Steps) -or $Steps.Median -or ($null -eq $Steps.Median)
        $size = $(if ($Steps -and $Steps.SharpenSize) { [int]$Steps.SharpenSize } else { 3 })
        $out = [DxTone]::Map($px, $lo, $hi, $exp)
        $bmp = [System.Windows.Media.Imaging.BitmapSource]::Create($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Gray8, $null, $out, $w)
        $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
        $o = [IO.File]::Create($tmp8); try { $enc.Save($o) } finally { $o.Close() }
        # Median first, then a wide unsharp mask: what Dimaxis's own screen shows (measured 2026-12-05
        # against a screenshot of Dimaxis at 100 %, see the note above Export-VisitXraysHq). The stored
        # size 3 corresponds to a 13x13 mask (4 x size + 1); ffmpeg's unsharp takes at most 13.
        $post = @()
        if ($median -and $sharp -gt 0) { $post += 'median=radius=1' }
        if ($sharp -gt 0) { $m = [Math]::Min(13, [Math]::Max(3, 4 * $size + 1)); $post += ('unsharp={0}:{0}:{1}' -f $m, $sharp.ToString([Globalization.CultureInfo]::InvariantCulture)) }
        if ($Upscale -gt 1 -and [Math]::Max($w, $h) -le 1600) { $post += "scale=iw*${Upscale}:ih*${Upscale}:flags=lanczos" }    # small plates only; a pano is big already
        $outDir = Split-Path $OutFile -Parent; if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
        if (Test-Path $OutFile) { Remove-Item $OutFile -Force }
        if ($OutFile -match '\.jpe?g$') {
            # -q:v 2: the film's grain survives (ffmpeg's default quality, used until 2026-12-05, left blocks).
            $vfArg = @(); if ($post.Count) { $vfArg = @('-vf', ($post -join ',')) }
            & $script:FfmpegPath -y -v error -i $tmp8 @vfArg -q:v 2 -update 1 $OutFile 2>&1 | Out-Null
        }
        elseif ($post.Count) { & $script:FfmpegPath -y -v error -i $tmp8 -vf ($post -join ',') -pix_fmt gray -update 1 $OutFile 2>&1 | Out-Null } else { Copy-Item -LiteralPath $tmp8 -Destination $OutFile }
        return (Test-Path $OutFile) -and ((Get-Item $OutFile).Length -gt 0)
    } finally {
        $ErrorActionPreference = $eap
        Remove-Item $tmp, $tmpIn, $tmp16, $tmp8 -Force -ErrorAction SilentlyContinue
    }
}

# The films of a visit day for the finding page: PNG, shown the way Dimaxis shows them.
# Same choice of films and same order as Export-VisitXraysSql.
function Export-VisitXraysHq {
    param([System.Data.Odbc.OdbcConnection]$Conn, [string]$PatientID, [string]$VisitDateYmd, [string]$OutDir, [string]$NamePrefix)
    $y = [int]$VisitDateYmd.Substring(0, 4); $m = [int]$VisitDateYmd.Substring(4, 2); $d = [int]$VisitDateYmd.Substring(6, 2)
    $safePid = $PatientID -replace "'", ""
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText = "SELECT IMAGENUMBER, IMAGETYPE, ROTANGLE, MIRRORVERT, MIRRORHORZ FROM IA_IMAGE_INFO WHERE PATIENTNUMBER = '$safePid' AND EXP_YEAR = $y AND EXP_MONTH = $m AND EXP_DAY = $d AND (IMAGETYPE LIKE 'XI%' OR IMAGETYPE LIKE 'XP%')"
    $rows = @(); $rdr = $cmd.ExecuteReader()
    try { while ($rdr.Read()) { $rows += @{ N = [int]$rdr['IMAGENUMBER']; Type = $rdr['IMAGETYPE'].ToString().Trim(); Rot = [int]$rdr['ROTANGLE']; MV = ([int]$rdr['MIRRORVERT'] -ne 0); MH = ([int]$rdr['MIRRORHORZ'] -ne 0) } } } finally { $rdr.Close() }
    if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $files = @()
    foreach ($r in ($rows | Sort-Object { $_.N })) {
        $tag = if ($r.Type.StartsWith('XP')) { 'PAN' } else { 'INTRA' }
        $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.TrimStart('0') }
        $outFile = Join-Path $OutDir ("{0}_{1}_{2}_m.png" -f $base, $tag, $r.N)    # _m: with the median and wide sharpening (the first day's PNGs had neither)
        if ([IO.File]::Exists($outFile) -and (New-Object IO.FileInfo($outFile)).Length -gt 0) { $files += $outFile; continue }
        $steps = Get-DimaxisDisplaySteps $Conn $safePid $r.N
        $dc = $Conn.CreateCommand(); $dc.CommandText = "SELECT IMAGEDATA FROM IA_IMAGE_DATA WHERE PATIENTNUMBER = '$safePid' AND IMAGENUMBER = $($r.N)"
        $dr = $dc.ExecuteReader(); $bytes = $null
        try { if ($dr.Read()) { $bytes = [byte[]]$dr['IMAGEDATA'] } } finally { $dr.Close() }
        if ($bytes -and (Convert-DimaxisImageBytesHq -SourceBytes $bytes -OutFile $outFile -RotAngle $r.Rot -MirrorVert $r.MV -MirrorHorz $r.MH -Steps $steps)) { $files += $outFile }
    }
    return $files
}
