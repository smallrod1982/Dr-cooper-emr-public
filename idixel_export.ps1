# idixel_export.ps1
# Films from Morita's i-Dixel (Cooper's TROPHY button opens them in ToiVIEW):
# periapicals and panoramics, read from its image share -- i-Dixel does not need
# to be open and its database password is not needed. Panoramics taken on the
# clinic's other machine, a RAY, are merged in (ray_pano_export.ps1), so the
# callers see one set of films. Used when site.xraySystem is "idixel"
# (site_config.ps1); same calling conventions as willmaster_export.ps1.
#
# Seen at the first clinic that uses it (2026-12-24, i-Dixel 2.150; the images
# are on another PC's share, user_net.3dxdb):
#   - Photo\<10 digits>\<yyyyMMdd>_<nn>\<kind>_<nn>\Series_<nn>\<17 digits>.bmp
#     The 10 digits are Cooper's 9-digit 病歷編號 with a 0 in front (all but one
#     of 7,046 folders). 419 of 420 patient-days of the last 60 days have a
#     Cooper visit of that patient on that date.
#   - <kind>: Camera and IntraOral = periapicals (8-bit gray BMP), PanoramaPlus
#     and Panorama = panoramics (2773x1504). CT and OtherImage are never exported.
#   - About 1 file in 200 of those is not an 8-bit gray BMP (a colour picture, a
#     JPEG named .bmp: something imported). It may not be a film, so it is not
#     exported, only mentioned (Odd).
#   - About 2 periapicals in 100 were turned or mirrored in i-Dixel after they
#     were taken (a plate scanned back to front). The BMP keeps the ORIGINAL
#     picture -- left and right swapped; only the thumbnail, at the same path
#     under Thumbnail\, shows it as i-Dixel does. So each film is compared with
#     its thumbnail and turned the same way (Get-IDixelTransform).
#   - No tooth numbers and no 片套 can be read without the database.
#
# Things a person has to know (RAY could not be searched, a picture left out,
# a film turned) are collected on the connection: Receive-IDixelNotes.
#
# Usage:
#   . .\idixel_export.ps1
#   $conn = Connect-IDixelFilms
#   Export-IDixelVisitFilms -Conn $conn -PatientID "000000000" -VisitDateYmd "20261224" -OutDir "$PWD\xray_staging\test"
#   Export-IDixelVisitPano  -Conn $conn -PatientID "000000000" -VisitDateYmd "20261224" -OutDir "$PWD\xray_staging\test" -AllowOlder
#   Receive-IDixelNotes $conn

. "$PSScriptRoot\site_config.ps1"
. "$PSScriptRoot\dicomlib.ps1"
. "$PSScriptRoot\ray_pano_export.ps1"

# A full-mouth set (Get-IDixelFmxSet): this many periapicals on one day. Without
# tooth numbers the count is all there is to go by, so it is the full 14 films
# the clinic rule names (nhi_rules.ps1), and the visit asks for a check.
$script:IDixelFmxMinFilms = 14

Add-Type -AssemblyName System.Drawing
if (-not ('IDixelFilm.Compare' -as [type])) {
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
namespace IDixelFilm {
    public static class Compare {
        const int N = 32;
        // The picture shrunk to N x N gray values.
        static double[] Gray(Image src) {
            using (var b = new Bitmap(N, N)) {
                using (var g = Graphics.FromImage(b)) { g.InterpolationMode = InterpolationMode.HighQualityBilinear; g.DrawImage(src, 0, 0, N, N); }
                var o = new double[N * N];
                for (int y = 0; y < N; y++) for (int x = 0; x < N; x++) { var c = b.GetPixel(x, y); o[y * N + x] = (c.R + c.G + c.B) / 3.0; }
                return o;
            }
        }
        // Transform t (System.Drawing.RotateFlipType 0-7: turn clockwise t%4 quarters, then mirror left-right when t > 3).
        static double[] Turn(double[] a, int t) {
            var o = new double[N * N];
            for (int y = 0; y < N; y++) for (int x = 0; x < N; x++) {
                int nx = x, ny = y;
                for (int k = 0; k < t % 4; k++) { int q = nx; nx = N - 1 - ny; ny = q; }
                if (t > 3) nx = N - 1 - nx;
                o[ny * N + nx] = a[y * N + x];
            }
            return o;
        }
        static double Corr(double[] a, double[] b) {
            double ma = 0, mb = 0; int n = a.Length;
            for (int i = 0; i < n; i++) { ma += a[i]; mb += b[i]; }
            ma /= n; mb /= n;
            double sab = 0, saa = 0, sbb = 0;
            for (int i = 0; i < n; i++) { double x = a[i] - ma, y = b[i] - mb; sab += x * y; saa += x * x; sbb += y * y; }
            return (saa == 0 || sbb == 0) ? 0 : sab / Math.Sqrt(saa * sbb);
        }
        // { best transform, its likeness to the thumbnail, the likeness with no transform }
        public static double[] Best(string film, string thumbnail) {
            double[] f, t;
            using (var i = Image.FromFile(film)) f = Gray(i);
            using (var i = Image.FromFile(thumbnail)) t = Gray(i);
            int best = 0; double bv = -2, upright = 0;
            for (int k = 0; k < 8; k++) { double c = Corr(Turn(f, k), t); if (k == 0) upright = c; if (c > bv) { bv = c; best = k; } }
            return new double[] { best, bv, upright };
        }
    }
}
'@
}

function Connect-IDixelFilms {
    $root = [string]$script:Site.IDixelPhotoRoot
    if (-not $root) { throw '這台電腦找不到 i-Dixel 的影像資料夾（沒有 i-Dixel 的資料來源設定）。請在「位置設定」填影像主機，或按「選影像資料夾…」選。' }
    if (-not [IO.Directory]::Exists($root)) { throw "連不到 i-Dixel 的影像資料夾（$root）。請確認存片的那台電腦有開機、網路通；第一次使用時，先在檔案總管開一次這個位置並記住帳密。" }
    $conn = [pscustomobject]@{ Root = $root; UseRay = ($script:Site.RayPano -ne 'none'); RayError = ''; RayFailedAt = [datetime]::MinValue; Notes = (New-Object System.Collections.Generic.List[string]) }
    if ($conn.UseRay) { try { Test-RaySource } catch { $conn.RayError = [string]$_.Exception.Message; $conn.RayFailedAt = Get-Date } }
    return $conn
}

function Add-IDixelNote($Conn, [string]$Text) { if (-not $Conn.Notes.Contains($Text)) { $Conn.Notes.Add($Text) } }
# The notes collected since the last call (and forgets them).
function Receive-IDixelNotes($Conn) {
    $out = $Conn.Notes.ToArray(); $Conn.Notes.Clear()
    return $out
}
# Which system an exported file came from, by its name.
function Get-IDixelFileSource([string]$File) { if ($File -match '_PAN_\d{8}_R\d+\.jpg$') { 'RAY' } else { 'i-Dixel' } }

# An 8-bit gray BMP, by its first bytes.
function Test-IDixelGrayBmp([string]$Path) {
    $b = New-Object byte[] 30
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try { $n = $fs.Read($b, 0, 30) } finally { $fs.Close() }
    return ($n -eq 30 -and $b[0] -eq 0x42 -and $b[1] -eq 0x4D -and [BitConverter]::ToInt16($b, 28) -eq 8)
}

# The films of one patient, newest first: panoramic (i-Dixel and RAY) and/or
# intra-oral ($Kinds: 'PAN', 'INTRA'), of one day ($DateYmd) or of all days.
function Get-IDixelFilms {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [string[]]$Kinds = @('PAN', 'INTRA'),
        [string]$DateYmd
    )
    $id = $PatientID.Trim()
    if ($id -notmatch '^[0-9]{1,10}$') { throw '病歷編號格式不正確（只接受數字）。' }
    if ($DateYmd -and $DateYmd -notmatch '^[0-9]{8}$') { throw '日期格式不正確（要 yyyyMMdd）。' }
    $films = New-Object System.Collections.Generic.List[object]
    $dir = Join-Path $Conn.Root $id.PadLeft(10, '0')
    if ([IO.Directory]::Exists($dir)) {
        foreach ($day in [IO.Directory]::GetDirectories($dir)) {
            if ([IO.Path]::GetFileName($day) -notmatch '^(\d{8})_(\d+)$') { continue }
            $date = $Matches[1]; $seq = [int]$Matches[2]
            if ($DateYmd -and $date -ne $DateYmd) { continue }
            foreach ($m in [IO.Directory]::GetDirectories($day)) {
                $kind = switch -Regex ([IO.Path]::GetFileName($m)) { '^(Camera|IntraOral)_\d+$' { 'INTRA' } '^Panorama(Plus)?_\d+$' { 'PAN' } }
                if (-not $kind -or $Kinds -notcontains $kind) { continue }
                foreach ($file in [IO.Directory]::GetFiles($m, '*.bmp', [IO.SearchOption]::AllDirectories)) {
                    $stem = [IO.Path]::GetFileNameWithoutExtension($file)
                    if ($stem -notmatch '^\d{8}(\d{9})$') { Add-IDixelNote $Conn "i-Dixel $date 有檔名不認得的影像，沒有列出，請在 TROPHY 看"; continue }
                    $films.Add([pscustomobject]@{ Kind = $kind; Date = $date; Time = $Matches[1]; Id = ('{0}{1:D2}' -f $Matches[1], ($seq % 100)); Source = $file; From = 'M'; Odd = (-not (Test-IDixelGrayBmp $file)) })
                }
            }
        }
    } elseif (-not [IO.Directory]::Exists($Conn.Root)) { throw "連不到 i-Dixel 的影像資料夾（$($Conn.Root)），請確認存片的那台電腦有開機、網路通。" }

    if ($Kinds -contains 'PAN' -and $Conn.UseRay) {
        # RAY failing must not take i-Dixel's films away, but it must be said: most
        # panoramics are in RAY. A failed connection is tried again after a minute.
        if ($Conn.RayError -and ((Get-Date) - $Conn.RayFailedAt).TotalSeconds -ge 60) { $Conn.RayError = '' }
        if (-not $Conn.RayError) {
            try {
                foreach ($r in @(Get-RayPanoFilms -PatientID $id -DateYmd $DateYmd)) { $films.Add($r) }
                $old = Get-RayListWarning; if ($old) { Add-IDixelNote $Conn "⚠ $old" }
            }
            catch {
                $msg = [string]$_.Exception.Message
                if ($msg -like '*不只一位病患*') { Add-IDixelNote $Conn "⚠ RAY 環口片沒有列出：$msg" } else { $Conn.RayError = $msg; $Conn.RayFailedAt = Get-Date }
            }
        }
        if ($Conn.RayError) { Add-IDixelNote $Conn "⚠ RAY 環口片還沒查（$($Conn.RayError)），這位病患在 RAY 可能有環口片" }
    }
    return @($films | Sort-Object Date, Time, Id -Descending)
}

# How i-Dixel shows this film compared with the file: @{ Transform (0 = as it
# is; RotateFlipType); Note }. Only a clear difference is acted on.
function Get-IDixelTransform([string]$Film, [string]$Root) {
    $share = Split-Path $Root -Parent
    $thumb = [IO.Path]::ChangeExtension((Join-Path (Join-Path $share 'Thumbnail') $Film.Substring($Root.TrimEnd('\').Length + 1)), '.jpg')
    $unsure = '方向可能在 i-Dixel 調整過，沒辦法確定，請對照 TROPHY（注意左右）'
    if (-not [IO.File]::Exists($thumb)) { return @{ Transform = 0; Note = '找不到 i-Dixel 的縮圖，沒辦法核對方向，請對照 TROPHY（注意左右）' } }
    try { $r = [IDixelFilm.Compare]::Best($Film, $thumb) } catch { return @{ Transform = 0; Note = $unsure } }
    if ($r[0] -eq 0) { return @{ Transform = 0; Note = $(if ($r[1] -lt 0.8) { $unsure } else { '' }) } }
    if ($r[1] -ge 0.8 -and ($r[1] - $r[2]) -ge 0.2) { return @{ Transform = [int]$r[0]; Note = '已照 i-Dixel 顯示的方向轉正，請對照 TROPHY 確認左右' } }
    return @{ Transform = 0; Note = $unsure }
}

# What to say beside an exported film about its direction ('' = nothing).
$script:IDixelNoteByFile = @{}
function Get-IDixelFilmNote([string]$File) { return [string]$script:IDixelNoteByFile[[IO.Path]::GetFileName([string]$File).ToUpper()] }

# Writes the given films (Get-IDixelFilms rows) into $OutDir as JPEG; returns
# the paths. The name says what the film is, when it was taken and where from:
#   <prefix>_INTRA_<yyyyMMdd>_M<number>.jpg   <prefix>_PAN_<yyyyMMdd>_M<number>.jpg   i-Dixel (Morita)
#   <prefix>_PAN_<yyyyMMdd>_R<number>.jpg                                             RAY
# The last digit of an i-Dixel number is the way the film was turned (0 = not),
# so a film turned in i-Dixel later is exported anew instead of reusing the old file.
function Export-IDixelFilmRows {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$PatientID, $Films, [Parameter(Mandatory)][string]$OutDir, [string]$NamePrefix)
    $Films = @($Films | Where-Object { $_ })
    if ($Films.Count -eq 0) { return @() }
    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $fullOutDir = (Resolve-Path -LiteralPath $OutDir).ProviderPath
    $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.Trim().TrimStart('0') }
    $exported = @()
    foreach ($f in $Films) {
        $what = "$(if ($f.From -eq 'R') { 'RAY' } else { 'i-Dixel' }) $($f.Date) 的$(if ($f.Kind -eq 'PAN') { '環口片' } else { '根尖片' })"
        if ($f.Odd) { Add-IDixelNote $Conn "$what 有格式不同的影像，沒有列出，請在 TROPHY 確認是不是 X 光片"; continue }
        try {
            if (-not [IO.File]::Exists($f.Source)) { throw '找不到影像檔' }
            $turn = @{ Transform = 0; Note = '' }
            if ($f.From -eq 'M') { $turn = Get-IDixelTransform $f.Source $Conn.Root }
            $outFile = Join-Path $fullOutDir ('{0}_{1}_{2}_{3}{4}{5}.jpg' -f $base, $f.Kind, $f.Date, $f.From, $f.Id, $(if ($f.From -eq 'M') { $turn.Transform } else { '' }))
            if ($turn.Note) { $script:IDixelNoteByFile[[IO.Path]::GetFileName($outFile).ToUpper()] = $turn.Note }
            # Converted on an earlier run: a film does not change once taken.
            if (-not ([IO.File]::Exists($outFile) -and (New-Object IO.FileInfo($outFile)).Length -gt 0)) {
                if ($turn.Transform -eq 0) { ConvertTo-PanoJpeg -SourceFile $f.Source -OutFile $outFile }
                else {
                    $img = [Drawing.Image]::FromFile($f.Source)
                    try { $img.RotateFlip([Drawing.RotateFlipType]$turn.Transform); [EzDentDicom.Converter]::SaveJpeg($img, $outFile, 92) } finally { $img.Dispose() }
                }
            }
            $exported += $outFile
        } catch {
            Write-Warning "$what 沒有匯出：$($_.Exception.Message)"
            Add-IDixelNote $Conn "⚠ $what 沒有匯出：$($_.Exception.Message)"
        }
    }
    return $exported
}

# The periapical and panoramic films of $PatientID taken on $VisitDateYmd
# (yyyyMMdd), as JPEG in $OutDir; returns the paths, in the order they were taken.
function Export-IDixelVisitFilms {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$VisitDateYmd,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$NamePrefix
    )
    $films = @(Get-IDixelFilms -Conn $Conn -PatientID $PatientID -DateYmd $VisitDateYmd)
    [Array]::Reverse($films)
    return (Export-IDixelFilmRows -Conn $Conn -PatientID $PatientID -Films $films -OutDir $OutDir -NamePrefix $NamePrefix)
}

# The panoramic film(s) for a visit, from i-Dixel and RAY together; same choice
# as Export-VisitPanoSql (ezdent_pano_sql.ps1): the films of the visit date, and
# with -AllowOlder the closest earlier date, or failing that the closest later one.
function Export-IDixelVisitPano {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$VisitDateYmd,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$NamePrefix,
        [switch]$AllowOlder
    )
    $images = @(Get-IDixelFilms -Conn $Conn -PatientID $PatientID -Kinds 'PAN')    # newest first
    $usable = @($images | Where-Object { -not $_.Odd })
    $selected = @($images | Where-Object { $_.Date -eq $VisitDateYmd })
    if (@($selected | Where-Object { -not $_.Odd }).Count -eq 0 -and $AllowOlder -and $usable.Count -gt 0) {
        $pick = $usable | Where-Object { $_.Date -lt $VisitDateYmd } | Select-Object -First 1
        if (-not $pick) { $pick = $usable[-1] }
        $selected = @($usable | Where-Object { $_.Date -eq $pick.Date })
    }
    if ($selected.Count -eq 0) { return @() }
    return (Export-IDixelFilmRows -Conn $Conn -PatientID $PatientID -Films $selected -OutDir $OutDir -NamePrefix $NamePrefix)
}

# The panoramic film(s) of the closest date before $BeforeYmd.
function Export-IDixelEarlierPano {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$PatientID, [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$BeforeYmd, [Parameter(Mandatory)][string]$OutDir, [string]$NamePrefix)
    $older = @(Get-IDixelFilms -Conn $Conn -PatientID $PatientID -Kinds 'PAN' | Where-Object { -not $_.Odd -and $_.Date -lt $BeforeYmd })    # newest first
    if ($older.Count -eq 0) { return @() }
    return (Export-IDixelFilmRows -Conn $Conn -PatientID $PatientID -Films @($older | Where-Object { $_.Date -eq $older[0].Date }) -OutDir $OutDir -NamePrefix $NamePrefix)
}

# Periapicals from before the visit, which may hold a root canal's pre-op film:
# those of the last $MaxDates dates within $MaxAgeDays. (Third clinic, Nov 2026:
# the pre-op film attached was from the 1st, 2nd or 3rd date back, 4-336 days old.)
# i-Dixel gives no tooth numbers, so a person has to see that it is the same tooth.
# A full-mouth set is left out: too many films to look through.
function Export-IDixelEarlierPeriapicals {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$PatientID, [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$BeforeYmd, [Parameter(Mandatory)][string]$OutDir, [string]$NamePrefix, [int]$MaxDates = 3, [int]$MaxAgeDays = 365)
    $oldest = [datetime]::ParseExact($BeforeYmd, 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture).AddDays(-$MaxAgeDays).ToString('yyyyMMdd')
    $days = @(Get-IDixelFilms -Conn $Conn -PatientID $PatientID -Kinds 'INTRA' | Where-Object { -not $_.Odd -and $_.Date -lt $BeforeYmd -and $_.Date -ge $oldest } |
        Group-Object Date | Where-Object { $_.Count -lt $script:IDixelFmxMinFilms } | Sort-Object Name -Descending | Select-Object -First $MaxDates)
    $films = @($days | ForEach-Object { $_.Group | Sort-Object Time, Id })
    return (Export-IDixelFilmRows -Conn $Conn -PatientID $PatientID -Films $films -OutDir $OutDir -NamePrefix $NamePrefix)
}

# A full-mouth set of periapicals: the newest day, on or before $OnOrBeforeYmd
# and at most $MaxAgeDays before it, with $script:IDixelFmxMinFilms or more.
# Returns @{ Date (yyyyMMdd); Films (in the order they were taken) } or $null.
function Get-IDixelFmxSet {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$OnOrBeforeYmd,
        [int]$MaxAgeDays = 365
    )
    $oldest = [datetime]::ParseExact($OnOrBeforeYmd, 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture).AddDays(-$MaxAgeDays).ToString('yyyyMMdd')
    $films = @(Get-IDixelFilms -Conn $Conn -PatientID $PatientID -Kinds 'INTRA' | Where-Object { -not $_.Odd -and $_.Date -le $OnOrBeforeYmd -and $_.Date -ge $oldest })
    $day = $films | Group-Object Date | Where-Object { $_.Count -ge $script:IDixelFmxMinFilms } | Sort-Object Name -Descending | Select-Object -First 1
    if (-not $day) { return $null }
    return @{ Date = $day.Name; Films = @($day.Group | Sort-Object Time, Id) }
}
