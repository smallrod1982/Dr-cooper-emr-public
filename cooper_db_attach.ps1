# cooper_db_attach.ps1
# Attaches an image to a visit by writing Cooper's own files/table directly,
# instead of driving the "選取圖檔" screen. Must run in 32-bit PowerShell
# (the Microsoft VFP OLE DB provider is 32-bit only).
#
# What Cooper's own "選取圖檔" does, measured from records it wrote itself
# (2026-11-28, see README "直接寫入圖檔資料表"), and what this reproduces:
#   1. copies the file into the visit's image folder, file name lower-cased
#   2. writes a 150px-high JPEG thumbnail to PREVIEW\<UPPER-CASED NAME>
#   3. appends one E_rc13 row: 檔名 upper-cased, FILE_PATH, FILE_SIZE,
#      FILE_DATE (file's modified time, ROC date, 2-second DOS rounding),
#      O_IKEY = the visit's own E_rc11.O_IKEY (a foreign key, NOT a running
#      number), FDI = 牙位 of the highlighted treatment line, everything else
#      blank -- except that some Cooper versions fill in PIC_TYPE, 建檔日期 and
#      操作電腦 at once (cooper_compat.ps1 Get-CooperRowStyle).
# E_rc11 is never written here: Cooper itself leaves its counters untouched
# for these rows, and the E_rc13 row is what the attachment list shows.
#
# The E_rc13 trio (DBF/CDX/FPT) is copied to cooper_backup\<timestamp>\ before
# the first write of every run. Old ones are cleared after a new one is made:
# the newest 30 and everything from the last 14 days stay (Remove-OldCooperBackups).

Add-Type -AssemblyName System.Drawing
. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"

. "$PSScriptRoot\site_config.ps1"
$script:CooperDataRoot = $script:Site.CooperDataRoot
$script:CooperBackupRoot = "$PSScriptRoot\cooper_backup"
$script:CooperBackupDone = @{}
. "$PSScriptRoot\cooper_compat.ps1"

function Assert-CooperDbAttach32Bit {
    if ([IntPtr]::Size -ne 4) {
        throw "cooper_db_attach.ps1 必須用 32-bit PowerShell 執行（C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe），VFP 驅動只有 32-bit。"
    }
}

function Open-CooperVfpConnection {
    param([Parameter(Mandatory)][string]$Root)
    Assert-CooperDbAttach32Bit
    $conn = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$Root;Collating Sequence=machine;")
    $conn.Open()
    return $conn
}

# Copies E_rc13.DBF/.CDX/.FPT aside, once per run per folder. The DBF copy is
# checked against its own header (record count x record length) so a copy
# taken in the middle of someone else's write is retried rather than kept.
function Backup-CooperAttachmentTable {
    param([string]$Root = $script:CooperDataRoot)
    if ($script:CooperBackupDone.ContainsKey($Root)) { return $script:CooperBackupDone[$Root] }

    $dest = Join-Path $script:CooperBackupRoot (Get-Date -Format 'yyyyMMdd_HHmmss')
    New-Item -ItemType Directory -Path $dest -Force | Out-Null
    $files = @(Get-ChildItem -LiteralPath $Root -File | Where-Object { $_.Name -match '^e_rc13\.(dbf|cdx|fpt)$' })
    if (@($files | Where-Object { $_.Extension -ieq '.dbf' }).Count -ne 1) { throw "在 $Root 找不到 E_rc13.DBF，無法備份。" }

    $ok = $false
    for ($attempt = 1; $attempt -le 3 -and -not $ok; $attempt++) {
        foreach ($f in $files) { Copy-Item -LiteralPath $f.FullName -Destination (Join-Path $dest $f.Name) -Force }
        $dbf = Get-ChildItem -LiteralPath $dest -File | Where-Object { $_.Extension -ieq '.dbf' } | Select-Object -First 1
        $hdr = New-Object byte[] 32
        $fs = [IO.File]::OpenRead($dbf.FullName)
        try { [void]$fs.Read($hdr, 0, 32) } finally { $fs.Close() }
        $expected = [long][BitConverter]::ToUInt16($hdr, 8) + [long][BitConverter]::ToInt32($hdr, 4) * [BitConverter]::ToUInt16($hdr, 10)
        if ($dbf.Length -eq $expected -or $dbf.Length -eq ($expected + 1)) { $ok = $true } else { Start-Sleep -Seconds 2 }
    }
    if (-not $ok) { throw "E_rc13.DBF 備份三次都跟檔頭記錄數對不上（可能一直有人在寫入），沒有進行任何寫入。備份資料夾：$dest" }

    $info = "來源：$Root`r`n時間：$(Get-Date -Format 'yyyy/MM/dd HH:mm:ss')`r`n" + (($files | ForEach-Object { "$($_.Name)  $($_.Length) bytes" }) -join "`r`n")
    [IO.File]::WriteAllText((Join-Path $dest 'backup_info.txt'), $info, (New-Object Text.UTF8Encoding($true)))
    $script:CooperBackupDone[$Root] = $dest
    # Only once the new backup is complete; a failure here must never stop an upload.
    try { [void](Remove-OldCooperBackups) } catch { Write-Host "清理舊備份時發生問題（不影響上傳）：$($_.Exception.Message)" -ForegroundColor Yellow }
    return $dest
}

# Old backups (2026-11-29, agreed by the clinic: 只留最近 30 份). One backup is
# about 60 MB and one is made per run that uploads, so nothing was ever freed.
# Removed: a folder directly under cooper_backup that
#   - this script made: its name is exactly a timestamp (yyyyMMdd_HHmmss) and
#     it holds backup_info.txt and nothing but E_rc13 files, and
#   - is not among the newest $script:CooperBackupKeep such folders, and
#   - is more than $script:CooperBackupMinDays days old (a day of repeated
#     test runs cannot push out a recent backup).
# Anything else there is never touched: attach_log.csv, folders named by hand
# (e.g. 20261128_204353_before_generate).
$script:CooperBackupKeep = 30
$script:CooperBackupMinDays = 14
function Remove-OldCooperBackups {
    param([string]$BackupRoot = $script:CooperBackupRoot, [int]$Keep = $script:CooperBackupKeep, [int]$MinDays = $script:CooperBackupMinDays)
    $removed = @()
    if (-not (Test-Path -LiteralPath $BackupRoot)) { return $removed }
    $mine = @(Get-ChildItem -LiteralPath $BackupRoot -Directory | Where-Object { $_.Name -match '^\d{8}_\d{6}$' } | Sort-Object Name -Descending)
    if ($mine.Count -le $Keep) { return $removed }
    $cut = (Get-Date).AddDays(-$MinDays)
    foreach ($d in ($mine | Select-Object -Skip $Keep)) {
        $taken = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($d.Name, 'yyyyMMdd_HHmmss', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$taken)) { continue }
        if ($taken -gt $cut) { continue }
        $inside = @(Get-ChildItem -LiteralPath $d.FullName -Force)
        if (@($inside | Where-Object { $_.Name -ieq 'backup_info.txt' }).Count -ne 1) { continue }
        if (@($inside | Where-Object { $_.PSIsContainer -or $_.Name -notmatch '^(backup_info\.txt|e_rc13\.(dbf|cdx|fpt))$' }).Count -gt 0) { continue }
        Remove-Item -LiteralPath $d.FullName -Recurse -Force
        $removed += $d.Name
    }
    if ($removed.Count) { Write-Host ("已清掉 {0} 份舊的圖檔資料表備份（保留最近 {1} 份，以及 {2} 天內的全部）。" -f $removed.Count, $Keep, $MinDays) }
    return $removed
}

# ---- one set of lookups for a whole upload click (2026-11-29) ----
# Every image used to read E_rc11 (146 MB), E_rc12 (96 MB) and E_rc13 (56 MB)
# over the network for itself: four table reads, 3-4 seconds, per image. An
# upload click now reads each table once for all its visits
# (Start-CooperLookupBatch) and the functions below answer from that.
# What keeps it as safe as reading every time:
#   - while it is in use the header of each table (record count, last-update
#     date, file length) is compared, once a second, with what it was when the
#     batch was read; any difference -- e.g. 「1.資料轉入選取」 run in Cooper
#     meanwhile -- and the batch is read again. A batch older than two minutes
#     is read again too. (Reading per image left 2-3 seconds between the
#     lookup and the write as well.)
#   - the image folder is still looked up, and the "same file already there"
#     test still made, live for every image;
#   - the row is still read back from E_rc13 after every single write, with
#     the independent reader. That check is not batched.
# Without a batch (the replay test, 自己選檔案, 撤回) everything reads live as before.
$script:CooperLookup = $null
$script:CooperLookupMaxAgeSeconds = 120

# Record count + last-update date from the header, and the length as the open
# handle reports it (a directory listing can lag behind while Cooper has the table open).
function Get-DbfStamp {
    param([Parameter(Mandatory)][string]$Path)
    $hdr = New-Object byte[] 12
    $fs = New-Object IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try { [void]$fs.Read($hdr, 0, 12); $len = $fs.Length } finally { $fs.Close() }
    return ([BitConverter]::ToString($hdr) + '/' + $len)
}

function Start-CooperLookupBatch {
    param([Parameter(Mandatory)][AllowEmptyCollection()][string[]]$VisitKeys, [string]$ReadRoot = $script:CooperDataRoot, [string]$WriteRoot = $script:CooperDataRoot)
    $script:CooperLookup = $null
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($VisitKeys | Where-Object { $_ }))
    if ($keys.Count -eq 0) { return }
    $p11 = Join-Path $ReadRoot 'E_rc11.DBF'; $p12 = Join-Path $ReadRoot 'E_rc12.DBF'; $p13 = Join-Path $WriteRoot 'E_rc13.DBF'
    # Stamps first: a change made while a table is being read shows up as a difference at the next use.
    $b = @{ ReadRoot = $ReadRoot; WriteRoot = $WriteRoot; Keys = $keys; LoadedAt = (Get-Date); CheckedAt = (Get-Date)
            Stamp11 = (Get-DbfStamp $p11); Stamp12 = (Get-DbfStamp $p12); Stamp13 = (Get-DbfStamp $p13)
            Visits = @{}; OIKeys = [System.Collections.Generic.HashSet[string]]::new(); Lines = @{}; Attached = @{} }
    foreach ($r in [FastDbf]::Scan($p11, [string[]]@('病歷編號', '就診次數', 'O_IKEY', '就醫日期', '姓名', '產生日期'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $b.Visits.ContainsKey($k)) { $b.Visits[$k] = New-Object System.Collections.ArrayList }
        [void]$b.Visits[$k].Add($r); [void]$b.OIKeys.Add("$([int]$r[2])")
    }
    if ($b.OIKeys.Count -gt 0) {
        foreach ($r in [FastDbf]::Scan($p12, [string[]]@('O_IKEY', '代號', '牙位', 'X_RAY'), $null, $null, $null, [string[]]@('O_IKEY'), $b.OIKeys)) {
            $k = "$([int]$r[0])"
            if (-not $b.Lines.ContainsKey($k)) { $b.Lines[$k] = New-Object System.Collections.ArrayList }
            [void]$b.Lines[$k].Add([pscustomobject]@{ Code = $r[1].Trim(); Tooth = $r[2].Trim(); XRay = $r[3].Trim() })
        }
    }
    foreach ($r in [FastDbf]::Scan($p13, [string[]]@('病歷編號', '就診次數', '檔名'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $b.Attached.ContainsKey($k)) { $b.Attached[$k] = [System.Collections.Generic.HashSet[string]]::new() }
        [void]$b.Attached[$k].Add($r[2].Trim().ToUpper())
    }
    $script:CooperLookup = $b
}
function Stop-CooperLookupBatch { $script:CooperLookup = $null }

# The batch, if there is one for this root and it is still current (read again
# when a table changed underneath it); $null means "read live".
function Get-CooperLookupBatch {
    param([string]$ReadRoot, [string]$WriteRoot)
    $b = $script:CooperLookup
    if (-not $b) { return $null }
    if ($ReadRoot -and $b.ReadRoot -ne $ReadRoot) { return $null }
    if ($WriteRoot -and $b.WriteRoot -ne $WriteRoot) { return $null }
    $now = Get-Date
    $stale = ($now - $b.LoadedAt).TotalSeconds -gt $script:CooperLookupMaxAgeSeconds
    # One image asks three times within a few milliseconds; the three headers are
    # looked at once a second (each look is three file opens over the network).
    if (-not $stale -and ($now - $b.CheckedAt).TotalSeconds -ge 1) {
        $stale = ((Get-DbfStamp (Join-Path $b.ReadRoot 'E_rc11.DBF')) -ne $b.Stamp11) -or ((Get-DbfStamp (Join-Path $b.ReadRoot 'E_rc12.DBF')) -ne $b.Stamp12) -or
                 ((Get-DbfStamp (Join-Path $b.WriteRoot 'E_rc13.DBF')) -ne $b.Stamp13)
        $b.CheckedAt = $now
    }
    if ($stale) { Start-CooperLookupBatch -VisitKeys ([string[]]@($b.Keys)) -ReadRoot $b.ReadRoot -WriteRoot $b.WriteRoot; $b = $script:CooperLookup }
    return $b
}

# The visit's row in Cooper's upload list (E_rc11). Throws unless exactly one.
function Get-CooperVisitInfo {
    param([Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo, [string]$ReadRoot = $script:CooperDataRoot)
    $key = "$PatientId|$VisitNo"
    $b = Get-CooperLookupBatch -ReadRoot $ReadRoot
    if ($b -and $b.Keys.Contains($key)) {
        $rows = @(); if ($b.Visits.ContainsKey($key)) { $rows = @($b.Visits[$key].ToArray()) }
    } else {
        $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($key))
        $rows = @([FastDbf]::Scan((Join-Path $ReadRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', 'O_IKEY', '就醫日期', '姓名', '產生日期'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys))
    }
    if ($rows.Count -eq 0) { throw "病歷 $PatientId 第 $VisitNo 次不在 Cooper 的上傳清單（E_rc11）裡，需要先對該就診日期執行「1.資料轉入選取」。" }
    if ($rows.Count -gt 1) { throw "病歷 $PatientId 第 $VisitNo 次在 E_rc11 出現 $($rows.Count) 筆，無法確定要掛在哪一筆，沒有寫入。" }
    $r = $rows[0]
    return [pscustomobject]@{ PatientId = $r[0].Trim(); VisitNo = [int]$r[1]; OIKey = [int]$r[2]; RocDate = $r[3].Trim(); Name = $r[4].Trim(); BatchDate = $r[5].Trim() }
}

function Get-CooperTreatmentLines {
    param([Parameter(Mandatory)][int]$OIKey, [string]$ReadRoot = $script:CooperDataRoot)
    $b = Get-CooperLookupBatch -ReadRoot $ReadRoot
    if ($b -and $b.OIKeys.Contains("$OIKey")) {
        if ($b.Lines.ContainsKey("$OIKey")) { return @($b.Lines["$OIKey"].ToArray()) }
        return @()
    }
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$OIKey"))
    $rows = [FastDbf]::Scan((Join-Path $ReadRoot 'E_rc12.DBF'), [string[]]@('O_IKEY', '代號', '牙位', 'X_RAY'), $null, $null, $null, [string[]]@('O_IKEY'), $keys)
    return @($rows | ForEach-Object { [pscustomobject]@{ Code = $_[1].Trim(); Tooth = $_[2].Trim(); XRay = $_[3].Trim() } })
}

function Get-CooperAttachmentRows {
    param([Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo, [string]$Root = $script:CooperDataRoot)
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$PatientId|$VisitNo"))
    $f = [string[]]@('病歷編號', '就診次數', '就醫日期', 'O_IKEY', '檔名', 'FILE_PATH', 'FILE_SIZE', 'FILE_DATE', 'PIC_TYPE', 'FDI')
    $rows = [FastDbf]::Scan((Join-Path $Root 'E_rc13.DBF'), $f, $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)
    return @($rows | ForEach-Object { [pscustomobject]@{ PatientId = $_[0].Trim(); VisitNo = [int]$_[1]; RocDate = $_[2].Trim(); OIKey = [int]$_[3]; FileName = $_[4].Trim(); FilePath = $_[5].Trim(); FileSize = [int]$_[6]; FileDate = $_[7]; PicType = $_[8].Trim(); FDI = $_[9].Trim() } })
}

# Cooper stores the file's modified time the way VFP reports it: ROC date,
# hour space-padded, seconds rounded UP to the next even second (DOS time).
function Format-CooperFileDate {
    param([Parameter(Mandatory)][datetime]$Time)
    $step = [long]20000000
    $ticks = [long]$Time.Ticks
    $rem = $ticks % $step
    if ($rem -ne 0) { $ticks += ($step - $rem) }
    $t = New-Object datetime $ticks
    return ('{0:D3}{1:D2}{2:D2}-{3,2}:{4:D2}:{5:D2}' -f ($t.Year - 1911), $t.Month, $t.Day, $t.Hour, $t.Minute, $t.Second)
}

function New-CooperPreview {
    param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Dest)
    $img = [System.Drawing.Image]::FromFile($Source)
    try {
        $h = 150
        $w = [Math]::Max(1, [int][Math]::Round($img.Width * $h / $img.Height, [MidpointRounding]::AwayFromZero))
        $bmp = New-Object System.Drawing.Bitmap($w, $h)
        try {
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            try {
                $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $g.DrawImage($img, 0, 0, $w, $h)
            } finally { $g.Dispose() }
            $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
            $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
            $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [int64]80)
            $bmp.Save($Dest, $codec, $ep)
        } finally { $bmp.Dispose() }
    } finally { $img.Dispose() }
}

function Find-CooperVisitFolder {
    param([Parameter(Mandatory)]$Visit, [Parameter(Mandatory)][string]$Root)
    $dateDir = Join-Path (Join-Path $Root $Visit.RocDate.Substring(0, 3)) $Visit.RocDate
    $suffix = '_{0}_{1:D3}' -f $Visit.PatientId, $Visit.VisitNo
    $hits = @()
    if (Test-Path -LiteralPath $dateDir) { $hits = @(Get-ChildItem -LiteralPath $dateDir -Directory | Where-Object { $_.Name.EndsWith($suffix) }) }
    if ($hits.Count -ne 1) { throw "在 $dateDir 找不到（或找到多個）結尾是 $suffix 的圖片資料夾，沒有寫入。Cooper 只會替需要附圖的就診建立這個資料夾。" }
    return $hits[0]
}

# Attaches $SourceFile to the visit as evidence for billing code $ForCode.
# -ReadRoot: where E_rc11/E_rc12 are looked up (always the real data, read-only).
# -WriteRoot: where E_rc13 and the image folder are written (the real data, or
#   an isolated copy for testing).
# -WhatIf: do every check and report what would be written, write nothing.
function Add-CooperAttachment {
    param(
        [Parameter(Mandatory)][string]$PatientId,
        [Parameter(Mandatory)][int]$VisitNo,
        [Parameter(Mandatory)][string]$SourceFile,
        [Parameter(Mandatory)][string]$ForCode,
        # Which line when the code is billed more than once with different teeth (34001C UALA and LL).
        [string]$ForTooth = '',
        [string]$ReadRoot = $script:CooperDataRoot,
        [string]$WriteRoot = $script:CooperDataRoot,
        # Only for the replay test: the style (and time, computer) of the row it writes again.
        $RowStyle,
        [switch]$WhatIf
    )
    Assert-CooperDbAttach32Bit
    # Real data only: refuse if Cooper or its tables changed since the last passing check (cooper_compat.ps1).
    if ($WriteRoot -eq $script:CooperDataRoot -and -not $WhatIf) { Assert-CooperCompatible }
    if (-not (Test-Path -LiteralPath $SourceFile -PathType Leaf)) { throw "找不到來源檔案：$SourceFile" }
    $src = Get-Item -LiteralPath $SourceFile
    if ($src.Extension -notmatch '^\.(jpg|jpeg)$') { throw "只支援 JPG 檔，這個檔案是 $($src.Extension)：$SourceFile" }

    $visit = Get-CooperVisitInfo -PatientId $PatientId -VisitNo $VisitNo -ReadRoot $ReadRoot
    $codeLines = @(Get-CooperTreatmentLines -OIKey $visit.OIKey -ReadRoot $ReadRoot | Where-Object { $_.Code -eq $ForCode })
    $line = @($codeLines | Where-Object { $ForTooth -and $_.Tooth -eq $ForTooth }) + $codeLines | Select-Object -First 1
    if (-not $line) { throw "這次就診（O_IKEY $($visit.OIKey)）的治療明細裡沒有代碼 $ForCode，沒有寫入。" }

    $folder = Find-CooperVisitFolder -Visit $visit -Root $WriteRoot
    $nameUpper = $src.Name.ToUpper()
    $destFile = Join-Path $folder.FullName $src.Name.ToLower()
    $previewDir = Join-Path $folder.FullName 'PREVIEW'
    $destPreview = Join-Path $previewDir $nameUpper
    # FILE_PATH is always written the way Cooper writes it, whichever root is in use.
    $filePathField = ('{0}\{1}\{2}\{3}\' -f $script:CooperDataRoot.ToUpper(), $visit.RocDate.Substring(0, 3), $visit.RocDate, $folder.Name)

    $big5 = [Text.Encoding]::GetEncoding(950)
    if ($big5.GetByteCount($nameUpper) -gt 100) { throw "檔名太長（超過 E_rc13 檔名欄位 100 bytes）：$nameUpper" }
    if ($big5.GetByteCount($filePathField) -gt 150) { throw "資料夾路徑太長（超過 FILE_PATH 欄位 150 bytes）：$filePathField" }

    # Same file name already recorded for this visit? From the batch when there is
    # one (kept current: see Get-CooperLookupBatch, and updated below after each
    # write); otherwise read now.
    $vkey = "$PatientId|$VisitNo"
    $batch = Get-CooperLookupBatch -ReadRoot $ReadRoot -WriteRoot $WriteRoot
    if ($batch -and $batch.Keys.Contains($vkey)) {
        $dup = $batch.Attached.ContainsKey($vkey) -and $batch.Attached[$vkey].Contains($nameUpper)
    } else {
        $batch = $null
        $existing = Get-CooperAttachmentRows -PatientId $PatientId -VisitNo $VisitNo -Root $WriteRoot
        $dup = @($existing | Where-Object { $_.FileName -ieq $nameUpper }).Count -gt 0
    }
    if ($dup) { throw "這次就診已經有同檔名的圖檔記錄（$nameUpper），沒有重複寫入。" }
    if (Test-Path -LiteralPath $destFile) { throw "圖片資料夾裡已經有同名檔案但沒有對應記錄：$destFile，請人工確認，沒有寫入。" }

    $record = [ordered]@{
        檔名 = $nameUpper; FDI = $line.Tooth; PIC_TYPE = ''; MEMO = ''; 已上傳 = ''
        就醫日期 = $visit.RocDate; 病歷編號 = $visit.PatientId; 就診次數 = $visit.VisitNo
        FILE_PATH = $filePathField; FILE_SIZE = [int]$src.Length; FILE_DATE = (Format-CooperFileDate $src.LastWriteTime)
        O_IKEY = $visit.OIKey; 建檔日期 = ''; 異動日期 = ''; 操作電腦 = ''
    }
    if (-not $RowStyle) { $RowStyle = Get-CooperRowStyle }
    if ($RowStyle.Style -eq 'stamped') {
        $record.PIC_TYPE = $RowStyle.PicType
        $record.建檔日期 = $(if ($RowStyle.Created) { $RowStyle.Created } else { Get-Date -Format 'yyyyMMddHHmmss' })
        $record.操作電腦 = $(if ($RowStyle.Computer) { $RowStyle.Computer } else { "$env:COMPUTERNAME # $env:USERNAME" })
        if ($big5.GetByteCount($record.操作電腦) -gt 30) { throw "電腦名稱加使用者名稱太長（超過 E_rc13 操作電腦欄位 30 bytes），沒有寫入。" }
    }
    if ($WhatIf) {
        return [pscustomobject]@{ Written = $false; Name = $visit.Name; DestFile = $destFile; Preview = $destPreview; Record = $record; Backup = $null }
    }

    $backup = Backup-CooperAttachmentTable -Root $WriteRoot
    $createdPreviewDir = $false
    try {
        Copy-Item -LiteralPath $src.FullName -Destination $destFile
        if (-not (Test-Path -LiteralPath $previewDir)) { New-Item -ItemType Directory -Path $previewDir | Out-Null; $createdPreviewDir = $true }
        New-CooperPreview -Source $destFile -Dest $destPreview

        $conn = Open-CooperVfpConnection -Root $WriteRoot
        try {
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = 'INSERT INTO E_rc13 (' + (($record.Keys) -join ', ') + ') VALUES (' + ((1..$record.Count | ForEach-Object { '?' }) -join ', ') + ')'
            foreach ($k in $record.Keys) { [void]$cmd.Parameters.AddWithValue($k, $record[$k]) }
            $n = $cmd.ExecuteNonQuery()
        } finally { $conn.Close() }
    } catch {
        # Undo only what this call created.
        if (Test-Path -LiteralPath $destPreview) { Remove-Item -LiteralPath $destPreview -Force }
        if ($createdPreviewDir -and (Test-Path -LiteralPath $previewDir)) { Remove-Item -LiteralPath $previewDir -Force }
        if (Test-Path -LiteralPath $destFile) { Remove-Item -LiteralPath $destFile -Force }
        throw "寫入失敗，已把這次複製的檔案移除，資料表沒有新增記錄：$($_.Exception.Message)"
    }

    # Read it back with the independent reader, not through the provider that wrote it.
    $after = @(Get-CooperAttachmentRows -PatientId $PatientId -VisitNo $VisitNo -Root $WriteRoot | Where-Object { $_.FileName -ieq $nameUpper })
    if ($after.Count -ne 1) { throw "寫入後用獨立讀取找到 $($after.Count) 筆 $nameUpper（應該剛好 1 筆），請人工檢查。備份在 $backup" }
    $a = $after[0]
    if ($a.OIKey -ne $visit.OIKey -or $a.FilePath -ne $filePathField -or $a.FileSize -ne [int]$src.Length -or $a.FDI -ne $line.Tooth) {
        throw "寫入後讀回的欄位跟預期不同，請人工檢查。備份在 $backup"
    }
    # The batch now knows about this row, and about the table as this write left it
    # (otherwise the next image would take our own write for somebody else's and read everything again).
    if ($batch -and [object]::ReferenceEquals($script:CooperLookup, $batch)) {
        if (-not $batch.Attached.ContainsKey($vkey)) { $batch.Attached[$vkey] = [System.Collections.Generic.HashSet[string]]::new() }
        [void]$batch.Attached[$vkey].Add($nameUpper)
        $batch.Stamp13 = Get-DbfStamp (Join-Path $WriteRoot 'E_rc13.DBF')
    }
    # Record which rows are this tool's, so the replay test never uses one as its "Cooper-written" reference.
    if ($WriteRoot -eq $script:CooperDataRoot) { Add-CooperAttachLog -PatientId $visit.PatientId -VisitNo $visit.VisitNo -FileName $nameUpper }
    return [pscustomobject]@{ Written = $true; Name = $visit.Name; DestFile = $destFile; Preview = $destPreview; Record = $record; Backup = $backup }
}

# Which of these visits ("病歷編號|就診次數") have been sent to the NHI: their images
# must not be taken back. Where Cooper leaves PIC_TYPE blank until then, a filled
# PIC_TYPE says so by itself; where it is filled in at once, E_rc11.已上傳 does.
function Get-CooperSentVisits([string[]]$VisitKeys) {
    $sent = [System.Collections.Generic.HashSet[string]]::new()
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($VisitKeys | Where-Object { $_ }))
    if ($keys.Count) { foreach ($r in [FastDbf]::Scan((Join-Path $script:CooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', '已上傳'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) { if ($r[2].Trim() -eq 'Y') { [void]$sent.Add("$($r[0].Trim())|$([int]$r[1])") } } }
    return ,$sent
}

# Takes back one attachment: marks its E_rc13 row deleted (the same soft delete
# VFP itself does) and removes the copied file and thumbnail. Exactly one live
# row must match, otherwise nothing is touched.
function Remove-CooperAttachment {
    param(
        [Parameter(Mandatory)][string]$PatientId,
        [Parameter(Mandatory)][int]$VisitNo,
        [Parameter(Mandatory)][string]$FileName,
        [string]$ReadRoot = $script:CooperDataRoot,
        [string]$WriteRoot = $script:CooperDataRoot
    )
    Assert-CooperDbAttach32Bit
    if ($WriteRoot -eq $script:CooperDataRoot) { Assert-CooperCompatible }
    $nameUpper = $FileName.ToUpper()
    $rows = @(Get-CooperAttachmentRows -PatientId $PatientId -VisitNo $VisitNo -Root $WriteRoot | Where-Object { $_.FileName -ieq $nameUpper })
    if ($rows.Count -ne 1) { throw "找到 $($rows.Count) 筆 $nameUpper 的記錄（要剛好 1 筆才會刪），沒有動任何東西。" }
    $visit = Get-CooperVisitInfo -PatientId $PatientId -VisitNo $VisitNo -ReadRoot $ReadRoot
    $folder = Find-CooperVisitFolder -Visit $visit -Root $WriteRoot

    $backup = Backup-CooperAttachmentTable -Root $WriteRoot
    $conn = Open-CooperVfpConnection -Root $WriteRoot
    try {
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = 'DELETE FROM E_rc13 WHERE O_IKEY = ? AND 病歷編號 = ? AND 就診次數 = ? AND UPPER(ALLTRIM(檔名)) == ?'
        [void]$cmd.Parameters.AddWithValue('k', [int]$rows[0].OIKey)
        [void]$cmd.Parameters.AddWithValue('p', $PatientId)
        [void]$cmd.Parameters.AddWithValue('v', [int]$VisitNo)
        [void]$cmd.Parameters.AddWithValue('f', $nameUpper)
        [void]$cmd.ExecuteNonQuery()
    } finally { $conn.Close() }

    $left = @(Get-CooperAttachmentRows -PatientId $PatientId -VisitNo $VisitNo -Root $WriteRoot | Where-Object { $_.FileName -ieq $nameUpper })
    if ($left.Count -ne 0) { throw "刪除後記錄還在，請人工檢查。備份在 $backup" }
    Stop-CooperLookupBatch    # whatever was read for an upload click no longer describes the table
    foreach ($p in @((Join-Path $folder.FullName $FileName.ToLower()), (Join-Path (Join-Path $folder.FullName 'PREVIEW') $nameUpper))) {
        if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
    }
    return [pscustomobject]@{ Removed = $true; Backup = $backup }
}
