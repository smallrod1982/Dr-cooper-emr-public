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
#      blank.
# E_rc11 is never written here: Cooper itself leaves its counters untouched
# for these rows, and the E_rc13 row is what the attachment list shows.
#
# The E_rc13 trio (DBF/CDX/FPT) is copied to cooper_backup\<timestamp>\ before
# the first write of every run. Backups are never deleted by this script.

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
    return $dest
}

# The visit's row in Cooper's upload list (E_rc11). Throws unless exactly one.
function Get-CooperVisitInfo {
    param([Parameter(Mandatory)][string]$PatientId, [Parameter(Mandatory)][int]$VisitNo, [string]$ReadRoot = $script:CooperDataRoot)
    $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$PatientId|$VisitNo"))
    $rows = @([FastDbf]::Scan((Join-Path $ReadRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', 'O_IKEY', '就醫日期', '姓名', '產生日期'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys))
    if ($rows.Count -eq 0) { throw "病歷 $PatientId 第 $VisitNo 次不在 Cooper 的上傳清單（E_rc11）裡，需要先對該就診日期執行「1.資料轉入選取」。" }
    if ($rows.Count -gt 1) { throw "病歷 $PatientId 第 $VisitNo 次在 E_rc11 出現 $($rows.Count) 筆，無法確定要掛在哪一筆，沒有寫入。" }
    $r = $rows[0]
    return [pscustomobject]@{ PatientId = $r[0].Trim(); VisitNo = [int]$r[1]; OIKey = [int]$r[2]; RocDate = $r[3].Trim(); Name = $r[4].Trim(); BatchDate = $r[5].Trim() }
}

function Get-CooperTreatmentLines {
    param([Parameter(Mandatory)][int]$OIKey, [string]$ReadRoot = $script:CooperDataRoot)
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
        [string]$ReadRoot = $script:CooperDataRoot,
        [string]$WriteRoot = $script:CooperDataRoot,
        [switch]$WhatIf
    )
    Assert-CooperDbAttach32Bit
    # Real data only: refuse if Cooper or its tables changed since the last passing check (cooper_compat.ps1).
    if ($WriteRoot -eq $script:CooperDataRoot -and -not $WhatIf) { Assert-CooperCompatible }
    if (-not (Test-Path -LiteralPath $SourceFile -PathType Leaf)) { throw "找不到來源檔案：$SourceFile" }
    $src = Get-Item -LiteralPath $SourceFile
    if ($src.Extension -notmatch '^\.(jpg|jpeg)$') { throw "只支援 JPG 檔，這個檔案是 $($src.Extension)：$SourceFile" }

    $visit = Get-CooperVisitInfo -PatientId $PatientId -VisitNo $VisitNo -ReadRoot $ReadRoot
    $line = Get-CooperTreatmentLines -OIKey $visit.OIKey -ReadRoot $ReadRoot | Where-Object { $_.Code -eq $ForCode } | Select-Object -First 1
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

    $existing = Get-CooperAttachmentRows -PatientId $PatientId -VisitNo $VisitNo -Root $WriteRoot
    if (@($existing | Where-Object { $_.FileName -ieq $nameUpper }).Count -gt 0) { throw "這次就診已經有同檔名的圖檔記錄（$nameUpper），沒有重複寫入。" }
    if (Test-Path -LiteralPath $destFile) { throw "圖片資料夾裡已經有同名檔案但沒有對應記錄：$destFile，請人工確認，沒有寫入。" }

    $record = [ordered]@{
        檔名 = $nameUpper; FDI = $line.Tooth; PIC_TYPE = ''; MEMO = ''; 已上傳 = ''
        就醫日期 = $visit.RocDate; 病歷編號 = $visit.PatientId; 就診次數 = $visit.VisitNo
        FILE_PATH = $filePathField; FILE_SIZE = [int]$src.Length; FILE_DATE = (Format-CooperFileDate $src.LastWriteTime)
        O_IKEY = $visit.OIKey; 建檔日期 = ''; 異動日期 = ''; 操作電腦 = ''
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
    # Record which rows are this tool's, so the replay test never uses one as its "Cooper-written" reference.
    if ($WriteRoot -eq $script:CooperDataRoot) { Add-CooperAttachLog -PatientId $visit.PatientId -VisitNo $visit.VisitNo -FileName $nameUpper }
    return [pscustomobject]@{ Written = $true; Name = $visit.Name; DestFile = $destFile; Preview = $destPreview; Record = $record; Backup = $backup }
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
    foreach ($p in @((Join-Path $folder.FullName $FileName.ToLower()), (Join-Path (Join-Path $folder.FullName 'PREVIEW') $nameUpper))) {
        if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
    }
    return [pscustomobject]@{ Removed = $true; Backup = $backup }
}
