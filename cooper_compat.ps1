# cooper_compat.ps1
# Guards cooper_db_attach.ps1 against a Cooper update changing what a valid
# attachment row looks like. Dot-sourced by cooper_db_attach.ps1.
#
# A "fingerprint" (Cooper's exe path/version/size/date + the field layout of
# E_rc11/E_rc12/E_rc13) is saved when a check passes. Before any real write
# the current fingerprint is compared with it. If it differs (or none is
# saved yet) the replay test runs on a private copy of E_rc13: take a row
# Cooper itself wrote, remove it from the copy, write it back with
# Add-CooperAttachment, and compare the two rows byte for byte. Only a pass
# re-enables writing. After an exe change the reference row must be one Cooper
# wrote AFTER the change. If there is none yet:
#   - only the exe changed, the tables did not: writing goes on "provisionally"
#     (cooper_compat_pending.json) and the check is made again every run; when
#     the updated Cooper's first own row appears it either passes (pending is
#     cleared) or fails (writing stops, and what the tool wrote meanwhile is
#     listed in cooper_backup\compat_check_<time>.csv). The clinic's choice,
#     2026-12-02, over waiting for staff to attach an image by hand.
#   - a table's layout changed too: writing stays off until staff attach one
#     image through Cooper's own "選取圖檔".
#
# The check runs when this tool runs, not in the background.

$script:CooperFingerprintPath = "$PSScriptRoot\cooper_fingerprint.json"
$script:CooperAttachLogPath = "$PSScriptRoot\cooper_backup\attach_log.csv"
$script:CooperCompatResult = $null
# Cooper's program changed but its tables did not: uploads go on while waiting
# for the updated Cooper's own first image to compare against (2026-12-02).
$script:CooperCompatPendingPath = "$PSScriptRoot\cooper_compat_pending.json"
function Read-CooperCompatPending {
    if (-not (Test-Path -LiteralPath $script:CooperCompatPendingPath)) { return $null }
    try { return ([IO.File]::ReadAllText($script:CooperCompatPendingPath, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch { return $null }
}
# The tool's own writes (attach_log.csv lines) at or after a time.
function Get-CooperAttachLogSince([datetime]$Since) {
    if (-not (Test-Path -LiteralPath $script:CooperAttachLogPath)) { return @() }
    return @([IO.File]::ReadAllLines($script:CooperAttachLogPath, [Text.Encoding]::UTF8) | Where-Object {
        $t = [datetime]::MinValue
        $_ -and [datetime]::TryParseExact(($_ -split ',')[0], 'yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$t) -and $t -ge $Since })
}

# How this Cooper fills PIC_TYPE / 建檔日期 / 操作電腦 when an image is attached:
#   blank    left empty; the NHI upload fills them in later (the original clinic)
#   stamped  filled in at once: '13B', the time (yyyyMMddHHmmss) and
#            "<computer> # <Windows user>" (third clinic, 2026-12-25, Cooper 1.30.34)
# Learnt from the row Cooper wrote itself that the replay test passed with, and
# kept in the fingerprint file; a file without it (made before this) means blank.
function Get-CooperRowStyle {
    $s = Read-CooperSavedFingerprint
    if ($s -and $s.rowStyle -eq 'stamped' -and $s.rowPicType) { return @{ Style = 'stamped'; PicType = [string]$s.rowPicType } }
    return @{ Style = 'blank'; PicType = '' }
}
# The style one row shows, or $null when it cannot tell: a row filled in long
# after its image was copied in was stamped by the NHI upload, not by attaching.
function Get-CooperStyleOfRow([string]$PicType, [string]$Created, [string]$Computer, [string]$File) {
    if (-not $PicType -and -not $Created -and -not $Computer) { return @{ Style = 'blank'; PicType = '' } }
    if (-not $PicType -or $Computer -notmatch '^\S.* # \S' -or $Created -notmatch '^\d{14}$') { return $null }
    $t = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($Created, 'yyyyMMddHHmmss', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$t)) { return $null }
    if ([Math]::Abs(($t - (Get-Item -LiteralPath $File).CreationTime).TotalSeconds) -gt 60) { return $null }
    return @{ Style = 'stamped'; PicType = $PicType; Created = $Created; Computer = $Computer }
}

function Get-DbfLayout {
    param([Parameter(Mandatory)][string]$Path)
    $fs = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        $br = New-Object IO.BinaryReader($fs)
        $hdr = $br.ReadBytes(32)
        $enc = [Text.Encoding]::GetEncoding(950)
        $fields = New-Object System.Collections.ArrayList
        $offset = 1
        while ($true) {
            $d = $br.ReadBytes(32)
            if ($d.Length -lt 32 -or $d[0] -eq 0x0D) { break }
            [void]$fields.Add([pscustomobject]@{ Name = $enc.GetString($d, 0, 11).TrimEnd([char]0); Type = [char]$d[11]; Len = [int]$d[16]; Dec = [int]$d[17]; Offset = $offset })
            $offset += [int]$d[16]
        }
        $sig = 'v{0:X2}|rec{1}|{2}' -f $hdr[0], [BitConverter]::ToUInt16($hdr, 10), (($fields | ForEach-Object { '{0}:{1}:{2}:{3}' -f $_.Name, $_.Type, $_.Len, $_.Dec }) -join ';')
        return [pscustomobject]@{ Signature = $sig; Fields = $fields.ToArray(); HeaderLen = [int][BitConverter]::ToUInt16($hdr, 8); RecLen = [int][BitConverter]::ToUInt16($hdr, 10); Records = [BitConverter]::ToInt32($hdr, 4) }
    } finally { $fs.Close() }
}

function Read-CooperSavedFingerprint {
    if (-not (Test-Path -LiteralPath $script:CooperFingerprintPath)) { return $null }
    try { return ([IO.File]::ReadAllText($script:CooperFingerprintPath, [Text.Encoding]::UTF8) | ConvertFrom-Json) } catch { return $null }
}

# Cooper's exe lives in a folder named after its version, so both the path and
# the file change on an update. Taken from the running process; if Cooper is
# not running, from the path saved last time.
function Get-CooperFingerprint {
    param($Saved)
    $path = $null
    $proc = Get-Process -Name cooper_xemr -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($proc) { try { $path = $proc.Path } catch {} }
    $exeKnown = [bool]$path
    if (-not $path -and $Saved -and $Saved.exePath -and (Test-Path -LiteralPath $Saved.exePath)) { $path = $Saved.exePath }
    $fp = [ordered]@{ exePath = ''; exeVersion = ''; exeLength = 0; exeModified = ''; exeInstalled = '' }
    if ($path) {
        $f = Get-Item -LiteralPath $path
        $fp.exePath = $path; $fp.exeVersion = [string]$f.VersionInfo.FileVersion; $fp.exeLength = [long]$f.Length
        $fp.exeModified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); $fp.exeInstalled = $f.CreationTime.ToString('yyyy-MM-dd HH:mm:ss')
    }
    foreach ($t in 'E_rc11', 'E_rc12', 'E_rc13') { $fp[$t] = (Get-DbfLayout (Join-Path $script:CooperDataRoot "$t.DBF")).Signature }
    return [pscustomobject]@{ Fingerprint = $fp; ExeFromRunningProcess = $exeKnown }
}

function Compare-CooperFingerprint {
    param($Saved, $Current)
    $diff = @()
    if (-not $Saved) { return @('還沒有驗證過的紀錄') }
    if ($Current.exePath -and ($Saved.exePath -ne $Current.exePath -or $Saved.exeVersion -ne $Current.exeVersion -or [long]$Saved.exeLength -ne [long]$Current.exeLength -or $Saved.exeModified -ne $Current.exeModified)) {
        $diff += "Cooper 程式變了（$($Saved.exeVersion) → $($Current.exeVersion)，$($Current.exePath)）"
    }
    foreach ($t in 'E_rc11', 'E_rc12', 'E_rc13') { if ($Saved.$t -ne $Current[$t]) { $diff += "$t 資料表欄位結構變了" } }
    return $diff
}

function Add-CooperAttachLog {
    param([string]$PatientId, [int]$VisitNo, [string]$FileName)
    $dir = Split-Path $script:CooperAttachLogPath -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $line = '{0},{1},{2},{3}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $PatientId, $VisitNo, $FileName.ToUpper()
    [IO.File]::AppendAllText($script:CooperAttachLogPath, $line + "`r`n", (New-Object Text.UTF8Encoding($false)))
}

function Get-CooperAttachLogKeys {
    $set = [System.Collections.Generic.HashSet[string]]::new()
    if (Test-Path -LiteralPath $script:CooperAttachLogPath) {
        foreach ($l in [IO.File]::ReadAllLines($script:CooperAttachLogPath, [Text.Encoding]::UTF8)) {
            $p = $l -split ','
            if ($p.Count -ge 4) { [void]$set.Add(('{0}|{1}|{2}' -f $p[1], [int]$p[2], $p[3].ToUpper())) }
        }
    }
    return ,$set
}

# Result: Pass | Fail | NoReference, with a one-line Detail.
# -NotBefore: only accept a reference row whose image Cooper copied in at or
# after this time (i.e. written by the updated program).
function Test-CooperReplay {
    param([Nullable[datetime]]$NotBefore)
    Assert-CooperDbAttach32Bit
    $work = Join-Path ([IO.Path]::GetTempPath()) ("cooper_replay_" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $work -Force | Out-Null
    try {
        Get-ChildItem -LiteralPath $script:CooperDataRoot -File | Where-Object { $_.Name -match '^e_rc13\.(dbf|cdx|fpt)$' } | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $work $_.Name) }
        $dbf = Join-Path $work 'E_rc13.DBF'
        $layout = Get-DbfLayout $dbf
        $fld = @{}; foreach ($f in $layout.Fields) { $fld[$f.Name] = $f }
        foreach ($need in '檔名', 'FDI', 'PIC_TYPE', '就醫日期', '病歷編號', '就診次數', 'FILE_PATH', 'O_IKEY', '建檔日期', '操作電腦') {
            if (-not $fld.ContainsKey($need)) { return [pscustomobject]@{ Result = 'Fail'; Detail = "E_rc13 已經沒有「$need」欄位" } }
        }
        $all = [IO.File]::ReadAllBytes($dbf)
        $enc = [Text.Encoding]::GetEncoding(950)
        $mine = Get-CooperAttachLogKeys
        $get = { param($o, $name) $enc.GetString($all, $o + $fld[$name].Offset, $fld[$name].Len).TrimEnd() }

        $ref = $null
        $tries = 0
        for ($i = $layout.Records - 1; $i -ge [Math]::Max(0, $layout.Records - 20000) -and -not $ref -and $tries -lt 8; $i--) {
            $o = $layout.HeaderLen + $i * $layout.RecLen
            if ($all[$o] -eq 0x2A) { continue }
            $name = & $get $o '檔名'; $patient = & $get $o '病歷編號'; $visit = [BitConverter]::ToInt32($all, $o + $fld['就診次數'].Offset)
            if ($name -notmatch '\.(JPG|JPEG)$') { continue }
            if ($mine.Contains(('{0}|{1}|{2}' -f $patient, $visit, $name.ToUpper()))) { continue }                 # this tool's own row
            $file = Join-Path (ConvertTo-CooperLocalPath (& $get $o 'FILE_PATH')) $name.ToLower()
            if (-not (Test-Path -LiteralPath $file)) { continue }
            $style = Get-CooperStyleOfRow (& $get $o 'PIC_TYPE') (& $get $o '建檔日期') (& $get $o '操作電腦') $file
            if (-not $style) { continue }   # filled in by another Cooper function
            if ($NotBefore -and (Get-Item -LiteralPath $file).CreationTime -lt $NotBefore) { break }               # older rows only get older
            $tries++
            $fdi = & $get $o 'FDI'
            $oikey = [BitConverter]::ToInt32($all, $o + $fld['O_IKEY'].Offset)
            $lines = @(Get-CooperTreatmentLines -OIKey $oikey)
            $code = @($lines | Where-Object { $_.Tooth -eq $fdi } | Select-Object -First 1).Code
            if (-not $code) { continue }
            if (@($lines | Where-Object { $_.Code -eq $code } | Select-Object -First 1).Tooth -ne $fdi) { continue }
            $bytes = New-Object byte[] $layout.RecLen
            [Array]::Copy($all, $o, $bytes, 0, $layout.RecLen)
            $ref = [pscustomobject]@{ PatientId = $patient; VisitNo = $visit; Name = $name; File = $file; Code = $code; RocDate = (& $get $o '就醫日期'); Folder = (Split-Path (& $get $o 'FILE_PATH').TrimEnd('\') -Leaf); Bytes = $bytes; Style = $style }
        }
        if (-not $ref) {
            $when = if ($NotBefore) { "（$($NotBefore.ToString('yyyy/MM/dd HH:mm')) 之後）" } else { '' }
            return [pscustomobject]@{ Result = 'NoReference'; Detail = "找不到 Cooper 自己用「選取圖檔」寫入$when、可以拿來比對的記錄" }
        }

        New-Item -ItemType Directory -Path (Join-Path $work (Join-Path $ref.RocDate.Substring(0, 3) (Join-Path $ref.RocDate $ref.Folder))) -Force | Out-Null
        $script:CooperBackupDone[$work] = '(重測用複本，不另外備份)'
        try {
            [void](Remove-CooperAttachment -PatientId $ref.PatientId -VisitNo $ref.VisitNo -FileName $ref.Name -WriteRoot $work)
            [void](Add-CooperAttachment -PatientId $ref.PatientId -VisitNo $ref.VisitNo -SourceFile $ref.File -ForCode $ref.Code -WriteRoot $work -RowStyle $ref.Style)
        } catch {
            return [pscustomobject]@{ Result = 'Fail'; Detail = "在複本上重寫 $($ref.Name) 失敗：$($_.Exception.Message)" }
        } finally { $script:CooperBackupDone.Remove($work) }

        $all2 = [IO.File]::ReadAllBytes($dbf)
        $n2 = [BitConverter]::ToInt32($all2, 4)
        $new = $null
        for ($i = $n2 - 1; $i -ge $layout.Records - 1 -and -not $new; $i--) {
            $o = $layout.HeaderLen + $i * $layout.RecLen
            if ($all2[$o] -ne 0x2A -and $enc.GetString($all2, $o + $fld['檔名'].Offset, $fld['檔名'].Len).TrimEnd() -eq $ref.Name -and $enc.GetString($all2, $o + $fld['病歷編號'].Offset, $fld['病歷編號'].Len).TrimEnd() -eq $ref.PatientId) { $new = $o }
        }
        if ($null -eq $new) { return [pscustomobject]@{ Result = 'Fail'; Detail = "重寫後在複本裡找不到新記錄（$($ref.Name)）" } }
        $diff = 0
        # FILE_PATH starts with the drive letter the writing PC sees Cooper under
        # (Y: on one PC, Z: on another); the reference row may come from another
        # PC, so that one letter is not compared (2026-12-02: a row written at
        # Z: failed the test on a Y: PC by exactly that byte).
        $driveByte = $fld['FILE_PATH'].Offset
        $sameDriveForm = [char]$ref.Bytes[$driveByte + 1] -eq ':' -and [char]$all2[$new + $driveByte + 1] -eq ':'
        for ($b = 1; $b -lt $layout.RecLen; $b++) { if ($b -eq $driveByte -and $sameDriveForm) { continue }; if ($ref.Bytes[$b] -ne $all2[$new + $b]) { $diff++ } }
        if ($diff -ne 0) { return [pscustomobject]@{ Result = 'Fail'; Detail = "跟 Cooper 自己寫的記錄（$($ref.Name)）有 $diff 個 byte 不同" } }
        return [pscustomobject]@{ Result = 'Pass'; Detail = "跟 Cooper 自己寫的記錄（$($ref.RocDate) $($ref.Name)）逐位元組相同"; Style = $ref.Style }
    } finally {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# Ok = writing is allowed. Checked once per run (-Force to check again).
function Test-CooperCompatibility {
    param([switch]$Force)
    if ($script:CooperCompatResult -and -not $Force) { return $script:CooperCompatResult }
    $saved = Read-CooperSavedFingerprint
    $cur = Get-CooperFingerprint -Saved $saved
    $changes = @(Compare-CooperFingerprint -Saved $saved -Current $cur.Fingerprint)
    $note = if (-not $cur.ExeFromRunningProcess) { '（Cooper 沒有開著，程式版本沿用上次記錄的位置來檢查）' } else { '' }

    if ($changes.Count -eq 0) {
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $true; Changed = $false; Message = "Cooper $($cur.Fingerprint.exeVersion) 與資料表結構跟上次驗證時相同$note" }
        return $script:CooperCompatResult
    }

    $notBefore = $null
    if ($saved -and $cur.Fingerprint.exePath -and @($changes | Where-Object { $_ -match '程式變了' }).Count -gt 0) {
        $f = Get-Item -LiteralPath $cur.Fingerprint.exePath
        $notBefore = if ($f.CreationTime -gt $f.LastWriteTime) { $f.CreationTime } else { $f.LastWriteTime }
    }
    $what = $changes -join '；'
    # Only Cooper's program changed, its tables did not (2026-12-02, the clinic chose
    # this over waiting): uploads go on "provisionally" until the updated Cooper
    # writes its first image itself; that row is then compared like any other, and
    # a difference stops uploads and lists what was written meanwhile.
    $exeOnly = [bool]($saved -and $notBefore -and @($changes | Where-Object { $_ -notmatch '程式變了' }).Count -eq 0)
    $pending = Read-CooperCompatPending
    $rp = Test-CooperReplay -NotBefore $notBefore
    if ($rp.Result -eq 'Pass') {
        $out = [ordered]@{}
        foreach ($k in $cur.Fingerprint.Keys) { $out[$k] = $cur.Fingerprint[$k] }
        $out.rowStyle = $rp.Style.Style; $out.rowPicType = $rp.Style.PicType
        $out.verifiedAt = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); $out.verifiedBy = $rp.Detail
        [IO.File]::WriteAllText($script:CooperFingerprintPath, ($out | ConvertTo-Json), (New-Object Text.UTF8Encoding($true)))
        $meanwhile = ''
        if ($pending) {
            $n = @(Get-CooperAttachLogSince ([datetime]$pending.detectedAt)).Count
            Remove-Item -LiteralPath $script:CooperCompatPendingPath -Force -ErrorAction SilentlyContinue
            $meanwhile = "等待確認期間程式寫入的 $n 張圖，寫法也跟新版 Cooper 相同。"
        }
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $true; Changed = $true; Message = "偵測到變更：$what。已自動在複本上重測通過（$($rp.Detail)），上傳功能照常。$meanwhile" }
    } elseif ($rp.Result -eq 'NoReference' -and $exeOnly) {
        if (-not $pending) {
            $pending = [ordered]@{ detectedAt = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); cooperSince = $notBefore.ToString('yyyy-MM-dd HH:mm:ss'); change = $what }
            [IO.File]::WriteAllText($script:CooperCompatPendingPath, ($pending | ConvertTo-Json), (New-Object Text.UTF8Encoding($true)))
        }
        $n = @(Get-CooperAttachLogSince ([datetime]$pending.detectedAt)).Count
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $true; Changed = $true; Provisional = $true; Message = "偵測到 Cooper 程式更新（$what），資料表結構沒有變，上傳照常（從 $($pending.detectedAt) 起已寫入 $n 張）。新版 Cooper 自己附第一張圖之後（助理平常在 Cooper 用「選取圖檔」附任何一張 JPG 就可以），程式會自動再確認一次寫法；萬一不同，會立刻停用上傳並列出這段期間寫入的圖。" }
    } elseif ($rp.Result -eq 'Fail' -and $pending) {
        $rows = @(Get-CooperAttachLogSince ([datetime]$pending.detectedAt))
        $list = Join-Path (Split-Path $script:CooperAttachLogPath -Parent) ('compat_check_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')
        [IO.File]::WriteAllLines($list, [string[]](@('寫入時間,病歷編號,就診次數,檔名') + $rows), (New-Object Text.UTF8Encoding($true)))
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $false; Changed = $true; Message = "偵測到變更：$what。新版 Cooper 自己寫的第一筆記錄跟程式的寫法不同（$($rp.Detail)），上傳功能已停用。從 $($pending.detectedAt) 起程式寫入了 $($rows.Count) 張圖，清單在 $list；這些圖可以在審核頁面最下面的「上傳紀錄」撤回後，改用 Cooper 的「選取圖檔」重新附上。程式需要更新後才能再上傳。" }
    } elseif ($rp.Result -eq 'NoReference') {
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $false; Changed = $true; Message = "偵測到變更：$what。$($rp.Detail)，所以無法確認上傳功能是否還正確，已先停用。請先在 Cooper 用「選取圖檔」手動上傳任一張圖，再重新執行本程式。" }
    } else {
        $script:CooperCompatResult = [pscustomobject]@{ Ok = $false; Changed = $true; Message = "偵測到變更：$what。自動重測沒有通過（$($rp.Detail)），上傳功能已停用，需要重新檢查程式。" }
    }
    return $script:CooperCompatResult
}

function Assert-CooperCompatible {
    $r = Test-CooperCompatibility
    if (-not $r.Ok) { throw $r.Message }
}
