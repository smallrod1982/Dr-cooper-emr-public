# Minimal read-only Visual FoxPro DBF reader (Big5 encoded).
# Returns an array of PSCustomObject rows. Skips deleted records by default.
# Memo (M) fields return only the raw pointer string (not resolved from FPT) unless -Fpt path supplied, see Read-DbfMemo.

$script:Big5 = [Text.Encoding]::GetEncoding(950)

function Read-Dbf {
    param(
        [Parameter(Mandatory)][string]$Path,
        [switch]$IncludeDeleted,
        [int]$MaxRecords = 0,       # 0 = all
        [string[]]$OnlyFields = $null,  # if set, only these fields are decoded (huge speedup); others are skipped
        [scriptblock]$Filter = $null     # optional filter over the decoded (OnlyFields) row; return $true to keep
    )
    $fs = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        $br = New-Object IO.BinaryReader($fs)
        $hdr = $br.ReadBytes(32)
        $nRecords = [BitConverter]::ToInt32($hdr, 4)
        $hLen = [BitConverter]::ToUInt16($hdr, 8)
        $rLen = [BitConverter]::ToUInt16($hdr, 10)

        $fields = @()
        while ($true) {
            $d = $br.ReadBytes(32)
            if ($d.Length -lt 32 -or $d[0] -eq 0x0D) { break }
            $name = ($script:Big5.GetString($d,0,11)).TrimEnd([char]0)
            $type = [char]$d[11]
            $len  = $d[16]
            $dec  = $d[17]
            $fields += [pscustomobject]@{ Name=$name; Type=$type; Len=$len; Dec=$dec }
        }

        # seek to start of records
        $fs.Seek($hLen, 'Begin') | Out-Null
        $toRead = if ($MaxRecords -gt 0) { [Math]::Min($MaxRecords, $nRecords) } else { $nRecords }

        $wantSet = $null
        if ($OnlyFields) { $wantSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$OnlyFields) }

        $rows = New-Object System.Collections.Generic.List[object]
        $buf = New-Object byte[] $rLen
        for ($r = 0; $r -lt $toRead; $r++) {
            $n = $fs.Read($buf, 0, $rLen)
            if ($n -lt $rLen) { break }
            $deleted = $buf[0] -eq 0x2A  # '*'
            if ($deleted -and -not $IncludeDeleted) { continue }
            $obj = [ordered]@{}
            $pos = 1
            foreach ($f in $fields) {
                if ($wantSet -and -not $wantSet.Contains($f.Name)) { $pos += $f.Len; continue }
                $raw = $buf[$pos..($pos+$f.Len-1)]
                switch ($f.Type) {
                    'C' { $obj[$f.Name] = ($script:Big5.GetString($raw)).TrimEnd() }
                    'N' { $txt = ([Text.Encoding]::ASCII.GetString($raw)).Trim(); $obj[$f.Name] = if ($txt -eq '') { $null } else { [double]$txt } }
                    'F' { $txt = ([Text.Encoding]::ASCII.GetString($raw)).Trim(); $obj[$f.Name] = if ($txt -eq '') { $null } else { [double]$txt } }
                    'I' { $obj[$f.Name] = [BitConverter]::ToInt32($raw,0) }
                    'L' {
                        $c = [char]$raw[0]
                        if ($c -eq 'T' -or $c -eq 't' -or $c -eq 'Y' -or $c -eq 'y') { $obj[$f.Name] = $true }
                        elseif ($c -eq 'F' -or $c -eq 'f' -or $c -eq 'N' -or $c -eq 'n') { $obj[$f.Name] = $false }
                        else { $obj[$f.Name] = $null }
                    }
                    'D' { $obj[$f.Name] = ([Text.Encoding]::ASCII.GetString($raw)).Trim() }
                    'M' { $obj[$f.Name] = ([Text.Encoding]::ASCII.GetString($raw)).Trim() }  # memo pointer only
                    default { $obj[$f.Name] = ($script:Big5.GetString($raw)).TrimEnd() }
                }
                $pos += $f.Len
            }
            $po = [pscustomobject]$obj
            if ($Filter -and -not (& $Filter $po)) { continue }
            $rows.Add($po)
        }
        return ,$rows.ToArray()
    } finally {
        $fs.Close()
    }
}

# Convert ROC-format date string (e.g. "1151117", 7 chars: YYYMMDD) to [datetime], $null if invalid/empty
function ConvertFrom-RocDate {
    param([string]$s)
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    $s = $s.Trim()
    if ($s.Length -eq 7) {
        $roc = [int]$s.Substring(0,3); $mm = [int]$s.Substring(3,2); $dd = [int]$s.Substring(5,2)
        if ($mm -lt 1 -or $mm -gt 12 -or $dd -lt 1 -or $dd -gt 31) { return $null }
        try { return Get-Date -Year ($roc+1911) -Month $mm -Day $dd } catch { return $null }
    } elseif ($s.Length -eq 6) {
        $roc = [int]$s.Substring(0,2); $mm = [int]$s.Substring(2,2); $dd=[int]$s.Substring(4,2)
        try { return Get-Date -Year ($roc+1911) -Month $mm -Day $dd } catch { return $null }
    }
    return $null
}

# The "北昕電子病歷系統(XML版)" program -- the ROUTINE attachment screen (3.依功能選取圖片),
# as opposed to bs_x_api.exe which is Y:\COOPER\bs_x_api.exe, the 健保抽查複核
# (NHI audit-response) upload tool -- its own 選圖 only works on 抽查 (audited) cases
# ("本件未抽查" otherwise) and is NOT what we automate here.
#   Y:\COOPER\簽約新程式xemr_1.20.14\cooper_xemr.exe  (process name: cooper_xemr)
# No API exists for it (unlike Dimaxis's PmBridge), so readiness is judged from the
# process + its main window title. This script never launches it and never logs in --
# that stays the user's own action; it only checks and prompts/waits.
$script:EmrProcessName = 'cooper_xemr'
$script:EmrExePath = '北昕電子病歷系統 cooper_xemr.exe'    # shown in the prompt only; where it is installed differs per PC
$script:EmrTitlePattern = '北昕電子病歷系統'

function Test-EmrSystemReady {
    $proc = Get-Process -Name $script:EmrProcessName -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) { return $false }
    # Logged in once it has shown its real main window (title set); still on the
    # login dialog, the title is typically empty or not yet the program's own title.
    return ($proc.MainWindowTitle -and $proc.MainWindowTitle -match $script:EmrTitlePattern)
}

function Wait-ForEmrSystem {
    param([int]$MaxWaitSeconds = 600, [int]$PollSeconds = 5)

    if (Test-EmrSystemReady) { return $true }

    $procRunning = [bool](Get-Process -Name $script:EmrProcessName -ErrorAction SilentlyContinue)
    Write-Host ""
    if (-not $procRunning) {
        Write-Host "=== 需要先開啟並登入「北昕電子病歷系統」===" -ForegroundColor Yellow
        Write-Host ("請自行開啟程式（{0}）並登入，我會自動每 {1} 秒檢查一次..." -f $script:EmrExePath, $PollSeconds)
    } else {
        Write-Host "=== 「北昕電子病歷系統」已啟動，但似乎還沒登入完成 ===" -ForegroundColor Yellow
        Write-Host "請完成登入，我會自動每 $PollSeconds 秒檢查一次..."
    }

    $waited = 0
    while ($waited -lt $MaxWaitSeconds) {
        Start-Sleep -Seconds $PollSeconds
        $waited += $PollSeconds
        if (Test-EmrSystemReady) {
            Write-Host "「北昕電子病歷系統」已就緒，繼續執行。" -ForegroundColor Green
            return $true
        }
        Write-Host "  ...仍在等待登入完成（已等待 $waited 秒）"
    }

    Write-Host ""
    Write-Host "等待超過 $MaxWaitSeconds 秒。請確認「北昕電子病歷系統」已開啟並登入後，重新執行此工具。" -ForegroundColor Red
    return $false
}

function ConvertTo-RocDateString {
    param([datetime]$d)
    $roc = $d.Year - 1911
    return ("{0:D3}{1:D2}{2:D2}" -f $roc, $d.Month, $d.Day)
}
