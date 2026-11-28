# attachment_gaps.ps1
# Which visits in a date range still have fewer attachments than their billing
# codes call for (nhi_rules.ps1). Read-only. Needs dbflib.ps1, fastdbf.ps1 and
# nhi_rules.ps1 dot-sourced first.

. "$PSScriptRoot\site_config.ps1"
$script:GapsCooperDataRoot = $script:Site.CooperDataRoot

function ConvertTo-DisplayDate([string]$roc) {
    $roc = $roc.Trim()
    return ('{0:D4}/{1}/{2}' -f ([int]$roc.Substring(0, 3) + 1911), $roc.Substring(3, 2), $roc.Substring(5, 2))
}

# Per clinic day in the range: has Cooper's upload list (E_rc11) been generated
# for it, and does it hold every visit that should be there? A visit can only
# get an attachment once it is in that list, i.e. after 「1.資料轉入選取」 was
# run for its date. "Should be there" is an estimate worked out from one day
# of real data (2026-11-26): finished visits (看診狀態 ☆☆☆) with a claim amount
# and 健保否 other than N.
function Get-CooperListStatus {
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate)
    Assert-CooperReachable
    $rocStart = ConvertTo-RocDateString $StartDate
    $rocEnd = ConvertTo-RocDateString $EndDate
    $op =[FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '看診狀態', '健保否', '申報金額'), '就診日期', $rocStart, $rocEnd, $null, $null)
    $inList = [System.Collections.Generic.HashSet[string]]::new()
    $listCount = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', '就醫日期'), '就醫日期', $rocStart, $rocEnd, $null, $null)) {
        [void]$inList.Add("$($r[0].Trim())|$([int]$r[1])")
        $listCount[$r[2].Trim()] = 1 + [int]$listCount[$r[2].Trim()]
    }
    $out = New-Object System.Collections.ArrayList
    $missingIds = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($g in ($op | Group-Object { $_[2].Trim() } | Sort-Object Name)) {
        $expected = @($g.Group | Where-Object { $_[3].Trim() -eq '☆☆☆' -and $_[4].Trim() -ne 'N' -and ($_[5] -as [double]) -gt 0 })
        $missing = @($expected | Where-Object { -not $inList.Contains("$($_[0].Trim())|$([int]$_[1])") })
        foreach ($m in $missing) { [void]$missingIds.Add($m[0].Trim()) }
        [void]$out.Add([pscustomobject]@{ RocDate = $g.Name; Display = (ConvertTo-DisplayDate $g.Name); Visits = $g.Count; Expected = $expected.Count; InList = [int]$listCount[$g.Name]; Generated = ([int]$listCount[$g.Name] -gt 0); MissingIds = @($missing | ForEach-Object { $_[0].Trim() }); MissingNames = @() })
    }
    if ($missingIds.Count -gt 0) {
        $nameById = @{}
        foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $missingIds)) { $nameById[$r[0].Trim()] = $r[1].Trim() }
        foreach ($d in $out) { $d.MissingNames = @($d.MissingIds | ForEach-Object { if ($nameById[$_]) { $nameById[$_] } else { $_ } }) }
    }
    return $out.ToArray()
}

# The same, as notices for the review page: @{ level = ok|warn|bad; text }.
function Get-CooperListNotices {
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate)
    $notices = New-Object System.Collections.ArrayList
    foreach ($d in (Get-CooperListStatus -StartDate $StartDate -EndDate $EndDate)) {
        if (-not $d.Generated) {
            [void]$notices.Add([ordered]@{ level = 'bad'; text = "$($d.Display)：Cooper 還沒有這天的上傳清單（看診 $($d.Visits) 筆）。找得到片也寫不進去，請先在 Cooper 執行「1.資料轉入選取」，日期起、日期止都填這一天，再回來按上傳。" })
        } elseif ($d.MissingNames.Count -gt 0) {
            $shown = ($d.MissingNames | Select-Object -First 8) -join '、'
            if ($d.MissingNames.Count -gt 8) { $shown += '…' }
            [void]$notices.Add([ordered]@{ level = 'warn'; text = "$($d.Display)：上傳清單有 $($d.InList) 筆，估計少了 $($d.MissingNames.Count) 筆已完診的就診（$shown）。這些就診寫不進去，需要對這天重新執行「1.資料轉入選取」。" })
        } else {
            [void]$notices.Add([ordered]@{ level = 'ok'; text = "$($d.Display)：上傳清單完整（$($d.InList) 筆）。" })
        }
    }
    return $notices.ToArray()
}

# Visits in the range that still have fewer attachments than their codes call
# for. Read-only. Returns ordered rows ready to show.
function Get-AttachmentGaps {
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate)
    Assert-CooperReachable
    $rocStart = ConvertTo-RocDateString $StartDate
    $rocEnd = ConvertTo-RocDateString $EndDate
    $visitRows =[FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '健保診察碼'), '就診日期', $rocStart, $rocEnd, $null, $null)
    $visitKeys = [System.Collections.Generic.HashSet[string]]::new()
    $dateByKey = @{}
    foreach ($r in $visitRows) { $k = "$($r[0].Trim())|$([int]$r[1])"; [void]$visitKeys.Add($k); $dateByKey[$k] = $r[2].Trim() }
    if ($visitKeys.Count -eq 0) { return @() }

    $rules = Read-Dbf -Path (Join-Path $script:Site.CooperRoot 'OPERASMC.DBF')
    $needsCode = @{}
    foreach ($r in $rules) { $needsCode[$r.醫令編號.Trim()] = ($r.'內含Ｘ光' -eq 'Y') -or ($r.'檢附Ｘ光' -eq 'Y') }
    $codesByKey = @{}
    $needKeys = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($o in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $visitKeys)) {
        $k = "$($o[0].Trim())|$([int]$o[1])"
        $code = $o[2].Trim()
        if (-not $codesByKey.ContainsKey($k)) { $codesByKey[$k] = New-Object System.Collections.Generic.List[string] }
        $codesByKey[$k].Add($code)
        if ($needsCode[$code] -or $code -in $evidenceRuleCodes) { [void]$needKeys.Add($k) }    # Cooper's flag, or a code the clinic's rules cover
    }
    # 00315C sits on the visit as its examination-fee code, not among the treatment lines.
    foreach ($r in $visitRows) {
        $examCode = $r[3].Trim()
        if ($examCode -in $sameDayPanoCodes) {
            $k = "$($r[0].Trim())|$([int]$r[1])"
            if (-not $codesByKey.ContainsKey($k)) { $codesByKey[$k] = New-Object System.Collections.Generic.List[string] }
            $codesByKey[$k].Add($examCode)
            [void]$needKeys.Add($k)
        }
    }
    if ($needKeys.Count -eq 0) { return @() }

    $namesByKey = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $needKeys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $namesByKey.ContainsKey($k)) { $namesByKey[$k] = New-Object System.Collections.Generic.List[string] }
        $namesByKey[$k].Add($r[2].Trim())
    }
    $inList = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $needKeys)) { [void]$inList.Add("$($r[0].Trim())|$([int]$r[1])") }

    $ids = [System.Collections.Generic.HashSet[string]]::new([string[]]@($needKeys | ForEach-Object { ($_ -split '\|')[0] }))
    $nameById = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $ids)) { $nameById[$r[0].Trim()] = $r[1].Trim() }

    $rows = foreach ($k in ($needKeys | Sort-Object { $dateByKey[$_] }, { $_ })) {
        $codes = @($codesByKey[$k])
        $req = Get-RequiredEvidence -Codes $codes
        $names = @(); if ($namesByKey.ContainsKey($k)) { $names = @($namesByKey[$k]) }   # @($null) would count as 1
        if ($names.Count -ge $req.Total) { continue }
        $pid_, $visitNo = $k -split '\|'
        $note = if (-not $inList.Contains($k)) { '不在 Cooper 上傳清單，要先對這個日期執行「1.資料轉入選取」才能附圖' }
                elseif ($names.Count -eq 0) { '還沒有任何附件' }
                else { '已附的數量少於規則需要的數量，可能不齊全' }
        $related = @($codes | Where-Object { $needsCode[$_] -or $_ -in $evidenceRuleCodes } | Select-Object -Unique)
        [ordered]@{
            就診日期 = (ConvertTo-DisplayDate $dateByKey[$k]); 姓名 = $nameById[$pid_]; 病歷號 = $pid_; 次數 = [int]$visitNo
            相關代碼 = ($related -join '、'); 需要 = $req.Text
            已附 = $(if ($names.Count) { "$($names.Count) 件（$($names -join '、')）" } else { '0 件' })
            說明 = $note
        }
    }
    return @($rows)
}
