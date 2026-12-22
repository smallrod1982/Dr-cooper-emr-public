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

# ---- what an upload does not change is read once (2026-11-29) ----
# The review page asks for the list status and the gaps again after every
# upload and every 撤回. Both used to read operate.DBF (148 MB), op_opasm.DBF
# (155 MB), OPERASMC and PATIENT again each time, about 10 seconds a click,
# although an upload only ever changes E_rc13, and what the assistant does in
# Cooper meanwhile (「1.資料轉入選取」) only E_rc11. So the visits of the
# range, their codes and the patients' names are kept for up to
# $script:GapsBaseMaxAgeSeconds and E_rc11 / E_rc13 are still read every time.
# Someone correcting a past visit's codes in Cooper during a review shows up
# here at the latest that many seconds later (or on the next run).
$script:GapsBase = $null
$script:GapsBaseMaxAgeSeconds = 600
$script:GapsNameById = @{}
function Get-GapsRangeBase {
    param([Parameter(Mandatory)][datetime]$StartDate, [Parameter(Mandatory)][datetime]$EndDate, [switch]$Fresh)
    $rocStart = ConvertTo-RocDateString $StartDate
    $rocEnd = ConvertTo-RocDateString $EndDate
    $b = $script:GapsBase
    if ($b -and -not $Fresh -and $b.RocStart -eq $rocStart -and $b.RocEnd -eq $rocEnd -and ((Get-Date) - $b.LoadedAt).TotalSeconds -le $script:GapsBaseMaxAgeSeconds) { return $b }
    Assert-CooperReachable
    $b = @{ RocStart = $rocStart; RocEnd = $rocEnd; LoadedAt = (Get-Date) }
    # Columns: 0 病歷編號 1 就診次數 2 就診日期 3 看診狀態 4 健保否 5 申報金額 6 健保診察碼
    $b.Visits = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), [string[]]@('病歷編號', '就診次數', '就診日期', '看診狀態', '健保否', '申報金額', '健保診察碼'), '就診日期', $rocStart, $rocEnd, $null, $null)
    $b.VisitKeys = [System.Collections.Generic.HashSet[string]]::new()
    $b.DateByKey = @{}
    foreach ($r in $b.Visits) { $k = "$($r[0].Trim())|$([int]$r[1])"; [void]$b.VisitKeys.Add($k); $b.DateByKey[$k] = $r[2].Trim() }
    $b.NeedsCode = @{}; $b.CodesByKey = @{}
    $b.NeedKeys = [System.Collections.Generic.HashSet[string]]::new()
    if ($b.VisitKeys.Count -gt 0) {
        foreach ($r in (Read-Dbf -Path (Join-Path $script:Site.CooperRoot 'OPERASMC.DBF'))) { $b.NeedsCode[$r.醫令編號.Trim()] = ($r.'內含Ｘ光' -eq 'Y') -or ($r.'檢附Ｘ光' -eq 'Y') }
        foreach ($o in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'op_opasm.DBF'), [string[]]@('病歷編號', '就診次數', '處置代號'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $b.VisitKeys)) {
            $k = "$($o[0].Trim())|$([int]$o[1])"
            $code = $o[2].Trim()
            if (-not $b.CodesByKey.ContainsKey($k)) { $b.CodesByKey[$k] = New-Object System.Collections.Generic.List[string] }
            $b.CodesByKey[$k].Add($code)
            if ($b.NeedsCode[$code] -or $code -in $evidenceRuleCodes) { [void]$b.NeedKeys.Add($k) }    # Cooper's flag, or a code the clinic's rules cover
        }
        # 00315C sits on the visit as its examination-fee code, not among the treatment lines.
        foreach ($r in $b.Visits) {
            $examCode = $r[6].Trim()
            if ($examCode -in $sameDayPanoCodes) {
                $k = "$($r[0].Trim())|$([int]$r[1])"
                if (-not $b.CodesByKey.ContainsKey($k)) { $b.CodesByKey[$k] = New-Object System.Collections.Generic.List[string] }
                $b.CodesByKey[$k].Add($examCode)
                [void]$b.NeedKeys.Add($k)
            }
        }
    }
    $script:GapsBase = $b
    return $b
}
# Patient names by chart number; PATIENT.DBF is read only for numbers not asked for before.
function Get-GapsPatientNames {
    param([string[]]$Ids)
    $want = [System.Collections.Generic.HashSet[string]]::new([string[]]@($Ids | Where-Object { $_ -and -not $script:GapsNameById.ContainsKey($_) }))
    if ($want.Count -gt 0) {
        foreach ($id in $want) { $script:GapsNameById[$id] = '' }    # not found is an answer too
        foreach ($r in [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), [string[]]@('病歷編號', '病患姓名'), $null, $null, $null, [string[]]@('病歷編號'), $want)) { $script:GapsNameById[$r[0].Trim()] = $r[1].Trim() }
    }
    return $script:GapsNameById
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
    $op = (Get-GapsRangeBase -StartDate $StartDate -EndDate $EndDate).Visits    # kept between calls, see Get-GapsRangeBase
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
        $nameById = Get-GapsPatientNames -Ids ([string[]]@($missingIds))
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
            [void]$notices.Add([ordered]@{ level = 'bad'; text = "$($d.Display)：Cooper 還沒有這天的上傳清單（看診 $($d.Visits) 筆）。找得到片也寫不進去，請先在健保附件工具按「逐日寫入上傳清單」（或在 Cooper 執行「1.資料轉入選取」，日期起、日期止都填這一天），再回來按上傳。" })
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
    # The visits, their codes and which of them need an attachment: kept between calls (Get-GapsRangeBase).
    $base = Get-GapsRangeBase -StartDate $StartDate -EndDate $EndDate
    $dateByKey = $base.DateByKey; $needsCode = $base.NeedsCode; $codesByKey = $base.CodesByKey; $needKeys = $base.NeedKeys
    if ($base.VisitKeys.Count -eq 0) { return @() }

    # Every line of the upload list (E_rc12) with X 光 or 附件 ticked is checked
    # (2026-12-02, the clinic: 「X ray 或 附件 有打勾的 就要把健保代碼列出來並且
    # 找出附件或X光片」 -- a visit with 34001C x1 and 34002C x2 counted as done
    # with one film). Its code joins the visit's codes even when Cooper's
    # OPERASMC flag and the rules do not know it, and 34001C/34002C need as many
    # films as their 總量.
    $inList = [System.Collections.Generic.HashSet[string]]::new()
    $keyByOIKey = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc11.DBF'), [string[]]@('病歷編號', '就診次數', 'O_IKEY'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $base.VisitKeys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"; [void]$inList.Add($k); $keyByOIKey[$r[2].Trim()] = $k
    }
    $flaggedByKey = @{}
    if ($keyByOIKey.Count -gt 0) {
        $oikeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($keyByOIKey.Keys))
        foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc12.DBF'), [string[]]@('O_IKEY', '代號', 'X_RAY', '附件', '牙位', '總量'), $null, $null, $null, [string[]]@('O_IKEY'), $oikeys)) {
            if ($r[2].Trim() -ne 'T' -and $r[3].Trim() -ne 'T') { continue }
            $k = $keyByOIKey[$r[0].Trim()]; if (-not $k) { continue }
            if (-not $flaggedByKey.ContainsKey($k)) { $flaggedByKey[$k] = New-Object System.Collections.ArrayList }
            [void]$flaggedByKey[$k].Add([pscustomobject]@{ Code = $r[1].Trim(); Tooth = $r[4].Trim(); Qty = [Math]::Max(1, [int]("$($r[5])".Trim() -as [double])); XRay = ($r[2].Trim() -eq 'T') })
        }
    }
    $checkKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($needKeys))
    foreach ($k in $flaggedByKey.Keys) { [void]$checkKeys.Add($k) }
    if ($checkKeys.Count -eq 0) { return @() }

    $namesByKey = @{}; $fdiByKey = @{}
    foreach ($r in [FastDbf]::Scan((Join-Path $script:GapsCooperDataRoot 'E_rc13.DBF'), [string[]]@('病歷編號', '就診次數', '檔名', 'FDI'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $checkKeys)) {
        $k = "$($r[0].Trim())|$([int]$r[1])"
        if (-not $namesByKey.ContainsKey($k)) { $namesByKey[$k] = New-Object System.Collections.Generic.List[string]; $fdiByKey[$k] = New-Object System.Collections.Generic.List[string] }
        $namesByKey[$k].Add($r[2].Trim()); $fdiByKey[$k].Add($r[3].Trim())
    }

    $nameById = Get-GapsPatientNames -Ids ([string[]]@($checkKeys | ForEach-Object { ($_ -split '\|')[0] } | Select-Object -Unique))

    $rows = foreach ($k in ($checkKeys | Sort-Object { $dateByKey[$_] }, { $_ })) {
        $flagged = @($flaggedByKey[$k] | Where-Object { $_ })
        $flagCodes = @($flagged | ForEach-Object { $_.Code })
        $codes = @(@($codesByKey[$k]) + $flagCodes | Where-Object { $_ } | Select-Object -Unique)
        # Lines with only 附件 ticked and no rule of ours (P3601C 考評表, P7102C...)
        # need one attachment each, not an X-ray film.
        $attachOnly = @($flagged | Where-Object { -not $_.XRay -and $_.Code -notin $evidenceRuleCodes -and -not $needsCode[$_.Code] } | ForEach-Object { $_.Code } | Select-Object -Unique)
        $xrayFlagged = @($flagged | Where-Object { $_.XRay } | ForEach-Object { $_.Code })
        $ruleCodes = @($codes | Where-Object { $_ -notin $attachOnly -and ($_ -in $evidenceRuleCodes -or $needsCode[$_] -or $_ -in $xrayFlagged -or $_ -in $flagCodes) })
        $paQty = 0; foreach ($l in $flagged) { if ($l.Code -in $periapicalCodes) { $paQty += $l.Qty } }
        $req = Get-RequiredEvidence -Codes $ruleCodes -PeriapicalQty $paQty
        $need = $(if ($ruleCodes.Count -gt 0) { $req.Total } else { 0 }) + $attachOnly.Count
        $needText = @($(if ($ruleCodes.Count -gt 0) { $req.Text }); $(if ($attachOnly.Count) { "附件 $($attachOnly.Count) 件（$($attachOnly -join '、')）" })) -join '、'
        $names = @(); if ($namesByKey.ContainsKey($k)) { $names = @($namesByKey[$k]) }   # @($null) would count as 1
        if ($names.Count -ge $need) { continue }
        # Which ticked lines look empty: no image with that line's 牙位 as its FDI.
        # Only a hint -- assistants attaching by hand in Cooper often leave FDI on
        # FM or a neighbouring tooth (Oct 2026: 115 of 311 visits), so the count
        # above decides whether a visit is listed at all.
        $fdis = @(); if ($fdiByKey.ContainsKey($k)) { $fdis = @($fdiByKey[$k]) }
        $lineEmpty = @(foreach ($l in $flagged) {
            if ($fdis -contains $l.Tooth) { continue }
            $what = $(if ($l.Code -in $periapicalCodes) { "，$($l.Qty) 張" } else { '' })
            $(if ($l.Tooth) { "$($l.Code)（牙位 $($l.Tooth)$what）" } else { $l.Code })
        })
        $pid_, $visitNo = $k -split '\|'
        $note = if (-not $inList.Contains($k)) { '不在 Cooper 上傳清單，要先對這個日期執行「1.資料轉入選取」才能附圖' }
                elseif ($names.Count -eq 0) { '還沒有任何附件' }
                else { '已附的數量少於規則需要的數量，可能不齊全' }
        if ($inList.Contains($k) -and $lineEmpty.Count -and $names.Count -gt 0) { $note += "；看起來還沒附：$($lineEmpty -join '、')" }
        $related = @($codes | Where-Object { $needsCode[$_] -or $_ -in $evidenceRuleCodes -or $_ -in $flagCodes } | Select-Object -Unique)
        [ordered]@{
            就診日期 = (ConvertTo-DisplayDate $dateByKey[$k]); 姓名 = $nameById[$pid_]; 病歷號 = $pid_; 次數 = [int]$visitNo
            相關代碼 = ($related -join '、'); 需要 = $needText
            已附 = $(if ($names.Count) { "$($names.Count) 件（$($names -join '、')）" } else { '0 件' })
            說明 = $note
        }
    }
    return @($rows)
}
