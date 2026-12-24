param(
    [Parameter(Mandatory)][datetime]$StartDate,
    [Parameter(Mandatory)][datetime]$EndDate,
    [string]$StagingRoot = "$PSScriptRoot\xray_staging",
    # Also go through visits that already have enough attachments in Cooper --
    # for checking what the rules would find for past visits. Exports to the
    # staging folder only, like any run.
    [switch]$IncludeComplete
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot\site_config.ps1"
Assert-CooperReachable
. "$PSScriptRoot\dbflib.ps1"
. "$PSScriptRoot\fastdbf.ps1"
. "$PSScriptRoot\dimaxis_sql_export.ps1"
. "$PSScriptRoot\ezdent_pano_sql.ps1"
. "$PSScriptRoot\willmaster_export.ps1"
. "$PSScriptRoot\idixel_export.ps1"
. "$PSScriptRoot\periapical_read.ps1"

# Which imaging software holds the films (site_config.ps1 xraySystem):
#   Dimaxis (periapicals, and its own panoramics) with EzDent-i for panoramics, or
#   Will-Master for both (2026-12-10, willmaster_export.ps1), or
#   i-Dixel for both, with RAY's panoramics merged in (2026-12-24, idixel_export.ps1).
# $filmSource / $panoSource are the names used in the notes; $panoConn is the
# connection panoramic films are looked up on ($null = not reachable).
$useWillMaster = $script:Site.XraySystem -eq 'willmaster'
$useIDixel = $script:Site.XraySystem -eq 'idixel'
$dimaxisConn = $null; $ezConn = $null; $wmConn = $null; $ixConn = $null
if ($useWillMaster) {
    $wmConn = Connect-WillMasterDb
    Write-Host "已連線至 Will-Master 資料庫（根尖片與環口片）"
    $filmSource = 'Will-Master'; $panoSource = 'Will-Master'
} elseif ($useIDixel) {
    $ixConn = Connect-IDixelFilms
    Write-Host "已連上 i-Dixel 的影像資料夾（根尖片與環口片）"
    $filmSource = 'i-Dixel'; $panoSource = $(if ($ixConn.UseRay) { 'i-Dixel／RAY' } else { 'i-Dixel' })
    if ($ixConn.RayError) { Write-Host "[提醒] RAY 環口片還沒查：$($ixConn.RayError)。這次只會找到 i-Dixel 的環口片，需要環口片的就診請另外到 RAY 看。" }
    elseif ($ixConn.UseRay) { Write-Host "已連線至 RAY 資料庫（環口片）" }
} else {
    # Periapical/panoramic export now goes straight through Dimaxis's SOLID
    # database via SQL (dimaxis_sql_export.ps1) -- Dimaxis itself no longer
    # needs to be open. Connect-DimaxisSolidDb pulls the saved credential from
    # Windows Credential Manager, or pops a GUI prompt once if it's missing.
    $dimaxisConn = Connect-DimaxisSolidDb
    Write-Host "已連線至 Dimaxis 資料庫"

    # EzDent-i is only the panoramic fallback, so failing to reach it must not stop
    # the Dimaxis export. -NoPrompt: never block a batch run on a password popup.
    try {
        $ezConn = Connect-EzDentPanoDb -NoPrompt
        Write-Host "已連線至 EzDent-i 資料庫（環口片備援）"
    } catch {
        # [提醒] so the launcher shows it in colour (a plain warning was easy to miss, 2026-11-30).
        Write-Host "[提醒] 連不上 EzDent-i 環口片資料庫，這次不會找環口片（需要環口片的就診會列為找不到）：$($_.Exception.Message)。按「檢查這台電腦的設定」看原因。"
    }
    $filmSource = 'Dimaxis'; $panoSource = 'EzDent-i'
}
$panoConn = $(if ($useWillMaster) { $wmConn } elseif ($useIDixel) { $ixConn } else { $ezConn })

# The panoramic film(s) for a visit, from whichever software the clinic uses.
function Export-PanoForVisit([string]$PatientID, [string]$VisitDateYmd, [string]$OutDir, [string]$NamePrefix, [bool]$AllowOlder) {
    if ($useWillMaster) { return @(Export-WillMasterVisitPano -Conn $wmConn -PatientID $PatientID -VisitDateYmd $VisitDateYmd -OutDir $OutDir -NamePrefix $NamePrefix -AllowOlder:$AllowOlder) }
    if ($useIDixel) { return @(Export-IDixelVisitPano -Conn $ixConn -PatientID $PatientID -VisitDateYmd $VisitDateYmd -OutDir $OutDir -NamePrefix $NamePrefix -AllowOlder:$AllowOlder) }
    return @(Export-VisitPanoSql -Conn $ezConn -PatientID $PatientID -VisitDateYmd $VisitDateYmd -OutDir $OutDir -NamePrefix $NamePrefix -AllowOlder:$AllowOlder)
}
function Close-XrayConnections {
    if ($dimaxisConn) { $dimaxisConn.Close() }
    if ($ezConn -is [System.Data.Odbc.OdbcConnection]) { $ezConn.Close() }
    if ($wmConn) { $wmConn.Close() }
}

# NHI proof rules told by the clinic: code lists live in nhi_rules.ps1.
. "$PSScriptRoot\nhi_rules.ps1"

$rocStart = ConvertTo-RocDateString $StartDate
$rocEnd   = ConvertTo-RocDateString $EndDate
Write-Host "range: $rocStart ~ $rocEnd"

function Roc7-ToYmd([string]$roc) {
    $roc = $roc.Trim()
    if ($roc.Length -ne 7) { return $null }
    $y = [int]$roc.Substring(0,3) + 1911
    return ("{0:D4}{1}" -f $y, $roc.Substring(3,4))
}

function Key($pid_, $visitNo) { "$($pid_.Trim())|$([int]$visitNo)" }

$visitRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'operate.DBF'), @('病歷編號','就診次數','就診日期','醫師代號','健保診察碼'), '就診日期', $rocStart, $rocEnd, $null, $null)
Write-Host "operate rows: $($visitRows.Count)"
$visitKeys = [System.Collections.Generic.HashSet[string]]::new()
$visitByKey = @{}
foreach ($row in $visitRows) { $k = Key $row[0] $row[1]; [void]$visitKeys.Add($k); $visitByKey[$k] = [pscustomobject]@{ 病歷編號=$row[0]; 就診次數=$row[1]; 就診日期=$row[2]; 醫師代號=$row[3] } }

$opRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'op_opasm.DBF'), @('病歷編號','就診次數','處置代號','位置代號'), $null, $null, $null, @('病歷編號','就診次數'), $visitKeys)
Write-Host "op_opasm rows: $($opRows.Count)"

$rules = Read-Dbf -Path (Join-Path $script:Site.CooperRoot 'OPERASMC.DBF')
$needsXrayCode = @{}
foreach ($r in $rules) { $needsXrayCode[$r.醫令編號.Trim()] = ($r.'內含Ｘ光' -eq 'Y') -or ($r.'檢附Ｘ光' -eq 'Y') }
$needXrayVisitKeys = [System.Collections.Generic.HashSet[string]]::new()
$codesByKey = @{}
# 根管治療相關代碼記錄的位置代號（見下方「90015C/90001C 家族」小節）用來
# 跟 AI 視覺判讀出來的牙位做比對——同一筆就診可能有好幾個代碼，只取第一
# 個有值的（同一療程理當是同一顆牙，簡化處理，沒有逐一核對每個代碼是否
# 一致）。
$rootCanalRelatedCodes = $periapicalOnlyCodes
$positionByKey = @{}
foreach ($o in $opRows) {
    $code = $o[2].Trim()
    $k = Key $o[0] $o[1]
    if (-not $codesByKey.ContainsKey($k)) { $codesByKey[$k] = New-Object System.Collections.Generic.List[string] }
    $codesByKey[$k].Add($code)
    # Cooper's own flag, or a code the clinic's rules ask a film for (Cooper's
    # table does not list 92092C, 91016C or the perio codes at all).
    if (($needsXrayCode.ContainsKey($code) -and $needsXrayCode[$code]) -or $code -in $filmRuleCodes) { [void]$needXrayVisitKeys.Add($k) }
    if (-not $positionByKey.ContainsKey($k) -and $code -in $rootCanalRelatedCodes) {
        $pos = $o[3].ToString().Trim()
        if ($pos) { $positionByKey[$k] = $pos }
    }
}
# 00315C is an examination-fee code: Cooper keeps it on the visit itself
# (operate.DBF 健保診察碼), not among the treatment lines, so it has to be
# picked up from there.
foreach ($row in $visitRows) {
    $examCode = $row[4].Trim()
    if ($examCode -in $sameDayPanoCodes) {
        $k = Key $row[0] $row[1]
        if (-not $codesByKey.ContainsKey($k)) { $codesByKey[$k] = New-Object System.Collections.Generic.List[string] }
        $codesByKey[$k].Add($examCode)
        [void]$needXrayVisitKeys.Add($k)
    }
}
Write-Host "needXray keys: $($needXrayVisitKeys.Count)"

$rcRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'e2_data\E_rc13.DBF'), @('病歷編號','就診次數'), $null, $null, $null, @('病歷編號','就診次數'), $needXrayVisitKeys)
Write-Host "E_rc13 rows: $($rcRows.Count)"
# A visit is done only when it has as many attachments as its codes call for
# (nhi_rules.ps1), not merely "at least one" -- otherwise a visit that needs a
# film AND a photo drops out of sight as soon as either is attached.
$attachCount = @{}
foreach ($r in $rcRows) { $k = Key $r[0] $r[1]; $attachCount[$k] = 1 + [int]$attachCount[$k] }

$missingKeys = $needXrayVisitKeys | Where-Object { $IncludeComplete -or [int]$attachCount[$_] -lt (Get-RequiredEvidence -Codes @($codesByKey[$_])).Total }
$missingVisits = foreach ($k in $missingKeys) { $visitByKey[$k] }
Write-Host "missing visits: $(($missingVisits | Measure-Object).Count)"

if (-not $missingVisits -or ($missingVisits | Measure-Object).Count -eq 0) {
    Write-Host "沒有需要處理的項目。"
    Close-XrayConnections
    return @()
}

$patientIds = $missingVisits | Select-Object -ExpandProperty 病歷編號 -Unique
$idsL = [System.Collections.Generic.HashSet[string]]::new([string[]]($patientIds | ForEach-Object { $_.Trim() }))
$patientRows = [FastDbf]::Scan((Join-Path $script:Site.CooperRoot 'PATIENT.DBF'), @('病歷編號','病患姓名','出生日期'), $null, $null, $null, @('病歷編號'), $idsL)
Write-Host "patient rows: $($patientRows.Count)"
$patientById = @{}
foreach ($row in $patientRows) { $patientById[$row[0].Trim()] = [pscustomobject]@{ 病歷編號=$row[0]; 病患姓名=$row[1]; 出生日期=$row[2] } }

$StagingRoot = "$PSScriptRoot\xray_staging"
if (-not (Test-Path $StagingRoot)) { New-Item -ItemType Directory -Path $StagingRoot -Force | Out-Null }
$summary = New-Object System.Collections.Generic.List[object]
$i2 = 0
foreach ($v in ($missingVisits | Sort-Object 就診日期, 病歷編號)) {
    $i2++
    $pid_ = $v.病歷編號.Trim()
    $pt = $patientById[$pid_]
    $name = if ($pt) { $pt.病患姓名.Trim() } else { $pid_ }
    $dob  = if ($pt) { $pt.出生日期.Trim() } else { '' }
    $visitDate = $v.就診日期.Trim()
    $visitNo = [int]$v.就診次數
    $rocYear = $visitDate.Substring(0,3)
    $folderName = "{0}_{1}_{2}_{3:D3}" -f $name, $dob, $pid_, $visitNo
    $outDir = Join-Path $StagingRoot (Join-Path $rocYear (Join-Path $visitDate $folderName))
    $namePrefix = "{0}_{1}" -f $pid_.Substring(5), $visitDate.Substring(3,4)
    # For the launcher's progress bar (it sets DRCOOPER_PROGRESS): step, done, total.
    if ($env:DRCOOPER_PROGRESS) { Write-Host "##progress 1 $($i2 - 1) $($missingVisits.Count) 第 $i2／$($missingVisits.Count) 筆就診" }
    Write-Host ("  [{0}/{1}] {2} 就診{3}次{4} ..." -f $i2, $missingVisits.Count, $pid_, $visitDate, $visitNo) -NoNewline
    $visitYmd = Roc7-ToYmd $visitDate
    # The day's films: Dimaxis's, or Will-Master's or i-Dixel's (panoramic and intra-oral alike).
    if ($useWillMaster) { $files = @(Export-WillMasterVisitFilms -Conn $wmConn -PatientID $pid_ -VisitDateYmd $visitYmd -OutDir $outDir -NamePrefix $namePrefix) }
    elseif ($useIDixel) { $files = @(Export-IDixelVisitFilms -Conn $ixConn -PatientID $pid_ -VisitDateYmd $visitYmd -OutDir $outDir -NamePrefix $namePrefix) }
    else { $files = @(Export-VisitXraysSql -Conn $dimaxisConn -PatientID $pid_ -VisitDateYmd $visitYmd -OutDir $outDir -NamePrefix $namePrefix) }
    $codes = @($codesByKey[(Key $v.病歷編號 $v.就診次數)])
    $notes = @()

    # Nothing taken that day + extraction code: any panoramic film counts.
    if ($files.Count -eq 0 -and @($codes | Where-Object { $_ -in $panoOkCodes }).Count -gt 0) {
        if (-not $panoConn) {
            $notes += "$panoSource 未連線，環口片未查"
        } else {
            try {
                $pano = @(Export-PanoForVisit $pid_ $visitYmd $outDir $namePrefix $true)
                if ($pano.Count -gt 0) {
                    $files += $pano
                    $takenOn = @($pano | ForEach-Object { if ($_ -match '_PAN_(\d{8})_[EWMR]\d+\.jpg$') { $Matches[1] } } | Select-Object -Unique)
                    $notes += "$panoSource 環口片（拍攝日 $($takenOn -join '、')）"
                    $kindNote = Get-EzDentPanoKindNote $pano; if ($kindNote) { $notes = @($kindNote) + @($notes) }
                }
            } catch {
                $notes += "$panoSource 查詢失敗：$($_.Exception.Message)"
            }
        }
    }

    # 00315C：申報本身就含當天拍的環口片，所以要附「當天」的環口片（不能
    # 用舊片）。牙周病統合治療三個階段都要治療前全口 X 光：滿 31 歲附環口
    # 片即可（可用就診日之前的舊片），未滿 31 歲要全口根尖片（Dimaxis 當天
    # 的根尖片上面已經匯出，這裡只加註提醒）。
    $wantSameDayPano = @($codes | Where-Object { $_ -in $sameDayPanoCodes }).Count -gt 0
    $wantPerioXray = @($codes | Where-Object { $_ -in $perioXrayCodes }).Count -gt 0
    # 91008C（齒齦下刮除術－局部）：環口片，可用舊片，沒有年齡限制。
    $wantPanoRequired = @($codes | Where-Object { $_ -in $panoRequiredCodes }).Count -gt 0

    # 牙周病統合治療（診所 2026-11-28）：有 14 張根尖片的片套（Dimaxis 的
    # 「14 Image FMX」）就附整套，沒有才附環口片。片套要在這次就診當天或之前
    # $perioFmxMaxAgeDays 天內拍的（太舊的不算治療前 X 光）。
    $hasFmx = $false; $fmxToCheck = $false
    if ($wantPerioXray -and $useWillMaster) {
        # Will-Master has no 片套: a day with many periapicals covering all four
        # quadrants is taken as the full-mouth set (willmaster_export.ps1
        # Get-WillMasterFmxSet), and the note asks for it to be checked.
        try {
            $fmx = Get-WillMasterFmxSet -Conn $wmConn -PatientID $pid_ -OnOrBeforeYmd $visitYmd -MaxAgeDays $perioFmxMaxAgeDays
            if ($fmx) {
                $fmxFiles = @(Export-WillMasterFilmRows -Conn $wmConn -PatientID $pid_ -Films $fmx.Films -OutDir $outDir -NamePrefix $namePrefix)
                foreach ($f in $fmxFiles) { if ($files -notcontains $f) { $files += $f } }    # taken today: already exported above
                $hasFmx = $fmxFiles.Count -gt 0
                $shown = '{0}/{1}/{2}' -f $fmx.Date.Substring(0, 4), $fmx.Date.Substring(4, 2), $fmx.Date.Substring(6, 2)
                $notes += "Will-Master 在 $shown 有 $($fmxFiles.Count) 張根尖片，當作全口根尖片：請確認是不是整套"
            }
        } catch {
            $notes += "Will-Master 全口根尖片查詢失敗：$($_.Exception.Message)"
        }
    } elseif ($wantPerioXray -and $useIDixel) {
        # i-Dixel gives no 片套 and no tooth numbers: a day with 14 or more
        # periapicals is taken as the set, and a person has to check it.
        try {
            $fmx = Get-IDixelFmxSet -Conn $ixConn -PatientID $pid_ -OnOrBeforeYmd $visitYmd -MaxAgeDays $perioFmxMaxAgeDays
            if ($fmx) {
                $fmxFiles = @(Export-IDixelFilmRows -Conn $ixConn -PatientID $pid_ -Films $fmx.Films -OutDir $outDir -NamePrefix $namePrefix)
                foreach ($f in $fmxFiles) { if ($files -notcontains $f) { $files += $f } }    # taken today: already exported above
                $hasFmx = $fmxFiles.Count -gt 0; $fmxToCheck = $hasFmx
                $shown = "{0}/{1}/{2}" -f $fmx.Date.Substring(0, 4), $fmx.Date.Substring(4, 2), $fmx.Date.Substring(6, 2)
                $notes += "i-Dixel 在 $shown 有 $($fmxFiles.Count) 張根尖片，當作全口根尖片：請確認是不是整套"
            }
        } catch {
            $notes += "i-Dixel 全口根尖片查詢失敗：$($_.Exception.Message)"
        }
    } elseif ($wantPerioXray) {
        try {
            $fmx = Get-DimaxisFmxSet -Conn $dimaxisConn -PatientID $pid_ -OnOrBeforeYmd $visitYmd -MaxAgeDays $perioFmxMaxAgeDays
            if ($fmx) {
                $fmxFiles = @(Export-DimaxisImageRows -Conn $dimaxisConn -PatientID $pid_ -Rows $fmx.Rows -OutDir $outDir -NamePrefix $namePrefix)
                foreach ($f in $fmxFiles) { if ($files -notcontains $f) { $files += $f } }    # taken today: already exported above
                $hasFmx = $fmxFiles.Count -gt 0
                $expected = $(if ($fmx.Template -match '^\s*(\d+)') { [int]$Matches[1] } else { 0 })
                $shown = '{0}/{1}/{2}' -f $fmx.Date.Substring(0, 4), $fmx.Date.Substring(4, 2), $fmx.Date.Substring(6, 2)
                $notes += "Dimaxis 全口根尖片片套「$($fmx.Template)」（拍攝日 $shown，$($fmxFiles.Count) 張）" + $(if ($expected -gt 0 -and $fmxFiles.Count -lt $expected) { "：片套只有 $($fmxFiles.Count)/$expected 張，請確認" } else { '' })
            }
        } catch {
            $notes += "Dimaxis 片套查詢失敗：$($_.Exception.Message)"
        }
    }

    $hasPano = @($files | Where-Object { $_ -match '_PAN_' }).Count -gt 0
    if (-not $hasPano -and ($wantSameDayPano -or ($wantPerioXray -and -not $hasFmx) -or $wantPanoRequired)) {
        $age = $null
        if ($dob -match '^\d{7}$') {
            try {
                $birth = [datetime]::ParseExact(('{0:D4}{1}' -f ([int]$dob.Substring(0, 3) + 1911), $dob.Substring(3, 4)), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
                $visitDay = [datetime]::ParseExact($visitYmd, 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
                $age = $visitDay.Year - $birth.Year; if ($visitDay -lt $birth.AddYears($age)) { $age-- }
            } catch {}
        }
        $perioNeedsPeriapicals = $wantPerioXray -and -not $wantSameDayPano -and -not $wantPanoRequired -and ($null -ne $age) -and $age -lt $perioPanoMinAge
        if ($perioNeedsPeriapicals) {
            $notes += "牙周病統合治療：病患 $age 歲（未滿 $perioPanoMinAge 歲），治療前 X 光要全口根尖片，不能只附環口片"
        } elseif (-not $panoConn) {
            $notes += "$panoSource 未連線，環口片未查"
        } else {
            try {
                $pano = @(Export-PanoForVisit $pid_ $visitYmd $outDir $namePrefix (-not $wantSameDayPano))
                if ($pano.Count -gt 0) {
                    $files += $pano
                    $takenOn = @($pano | ForEach-Object { if ($_ -match '_PAN_(\d{8})_[EWMR]\d+\.jpg$') { $Matches[1] } } | Select-Object -Unique)
                    $notes += "$panoSource 環口片（拍攝日 $($takenOn -join '、')）"
                    $kindNote = Get-EzDentPanoKindNote $pano; if ($kindNote) { $notes = @($kindNote) + @($notes) }
                } elseif ($wantSameDayPano) {
                    $notes += "00315C 需要當天的環口片，$panoSource 找不到當天拍的"
                } elseif ($wantPerioXray) {
                    $notes += "牙周病統合治療需要治療前環口片，$panoSource 找不到"
                } else {
                    $notes += "$(@($codes | Where-Object { $_ -in $panoRequiredCodes }) -join '、') 需要環口片，$panoSource 找不到"
                }
            } catch {
                $notes += "$panoSource 查詢失敗：$($_.Exception.Message)"
            }
        }
    }

    # 較早的環口片（site.olderFilms，第三間診所 2026-12-25 要求自動找舊片）：91021C~23C
    # 除了上面找到的，再列出前一次拍的；91018C 當天有拍時也列出前一次拍的。那間診所
    # 2026/11 每次就診只附一張，有時附當天的、有時附較早的，程式分不出來，所以由人挑選。
    $olderPanoPick = ''
    if ($useIDixel -and $script:Site.OlderFilms -and -not $hasFmx -and ($wantPerioXray -or $codes -contains '91018C')) {
        $panoDates = @($files | ForEach-Object { if ($_ -match '_PAN_(\d{8})_') { $Matches[1] } } | Sort-Object -Unique)
        if ($panoDates.Count -gt 0 -and ($wantPerioXray -or $panoDates -contains $visitYmd)) {
            try {
                $earlier = @(Export-IDixelEarlierPano -Conn $ixConn -PatientID $pid_ -BeforeYmd $panoDates[0] -OutDir $outDir -NamePrefix $namePrefix | Where-Object { $files -notcontains $_ })
                if ($earlier.Count -gt 0) {
                    $files += $earlier
                    $all = @($files | ForEach-Object { if ($_ -match '_PAN_(\d{8})_') { $Matches[1] } } | Sort-Object -Unique -Descending)
                    $notes += "也列出較早的環口片（拍攝日 $($all[-1])）"
                    $olderPanoPick = "列出 $($all.Count) 個日期的環口片（$($all -join '、')）：請把要附的按「確認」，其他按「有誤」"
                }
            } catch {
                $notes += "較早的環口片查詢失敗：$($_.Exception.Message)"
            }
        }
    }

    # 90015C/90001C 家族（根管治療）的術前/術後規則：90015C 單獨申報要術
    # 前片、完成代碼單獨申報要術後片、兩者同一次申報兩張都要。哪個方向都
    # 一樣是找「這筆就診當天」的根尖片（Export-VisitXraysSql 本來就是精確
    # 比對就診當天日期），所以單獨申報的情況不用額外處理；只有「同一次申
    # 報兩者都有」時才需要額外檢查是不是真的匯出到 2 張——但匯出的檔案當
    # 天日期一樣、無法單靠日期分辨哪張是術前哪張是術後，这需要人工確認
    # （未來若要自動判斷，見 README「給『AI 視覺判讀』功能的備註」）。
    # 90015C 的術前片另外多一條規則：根尖片真的找不到時，可以用舊的環口
    # 片頂替（見下方 $preOpPanoFiles）。
    $periapicalFiles = @($files | Where-Object { $_ -match '_INTRA_' })
    $hasPreOpCode = $codes -contains $rootCanalPreOpCode
    $hasPostOpCode = @($codes | Where-Object { $_ -in $rootCanalPostOpCodes }).Count -gt 0
    $needsBothDirections = $hasPreOpCode -and $hasPostOpCode
    $needsPeriapicalOnly = @($codes | Where-Object { $_ -in $periapicalOnlyCodes }).Count -gt 0

    # 根管治療的術前片常是之前拍的（site.olderFilms，第三間診所 2026-12-25）：先找出
    # 較早的根尖片；當天的片已經夠確定時不列（見下方 $useOlderPa）。90015C 單獨申報、
    # 當天有拍根尖片時，術前片就是當天的，不用找。
    $olderPaFiles = @(); $coverage = $null
    $endoCode = @($codes | Where-Object { $_ -eq $rootCanalPreOpCode -or $_ -in $rootCanalPostOpCodes -or $_ -in $difficultCase2FilmCodes -or $_ -in $difficultCase3FilmCodes })
    $preOpOnly = $endoCode.Count -gt 0 -and @($endoCode | Where-Object { $_ -ne $rootCanalPreOpCode }).Count -eq 0
    if ($useIDixel -and $script:Site.OlderFilms -and $endoCode.Count -gt 0 -and -not ($preOpOnly -and $periapicalFiles.Count -gt 0)) {
        try { $olderPaFiles = @(Export-IDixelEarlierPeriapicals -Conn $ixConn -PatientID $pid_ -BeforeYmd $visitYmd -OutDir $outDir -NamePrefix $namePrefix | Where-Object { $files -notcontains $_ }) }
        catch { $notes += "較早的根尖片查詢失敗：$($_.Exception.Message)" }
    }

    # 90015C 的術前片：根尖片找不到時，也可以用舊的環口片頂替（使用者
    # 2026-11-27 新增的規則）。只適用於術前這一張——90001C 家族的術後片
    # 一定要根尖片，環口片不能頂替，所以只在完全沒有根尖片時才查環口片。
    $preOpPanoFiles = @()
    if ($hasPreOpCode -and $periapicalFiles.Count -eq 0 -and $olderPaFiles.Count -eq 0) {
        if (-not $panoConn) {
            $notes += "90015C術前片：$panoSource 未連線，環口片未查"
        } else {
            try {
                $preOpPanoFiles = @(Export-PanoForVisit $pid_ $visitYmd $outDir $namePrefix $true)
                if ($preOpPanoFiles.Count -gt 0) {
                    $files += $preOpPanoFiles
                    $takenOn = @($preOpPanoFiles | ForEach-Object { if ($_ -match '_PAN_(\d{8})_[EWMR]\d+\.jpg$') { $Matches[1] } } | Select-Object -Unique)
                    $notes += "90015C術前片改用${panoSource}環口片（拍攝日 $($takenOn -join '、')）"
                    $kindNote = Get-EzDentPanoKindNote $preOpPanoFiles; if ($kindNote) { $notes = @($kindNote) + @($notes) }
                }
            } catch {
                $notes += "90015C術前片：${panoSource}查詢失敗：$($_.Exception.Message)"
            }
        }
    }

    # 難症特別處理（90091C~97C，2026-11-27 使用者確認診所有在用）：跟
    # 90001C 家族一樣，通常是同一天跟完成代碼一起申報，所以沿用同一套
    # 「同次申報」判斷——90095C~97C 比較嚴格，需要術前+術中(插針)+術後
    # 三張；90091C~94C 等同於一般的術前+術後兩張。
    $hasDifficult2 = @($codes | Where-Object { $_ -in $difficultCase2FilmCodes }).Count -gt 0
    $hasDifficult3 = @($codes | Where-Object { $_ -in $difficultCase3FilmCodes }).Count -gt 0

    $requiredStages = $null
    if ($hasDifficult3) { $requiredStages = @('pre', 'intra', 'post') }
    elseif ($needsBothDirections -or $hasDifficult2) { $requiredStages = @('pre', 'post') }

    $expectedTooth = $positionByKey[(Key $v.病歷編號 $v.就診次數)]

    # When the program cannot tell which of the day's films are the ones the
    # code asks for, every film of that day is already in $files (Dimaxis is
    # queried for the whole day) and the review page lists them all; $pickNote
    # tells the assistant to choose, and such a visit is never uploaded
    # automatically. $stageByFile carries the AI's per-film reading so each
    # tile can say what the AI thought it was.
    $pickNote = ''
    $stageByFile = @{}
    $stageName = @{ pre = '術前'; intra = '術中插針'; post = '術後'; unclear = '無法判斷' }
    $confName = @{ high = '高'; mid = '中'; medium = '中'; low = '低' }
    $wantText = $(if ($requiredStages) { (($requiredStages | ForEach-Object { $stageName[$_] }) -join '、') + ' 各 1 張' } else { '' })

    $needsPeriapical = $false
    if ($requiredStages) {
        # 需要 2 張以上根尖片的情況（同次申報術前+術後，或難症特別處理）：
        # 環口片只能頂替 90015C 的術前那一張，其餘方向一定要根尖片。張數不
        # 夠時直接標記，不用花 API 叫 AI 判讀；張數夠的話，用
        # Get-PeriapicalFilmReading 實際判讀每張是術前/術中/術後，而不是只
        # 看數字夠不夠（見 periapical_read.ps1、README「給『AI 視覺判讀』
        # 功能的備註」），同時核對 Cooper 病歷記載的牙位（位置代號）。
        if ($periapicalFiles.Count -eq 0) {
            $needsPeriapical = $true
            $note = "需 $($requiredStages.Count) 張根尖片（$(($requiredStages | ForEach-Object { @{pre='術前';intra='術中插針';post='術後'}[$_] }) -join '+')），目前 0 張"
            if ($preOpPanoFiles.Count -gt 0) { $note += "；90015C術前已用環口片頂替，但其餘方向仍需根尖片" }
            if ($olderPaFiles.Count -gt 0) { $note = "需要$wantText，當天沒有根尖片，只有較早拍的" }
            $notes += $note
        } elseif ($periapicalFiles.Count -lt $requiredStages.Count -and $periapicalFiles.Count + $olderPaFiles.Count -ge $requiredStages.Count) {
            $notes += "需要$wantText，當天只有 $($periapicalFiles.Count) 張根尖片，其餘要從較早拍的裡面挑"
        } elseif ($periapicalFiles.Count -lt $requiredStages.Count) {
            $needsPeriapical = $true
            $notes += "需 $($requiredStages.Count) 張根尖片，目前只匯出到 $($periapicalFiles.Count) 張，一定不齊全（未呼叫 AI 判讀，張數已經不夠）"
            $pickNote = "需要$wantText，當天只有 $($periapicalFiles.Count) 張根尖片，全部列出來：請確認要附的，缺的那張要另外找"
        } else {
            $coverage = Test-PeriapicalStageCoverage -FilePaths $periapicalFiles -RequiredStages $requiredStages -ExpectedToothNumber $expectedTooth
            $needsPeriapical = -not $coverage.Satisfied
            $notes += $coverage.Note
            foreach ($r in @($coverage.Readings)) {
                if ($r.NoAi) { $stageByFile[$r.File] = '沒有 AI 判讀：請看片子決定是術前還是術後'; continue }
                $label = "AI 判讀：$($stageName[[string]$r.Stage])（信心$($confName[[string]$r.Confidence])"
                if ($r.ToothNumber) { $label += "，牙位 $($r.ToothNumber)" }
                $stageByFile[$r.File] = $label + '）'
            }
            if ($coverage.NoAi) {
                $pickNote = "需要$wantText，沒有使用 AI 判讀，當天的 $($periapicalFiles.Count) 張根尖片全部列出來：請看片子把要附的按「確認」，其他按「有誤」"
            } elseif (-not $coverage.Satisfied -or $periapicalFiles.Count -gt $requiredStages.Count) {
                $pickNote = "需要$wantText，AI 沒辦法確定是哪幾張，當天的 $($periapicalFiles.Count) 張根尖片全部列出來：請把要附的按「確認」，其他按「有誤」"
            }
        }
    } elseif ($needsPeriapicalOnly -and $periapicalFiles.Count -eq 0 -and $preOpPanoFiles.Count -eq 0 -and -not ($olderPaFiles.Count -gt 0 -and @($codes | Where-Object { $_ -in $periapicalOnlyCodes -and $_ -ne $rootCanalPreOpCode }).Count -eq 0)) {
        $needsPeriapical = $true
        $missingCodes = (@($codes | Where-Object { $_ -in $periapicalOnlyCodes }) -join '、')
        $notes += "$missingCodes 缺根尖片"
    } elseif (($hasPreOpCode -or $hasPostOpCode) -and $periapicalFiles.Count -gt 1) {
        # 90015C alone wants the pre-op film, a 90001C-family code alone the
        # post-op one; with several films that day (working-length films, a
        # retake) the program does not know which is which.
        $pickNote = "需要$(if ($hasPreOpCode) { '術前' } else { '術後' })根尖片 1 張，當天有 $($periapicalFiles.Count) 張，全部列出來：請把要附的按「確認」，其他按「有誤」"
    }

    # 90007C／90008C／92030C（去除牙冠、去除釘柱、前齒根尖切除，診所
    # 2026-11-28）：術前、術後各一張，根尖片或環口片都可以。當天的片不到兩
    # 張時，補查 EzDent-i 的環口片（通常是之前拍的，當術前片）。哪張是術
    # 前、哪張是術後不叫 AI 判讀（periapical_read.ps1 是針對根管充填寫
    # 的），在備註提醒人工確認。
    $prePostCodes = @($codes | Where-Object { $_ -in $prePostFilmCodes } | Select-Object -Unique)
    if ($prePostCodes.Count -gt 0) {
        if ($files.Count -lt 2 -and @($files | Where-Object { $_ -match '_PAN_' }).Count -eq 0) {
            if (-not $panoConn) {
                $notes += "$panoSource 未連線，環口片未查"
            } else {
                try {
                    $pano = @(Export-PanoForVisit $pid_ $visitYmd $outDir $namePrefix $true)
                    if ($pano.Count -gt 0) {
                        $files += $pano
                        $takenOn = @($pano | ForEach-Object { if ($_ -match '_PAN_(\d{8})_[EWMR]\d+\.jpg$') { $Matches[1] } } | Select-Object -Unique)
                        $notes += "$panoSource 環口片（拍攝日 $($takenOn -join '、')）"
                        $kindNote = Get-EzDentPanoKindNote $pano; if ($kindNote) { $notes = @($kindNote) + @($notes) }
                    }
                } catch {
                    $notes += "$panoSource 查詢失敗：$($_.Exception.Message)"
                }
            }
        }
        $label = $prePostCodes -join '、'
        if ($files.Count -ge 2) {
            $notes += "$label 需術前、術後各一張：找到 $($files.Count) 張，請確認術前、術後都有"
            if ($files.Count -gt 2 -and -not $pickNote) { $pickNote = "需要術前、術後各 1 張，找到 $($files.Count) 張，全部列出來：請把要附的按「確認」，其他按「有誤」" }
        } else {
            $needsPeriapical = $true
            $notes += "$label 需術前、術後各一張，目前只找到 $($files.Count) 張"
        }
    }

    # The earlier periapicals join the list last, so the counts above are the day's own
    # films. Not when the AI already found every film it needs among the day's.
    $useOlderPa = $olderPaFiles.Count -gt 0 -and -not ($coverage -and $coverage.Satisfied -and -not $coverage.NoAi)
    if ($useOlderPa) {
        $files += $olderPaFiles
        foreach ($f in $olderPaFiles) { if ($f -match '_INTRA_(\d{4})(\d{2})(\d{2})_') { $stageByFile[(Split-Path $f -Leaf)] = "較早拍的根尖片（$($Matches[1])/$($Matches[2])/$($Matches[3])）：可能是術前片，請核對是不是同一顆牙" } }
        $notes += "也列出較早的根尖片 $($olderPaFiles.Count) 張"
        $pickNote = "$(if ($wantText) { "需要$wantText" } elseif ($preOpOnly) { '需要術前根尖片 1 張' } else { '需要術後根尖片，診所有時也附術前片' })；當天 $($periapicalFiles.Count) 張、較早拍的 $($olderPaFiles.Count) 張根尖片全部列出來：請核對牙位，把要附的按「確認」，其他按「有誤」"
    }
    if ($olderPanoPick) { $pickNote = (@($pickNote, $olderPanoPick) | Where-Object { $_ }) -join '；' }

    # Will-Master keeps the tooth numbers chosen when a periapical was taken
    # (Dimaxis keeps none): shown beside each film, after the AI's reading if any.
    if ($useWillMaster) {
        foreach ($f in @($files | Where-Object { $_ -match '_INTRA_' })) {
            $t = (Get-WillMasterFilmTooth $f) -replace '[^0-9,.]', ''
            if (-not $t) { continue }
            $leaf = Split-Path $f -Leaf
            $stageByFile[$leaf] = (@($stageByFile[$leaf], "Will-Master 記錄的牙位：$t") | Where-Object { $_ }) -join '，'
        }
    }

    # i-Dixel: beside each film, whether its direction was changed or is unsure;
    # and what a person has to know about this visit (RAY not searched, a picture
    # left out). RAY is only mentioned where a panoramic could have been used.
    if ($useIDixel) {
        $directionCheck = $false
        foreach ($f in $files) {
            $t = Get-IDixelFilmNote $f
            if (-not $t) { continue }
            $directionCheck = $true
            $leaf = Split-Path $f -Leaf
            $stageByFile[$leaf] = (@($stageByFile[$leaf], $t) | Where-Object { $_ }) -join '，'
        }
        # A visit with 需挑選 is never uploaded automatically.
        if (-not $pickNote -and $fmxToCheck) { $pickNote = '這些根尖片是用張數判斷成全口片套的，請確認是不是整套' }
        if (-not $pickNote -and $directionCheck) { $pickNote = '有片子的方向要核對（看片子旁的說明），請對照 TROPHY 確認左右再按「確認」' }
        $panoUsable = $wantSameDayPano -or $wantPerioXray -or $wantPanoRequired -or $hasPreOpCode -or $prePostCodes.Count -gt 0 -or @($codes | Where-Object { $_ -in $panoOkCodes }).Count -gt 0
        $ixNotes = @(Receive-IDixelNotes $ixConn | Where-Object { $panoUsable -or $_ -notlike '*RAY 環口片*' })
        $notes = @($ixNotes | Where-Object { $_ -like '⚠*' }) + @($notes) + @($ixNotes | Where-Object { $_ -notlike '⚠*' })
    }

    Write-Host (" exported={0} {1}" -f $files.Count, ($notes -join '；'))
    $summary.Add([pscustomobject]@{
        病歷編號 = $pid_; 病患姓名 = $name; 就診日期 = $visitDate; 就診次數 = $visitNo
        醫師代號 = $v.醫師代號; 匯出張數 = $files.Count; 缺根尖片 = $needsPeriapical; 備註 = ($notes -join '；')
        需挑選 = $pickNote
        判讀 = (@($stageByFile.Keys | ForEach-Object { "$_=$($stageByFile[$_])" }) -join '|')
        資料夾 = $outDir; 檔案 = ($files -join ';')
    })
}
$csvPath = Join-Path $StagingRoot "review_$rocStart`_$rocEnd.csv"
$summary | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
$notFound = @($summary | Where-Object { $_.匯出張數 -eq 0 })
Write-Host "`n=== 完成 ==="
Write-Host ("總就診數: {0}" -f $summary.Count)
Write-Host ("成功匯出至少1張: {0}" -f ($summary | Where-Object { $_.匯出張數 -gt 0 } | Measure-Object).Count)
Write-Host ("完全沒匯出到(需人工確認): {0}" -f $notFound.Count)
if ($notFound.Count -gt 0) {
    Write-Host "`n!!! 以下就診找不到對應X光片，請人工確認 !!!"
    foreach ($nf in ($notFound | Sort-Object 就診日期, 病歷編號)) {
        Write-Host ("  - {0} (病歷編號 {1}) 就診日期 {2} 第{3}次" -f $nf.病患姓名, $nf.病歷編號, $nf.就診日期, $nf.就診次數)
    }
}
# Visits with no file at all are already listed above; these have some film,
# just not the periapical evidence their code(s) require (34001C/34002C, or
# the 90015C/90001C 家族 missing-direction/missing-count case -- see 備註).
$partial = @($summary | Where-Object { $_.缺根尖片 -and $_.匯出張數 -gt 0 })
if ($partial.Count -gt 0) {
    Write-Host "`n!!! 以下就診有匯出影像，但根尖片證明仍不齊全（詳見備註）!!!"
    foreach ($p in ($partial | Sort-Object 就診日期, 病歷編號)) {
        Write-Host ("  - {0} (病歷編號 {1}) 就診日期 {2} 第{3}次" -f $p.病患姓名, $p.病歷編號, $p.就診日期, $p.就診次數)
    }
}
$toPick = @($summary | Where-Object { $_.需挑選 })
if ($toPick.Count -gt 0) {
    Write-Host "`n以下就診不確定要附哪幾張，當天的片都列在審核頁面，請助理挑選："
    foreach ($p in ($toPick | Sort-Object 就診日期, 病歷編號)) {
        Write-Host ("  - {0} (病歷編號 {1}) 就診日期 {2} 第{3}次：{4}" -f $p.病患姓名, $p.病歷編號, $p.就診日期, $p.就診次數, $p.需挑選)
    }
}
Write-Host ("`n暫存資料夾: {0}" -f $StagingRoot)
Write-Host ("總表: {0}" -f $csvPath)
Close-XrayConnections
return $summary
