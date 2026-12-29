# visit_films.ps1
# The films of one visit, for a page to show: Get-VisitFilms. Taken out of
# finding_server.ps1 (2026-12-28) so that the 抽審 page (sampling_server.ps1)
# finds them the same way.
#
# Dot-source it after site_config, fastdbf, dimaxis_sql_export, ezdent_pano_sql,
# willmaster_export and idixel_export (the i-Dixel + RAY version). The caller sets $filmDir (where the pictures go) and
# $panoCodes (the codes whose visit may show an older pano when the day has none).
# $r needs Pid, Roc, VisitNo, Date (yyyy/MM/dd) and Code.

# ---- films ----
$script:DxConn = $null; $script:DxFailedAt = [datetime]::MinValue; $script:DxError = ''
$script:EzConn = $null; $script:EzFailedAt = [datetime]::MinValue; $script:EzError = ''
$script:WmConn = $null; $script:WmFailedAt = [datetime]::MinValue; $script:WmError = ''
$script:FilmsByVisit = @{}
function Get-VisitFilms($r, [switch]$FilmsOnly) {    # -FilmsOnly: not the pictures already attached in Cooper
    $vkey = "$($r.Pid)_$($r.Roc)_$('{0:D3}' -f $r.VisitNo)"
    if ($script:FilmsByVisit.ContainsKey($vkey)) { return $script:FilmsByVisit[$vkey] }
    $ymd = $r.Date -replace '/', ''
    $films = New-Object System.Collections.ArrayList; $notes = New-Object System.Collections.ArrayList
    # Will-Master (a clinic whose films are all in it, 2026-12-10): that day's
    # films, and for the pano codes an older pano when the day has none.
    # i-Dixel (with RAY's panoramics, 2026-12-24) goes the same way; $script:WmConn is whichever.
    $ix = $script:Site.XraySystem -eq 'idixel'
    $wm = $ix -or $script:Site.XraySystem -eq 'willmaster'
    $wmName = $(if ($ix) { 'i-Dixel' } else { 'Will-Master' })
    if ($wm) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:WmConn) {
                    if (((Get-Date) - $script:WmFailedAt).TotalSeconds -lt 60) { throw $script:WmError }
                    try { $script:WmConn = $(if ($ix) { Connect-IDixelFilms } else { Connect-WillMasterDb -NoPrompt }) } catch { $script:WmFailedAt = Get-Date; $script:WmError = "連不到 $wmName 的$(if ($ix) { "影像資料夾" } else { "資料庫" })（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:WmError }
                }
                if ($ix) { $got = @(Export-IDixelVisitFilms -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey) }
                else { $got = @(Export-WillMasterVisitFilms -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey) }
                if (@($got | Where-Object { $_ -match '_PAN_' }).Count -eq 0 -and ($r.Code -in $panoCodes -or $got.Count -eq 0)) {
                    if ($ix) { $got += @(Export-IDixelVisitPano -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes)) }
                    else { $got += @(Export-WillMasterVisitPano -Conn $script:WmConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes)) }
                }
                foreach ($f in $got) {
                    $d = $(if ($f -match '_(?:PAN|INTRA)_(\d{4})(\d{2})(\d{2})_[WMR]') { "$($Matches[1])/$($Matches[2])/$($Matches[3])" } else { $r.Date })
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = $(if ($f -match '_PAN_') { '環口片' } else { '根尖片／咬翼片' }); date = $d; source = $(if ($ix) { Get-IDixelFileSource $f } else { 'Will-Master' }); older = ($d -ne $r.Date) })
                    if ($ix) { $t = Get-IDixelFilmNote $f; if ($t) { [void]$notes.Add($t) } }
                }
                if ($ix) { foreach ($t in @(Receive-IDixelNotes $script:WmConn)) { [void]$notes.Add($t) } }
                break
            } catch {
                if ($script:WmConn) { try { $script:WmConn.Close() } catch {}; $script:WmConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # Dimaxis: that day's films.
    if (-not $wm -and $script:Site.DimaxisDsn) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:DxConn) {
                    if (((Get-Date) - $script:DxFailedAt).TotalSeconds -lt 60) { throw $script:DxError }
                    try { $script:DxConn = Connect-DimaxisSolidDb } catch { $script:DxFailedAt = Get-Date; $script:DxError = "連不到 Dimaxis 的資料庫（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:DxError }
                }
                # PNG, with Dimaxis's own display steps (Export-VisitXraysHq): the JPEGs made for attaching are too rough to read a film from.
                foreach ($f in @(Export-VisitXraysHq -Conn $script:DxConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey)) {
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = $(if ($f -match '_PAN_') { '環口片' } else { '根尖片／咬翼片' }); date = $r.Date; source = 'Dimaxis' })
                }
                break
            } catch {
                if ($script:DxConn) { try { $script:DxConn.Close() } catch {}; $script:DxConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # EzDent-i: the pano, for the pano codes (or when Dimaxis had nothing).
    if (-not $wm -and ($r.Code -in $panoCodes -or $films.Count -eq 0)) {
        for ($try = 1; $try -le 2; $try++) {
            try {
                if (-not $script:EzConn) {
                    if (((Get-Date) - $script:EzFailedAt).TotalSeconds -lt 60) { throw $script:EzError }
                    try { $script:EzConn = Connect-EzDentPanoDb -NoPrompt } catch { $script:EzFailedAt = Get-Date; $script:EzError = "連不到 EzDent-i 的資料庫（一分鐘後可再試）：$($_.Exception.Message)"; throw $script:EzError }
                }
                foreach ($f in @(Export-VisitPanoSql -Conn $script:EzConn -PatientID $r.Pid -VisitDateYmd $ymd -OutDir $filmDir -NamePrefix $vkey -AllowOlder:($r.Code -in $panoCodes))) {
                    $d = $(if ($f -match '_PAN_(\d{4})(\d{2})(\d{2})_') { "$($Matches[1])/$($Matches[2])/$($Matches[3])" } else { $r.Date })
                    [void]$films.Add([ordered]@{ file = [IO.Path]::GetFileName($f); kind = '環口片'; date = $d; source = 'EzDent-i'; older = ($d -ne $r.Date) })
                }
                break
            } catch {
                if ($script:EzConn) { try { $script:EzConn.Close() } catch {}; $script:EzConn = $null; if ($try -eq 1) { continue } }
                [void]$notes.Add([string]$_.Exception.Message); break
            }
        }
    }
    # Nothing from either: what is already attached to the visit in Cooper.
    if (-not $FilmsOnly -and $films.Count -eq 0) {
        try {
            $keys = [System.Collections.Generic.HashSet[string]]::new([string[]]@("$($r.Pid)|$($r.VisitNo)"))
            foreach ($a in [FastDbf]::Scan((Join-Path $script:Site.CooperDataRoot 'E_rc13.DBF'), [string[]]@('檔名', 'FILE_PATH'), $null, $null, $null, [string[]]@('病歷編號', '就診次數'), $keys)) {
                $src = Join-Path (ConvertTo-CooperLocalPath $a[1].Trim()) $a[0].Trim().ToLower()
                if ($src -notmatch '\.jpe?g$' -or -not (Test-Path -LiteralPath $src)) { continue }
                if (-not (Test-Path -LiteralPath $filmDir)) { New-Item -ItemType Directory -Path $filmDir -Force | Out-Null }
                $name = "{0}_ATT_{1}.jpg" -f $vkey, ([IO.Path]::GetFileNameWithoutExtension($src) -replace '[^A-Za-z0-9]', '')
                Copy-Item -LiteralPath $src -Destination (Join-Path $filmDir $name) -Force
                [void]$films.Add([ordered]@{ file = $name; kind = '已附在 Cooper 的圖'; date = $r.Date; source = 'Cooper' })
            }
        } catch { [void]$notes.Add("讀不到 Cooper 已附的圖：$($_.Exception.Message)") }
    }
    $res = [ordered]@{ films = @($films); notes = @($notes) }
    if ($films.Count -gt 0 -or $notes.Count -eq 0) { $script:FilmsByVisit[$vkey] = $res }    # a failed look-up is tried again next time
    return $res
}
