# site_config.ps1
# Every location that belongs to this clinic's network rather than to the
# program, in one place, so the same files run on another PC (or another
# clinic's setup) by changing settings instead of code.
#
# Defaults below are this clinic's. To override on a PC, add a "site" section
# to attachment_settings.json next to the scripts (that file is per-PC and not
# in the repo), with only the keys that differ, e.g.
#   { "site": { "cooperRoot": "Z:\\COOPER", "cameraFolders": ["\\\\NAS2\\camera"] } }
#
#   cooperRoot      Cooper's data folder AS COOPER ITSELF SEES IT -- the path it
#                   writes into its own image records (E_rc13.FILE_PATH). Use
#                   the same drive letter Cooper uses, not a UNC equivalent.
#   cameraFolders   where the clinic camera's photos land
#   dimaxisDsn      name of the 32-bit ODBC DSN for Dimaxis's SOLID database
#   ezdentHost      PC that runs EzDent-i's PostgreSQL database and holds its image files
#   photoCachePath  where AI photo readings are remembered. The clinic keeps one
#                   shared file on the NAS (2026-11-28) so a photo read on one
#                   PC is not paid for again on another. "local" = a file next
#                   to the scripts. When the shared folder cannot be reached the
#                   local file is used for that run, with a warning.
#   perioFormsPath  where the perio form page (perio_server.ps1) keeps each
#                   patient's pocket chart / plaque record and the finished
#                   sheet images. Shared on the NAS so any PC can carry on a
#                   chart started on another; "local" = a perio_forms folder next
#                   to the scripts. Unreachable -> local, with a warning.
# Dot-source it; it sets $script:Site.

$script:SiteDefaults = [ordered]@{
    cooperRoot     = 'Y:\COOPER'
    cameraFolders  = @('\\ClinicNAS\camera\1F camera', '\\ClinicNAS\camera\2F camera')
    dimaxisDsn     = 'tcpip 192.168.1.100 1313'
    ezdentHost     = '192.168.1.200'
    photoCachePath = '\\ClinicNAS\Download\ai photo recognize\photo_cache.json'
    perioFormsPath = '\\ClinicNAS\Download\ai photo recognize\perio_forms'
}

function Get-SiteConfig {
    $cfg = [ordered]@{}
    foreach ($k in $script:SiteDefaults.Keys) { $cfg[$k] = $script:SiteDefaults[$k] }
    $path = "$PSScriptRoot\attachment_settings.json"
    if (Test-Path -LiteralPath $path) {
        try {
            $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json
            if ($s.site) {
                foreach ($p in $s.site.PSObject.Properties) {
                    if ($cfg.Contains($p.Name) -and $null -ne $p.Value -and "$($p.Value)" -ne '') { $cfg[$p.Name] = $p.Value }
                }
            }
        } catch { Write-Warning "attachment_settings.json 讀不懂，路徑設定改用預設值：$($_.Exception.Message)" }
    }
    $root = ([string]$cfg.cooperRoot).TrimEnd('\')
    $localCache = "$PSScriptRoot\photo_cache.json"
    $cachePath = [string]$cfg.photoCachePath
    if (-not $cachePath -or $cachePath -eq 'local') { $cachePath = $localCache }
    $cacheFallback = $false
    if ($cachePath -ne $localCache) {
        # Checked once per process: this file is dot-sourced by every script,
        # and an unreachable network folder takes seconds to say so.
        if ($null -eq $global:SitePhotoCacheReachable -or $global:SitePhotoCacheChecked -ne $cachePath) {
            $ok = $false; try { $ok = Test-Path -LiteralPath (Split-Path $cachePath -Parent) } catch {}
            $global:SitePhotoCacheReachable = $ok; $global:SitePhotoCacheChecked = $cachePath
            if (-not $ok) { Write-Warning "連不到共用的辨識紀錄資料夾（$(Split-Path $cachePath -Parent)），這次改用這台電腦自己的紀錄檔；這次新辨識的照片，其他電腦之後會再辨識一次。" }
        }
        if (-not $global:SitePhotoCacheReachable) { $cachePath = $localCache; $cacheFallback = $true }
    }
    $localPerio = "$PSScriptRoot\perio_forms"
    $perioPath = ([string]$cfg.perioFormsPath).TrimEnd('\')
    if (-not $perioPath -or $perioPath -eq 'local') { $perioPath = $localPerio }
    $perioFallback = $false
    if ($perioPath -ne $localPerio) {
        if ($null -eq $global:SitePerioReachable -or $global:SitePerioChecked -ne $perioPath) {
            # The folder itself is created on first use; its parent has to be there.
            $ok = $false; try { $ok = Test-Path -LiteralPath (Split-Path $perioPath -Parent) } catch {}
            $global:SitePerioReachable = $ok; $global:SitePerioChecked = $perioPath
            if (-not $ok) { Write-Warning "連不到共用的牙周填表資料夾（$perioPath），這次改存在這台電腦；其他電腦看不到這次填的內容。" }
        }
        if (-not $global:SitePerioReachable) { $perioPath = $localPerio; $perioFallback = $true }
    }
    return [pscustomobject]@{
        CooperRoot     = $root
        CooperDataRoot = "$root\e2_data"    # not Join-Path: that throws when the drive letter does not exist on this PC
        CameraFolders  = [string[]]@($cfg.cameraFolders)
        DimaxisDsn     = [string]$cfg.dimaxisDsn
        EzDentHost     = [string]$cfg.ezdentHost
        PhotoCachePath = $cachePath
        PhotoCacheFallback = $cacheFallback    # true = the shared file could not be reached, using the local one
        PerioFormsPath = $perioPath
        PerioFormsFallback = $perioFallback
    }
}

$script:Site = Get-SiteConfig

# Called by the scripts that read Cooper's tables, before they touch them, so
# a PC that is not connected to Cooper's folder says so in plain words instead
# of failing with "Cannot find drive".
function Assert-CooperReachable {
    $probe = "$($script:Site.CooperRoot)\operate.DBF"
    $ok = $false; try { $ok = Test-Path -LiteralPath $probe } catch {}
    if (-not $ok) {
        throw "這台電腦連不到 Cooper 的資料夾（$($script:Site.CooperRoot)）。請確認已連上 Cooper 用的網路磁碟；位置不同時，在 attachment_settings.json 的 site.cooperRoot 設定。可執行 check_setup.ps1 檢查這台電腦還缺什麼。"
    }
}
