# check_setup.ps1
# Run on a PC before using the tool there (and after anything on the PC or
# network changes): checks every outside thing the tool depends on and says,
# for each one that is missing, what to do about it. Read-only -- it changes
# nothing. Must run in 32-bit PowerShell, like the tool itself:
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -ExecutionPolicy Bypass -File .\check_setup.ps1
#
# Get-SetupReport returns the same list as objects ({ Item; Ok; Detail; Fix })
# for a caller that wants to show it.

param(
    [switch]$Quiet,
    # Print the readable list only, without also returning the rows as objects
    # (the launcher window shows this script's output as it is).
    [switch]$TextOnly
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
. "$PSScriptRoot\site_config.ps1"
. "$PSScriptRoot\credmgr.ps1"
. "$PSScriptRoot\vision_providers.ps1"

function Get-SetupReport {
    $rows = New-Object System.Collections.ArrayList
    $add = { param($item, $ok, $detail, $fix) [void]$rows.Add([pscustomobject]@{ Item = $item; Ok = [bool]$ok; Detail = $detail; Fix = $(if ($ok) { '' } else { $fix }) }) }
    $site = $script:Site

    & $add '32-bit PowerShell' ([IntPtr]::Size -eq 4) "目前是 $([IntPtr]::Size * 8)-bit" '改用 C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe 執行（Dimaxis、EzDent-i、Cooper 的資料庫驅動都是 32-bit）。'

    $cooperOk = $false; try { $cooperOk = (Test-Path -LiteralPath "$($site.CooperRoot)\operate.DBF") -and (Test-Path -LiteralPath "$($site.CooperDataRoot)\E_rc13.DBF") } catch {}
    & $add 'Cooper 資料夾' $cooperOk $site.CooperRoot '這台電腦要跟 Cooper 用同一個磁碟代號連到 Cooper 的資料夾；位置不同時在 attachment_settings.json 的 site.cooperRoot 設定。'

    $cams = @($site.CameraFolders | ForEach-Object { [pscustomobject]@{ Path = $_; Ok = (Test-Path -LiteralPath $_) } })
    & $add '相機照片資料夾' (@($cams | Where-Object { -not $_.Ok }).Count -eq 0) (($cams | ForEach-Object { "$($_.Path)$(if ($_.Ok) { '' } else { '（連不到）' })" }) -join '；') '在檔案總管開一次這個網路資料夾並記住帳密；位置不同時改 site.cameraFolders。'

    $dsn = $null; try { $dsn = Get-OdbcDsn -Name $site.DimaxisDsn -Platform '32-bit' -ErrorAction Stop } catch {}
    & $add 'Dimaxis 資料來源（根尖片）' ([bool]$dsn) "32-bit ODBC DSN「$($site.DimaxisDsn)」" '在「ODBC 資料來源 (32 位元)」建立同名的 DSN，指向 Dimaxis 的 SOLID 資料庫（見 README 安裝需求）。'
    $dimCred = $false; try { [void](Get-WindowsCredential -Target 'DimaxisSolidDB'); $dimCred = $true } catch {}
    & $add 'Dimaxis 資料庫帳密' $dimCred 'Windows 認證管理員 DimaxisSolidDB' '執行 save_dimaxis_credential.ps1，或第一次執行工具時在跳出的視窗輸入。'

    & $add 'ffmpeg（轉 Dimaxis 影像）' (Test-Path -LiteralPath "$PSScriptRoot\tools\ffmpeg.exe") 'tools\ffmpeg.exe' '下載 ffmpeg essentials，把 bin\ffmpeg.exe 放到 tools 資料夾（見 README 安裝需求）。'

    $isEzHost = Test-Path -LiteralPath 'D:\VATECH\Common\FM\FMData\Files'
    $ezFiles = if ($isEzHost) { 'D:\VATECH\Common\FM\FMData\Files' } else { "\\$($site.EzDentHost)\D\VATECH\Common\FM\FMData\Files" }
    $ezFilesOk = $false; try { $ezFilesOk = Test-Path -LiteralPath $ezFiles } catch {}
    & $add 'EzDent-i 影像資料夾（環口片）' $ezFilesOk $ezFiles "在檔案總管開啟 \\$($site.EzDentHost)\D，用有權限的帳號登入並記住。"
    if (-not $isEzHost) {
        $drv = $null; try { $drv = Get-OdbcDriver -Name 'PostgreSQL Unicode' -Platform '32-bit' -ErrorAction Stop } catch {}
        & $add 'EzDent-i 資料庫驅動' ([bool]$drv) '32-bit psqlODBC（PostgreSQL Unicode）' '執行 setup_ezdent_login.ps1，它會安裝專案附的驅動並測試連線。'
    }
    $ezPw = (Test-Path -LiteralPath "$PSScriptRoot\ezdent_password.txt") -or (Test-Path -LiteralPath "$env:APPDATA\postgresql\pgpass.conf")
    & $add 'EzDent-i 資料庫密碼' $ezPw 'ezdent_password.txt 或 pgpass.conf' '執行 setup_ezdent_login.ps1 輸入密碼（密碼在資料庫主機上，見 README）。'

    $vfp = $false; $vfpMsg = ''
    if ([IntPtr]::Size -eq 4 -and (Test-Path -LiteralPath $site.CooperDataRoot)) {
        try { $c = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$($site.CooperDataRoot);Collating Sequence=machine;"); $c.Open(); $c.Close(); $vfp = $true } catch { $vfpMsg = $_.Exception.Message }
    } else { $vfpMsg = '要在 32-bit PowerShell 且連得到 Cooper 資料夾時才能檢查' }
    & $add 'Cooper 寫入驅動（VFP OLE DB）' $vfp $(if ($vfp) { 'VFPOLEDB.1 可用' } else { $vfpMsg }) '安裝 Microsoft OLE DB Provider for Visual FoxPro（見 README 安裝需求）。只找片、不上傳的話可以不裝。'

    $vs = Get-VisionSettings
    & $add 'AI 辨識的 API key' (Test-VisionApiKey $vs.Provider) "$($script:VisionProviders[$vs.Provider].Label) $(if ($vs.Model) { $vs.Model } else { '（預設模型）' })" '在審核頁面的「設定」按「輸入／更換 API key」，或第一次辨識時在跳出的視窗輸入。'

    $cacheDir = Split-Path $site.PhotoCachePath -Parent
    $cacheOk = (-not $site.PhotoCacheFallback) -and (Test-Path -LiteralPath $cacheDir)
    $cacheDetail = if ($site.PhotoCacheFallback) { "連不到共用的紀錄資料夾，暫時改用這台電腦自己的 $($site.PhotoCachePath)" }
                   else { "$($site.PhotoCachePath)$(if (Test-Path -LiteralPath $site.PhotoCachePath) { '（已存在）' } else { '（還沒有，第一次辨識時會自動建立）' })" }
    & $add '辨識紀錄檔的位置' $cacheOk $cacheDetail '在檔案總管開一次共用的紀錄資料夾並記住帳密（位置見 site_config.ps1 的 photoCachePath）。連不到時程式仍可使用，只是這台電腦會自己另外記一份、照片會重複辨識。要改位置就設 attachment_settings.json 的 site.photoCachePath（填 local 表示只用這台電腦自己的）。'

    $perioOk = -not $site.PerioFormsFallback
    $perioDetail = if ($site.PerioFormsFallback) { "連不到共用的牙周填表資料夾，暫時改存在這台電腦的 $($site.PerioFormsPath)" } else { "$($site.PerioFormsPath)$(if (Test-Path -LiteralPath $site.PerioFormsPath) { '（已存在）' } else { '（還沒有，第一次填表時會自動建立）' })" }
    & $add '牙周填表資料的位置' $perioOk $perioDetail '連到共用資料夾（同上）。連不到時填的表只存在這台電腦，別台電腦看不到、附件工具在別台電腦也找不到填好的表。要改位置就設 attachment_settings.json 的 site.perioFormsPath。'

    return $rows.ToArray()
}

if ($MyInvocation.InvocationName -ne '.') {
    $report = Get-SetupReport
    if (-not $Quiet) {
        foreach ($r in $report) {
            Write-Host ("[{0}] {1}：{2}" -f $(if ($r.Ok) { ' OK ' } else { '缺少' }), $r.Item, $r.Detail) -ForegroundColor $(if ($r.Ok) { 'Green' } else { 'Yellow' })
            if (-not $r.Ok) { Write-Host ("       → " + $r.Fix) }
        }
        $bad = @($report | Where-Object { -not $_.Ok }).Count
        Write-Host ("`n" + $(if ($bad) { "有 $bad 項還沒準備好。" } else { '這台電腦可以使用。' }))
    }
    if (-not $TextOnly) { $report }
}
