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
. "$PSScriptRoot\ezdent_pano_sql.ps1"    # Connect-EzDentPanoDb, for the real connection test
. "$PSScriptRoot\willmaster_export.ps1"  # Connect-WillMasterDb, the same for a clinic on Will-Master
. "$PSScriptRoot\idixel_export.ps1"      # Connect-IDixelFilms, Get-RayStatus, for a clinic on i-Dixel (and RAY)

function Get-SetupReport {
    $rows = New-Object System.Collections.ArrayList
    # Auto: what install_prereqs.ps1 can do about a missing item ('' = a person has to).
    $add = { param($item, $ok, $detail, $fix, $auto) [void]$rows.Add([pscustomobject]@{ Item = $item; Ok = [bool]$ok; Detail = $detail; Fix = $(if ($ok) { '' } else { $fix }); Auto = $(if ($ok -or -not $auto) { '' } else { $auto }) }) }
    $site = $script:Site

    & $add '32-bit PowerShell' ([IntPtr]::Size -eq 4) "目前是 $([IntPtr]::Size * 8)-bit" '改用 C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe 執行（Dimaxis、EzDent-i、Cooper 的資料庫驅動都是 32-bit）。'

    # Found on this PC (site_config.ps1 Find-CooperRoot) unless set by hand.
    $cooperOk = $site.CooperRoot -and (Test-CooperFolder $site.CooperRoot)
    $cooperDetail = if (-not $site.CooperRoot) { $site.CooperProblem } elseif ($cooperOk) { "$($site.CooperRoot)（$($site.CooperHow)）" } else { "$($site.CooperRoot)（$($site.CooperHow)）連不到，或裡面沒有 Cooper 的資料表" }
    & $add 'Cooper 資料夾' $cooperOk $cooperDetail '先在這台電腦打開 Cooper（或連上 Cooper 用的網路磁碟）再檢查一次，程式會自己找到；還是找不到就按「自動安裝缺少的元件」，選 Cooper 資料大概在哪裡（例如連到 Server 的磁碟），裡面的 COOPER 資料夾程式會自己找。' 'cooperroot'

    $cams = @($site.CameraFolders | ForEach-Object { [pscustomobject]@{ Path = $_; Ok = (Test-Path -LiteralPath $_) } })
    if ($cams.Count -eq 0) { & $add '相機照片資料夾' $false '還沒設定' '在啟動視窗按「位置設定」，在「口內照片資料夾」按「新增」，選相機存照片的資料夾（可以好幾個）。' }
    else { & $add '相機照片資料夾' (@($cams | Where-Object { -not $_.Ok }).Count -eq 0) (($cams | ForEach-Object { "$($_.Path)$(if ($_.Ok) { '' } else { '（連不到）' })" }) -join '；') '在檔案總管開一次這個網路資料夾並記住帳密；位置不對時到「位置設定」修改。' }

    # Which imaging software the films come from (site_config.ps1 xraySystem): the
    # items below are Will-Master's, or i-Dixel's and RAY's, or Dimaxis's and EzDent-i's.
    $wm = $site.XraySystem -eq 'willmaster'
    $ix = $site.XraySystem -eq 'idixel'
    & $add 'X 光片軟體' $true $(if ($ix) { "i-Dixel（TROPHY）：根尖片和環口片$(if ($site.RayPano -ne 'none') { '；加上 RAY（RayBridge）的環口片' })" } elseif ($wm) { 'Will-Master（HDX WILL）：根尖片和環口片都從它的資料庫找' } else { 'Dimaxis（根尖片）＋ EzDent-i（環口片）' }) ''
    if ($wm) {
        $wmConn = $null; $wmMsg = ''
        if (-not $site.WillMasterServer) { $wmMsg = '這台電腦找不到 Will-Master 的資料庫（沒有 HDXWILL 這個 SQL Server，也找不到 Will-Master 的設定檔）' }
        else {
            try {
                $wmConn = Connect-WillMasterDb -NoPrompt
                $n = @(Invoke-WillMasterQuery -Conn $wmConn -Sql "SELECT SUM(CASE WHEN TYPE_CODE = '03' THEN 1 ELSE 0 END) AS pano, SUM(CASE WHEN TYPE_CODE = '05' THEN 1 ELSE 0 END) AS intra FROM image")[0]
                $wmMsg = "$($site.WillMasterServer)（$($site.WillMasterServerHow)）連得上（環口片 $($n.pano) 張、根尖片 $($n.intra) 張）"
            } catch { $wmMsg = "$($site.WillMasterServer)（$($site.WillMasterServerHow)）連不上：$($_.Exception.Message)" }
        }
        & $add 'Will-Master 資料庫連線（根尖片、環口片）' ([bool]$wmConn) $wmMsg '確認 Will-Master 的資料庫主機有開機、網路通。這台電腦不是資料庫主機時：先到資料庫主機打開「位置設定」→「建立唯讀帳號…」設定一組帳號密碼（只要做一次），再回這台電腦的「位置設定」按「測試連線」，在跳出的視窗輸入那組帳號密碼；主機位置不對也在那裡改，填「主機名稱\HDXWILL」。'
        if ($wmConn) {
            $wmRoot = $null; $wmRootOk = $false
            try { $wmRoot = Get-WillMasterStorageRoot -Conn $wmConn -StorageNum 0; if ($wmRoot) { $wmRootOk = Test-Path -LiteralPath $wmRoot } } catch {}
            & $add 'Will-Master 影像資料夾' $wmRootOk $(if ($wmRootOk) { $wmRoot } elseif ($wmRoot) { "$wmRoot 連不到" } else { '找不到（資料庫記的位置這台電腦開不了）' }) "在檔案總管開啟 \\$(Get-WillMasterServerHost) 用有權限的帳號登入並勾「記住我的認證」，再檢查一次；還是不行就到「位置設定」按「選影像資料夾…」選（網路 → 資料庫主機 → dicom），再按「測試連線」。"
            $wmConn.Close()
        }
    }
    if ($ix) {
        $ixOk = $false
        try { $ixRoot = [string]$site.IDixelPhotoRoot; $ixOk = [bool]$ixRoot -and (Test-IDixelPhotoFolder $ixRoot) } catch {}
        & $add 'i-Dixel 影像資料夾（根尖片、環口片）' $ixOk $(if ($ixOk) { "$ixRoot（$($site.IDixelHostHow)）" } elseif ($ixRoot) { "$ixRoot 連不到，或裡面不是 i-Dixel 的影像" } else { '這台電腦找不到 i-Dixel 的資料來源設定' }) '確認存片的那台電腦有開機、網路通；第一次使用時，先在檔案總管開一次這個網路資料夾並記住帳密。位置不對時到「位置設定」按「選影像資料夾…」。'
        if ($site.RayPano -ne 'none') {
            $rayOk = $false
            try { $rs = Get-RayStatus; $rayOk = $rs.FileFound; $rayMsg = "連得上（環口片 $($rs.Count) 張）$(if (-not $rayOk) { '，但找不到最新一張的影像檔' })$($w = Get-RayListWarning; if ($w) { "；$w" })" } catch { $rayMsg = [string]$_.Exception.Message }
            & $add 'RAY 連線（環口片）' $rayOk $rayMsg '不是存放 RAY 的那台電腦：確認 RAY 那台電腦有開機並登入、已經執行過 setup_ray_share.ps1，再在檔案總管開一次它的分享資料夾並記住帳密。是存放 RAY 的那台電腦，確認 RAY 的程式有開、PostgreSQL 服務有啟動。連不上時找片照常跑，但只會有 i-Dixel 的環口片，需要環口片的就診會註明「RAY 環口片還沒查」。'
        }
    }
    if (-not $wm -and -not $ix) {
    $dsn = $null
    if ($site.DimaxisDsn) {
        try { $dsn = Get-OdbcDsn -Name $site.DimaxisDsn -Platform '32-bit' -ErrorAction Stop } catch {}
        & $add 'Dimaxis 資料來源（根尖片）' ([bool]$dsn) "32-bit ODBC DSN「$($site.DimaxisDsn)」" '在「ODBC 資料來源 (32 位元)」建立同名的 DSN，指向 Dimaxis 的 SOLID 資料庫（見 README 安裝需求）。' $(if (Get-OdbcDriver -Name 'SOLID ODBC Driver 4.1 - (UNICODE)' -Platform '32-bit' -ErrorAction SilentlyContinue) { 'dimaxisdsn' })
    } else {
        # 'auto' found none (or several): the name to use is not known.
        & $add 'Dimaxis 資料來源（根尖片）' $false '找不到用 SOLID 驅動的 32-bit 資料來源（或不只一個）' '在啟動視窗按「位置設定」，在「根尖片資料庫」選 Dimaxis 的資料來源；還沒建立的話按「ODBC 設定」建立一個指向 Dimaxis SOLID 資料庫的 32-bit 資料來源（見 README 安裝需求）。'
    }
    $dimCred = $false; try { [void](Get-WindowsCredential -Target 'DimaxisSolidDB'); $dimCred = $true } catch {}
    & $add 'Dimaxis 資料庫帳密' $dimCred 'Windows 認證管理員 DimaxisSolidDB' '執行 save_dimaxis_credential.ps1，或第一次執行工具時在跳出的視窗輸入。' 'dimaxiscred'
    # Really connecting, not only "the pieces are there" (2026-11-30, the clinic:
    # 缺少的部分要提醒). Saved password only; never a popup from here.
    if ($dsn -and $dimCred) {
        $dimOk = $false
        try {
            $cr = Get-WindowsCredential -Target 'DimaxisSolidDB'
            $c = New-Object System.Data.Odbc.OdbcConnection("DSN=$($site.DimaxisDsn);Uid=$($cr.Username);Pwd=$($cr.Password);"); $cr.Password = $null
            $c.ConnectionTimeout = 8; $c.Open(); $c.Close(); $dimOk = $true; $dimMsg = '連得上'
        } catch { $dimMsg = "連不上：$($_.Exception.Message)" }
        $dimAuth = $dimMsg -match 'password|login|authentication|密碼|帳號|14506|Invalid user'
        & $add 'Dimaxis 資料庫連線（根尖片）' $dimOk $dimMsg $(if ($dimAuth) { '帳號或密碼不對：按「自動安裝缺少的元件」重新輸入。' } else { '確認 Dimaxis 的資料庫電腦有開機、網路通；在「位置設定」確認選的是 Dimaxis 的資料來源。' }) $(if ($dimAuth) { 'dimaxiscredfix' })
    }

    & $add 'ffmpeg（轉 Dimaxis 影像）' (Test-Path -LiteralPath "$PSScriptRoot\tools\ffmpeg.exe") 'tools\ffmpeg.exe' '按「自動安裝缺少的元件」：有專案附的 tools\ffmpeg.zip 就從裡面解出來，沒有（公開版）會下載約 115 MB，下載時會顯示進度（見 README 安裝需求）。只有 Dimaxis 的根尖片用得到。' 'ffmpeg'

    & $add 'EzDent-i 資料庫主機（環口片）' ([bool]$site.EzDentHost) $(if ($site.EzDentHost) { "$($site.EzDentHost)（$($site.EzDentHostHow)）" } else { '這台電腦沒有安裝 EzDent-i，找不到它的設定' }) '在這台電腦安裝 EzDent-i，程式會從它的設定讀到主機；或按「自動安裝缺少的元件」輸入資料庫主機的位址。' 'ezdenthost'
    $ezLoc = if ($site.EzDentHost -or ($site.EzDentFilesSetting -and $site.EzDentFilesSetting -ne 'auto')) { Get-EzDentFilesLocation } else { [pscustomobject]@{ Path = $null; How = ''; Problem = '要先知道資料庫主機' } }
    $ezFilesOk = $false; if ($ezLoc.Path) { try { $ezFilesOk = Test-Path -LiteralPath $ezLoc.Path } catch {} }
    $ezDetail = if (-not $ezLoc.Path) { $ezLoc.Problem } elseif ($ezFilesOk) { "$($ezLoc.Path)（$($ezLoc.How)）" } else { "$($ezLoc.Path)（$($ezLoc.How)）連不到" }
    & $add 'EzDent-i 影像資料夾（環口片）' $ezFilesOk $ezDetail "在檔案總管開啟 \\$($site.EzDentHost)，用有權限的帳號登入並勾「記住我的認證」，再檢查一次；還是找不到就按「自動安裝缺少的元件」，選主機上 EzDent-i 的 VATECH 資料夾，裡面的影像資料夾程式會自己找。" 'ezdentfiles'
    $isEzHost = $ezFilesOk -and $ezLoc.How -like '*這台電腦的磁碟*'
    $drv = $true
    if (-not $isEzHost) {
        $drv = $null; try { $drv = Get-OdbcDriver -Name 'PostgreSQL Unicode' -Platform '32-bit' -ErrorAction Stop } catch {}
        & $add 'EzDent-i 資料庫驅動' ([bool]$drv) '32-bit psqlODBC（PostgreSQL Unicode）' '執行 setup_ezdent_login.ps1，它會安裝專案附的驅動並測試連線。' 'psqlodbc'
    }
    $ezCred = $false; try { [void](Get-WindowsCredential -Target 'EzDentPanoDB'); $ezCred = $true } catch {}
    $ezPw = (Test-Path -LiteralPath "$PSScriptRoot\ezdent_password.txt") -or (Test-Path -LiteralPath "$env:APPDATA\postgresql\pgpass.conf") -or $ezCred
    & $add 'EzDent-i 資料庫密碼' $ezPw 'ezdent_password.txt、pgpass.conf 或 Windows 認證管理員 EzDentPanoDB' '執行 setup_ezdent_login.ps1 輸入密碼（密碼在資料庫主機上，見 README）。' 'ezdentpw'
    # Really connecting, the way a run does (-NoPrompt). A PC once listed every
    # EzDent-i item OK and still found no pano in a run (2026-11-30).
    if ($site.EzDentHost -and $ezPw -and $drv) {
        $ezOk = $false
        try {
            $c = Connect-EzDentPanoDb -NoPrompt
            $n = Invoke-EzDentPanoQuery -Conn $c -Sql "SELECT count(*) AS n FROM e2_img WHERE img_modality = 'Panorama'"
            if ($c -is [System.Data.Odbc.OdbcConnection]) { $c.Close() }
            $ezOk = $true; $ezMsg = "連得上（環口片 $($n.n) 筆）"
        } catch { $ezMsg = "連不上：$($_.Exception.Message)" }
        $ezAuth = $ezMsg -match 'password|authentication|密碼'
        & $add 'EzDent-i 資料庫連線（環口片）' $ezOk $ezMsg "$(if ($ezAuth) { '帳號或密碼不對：按「自動安裝缺少的元件」重新輸入（帳號通常是 postgres）。' } else { "確認資料庫主機 $($site.EzDentHost) 有開機、網路通；主機的 PostgreSQL 也要允許這台電腦連線。" })連不上時找片照常跑，但不會找環口片。" $(if ($ezAuth) { 'ezdentpwfix' })
    }
    }    # not Will-Master, not i-Dixel

    # Installed = registered (32-bit view, since this runs 32-bit). Opening Cooper's
    # tables is the real test, but needs the Cooper folder: without it, an
    # installed driver is reported as installed instead of as missing (2026-11-30:
    # another PC kept showing it missing after installing, because Cooper's folder
    # was the thing missing).
    $vfpRegistered = Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\VFPOLEDB.1'
    $vfp = $false; $vfpMsg = ''
    if ([IntPtr]::Size -ne 4) { $vfpMsg = '要在 32-bit PowerShell 才能檢查' }
    elseif (-not $vfpRegistered) { $vfpMsg = '這台電腦還沒安裝' }
    elseif ($site.CooperRoot -and (Test-Path -LiteralPath $site.CooperDataRoot)) {
        try { $c = New-Object System.Data.OleDb.OleDbConnection("Provider=VFPOLEDB.1;Data Source=$($site.CooperDataRoot);Collating Sequence=machine;"); $c.Open(); $c.Close(); $vfp = $true; $vfpMsg = 'VFPOLEDB.1 可用' } catch { $vfpMsg = "已安裝，但打不開 Cooper 的資料表：$($_.Exception.Message)" }
    } else { $vfp = $true; $vfpMsg = '已安裝（Cooper 資料夾連上後才能實際測試）' }
    & $add 'Cooper 寫入驅動（VFP OLE DB）' $vfp $vfpMsg '安裝 Microsoft OLE DB Provider for Visual FoxPro（見 README 安裝需求）。只找片、不上傳的話可以不裝。' $(if (-not $vfpRegistered) { 'vfpoledb' })

    $vs = Get-VisionSettings
    # Optional: without a key the tool still works, the AI steps become manual checks.
    $hasKey = Test-VisionApiKey $vs.Provider
    $aiDetail = if (-not $vs.Enabled) { '沒有設定（「AI 設定」關閉了 AI）：工具照常可用，但口內照片姓名、根尖片術前／術後、記錄表照片、牙周 AI 初稿不會自動辨識，改由人工確認。' }
                elseif ($hasKey) { "$($script:VisionProviders[$vs.Provider].Label) $(if ($vs.Model) { $vs.Model } else { '（預設模型）' })" }
                else { '沒有設定：工具照常可用，但口內照片姓名、根尖片術前／術後、記錄表照片、牙周 AI 初稿不會自動辨識，改由人工確認。要用 AI，按上方「AI 設定」輸入 API key。' }
    & $add 'AI 辨識的 API key（選用）' $true $aiDetail ''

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
            if ($r.Item -like 'AI 辨識*' -and $r.Detail -like '沒有設定*') { Write-Host ("[選用] {0}：{1}" -f $r.Item, $r.Detail) -ForegroundColor Cyan; continue }
            Write-Host ("[{0}] {1}：{2}" -f $(if ($r.Ok) { ' OK ' } else { '缺少' }), $r.Item, $r.Detail) -ForegroundColor $(if ($r.Ok) { 'Green' } else { 'Yellow' })
            if (-not $r.Ok) { Write-Host ("       → " + $r.Fix + $(if ($r.Auto) { '（可以按「自動安裝」處理）' } else { '' })) }
        }
        $badRows = @($report | Where-Object { -not $_.Ok })
        $bad = $badRows.Count
        # Named in the last line too: the launcher shows that line at the top, and
        # the [缺少] lines themselves can be scrolled out of view (2026-11-30).
        Write-Host ("`n" + $(if ($bad) { "有 $bad 項還沒準備好：$(($badRows | ForEach-Object { $_.Item }) -join '、')。" } else { '這台電腦可以使用。' }))
        foreach ($r in $badRows) { Write-Host ("  ・{0} → {1}" -f $r.Item, $r.Fix) }
        if (@($report | Where-Object { $_.Item -like 'AI 辨識*' -and $_.Detail -like '沒有設定*' }).Count) { Write-Host '目前沒有 AI 辨識（沒有 API key）：照片和根尖片會列出來請人工比對。' }
        $autoCount = @($report | Where-Object { $_.Auto }).Count
        if ($autoCount) { Write-Host "其中 $autoCount 項可以自動處理：按「自動安裝缺少的元件」。" }
    }
    if (-not $TextOnly) { $report }
}
