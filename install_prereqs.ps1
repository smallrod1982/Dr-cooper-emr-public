# install_prereqs.ps1
# Fixes what check_setup.ps1 marked as fixable on this PC ("Auto"), after
# asking once in a dialog that lists every download and installation:
#
#   ffmpeg      unpack tools\ffmpeg.zip carried in the project (pinned SHA-256);
#               without it, download the "essentials" build from gyan.dev
#               (~115 MB), check the SHA-256 the site publishes, keep bin\ffmpeg.exe
#   psqlodbc    install the 32-bit psqlODBC bundled in tools\ (SHA-256 pinned)
#   vfpoledb    install Microsoft's OLE DB Provider for Visual FoxPro 8.0 from
#               tools\vfpoledb.exe (downloaded from download.microsoft.com only
#               when that is missing), run only if its SHA-256 matches the
#               pinned one (it is not signed); done = VFPOLEDB.1 registered
#   dimaxisdsn  create the 32-bit system ODBC data source for Dimaxis (needs the
#               SOLID ODBC driver, which comes with the Dimaxis installation)
#   dimaxiscred / ezdentpw / apikey
#               the usual entry windows; passwords and keys go straight into
#               this PC's Windows Credential Manager, never into a file or log
#
# Installing needs administrator rights: Windows asks (UAC) for each one.
# Started by the launcher's 「自動安裝缺少的元件」 button; 32-bit PowerShell.

param(
    [switch]$Yes,       # skip the confirmation dialog (testing)
    [switch]$ListOnly   # only say what would be done; nothing is downloaded or installed
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.Windows.Forms
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
. "$PSScriptRoot\check_setup.ps1"    # Get-SetupReport (dot-sourced: no output)

$tools = Join-Path $PSScriptRoot 'tools'
$downloads = Join-Path $tools 'installers'
$ps32 = 'C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
$solidDriver = 'SOLID ODBC Driver 4.1 - (UNICODE)'
$psqlMsiHash = '3DA354F2A210C0BC03600CF4DF28AC58A0BD10091E673CB920801818740338E3'    # same as setup_ezdent_login.ps1
$vfpUrl = 'https://download.microsoft.com/download/4/3/f/43fbe7c7-81ae-4a0e-acc1-8532a99c5d2d/vfpoledb.exe'
# This 2003-era installer carries no Authenticode signature (checked
# 2026-11-28: "NotSigned"), so the file fetched over HTTPS from
# download.microsoft.com that day is pinned instead (2,334,368 bytes).
$vfpHash = '360D8D07B3453AB38E16DF06A032AE5024A99DB9948009A4CA5721A5DF31C2C1'
$ffmpegUrl = 'https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip'

$plan = [ordered]@{
    cooperroot  = '跳出選資料夾的視窗，請你選 Cooper 資料大概在哪裡（例如連到 Server 的磁碟），裡面的 COOPER 資料夾程式會自己找（程式自己找不到時）'
    ezdenthost  = '跳出視窗，請你輸入 EzDent-i 資料庫主機的位址（這台電腦沒有安裝 EzDent-i 時）'
    ezdentfiles = '跳出選資料夾的視窗，請你選資料庫主機上 EzDent-i 的 VATECH 資料夾，裡面的影像資料夾程式會自己找（程式自己找不到時；如果只是還沒登入主機的分享，先登入再檢查一次就好）'
    ffmpeg     = '從專案附的 tools\ffmpeg.zip 解出 ffmpeg.exe（會核對檔案指紋；沒有附檔時才從 www.gyan.dev 下載約 115 MB）'
    psqlodbc    = '安裝資料夾裡附的 32 位元 psqlODBC 驅動（讀 EzDent-i 環口片用，需要系統管理員權限）'
    vfpoledb    = '安裝程式附的 Microsoft OLE DB Provider for Visual FoxPro 8.0（tools\vfpoledb.exe，會核對檔案指紋；沒有附檔時才從 download.microsoft.com 下載；需要系統管理員權限）'
    dimaxisdsn  = "建立 32 位元 ODBC 資料來源「$($script:Site.DimaxisDsn)」（讀 Dimaxis 根尖片用，需要系統管理員權限）"
    dimaxiscred = '跳出視窗，請你輸入 Dimaxis 資料庫的帳號密碼'
    ezdentpw    = '跳出視窗，請你輸入 EzDent-i 資料庫的密碼（帳號 postgres）'
    ezdentpwfix = '跳出視窗，請你重新輸入 EzDent-i 資料庫的帳號密碼（存著的那組資料庫不接受）'
    dimaxiscredfix = '跳出視窗，請你重新輸入 Dimaxis 資料庫的帳號密碼（存著的那組資料庫不接受）'
    apikey      = '跳出視窗，請你輸入 AI 辨識服務的 API key'
}

function Invoke-Elevated([string]$File, [string]$Arguments) {
    $p = Start-Process -FilePath $File -ArgumentList $Arguments -Verb RunAs -Wait -PassThru
    return $p.ExitCode
}
# Folder picker in front of the launcher window; $null when cancelled.
function Select-Folder([string]$Description) {
    $owner = New-Object Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false }
    try {
        $dlg = New-Object Windows.Forms.FolderBrowserDialog
        $dlg.Description = $Description
        $dlg.ShowNewFolderButton = $false
        if ($dlg.ShowDialog($owner) -ne 'OK') { return $null }
        return $dlg.SelectedPath.TrimEnd('\')
    } finally { $owner.Dispose() }
}
# Re-read the settings after one was saved, so the re-check below sees it.
function Update-SiteAfterSave { $global:SiteCooperFound = $null; $global:SiteEzDentDb = $null; $global:SiteEzDentFiles = $null; $script:Site = Get-SiteConfig }

function Save-Download([string]$Url, [string]$Out) {
    if (-not (Test-Path -LiteralPath (Split-Path $Out -Parent))) { New-Item -ItemType Directory -Path (Split-Path $Out -Parent) -Force | Out-Null }
    $tmp = "$Out.part"
    Invoke-WebRequest -Uri $Url -OutFile $tmp -UseBasicParsing -TimeoutSec 600
    Move-Item -LiteralPath $tmp -Destination $Out -Force
}

$todo = @(Get-SetupReport | Where-Object { $_.Auto } | ForEach-Object { $_.Auto } | Select-Object -Unique)
if ($todo.Count -eq 0) { Write-Host '沒有可以自動處理的項目。'; return }

$lines = ($todo | ForEach-Object { '・' + $plan[$_] }) -join "`n"
if ($ListOnly) { Write-Host "會處理：`n$lines"; return }
if (-not $Yes) {
    $answer = [Windows.Forms.MessageBox]::Show("要自動處理下面這些項目嗎？`n`n$lines`n`n需要系統管理員權限的項目，Windows 會再跳出確認視窗。", '健保附件工具：自動安裝', 'YesNo', 'Question')
    if ($answer -ne 'Yes') { Write-Host '已取消，沒有安裝任何東西。'; return }
}

foreach ($item in $todo) {
    Write-Host "=== $($plan[$item]) ==="
    try {
        switch ($item) {
            'cooperroot' {
                # Only roughly where (the clinic, 2026-11-30); the COOPER folder itself is found from there.
                $picked = Select-Folder '請選 Cooper 資料大概在哪裡就好（例如這台電腦連到 Server 的那個磁碟，像 Z:），裡面的 COOPER 資料夾程式會自己找。請從 Cooper 在這台電腦用的磁碟代號選，不要從「網路」選。'
                if (-not $picked) { Write-Host '已取消'; break }
                Write-Host "在 $picked 底下找 Cooper 的資料夾…"
                $hits = @(Resolve-CooperFolders $picked)
                if ($hits.Count -eq 0) { throw "$picked 底下找不到 Cooper 的資料夾（有 operate.DBF 和 e2_data 的那個），沒有儲存。請確認選的是 Cooper 資料所在的磁碟或資料夾。" }
                if ($hits.Count -gt 1) { throw "$picked 底下找到不只一個 Cooper 資料夾（$($hits -join '、')），不確定是哪一個，沒有儲存。請直接選正在用的那個 COOPER 資料夾。" }
                $p = $hits[0]
                if ($p -like '\\*') { Write-Host '注意：選的是網路路徑（\\ 開頭），不是磁碟代號。Cooper 在這台電腦是用磁碟代號開的話，請改從那個磁碟選，不然寫進 Cooper 的圖檔位置會跟 Cooper 自己寫的不一樣。' }
                Set-SiteSetting -Name cooperRoot -Value $p; Update-SiteAfterSave
                Write-Host "已儲存：Cooper 資料夾 $p"
            }
            'ezdenthost' {
                Add-Type -AssemblyName Microsoft.VisualBasic
                $h = [Microsoft.VisualBasic.Interaction]::InputBox('EzDent-i 資料庫主機的位址（例如 192.168.1.50 或電腦名稱）：', '健保附件工具：EzDent-i 資料庫主機', '').Trim()
                if (-not $h) { Write-Host '已取消'; break }
                $tcp = New-Object Net.Sockets.TcpClient
                try { $ok = $tcp.ConnectAsync($h, 5432).Wait(3000) -and $tcp.Connected } catch { $ok = $false } finally { $tcp.Close() }
                if (-not $ok) { throw "連不到 $h 的資料庫連接埠 5432，沒有儲存。請確認位址，以及那台電腦有開機。" }
                Set-SiteSetting -Name ezdentHost -Value $h; Update-SiteAfterSave
                Write-Host "已儲存：EzDent-i 資料庫主機 $h"
            }
            'ezdentfiles' {
                # The clinic asked (2026-11-30) to pick only the VATECH folder; the rest is found from there.
                $picked = Select-Folder '請選 EzDent-i 的 VATECH 資料夾（在資料庫主機上，例如：網路 → 主機名稱 → d → VATECH）。裡面的影像資料夾程式會自己找。'
                if (-not $picked) { Write-Host '已取消'; break }
                $p = Resolve-EzDentFilesFolder $picked
                if (-not $p) { throw "$picked 底下找不到 EzDent-i 的影像資料夾（Common\FM\FMData\Files，裡面是 Sub 開頭的資料夾），沒有儲存。請確認選的是 EzDent-i 的 VATECH 資料夾。" }
                Set-SiteSetting -Name ezdentFilesPath -Value $p; Update-SiteAfterSave
                Write-Host "已儲存：EzDent-i 影像資料夾 $p"
            }
            'ffmpeg' {
                # Carried in the project as tools\ffmpeg.zip since 2026-11-30; the download below is for a copy without it.
                if (Install-BundledFfmpeg) { Write-Host '完成：從專案附的 tools\ffmpeg.zip 解出 tools\ffmpeg.exe'; break }
                $zip = Join-Path $env:TEMP 'ffmpeg-release-essentials.zip'
                Write-Host '下載中（約 115 MB，視網路速度要幾分鐘）…'
                Save-Download $ffmpegUrl $zip
                $expected = ((Invoke-WebRequest -Uri "$ffmpegUrl.sha256" -UseBasicParsing -TimeoutSec 60).Content -split '\s+')[0].Trim()
                if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -ne $expected.ToUpper()) { Remove-Item -LiteralPath $zip -Force; throw '下載的檔案和官方公布的 SHA-256 不符，沒有使用。' }
                Add-Type -AssemblyName System.IO.Compression.FileSystem
                $z = [IO.Compression.ZipFile]::OpenRead($zip)
                try {
                    $entry = $z.Entries | Where-Object { $_.FullName -match '/bin/ffmpeg\.exe$' } | Select-Object -First 1
                    if (-not $entry) { throw '壓縮檔裡找不到 bin\ffmpeg.exe' }
                    [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $tools 'ffmpeg.exe'), $true)
                } finally { $z.Dispose() }
                Remove-Item -LiteralPath $zip -Force
                Write-Host '完成：tools\ffmpeg.exe'
            }
            'psqlodbc' {
                $msi = Join-Path $tools 'psqlodbc_x86.msi'
                if (-not (Test-Path -LiteralPath $msi)) { throw "找不到 $msi（資料夾要整個複製過來，tools 資料夾不能少）" }
                if ((Get-FileHash -LiteralPath $msi -Algorithm SHA256).Hash -ne $psqlMsiHash) { throw "$msi 的 SHA-256 和紀錄不符，沒有安裝。" }
                $code = Invoke-Elevated 'msiexec.exe' "/i `"$msi`" /passive /norestart"
                if ($code -in 0, 3010) { Write-Host "完成$(if ($code -eq 3010) { '（需要重新開機才會生效）' })" } else { throw "安裝沒有完成（msiexec 代碼 $code）" }
            }
            'vfpoledb' {
                # Carried in tools\ since 2026-11-30 (the clinic: 「能包在程式裡嗎」); downloaded only when missing.
                $exe = Join-Path $tools 'vfpoledb.exe'
                if (-not (Test-Path -LiteralPath $exe)) { $exe = Join-Path $downloads 'vfpoledb.exe' }
                if (-not (Test-Path -LiteralPath $exe)) { Write-Host '從 Microsoft 下載中…'; Save-Download $vfpUrl $exe }
                $sig = Get-AuthenticodeSignature -LiteralPath $exe
                $signedByMs = $sig.Status -eq 'Valid' -and $sig.SignerCertificate.Subject -match 'O=Microsoft Corporation'
                if (-not $signedByMs -and (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash -ne $vfpHash) {
                    Remove-Item -LiteralPath $exe -Force
                    throw '下載的 vfpoledb.exe 跟記錄的不一樣（檔案指紋不符、也沒有 Microsoft 簽章），已刪除、沒有執行。請到 Microsoft 下載中心手動下載安裝。'
                }
                Write-Host '執行安裝程式（如果出現安裝視窗，請照畫面按「下一步」到完成）…'
                # InstallShield's launcher hands the work to Windows Installer and can
                # return before it is finished (another PC, 2026-11-30: "done", yet still
                # missing), so success is judged by the provider being registered.
                $code = Invoke-Elevated $exe '/s /v"/qb /norestart"'
                $deadline = (Get-Date).AddMinutes(5); $next = (Get-Date).AddSeconds(15)
                while (-not (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\VFPOLEDB.1') -and (Get-Date) -lt $deadline) {
                    Start-Sleep -Seconds 2
                    if ((Get-Date) -gt $next) { Write-Host '還在安裝中…（有安裝視窗的話，請照畫面按完）'; $next = (Get-Date).AddSeconds(15) }
                }
                if (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\VFPOLEDB.1') { Write-Host '完成：VFP OLE DB 已安裝' }
                else { throw "安裝程式結束了（代碼 $code），但這台電腦還是沒有 VFP OLE DB。如果剛才的安裝視窗被取消或關掉，再按一次「自動安裝缺少的元件」；或到專案的 tools 資料夾，在 vfpoledb.exe 上按右鍵 →「以系統管理員身分執行」，照畫面裝完。" }
            }
            'dimaxisdsn' {
                if (-not (Get-OdbcDriver -Name $solidDriver -Platform '32-bit' -ErrorAction SilentlyContinue)) { throw "這台電腦沒有 $solidDriver，要先安裝 Dimaxis（或它的 SOLID 用戶端），沒辦法自動處理。" }
                # Same settings as the clinic's working data source: the name itself is the server address ("tcpip <IP> <port>").
                $name = $script:Site.DimaxisDsn -replace "'", "''"
                $cmd = "Add-OdbcDsn -Name '$name' -DriverName '$solidDriver' -DsnType System -Platform 32-bit -SetPropertyValue @('Description=SOLID ODBC FE 4.1 driver (client)','NetworkName=','Option1=No','Option2=No')"
                $code = Invoke-Elevated $ps32 "-NoProfile -Command `"$cmd`""
                if (Get-OdbcDsn -Name $script:Site.DimaxisDsn -Platform '32-bit' -ErrorAction SilentlyContinue) { Write-Host '完成' } else { throw "沒有建立成功（代碼 $code）" }
            }
            # The saved password is there but the database refuses it: ask again (overwrites the saved one).
            'ezdentpwfix'    { if (Show-CredentialPromptDialog -Target 'EzDentPanoDB' -DefaultUsername 'postgres') { Write-Host '已儲存新的 EzDent-i 資料庫帳密' } else { Write-Host '已取消' } }
            'dimaxiscredfix' { if (Show-CredentialPromptDialog -Target 'DimaxisSolidDB' -DefaultUsername 'dba') { Write-Host '已儲存新的 Dimaxis 資料庫帳密' } else { Write-Host '已取消' } }
            'dimaxiscred' { if (Get-OrPromptWindowsCredential -Target 'DimaxisSolidDB' -DefaultUsername 'dba') { Write-Host '已儲存' } else { Write-Host '已取消' } }
            'ezdentpw'    { if (Get-OrPromptWindowsCredential -Target 'EzDentPanoDB' -DefaultUsername 'postgres') { Write-Host '已儲存' } else { Write-Host '已取消' } }
            'apikey'      { $vs = Get-VisionSettings; if (Request-VisionApiKey -Provider $vs.Provider) { Write-Host '已儲存' } else { Write-Host '已取消' } }
        }
    } catch {
        Write-Host "沒有完成：$($_.Exception.Message)"
    }
}
Write-Host "`n處理完了，重新檢查一次："
$report = Get-SetupReport
$bad = @($report | Where-Object { -not $_.Ok })
foreach ($r in $bad) { Write-Host ("[缺少] {0}：{1}" -f $r.Item, $r.Detail); Write-Host ("       → " + $r.Fix) }
Write-Host $(if ($bad.Count) { "有 $($bad.Count) 項還沒準備好：$(($bad | ForEach-Object { $_.Item }) -join '、')。" } else { '這台電腦可以使用。' })
