# setup_ezdent_login.ps1
# Run on a PC other than the database host, as the Windows user who will run
# xray_export.ps1, to check driver, image share and database connection.
# The password is never in this repo and never printed.
#
#   .\setup_ezdent_login.ps1
#       with ezdent_password.txt (password only) in this folder: only checks.
#       Without it: asks for the password and saves it to that user's
#       %APPDATA%\postgresql\pgpass.conf, then checks.
#   .\setup_ezdent_login.ps1 -FromFile E:\pgpass.conf
#       takes it from a copy of the database host's pgpass.conf (carried on a
#       USB stick, say). The host name there is "localhost"; it is rewritten to
#       the database host's address. Delete the copy afterwards.
#
# If the 32-bit psqlODBC driver is missing, offers to install the copy bundled
# in tools\ (needs administrator rights; -NoInstall only reports it).
param(
    [string]$FromFile,
    [string]$User = "postgres",
    [securestring]$Password,
    [switch]$NoInstall
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\ezdent_pano_sql.ps1"

$hostName = $script:EzDentDbHost
$database = "E2"
$path = $script:EzDentPgpassPath

$usePasswordFile = -not $FromFile -and -not $Password -and (Test-Path -LiteralPath $script:EzDentPasswordFile)
if ($usePasswordFile) {
    Write-Host "使用密碼檔 $($script:EzDentPasswordFile)（不寫入 pgpass.conf）"
} else {
    if ($FromFile) {
        # The password field is already escaped in the source file; copy it as is.
        $pattern = "^(localhost|127\.0\.0\.1|$([regex]::Escape($hostName))|\*):(5432|\*):($database|\*):$([regex]::Escape($User)):(.+)$"
        $field = $null
        foreach ($line in (Get-Content -LiteralPath $FromFile -Encoding UTF8)) {
            if ($line -match $pattern) { $field = $Matches[4]; break }
        }
        if (-not $field) { throw "$FromFile 裡找不到帳號 $User 可用的設定。" }
    } else {
        if (-not $Password) { $Password = Read-Host "請輸入 EzDent-i 資料庫帳號 $User 的密碼" -AsSecureString }
        $plain = (New-Object System.Net.NetworkCredential("", $Password)).Password
        if (-not $plain) { throw "沒有輸入密碼。" }
        # pgpass.conf escapes backslash and colon with a backslash.
        $field = $plain.Replace('\', '\\').Replace(':', '\:')
        $plain = $null
    }

    # Keep every other entry; ours goes first because the first match wins.
    $own = "^$([regex]::Escape($hostName)):5432:$($database):$([regex]::Escape($User)):"
    $others = @()
    if (Test-Path -LiteralPath $path) {
        $others = @(Get-Content -LiteralPath $path -Encoding UTF8 | Where-Object { $_ -notmatch $own })
    }
    $dir = Split-Path $path -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $lines = [string[]](@("${hostName}:5432:${database}:${User}:$field") + $others)
    # No BOM: libpq would read it as part of the first host name.
    [IO.File]::WriteAllLines($path, $lines, (New-Object System.Text.UTF8Encoding($false)))
    $field = $null
    Write-Host "已寫入 $path"
}

Write-Host "`n=== 檢查 ==="
$bits = [IntPtr]::Size * 8
if ($bits -ne 32) {
    Write-Warning "目前是 64-bit PowerShell；xray_export.ps1 用 32-bit 執行，請用 32-bit PowerShell 再跑一次確認。"
}

# The database host talks through psql.exe and needs no ODBC driver.
$driverName = "PostgreSQL Unicode"
if (-not (Test-Path -LiteralPath $script:EzDentLocalFilesRoot)) {
    if (Get-OdbcDriver -Name $driverName -Platform '32-bit' -ErrorAction SilentlyContinue) {
        Write-Host "32-bit ODBC 驅動已安裝：$driverName"
    } else {
        Write-Warning "尚未安裝 32-bit 的 psqlODBC（$driverName）。"
        $msi = Join-Path $PSScriptRoot "tools\psqlodbc_x86.msi"
        # See tools\psqlodbc_x86.NOTICE.txt. The MSI is unsigned, so check it.
        $msiHash = "3DA354F2A210C0BC03600CF4DF28AC58A0BD10091E673CB920801818740338E3"
        if (-not $NoInstall) {
            if (-not (Test-Path -LiteralPath $msi)) { throw "找不到安裝檔 $msi。" }
            if ((Get-FileHash -LiteralPath $msi -Algorithm SHA256).Hash -ne $msiHash) {
                throw "$msi 的 SHA-256 和紀錄不符，不安裝。"
            }
            if ((Read-Host "要現在安裝專案附的 psqlODBC 18.00.0007 嗎？需要系統管理員權限 (Y/N)") -eq 'Y') {
                try {
                    $install = Start-Process msiexec.exe -ArgumentList "/i `"$msi`"" -Verb RunAs -Wait -PassThru
                    if ($install.ExitCode -in 0, 3010) {
                        Write-Host "安裝程式結束（exit code $($install.ExitCode)；3010 代表需要重新開機）。"
                    } else {
                        Write-Warning "安裝沒有完成（msiexec exit code $($install.ExitCode)）。"
                    }
                } catch {
                    Write-Warning "無法啟動安裝程式：$($_.Exception.Message)"
                }
            }
        }
    }
}

if (Test-Path -LiteralPath $script:EzDentFilesRoot) {
    Write-Host "影像資料夾可讀取：$($script:EzDentFilesRoot)"
} else {
    Write-Warning "讀不到影像資料夾：$($script:EzDentFilesRoot)（請先在檔案總管開啟 \\$hostName\D 並確認權限）。"
}

try {
    $conn = Connect-EzDentPanoDb -NoPrompt
    $count = Invoke-EzDentPanoQuery -Conn $conn -Sql "SELECT count(*) AS n FROM e2_img WHERE img_modality = 'Panorama'"
    Write-Host "資料庫連線成功（$bits-bit），環口片紀錄 $($count.n) 筆。"
    if ($conn -is [System.Data.Odbc.OdbcConnection]) { $conn.Close() }
} catch {
    Write-Warning "資料庫連線失敗（$bits-bit）：$($_.Exception.Message)"
    Write-Warning "若訊息提到找不到資料來源或驅動程式：請用 32-bit PowerShell 執行本腳本並安裝 psqlODBC（驅動名稱 $driverName）。"
}
