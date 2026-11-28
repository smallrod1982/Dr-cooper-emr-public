# ezdent_pano_sql.ps1
# Exports panoramic films directly from EzDent-i's own database and image
# store -- EzDent-i does not need to be open. Same calling convention as
# dimaxis_sql_export.ps1, replacing the UI automation in ezdent_lookup.ps1.
#
# Verified on the database host (192.168.1.200, 2026-11-27):
#   - PostgreSQL 9.2, database "E2". e2_img (one row per image, modality
#     enum 'Panorama') joins e2_pat on pat_id; e2_pat.pat_chartno uses the
#     same 9-digit 病歷編號 as Cooper (for nearly all patients).
#   - Image files are NOT in the database. e2_img.img_filename lives in one
#     of the Sub###### folders under ...\Common\FM\FMData\Files on D:. The
#     folder is not stored in the table, so it is found by searching.
#     (VTFMConfig.ini's top_dir points at a C: folder that is empty.)
#   - Files are DICOM (.dcm) since mid-2018, BMP before that.
#
# Connect-EzDentPanoDb:
#   On the database host: runs psql.exe, using the "localhost" entry of the
#       current Windows user's %APPDATA%\postgresql\pgpass.conf.
#   On any other PC: ODBC (psqlODBC "PostgreSQL Unicode" driver). The password
#       comes from, in this order:
#         1. ezdent_password.txt next to this script -- one line, the password
#            only; the account is "postgres". Git-ignored, never commit it.
#         2. a "192.168.1.200" entry in pgpass.conf (libpq reads it itself).
#         3. Windows Credential Manager target "EzDentPanoDB" (-NoPrompt: fail
#            instead of showing a popup).
# The account is the "postgres" superuser (the clinic's choice, rather than a
# separate account). Both connection types force
# a read-only session -- a guard against accidental writes, not a permission
# boundary.
#
# Usage:
#   . .\ezdent_pano_sql.ps1
#   $conn = Connect-EzDentPanoDb
#   Export-VisitPanoSql -Conn $conn -PatientID "000000000" `
#       -VisitDateYmd "20261127" -OutDir "$PWD\xray_staging\test" -AllowOlder

. "$PSScriptRoot\credmgr.ps1"
. "$PSScriptRoot\credprompt.ps1"
. "$PSScriptRoot\dicomlib.ps1"

. "$PSScriptRoot\site_config.ps1"
$script:EzDentDbHost = $script:Site.EzDentHost
$script:EzDentPsqlPath = "C:\PostgreSQL\9.2\bin\psql.exe"

# Local path on the database host; from any other PC, the same folder through
# that host's "D" share.
$script:EzDentLocalFilesRoot = "D:\VATECH\Common\FM\FMData\Files"
$script:EzDentFilesRoot = $script:EzDentLocalFilesRoot
if (-not (Test-Path -LiteralPath $script:EzDentFilesRoot)) {
    $script:EzDentFilesRoot = "\\$($script:EzDentDbHost)\D\VATECH\Common\FM\FMData\Files"
}
$script:EzDentPgpassPath = Join-Path $env:APPDATA "postgresql\pgpass.conf"
$script:EzDentPasswordFile = Join-Path $PSScriptRoot "ezdent_password.txt"
$script:EzDentDefaultUser = "postgres"

# Returns the password in ezdent_password.txt (first non-blank line), or $null
# if there is no such file.
function Get-EzDentFilePassword {
    if (-not (Test-Path -LiteralPath $script:EzDentPasswordFile)) { return $null }
    $line = Get-Content -LiteralPath $script:EzDentPasswordFile -Encoding UTF8 |
        Where-Object { $_.Trim() } | Select-Object -First 1
    if (-not $line) { throw "$($script:EzDentPasswordFile) 是空的，請在裡面放一行資料庫密碼。" }
    return $line.Trim()
}

# ODBC connection string value in braces, so that ; = { } in a password survive.
function Format-EzDentOdbcValue {
    param([Parameter(Mandatory)][string]$Value)
    return "{" + $Value.Replace("}", "}}") + "}"
}

# Returns the user name of the first pgpass.conf entry that applies to this
# host and database, or $null. The pattern stops before the password field.
function Get-EzDentPgpassUser {
    param([Parameter(Mandatory)][string]$HostName, [string]$Database = "E2")
    if (-not (Test-Path -LiteralPath $script:EzDentPgpassPath)) { return $null }
    foreach ($line in (Get-Content -LiteralPath $script:EzDentPgpassPath)) {
        if ($line -match '^\s*#') { continue }
        if ($line -notmatch '^([^:]*):([^:]*):([^:]*):([^:]+):') { continue }
        if (($Matches[1] -in $HostName, '*') -and ($Matches[2] -in '5432', '*') -and
            ($Matches[3] -in $Database, '*') -and ($Matches[4] -ne '*')) {
            return $Matches[4]
        }
    }
    return $null
}

function Connect-EzDentPanoDb {
    param(
        [string]$Database = "E2",
        [switch]$UsePsql,
        [string]$PsqlUser,
        [switch]$NoPrompt
    )

    $localUser = Get-EzDentPgpassUser -HostName "localhost" -Database $Database
    $onDbHost = (Test-Path -LiteralPath $script:EzDentPsqlPath) -and
                (Test-Path -LiteralPath $script:EzDentLocalFilesRoot)
    if ($UsePsql -or ($onDbHost -and $localUser)) {
        if (-not (Test-Path -LiteralPath $script:EzDentPsqlPath)) {
            throw "找不到 psql.exe（$($script:EzDentPsqlPath)）。-UsePsql 只能在資料庫主機上使用。"
        }
        $user = if ($PsqlUser) { $PsqlUser } elseif ($localUser) { $localUser } else { "postgres" }
        $conn = [pscustomobject]@{ Mode = 'psql'; Database = $Database; User = $user }
        Invoke-EzDentPanoQuery -Conn $conn -Sql "SELECT 1 AS ok" | Out-Null
        return $conn
    }

    $base = "Driver={PostgreSQL Unicode};Server=$($script:EzDentDbHost);Port=5432;Database=$Database;"
    $filePassword = Get-EzDentFilePassword
    $remoteUser = Get-EzDentPgpassUser -HostName $script:EzDentDbHost -Database $Database
    $cred = $null
    if ($filePassword) {
        $user = if ($PsqlUser) { $PsqlUser } else { $script:EzDentDefaultUser }
        $connStr = "${base}Uid=$user;Pwd=$(Format-EzDentOdbcValue $filePassword);"
        $filePassword = $null
    } elseif ($remoteUser) {
        # No Pwd: the driver's libpq looks it up in pgpass.conf.
        $connStr = "${base}Uid=$remoteUser;"
    } elseif ($NoPrompt) {
        throw "沒有 $($script:EzDentPasswordFile)，$($script:EzDentPgpassPath) 裡也沒有 $($script:EzDentDbHost) 的帳密設定。"
    } else {
        $cred = Get-OrPromptWindowsCredential -Target "EzDentPanoDB" -DefaultUsername "ewsoft2013"
        if (-not $cred) { throw "沒有可用的 EzDent-i 資料庫帳密（使用者取消輸入）。" }
        $connStr = "${base}Uid=$($cred.Username);Pwd=$($cred.Password);"
    }
    $odbc = New-Object System.Data.Odbc.OdbcConnection($connStr)
    $odbc.ConnectionTimeout = 10
    $odbc.Open()
    if ($cred) { $cred.Password = $null }
    $cmd = $odbc.CreateCommand()
    $cmd.CommandText = "SET default_transaction_read_only = on"
    $cmd.ExecuteNonQuery() | Out-Null
    return $odbc
}

# Runs one SELECT on either kind of connection; returns one object per row,
# with a property per column (all values as strings).
function Invoke-EzDentPanoQuery {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$Sql)

    if ($Conn -is [System.Data.Odbc.OdbcConnection]) {
        $cmd = $Conn.CreateCommand()
        $cmd.CommandText = $Sql
        $rdr = $cmd.ExecuteReader()
        try {
            while ($rdr.Read()) {
                $row = [ordered]@{}
                for ($i = 0; $i -lt $rdr.FieldCount; $i++) { $row[$rdr.GetName($i)] = [string]$rdr.GetValue($i) }
                [pscustomobject]$row
            }
        } finally {
            $rdr.Close()
        }
        return
    }

    # psql mode. The SQL is passed as a command-line argument, so it must not
    # contain double quotes (Windows PowerShell 5.1 would mangle them).
    $oldOptions = $env:PGOPTIONS
    $oldTimeout = $env:PGCONNECT_TIMEOUT
    try {
        $env:PGOPTIONS = '-c default_transaction_read_only=on'
        $env:PGCONNECT_TIMEOUT = '10'
        $lines = @(& $script:EzDentPsqlPath -w -X -q -v ON_ERROR_STOP=1 -h localhost -p 5432 -U $Conn.User -d $Conn.Database -A -F '|' -P footer=off -c $Sql)
        if ($LASTEXITCODE -ne 0) { throw "psql 查詢失敗（exit code $LASTEXITCODE）。" }
    } finally {
        $env:PGOPTIONS = $oldOptions
        $env:PGCONNECT_TIMEOUT = $oldTimeout
    }
    if ($lines.Count -lt 2) { return }
    $lines | ConvertFrom-Csv -Delimiter '|'
}

function Get-EzDentPanoTableList {
    param([Parameter(Mandatory)]$Conn)
    Invoke-EzDentPanoQuery -Conn $Conn -Sql "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public' ORDER BY table_name" |
        ForEach-Object { $_.table_name }
}

function Get-EzDentPanoTableColumns {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$TableName)
    $safe = $TableName -replace "'", ""
    Invoke-EzDentPanoQuery -Conn $Conn -Sql "SELECT column_name, data_type FROM information_schema.columns WHERE table_schema = 'public' AND table_name = '$safe' ORDER BY ordinal_position" |
        ForEach-Object { [pscustomobject]@{ Name = $_.column_name; Type = $_.data_type } }
}

# All panoramic films of one patient, newest first.
function Get-EzDentPanoImages {
    param([Parameter(Mandatory)]$Conn, [Parameter(Mandatory)][string]$PatientID)

    # The value goes straight into the SQL text, so accept digits only.
    $id = $PatientID.Trim()
    if ($id -notmatch '^[0-9]{1,12}$') { throw "病歷編號格式不正確（只接受數字）。" }

    $sql = @"
SELECT i.img_id, i.img_filename,
       to_char(i.img_acquisition_datetime, 'YYYYMMDDHH24MISS') AS acquired
FROM e2_img i
JOIN e2_pat p ON p.pat_id = i.pat_id
WHERE p.pat_chartno = '$id'
  AND i.img_modality = 'Panorama'
  AND i.img_acquisition_datetime IS NOT NULL
ORDER BY i.img_acquisition_datetime DESC
"@
    Invoke-EzDentPanoQuery -Conn $Conn -Sql $sql | ForEach-Object {
        [pscustomobject]@{
            ImageId  = [int]$_.img_id
            FileName = $_.img_filename
            Date     = $_.acquired.Substring(0, 8)
        }
    }
}

# Returns the full path of an image file, or $null if no Sub folder has it.
function Find-EzDentImageFile {
    param([Parameter(Mandatory)][string]$FileName, [string]$FilesRoot = $script:EzDentFilesRoot)

    if ($FileName -ne [IO.Path]::GetFileName($FileName)) { return $null }
    if (-not (Test-Path -LiteralPath $FilesRoot)) {
        throw "讀不到 EzDent-i 影像資料夾：$FilesRoot（請確認網路分享與存取權限）。"
    }
    # Newest folders first: recent films are what a monthly run mostly wants.
    $folders = [IO.Directory]::GetDirectories($FilesRoot, 'Sub*')
    [Array]::Sort($folders)
    [Array]::Reverse($folders)
    foreach ($folder in $folders) {
        $candidate = [IO.Path]::Combine($folder, $FileName)
        if ([IO.File]::Exists($candidate)) { return $candidate }
    }
    return $null
}

# Exports the panoramic film(s) for $PatientID taken on $VisitDateYmd
# (yyyyMMdd) into $OutDir as JPEG; returns the exported file paths.
#
# -AllowOlder is the clinic's 92014C/92015C/92016C rule (any panoramic film
# counts): with nothing on the visit date, use the closest earlier date, or
# failing that the closest later one. Leave it off for any code that needs a
# same-day film.
function Export-VisitPanoSql {
    param(
        [Parameter(Mandatory)]$Conn,
        [Parameter(Mandatory)][string]$PatientID,
        [Parameter(Mandatory)][ValidatePattern('^[0-9]{8}$')][string]$VisitDateYmd,
        [Parameter(Mandatory)][string]$OutDir,
        [string]$NamePrefix,
        [switch]$AllowOlder,
        [string]$FilesRoot = $script:EzDentFilesRoot
    )

    $images = @(Get-EzDentPanoImages -Conn $Conn -PatientID $PatientID)
    $selected = @($images | Where-Object { $_.Date -eq $VisitDateYmd })
    if ($selected.Count -eq 0 -and $AllowOlder -and $images.Count -gt 0) {
        # $images is newest first.
        $pick = $images | Where-Object { $_.Date -lt $VisitDateYmd } | Select-Object -First 1
        if (-not $pick) { $pick = $images[-1] }
        $selected = @($images | Where-Object { $_.Date -eq $pick.Date })
    }
    if ($selected.Count -eq 0) { return @() }

    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $fullOutDir = (Resolve-Path -LiteralPath $OutDir).ProviderPath
    $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.Trim().TrimStart('0') }

    $exportedFiles = @()
    foreach ($img in $selected) {
        # Converted on an earlier run (the name carries the image id and date).
        $already = Join-Path $fullOutDir ("{0}_PAN_{1}_E{2}.jpg" -f $base, $img.Date, $img.ImageId)
        if ([IO.File]::Exists($already) -and (New-Object IO.FileInfo($already)).Length -gt 0) { $exportedFiles += $already; continue }
        $source = Find-EzDentImageFile -FileName $img.FileName -FilesRoot $FilesRoot
        if (-not $source) {
            Write-Warning "環口片 img_id=$($img.ImageId) 在資料庫有紀錄，但找不到影像檔。"
            continue
        }
        # The film's own date is in the name so a reused older film is obvious.
        $outFile = Join-Path $fullOutDir ("{0}_PAN_{1}_E{2}.jpg" -f $base, $img.Date, $img.ImageId)
        try {
            ConvertTo-PanoJpeg -SourceFile $source -OutFile $outFile
            $exportedFiles += $outFile
        } catch {
            Write-Warning "環口片 img_id=$($img.ImageId) 轉檔失敗：$($_.Exception.Message)"
        }
    }

    return $exportedFiles
}
