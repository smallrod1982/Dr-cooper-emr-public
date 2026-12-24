# site_config.ps1
# Every location that belongs to this clinic's network rather than to the
# program, in one place, so the same files run on another PC (or another
# clinic's setup) by changing settings instead of code.
#
# The defaults below belong to no clinic (2026-11-30: the program is updated
# from the public repo, so no clinic's own folders may live in the code). A
# clinic's values are in the "site" section of attachment_settings.json next to
# the scripts -- per PC, not in the repo, never touched by 「更新程式」 -- and
# are set in the launcher's 「位置設定」, e.g.
#   { "site": { "cameraFolders": ["\\\\NAS\\camera\\1F camera"], "photoCachePath": "\\\\NAS\\共用\\photo_cache.json" } }
# (update_program.ps1 writes the values a PC was using into that file before its
# first update, so a PC set up when the defaults were still the clinic's keeps them.)
#
#   cooperRoot      Cooper's data folder AS COOPER ON THIS PC SEES IT -- the path
#                   it writes into its own image records (E_rc13.FILE_PATH).
#                   "auto" (default) = found on this PC, see Find-CooperRoot.
#                   Each PC's Cooper writes its OWN drive letter (2026-11-30:
#                   97,165 rows say Z:\COOPER, written on the PCs that map the
#                   Cooper share as Z:; the rows written on the PC that maps it
#                   as Y: say Y:\COOPER), so there is no one clinic-wide value.
#   cameraFolders   where the clinic camera's photos land (none by default: set in 位置設定)
#   dimaxisDsn      name of the 32-bit ODBC DSN for Dimaxis's SOLID database.
#                   "auto" = the 32-bit data source that uses the SOLID driver.
#   ezdentHost      PC that runs EzDent-i's PostgreSQL database. "auto" = read
#                   from EzDent-i's own VTDBConfig.ini on this PC.
#   ezdentFilesPath EzDent-i's image folder (...\FMData\Files). "auto" = this
#                   PC's disks, then the database host's shares.
#   xraySystem      which imaging software holds the clinic's films:
#                   "dimaxis"    = Dimaxis (periapicals) + EzDent-i (panoramics)
#                   "willmaster" = HDX WILL Will-Master (both; willmaster_export.ps1)
#                   "idixel"     = Morita i-Dixel (periapicals and panoramics) + RAY
#                                  (panoramics; idixel_export.ps1, ray_pano_export.ps1)
#                   "auto" (default) = "willmaster" when this PC has no Dimaxis
#                   data source but does have Will-Master, "idixel" when it has
#                   neither but does have i-Dixel, else "dimaxis".
#   idixelHost      the PC with i-Dixel's images. "auto" = the server of i-Dixel's
#                   own data source on this PC.
#   idixelPhotoPath i-Dixel's image folder (the one with a folder per 病歷編號).
#                   "auto" = \\<idixelHost>\user_net.3dxdb\Photo.
#   rayPano         "auto" (default) = look for panoramics in RAY too, and say so
#                   on the visit when RAY cannot be reached; "none" = a clinic
#                   without a RAY machine.
#   rayIndexPath    for a PC other than the one with RAY's database: the shared folder with
#   rayImagePath    RAY's list (ray_index.txt), and RAY's shared image folder (DICOMImage).
#                   Empty (default) = ask the database on this PC. See ray_pano_export.ps1.
#   olderFilms      "none" (default) = the rules as nhi_rules.ps1 has them;
#                   "auto" = also look for films from before the visit: a panoramic
#                   for 91018C, an earlier panoramic for 91021C-91023C, earlier
#                   periapicals (pre-op) for root canals. A clinic's own habit, so
#                   it has to be turned on. The last two need xraySystem "idixel".
#   willMasterServer  Will-Master's SQL Server, e.g. "SERVERPC\HDXWILL". "auto" =
#                   this PC's own HDXWILL instance, else the server named in
#                   Will-Master's WillMaster.ini on this PC.
#   willMasterFilesPath  Will-Master's image folder (the one with a folder per
#                   病歷編號). "auto" = as the database's storagemgr table says.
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
    cooperRoot     = 'auto'
    cameraFolders  = @()
    dimaxisDsn     = 'auto'
    ezdentHost     = 'auto'
    ezdentFilesPath = 'auto'
    xraySystem     = 'auto'
    willMasterServer = 'auto'
    willMasterFilesPath = 'auto'
    idixelHost     = 'auto'
    idixelPhotoPath = 'auto'
    rayPano        = 'auto'
    rayIndexPath   = ''
    rayImagePath   = ''
    olderFilms     = 'none'
    # In the program folder unless a shared folder is chosen in 位置設定 (the clinic, 2026-11-30).
    photoCachePath = 'local'
    perioFormsPath = 'local'
    # P3601C 醫師自我考評表 (2026-11-30): one sub-folder per doctor (named after
    # the doctor as Cooper's DOCTOR.DBF has it), the form's page images inside.
    # Shared like the perio forms; "local" = a self_eval_forms folder next to the scripts.
    selfEvalPath   = 'local'
}

# The 32-bit ODBC data source that uses the SOLID driver (Dimaxis), when exactly one does.
function Find-DimaxisDsn {
    $found = @()
    foreach ($k in 'HKLM:\SOFTWARE\WOW6432Node\ODBC\ODBC.INI\ODBC Data Sources', 'HKCU:\Software\ODBC\ODBC.INI\ODBC Data Sources') {
        if (-not (Test-Path $k)) { continue }
        $p = Get-ItemProperty $k
        foreach ($n in $p.PSObject.Properties) { if ($n.Name -notlike 'PS*' -and [string]$n.Value -match 'SOLID') { $found += $n.Name } }
    }
    $found = @($found | Select-Object -Unique)
    if ($found.Count -eq 1) { return $found[0] }
    return ''
}

# Will-Master's SQL Server (2026-12-10, a clinic whose films are all in HDX WILL's
# Will-Master): this PC's own HDXWILL instance when it is the database host,
# else the server Will-Master on this PC is set up to use ([SERVER] IP in its
# WillMaster.ini; only that one line is read). Nothing when neither is found.
function Find-WillMasterServer {
    $svc = $null; try { $svc = Get-Service -Name 'MSSQL$HDXWILL' -ErrorAction Stop } catch {}
    if ($svc) { return [pscustomobject]@{ Server = 'localhost\HDXWILL'; How = '這台電腦就是 Will-Master 的資料庫主機' } }
    foreach ($d in [IO.DriveInfo]::GetDrives()) {
        if ($d.DriveType -ne 'Fixed') { continue }
        $ini = Join-Path $d.Name 'Will-Master\WillMaster.ini'
        if (-not [IO.File]::Exists($ini)) { continue }
        $inServer = $false
        foreach ($line in [IO.File]::ReadAllLines($ini)) {
            if ($line -match '^\s*\[(.+?)\]') { $inServer = $Matches[1].Trim() -eq 'SERVER'; continue }
            if ($inServer -and $line -match '^\s*IP\s*=\s*([\w.\-]+)\s*$' -and $Matches[1] -notin '127.0.0.1', 'localhost') {
                return [pscustomobject]@{ Server = "$($Matches[1])\HDXWILL"; How = "從 Will-Master 的設定檔找到（$ini）" }
            }
        }
    }
}

# The PC that holds i-Dixel's database and images: the server in i-Dixel's own
# data source on this PC (the one whose database is user_net). '' when there is none.
function Find-IDixelHost {
    foreach ($k in 'HKLM:\SOFTWARE\WOW6432Node\ODBC\ODBC.INI', 'HKLM:\SOFTWARE\ODBC\ODBC.INI', 'HKCU:\Software\ODBC\ODBC.INI') {
        if (-not (Test-Path $k)) { continue }
        foreach ($s in (Get-ChildItem $k -ErrorAction SilentlyContinue)) {
            if ([string]$s.GetValue('Database') -ne 'user_net') { continue }
            $h = (([string]$s.GetValue('Server')) -split '[\\,]')[0].Trim()
            if ($h -in '.', '(local)', 'localhost', '127.0.0.1') { $h = $env:COMPUTERNAME }
            if ($h -match '^[\w.\-]+$') { return $h }
        }
    }
    return ''
}

# ---- finding Cooper and EzDent-i on this PC (2026-11-30) ----
# The clinic asked for no built-in locations: another PC maps the Cooper share
# under another letter, and another clinic has other servers. Every finder
# returns [pscustomobject]@{ Path; How; Problem } -- Path $null when nothing
# (or more than one thing, which it will not guess between) was found. Results
# are kept for the life of the process: this file is dot-sourced by every script.

# A folder is Cooper's when it holds operate.DBF and e2_data\E_rc13.DBF.
function Test-CooperFolder([string]$Path) {
    if (-not $Path) { return $false }
    try { return (Test-Path -LiteralPath "$Path\operate.DBF") -and (Test-Path -LiteralPath "$Path\e2_data\E_rc13.DBF") } catch { return $false }
}
# From a program file or folder, up to the first folder that is Cooper's.
function Get-CooperFolderAbove([string]$Path) {
    $d = $Path
    for ($i = 0; $i -lt 4 -and $d; $i++) {
        if (Test-CooperFolder $d) { return $d.TrimEnd('\') }
        $d = Split-Path $d -Parent
    }
    return $null
}
# From a rough location a person picked (a drive, the share, COOPER itself or
# a folder inside it -- 2026-11-30, the clinic asked to give only roughly where)
# to the Cooper folder. Returns the folders found: one is the answer, none or
# several means asking again.
function Resolve-CooperFolders([string]$Picked) {
    if (-not $Picked) { return @() }
    $Picked = $Picked.TrimEnd('\')
    if ($Picked -match '^[A-Za-z]:$') { $Picked += '\' }
    # Picked COOPER itself, or something inside it (e2_data, a program folder).
    $up = Get-CooperFolderAbove $Picked
    if ($up) { return @($up) }
    # Somewhere above it: the usual names first, then up to three levels down.
    $base = $Picked.TrimEnd('\')
    foreach ($sub in 'COOPER', 'DATA\COOPER') { if (Test-CooperFolder "$base\$sub") { return @("$base\$sub") } }
    $found = @(); $level = @($Picked); $seen = 0
    for ($depth = 1; $depth -le 3 -and $level.Count -and $seen -lt 3000; $depth++) {
        $next = @()
        foreach ($d in $level) {
            try { $kids = [IO.Directory]::GetDirectories($d) } catch { continue }
            foreach ($k in $kids) {
                $seen++
                if (Test-Path -LiteralPath "$k\operate.DBF") {
                    if (Test-CooperFolder $k) { $found += $k.TrimEnd('\') }
                    continue    # inside a Cooper folder there is no other one
                }
                $leaf = Split-Path $k -Leaf
                if ($leaf -notmatch '^(\$|System Volume Information|Windows|Program Files|ProgramData|Users)') { $next += $k }
            }
        }
        $level = $next
    }
    return @($found | Select-Object -Unique)
}

# Targets of the desktop / start-menu / taskbar shortcuts whose target or name matches.
function Get-ShortcutTargets([string]$Pattern) {
    $out = @()
    try { $sh = New-Object -ComObject WScript.Shell } catch { return $out }
    $dirs = @(@('Desktop', 'CommonDesktopDirectory', 'StartMenu', 'CommonStartMenu') | ForEach-Object { [Environment]::GetFolderPath($_) }) +
            "$env:APPDATA\Microsoft\Internet Explorer\Quick Launch"
    foreach ($dir in ($dirs | Where-Object { $_ -and (Test-Path -LiteralPath $_) })) {
        foreach ($f in (Get-ChildItem -LiteralPath $dir -Filter *.lnk -Recurse -ErrorAction SilentlyContinue)) {
            $t = $null; try { $t = $sh.CreateShortcut($f.FullName).TargetPath } catch {}
            if ($t -and ($t -match $Pattern -or $f.BaseName -match $Pattern)) { $out += $t }
        }
    }
    return $out
}
# Drive letters used in FILE_PATH by the newest rows of E_rc13 (header and the
# last $Take records only, so it is quick even over the network).
function Get-CooperRecentDriveLetters([string]$Root, [int]$Take = 300) {
    $count = @{}
    try {
        $fs = New-Object IO.FileStream("$Root\e2_data\E_rc13.DBF", [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        try {
            $br = New-Object IO.BinaryReader($fs)
            $hdr = $br.ReadBytes(32)
            $n = [BitConverter]::ToInt32($hdr, 4); $hlen = [BitConverter]::ToUInt16($hdr, 8); $rlen = [BitConverter]::ToUInt16($hdr, 10)
            $off = 1; $fOff = -1; $fLen = 0
            while ($fs.Position + 32 -le $hlen) {
                $d = $br.ReadBytes(32)
                if ($d[0] -eq 0x0D) { break }
                $name = [Text.Encoding]::ASCII.GetString($d, 0, 11).Split([char]0)[0]
                if ($name -eq 'FILE_PATH') { $fOff = $off; $fLen = $d[16] }
                $off += $d[16]
            }
            if ($fOff -lt 0) { return $count }
            for ($i = [Math]::Max(0, $n - $Take); $i -lt $n; $i++) {
                $fs.Position = $hlen + [long]$i * $rlen
                $rec = $br.ReadBytes($rlen)
                if ($rec.Length -lt $rlen -or $rec[0] -eq 0x2A) { continue }    # short read / deleted row
                $p = [Text.Encoding]::ASCII.GetString($rec, $fOff, [Math]::Min(3, $fLen))
                if ($p -match '^([A-Za-z]):\\') { $l = $Matches[1].ToUpper(); $count[$l] = 1 + [int]$count[$l] }
            }
        } finally { $fs.Close() }
    } catch {}
    return $count
}

# Where Cooper's data is, as Cooper on this PC sees it. In order:
#   1. Cooper running on this PC: the folder its program sits in (or above)
#   2. a Cooper shortcut on this PC
#   3. every drive letter: X:\COOPER or X:\DATA\COOPER. Network drives win over
#      local ones (a local copy is likely a backup). If one share is mapped
#      under two letters, the letter the newest E_rc13 rows use wins.
function Find-CooperRoot {
    foreach ($p in @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Name -match 'cooper|xemr' })) {
        $exe = $null; try { $exe = $p.Path } catch {}
        if ($exe) { $r = Get-CooperFolderAbove (Split-Path $exe -Parent); if ($r) { return [pscustomobject]@{ Path = $r; How = '從執行中的 Cooper 找到'; Problem = '' } } }
    }
    $fromLinks = @(Get-ShortcutTargets 'cooper|xemr|北昕|酷博士' | ForEach-Object { Get-CooperFolderAbove (Split-Path $_ -Parent) } | Where-Object { $_ } | Select-Object -Unique)
    if ($fromLinks.Count -eq 1) { return [pscustomobject]@{ Path = $fromLinks[0]; How = '從 Cooper 的捷徑找到'; Problem = '' } }

    $found = @()
    foreach ($d in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
        foreach ($sub in 'COOPER', 'DATA\COOPER') {
            $p = "$($d.Root.TrimEnd('\'))\$sub"
            if (Test-CooperFolder $p) { $found += [pscustomobject]@{ Path = $p; Letter = $d.Name.ToUpper(); Share = [string]$d.DisplayRoot } }
        }
    }
    if ($fromLinks.Count -gt 1) { $found = @($found | Where-Object { $fromLinks -contains $_.Path }) }
    $net = @($found | Where-Object { $_.Share -like '\\*' })
    if ($net.Count) { $found = $net }
    if ($found.Count -gt 1) {
        $recent = Get-CooperRecentDriveLetters $found[0].Path
        $best = @($found | Sort-Object { -[int]$recent[$_.Letter] })
        if ([int]$recent[$best[0].Letter] -gt 0 -and [int]$recent[$best[0].Letter] -gt [int]$recent[$best[1].Letter]) {
            return [pscustomobject]@{ Path = $best[0].Path; How = "自動找到（$($found.Count) 個磁碟代號都連得到，選 Cooper 最近的圖檔記錄用的 $($best[0].Letter):）"; Problem = '' }
        }
        return [pscustomobject]@{ Path = $null; How = ''; Problem = "找到不只一個 Cooper 資料夾（$(($found | ForEach-Object { $_.Path }) -join '、')），不確定 Cooper 用哪一個" }
    }
    if ($found.Count -eq 1) { return [pscustomobject]@{ Path = $found[0].Path; How = '自動找到'; Problem = '' } }
    return [pscustomobject]@{ Path = $null; How = ''; Problem = '這台電腦找不到 Cooper 的資料夾（Cooper 沒有開著、沒有 Cooper 捷徑，各磁碟也沒有 COOPER 資料夾）' }
}

# EzDent-i's own database settings on this PC: Setting\VTDBConfig.ini, [e2_db].
function Find-EzDentDbConfig {
    $bases = @("${env:ProgramFiles(x86)}\VATECH\EzDent-i", "$env:ProgramFiles\VATECH\EzDent-i") | Select-Object -Unique
    foreach ($b in $bases) {
        foreach ($ini in "$b\Setting\VTDBConfig.ini", "$b\Setting\Temp\VTDBConfig.ini") {
            if (-not (Test-Path -LiteralPath $ini)) { continue }
            $sec = ''; $v = @{}
            foreach ($line in (Get-Content -LiteralPath $ini -ErrorAction SilentlyContinue)) {
                if ($line -match '^\s*\[(.+?)\]') { $sec = $Matches[1].ToLower(); continue }
                if ($sec -eq 'e2_db' -and $line -match '^\s*(hostname|port|dbname)\s*=\s*(.*?)\s*$') { $v[$Matches[1].ToLower()] = $Matches[2] }
            }
            if ($v.hostname) { return [pscustomobject]@{ Host = $v.hostname; Port = $(if ($v.port) { [int]$v.port } else { 5432 }); Database = $(if ($v.dbname) { $v.dbname } else { 'E2' }); Source = $ini } }
        }
    }
    return $null
}

# From a folder a person picked -- normally VATECH, but the image folder itself
# or anything in between works too -- to EzDent-i's image folder (the one
# holding the Sub###### folders); $null when there is none under it.
# The look through other layouts is kept short ($script:ResolveEzDentMaxFolders
# folders, $script:ResolveEzDentMaxSeconds seconds): a folder picked by mistake
# can hold tens of thousands of folders -- another clinic picked Will-Master's
# image share, one folder per patient and per day, over the network, and the
# 位置設定 window stopped answering (2026-12-10). $script:ResolveEzDentGaveUp
# says the look was cut short.
$script:ResolveEzDentMaxFolders = 300
$script:ResolveEzDentMaxSeconds = 8
$script:ResolveEzDentGaveUp = $false
function Resolve-EzDentFilesFolder([string]$Picked) {
    $script:ResolveEzDentGaveUp = $false
    if (-not $Picked) { return $null }
    $Picked = $Picked.TrimEnd('\')
    $isFiles = { param($p) try { @([IO.Directory]::GetDirectories($p, 'Sub*')).Count -gt 0 } catch { $false } }
    if (& $isFiles $Picked) { return $Picked }
    foreach ($t in 'Common\FM\FMData\Files', 'FM\FMData\Files', 'FMData\Files', 'Files', 'VATECH\Common\FM\FMData\Files') {
        $p = "$Picked\$t"
        if ((Test-Path -LiteralPath $p) -and (& $isFiles $p)) { return $p }
    }
    # Another layout: any folder named Files, up to four levels down, that holds Sub folders.
    $clock = [Diagnostics.Stopwatch]::StartNew(); $listed = 0
    $level = New-Object System.Collections.Generic.List[string]; $level.Add($Picked)
    for ($depth = 1; $depth -le 4 -and $level.Count; $depth++) {
        $next = New-Object System.Collections.Generic.List[string]
        foreach ($d in $level) {
            if ($listed -ge $script:ResolveEzDentMaxFolders -or $clock.Elapsed.TotalSeconds -ge $script:ResolveEzDentMaxSeconds) { $script:ResolveEzDentGaveUp = $true; return $null }
            $listed++
            try {
                # Enumerated one at a time, so a folder with thousands of folders in it costs no more than the limit.
                foreach ($k in [IO.Directory]::EnumerateDirectories($d)) {
                    $leaf = [IO.Path]::GetFileName($k)
                    if ($leaf -ieq 'Files' -and (& $isFiles $k)) { return $k }
                    if ($leaf -notlike 'Sub*') {
                        if ($next.Count -ge $script:ResolveEzDentMaxFolders) { $script:ResolveEzDentGaveUp = $true; break }
                        $next.Add($k)
                    }
                    if ($clock.Elapsed.TotalSeconds -ge $script:ResolveEzDentMaxSeconds) { $script:ResolveEzDentGaveUp = $true; return $null }
                }
            } catch { continue }
        }
        $level = $next
    }
    return $null
}

# Is this Will-Master's image folder: a folder per patient, and in it a folder
# per day (yyyyMMdd). Only the first few folders are looked at -- the real one
# holds thousands.
function Test-WillMasterFilesFolder([string]$Path) {
    if (-not $Path) { return $false }
    $seen = 0
    try {
        foreach ($k in [IO.Directory]::EnumerateDirectories($Path)) {
            if (++$seen -gt 40) { break }
            if ([IO.Path]::GetFileName($k) -like 'Sub*') { continue }    # EzDent-i's
            $n = 0
            try {
                foreach ($d in [IO.Directory]::EnumerateDirectories($k)) {
                    if ([IO.Path]::GetFileName($d) -match '^(19|20)\d{6}$') { return $true }
                    if (++$n -ge 5) { break }
                }
            } catch {}
        }
    } catch {}
    return $false
}

# Is this i-Dixel's image folder: a folder per patient (10 digits), and in it a
# folder per visit (yyyyMMdd_nn). Only the first few folders are looked at.
function Test-IDixelPhotoFolder([string]$Path) {
    if (-not $Path) { return $false }
    $seen = 0
    try {
        foreach ($k in [IO.Directory]::EnumerateDirectories($Path)) {
            if (++$seen -gt 40) { break }
            if ([IO.Path]::GetFileName($k) -notmatch '^\d{10}$') { continue }
            foreach ($d in [IO.Directory]::EnumerateDirectories($k)) { if ([IO.Path]::GetFileName($d) -match '^(19|20)\d{6}_\d+$') { return $true }; break }
        }
    } catch {}
    return $false
}

# From a folder a person picked in 位置設定 with the one "choose the image
# folder" button (2026-12-10, the clinic asked for a button that is not tied to
# one imaging software): which software's image folder it is, and the folder
# itself. System is the site.xraySystem value that software belongs to.
# $null when it is none of the kinds known.
#
# Another make of X-ray software (the clinic, 2026-12-10: "there may be other
# brands") is one more entry in $script:XrayImageFolderKinds -- how to tell its
# folder -- next to its own export script; every make keeps its films its own
# way, so there is no reading them without that script. Quick checks first:
# the first kind that recognises the folder wins.
$script:XrayImageFolderKinds = @(
    @{ System = 'idixel'; Name = 'i-Dixel'
       Find = { param($p) foreach ($c in "$p\Photo", $p, "$p\user_net.3dxdb\Photo") { if ((Split-Path $c -Leaf) -eq 'Photo' -and (Test-IDixelPhotoFolder $c)) { return $c } } } }
    @{ System = 'willmaster'; Name = 'Will-Master'
       Find = { param($p) foreach ($c in $p, "$p\DICOM") { if (Test-WillMasterFilesFolder $c) { return $c } } } }
    @{ System = 'dimaxis'; Name = 'EzDent-i'
       Find = { param($p) Resolve-EzDentFilesFolder $p } }
)
function Resolve-XrayImageFolder([string]$Picked) {
    $script:ResolveEzDentGaveUp = $false
    if (-not $Picked) { return $null }
    $Picked = $Picked.TrimEnd('\')
    foreach ($kind in $script:XrayImageFolderKinds) {
        $found = & $kind.Find $Picked | Select-Object -First 1
        if ($found) { return [pscustomobject]@{ System = $kind.System; Name = $kind.Name; Path = [string]$found } }
    }
    return $null
}
function Get-XrayImageFolderKindNames { return @($script:XrayImageFolderKinds | ForEach-Object { $_.Name }) }

function Get-HostIPv4([string]$Name) {
    try { return @([Net.Dns]::GetHostAddresses($Name) | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.IPAddressToString }) } catch { return @() }
}
# Every name this PC may reach the database host by. EzDent-i's config holds an
# IP, but Windows keeps share log-ins per server NAME: a PC that logged in to
# \\XRAY-PC\d cannot open \\192.168.1.200\D (another PC, 2026-11-30). So: the
# setting itself, the servers this PC already connects to (net use, mapped
# drives) that are the same machine, and the machine's own name.
function Get-EzDentHostNames([string]$DbHost) {
    $names = New-Object System.Collections.Generic.List[string]
    if (-not $DbHost) { return @() }
    $names.Add($DbHost)
    $ips = @(Get-HostIPv4 $DbHost)
    if (-not $ips.Count) { return @($names) }
    $servers = @(net use 2>$null | ForEach-Object { if ($_ -match '\\\\([^\\\s]+)\\') { $Matches[1] } }) +
               @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue | ForEach-Object { if ([string]$_.DisplayRoot -match '^\\\\([^\\]+)\\') { $Matches[1] } })
    foreach ($s in ($servers | Select-Object -Unique)) {
        if ($names -contains $s) { continue }
        if (@(Get-HostIPv4 $s | Where-Object { $ips -contains $_ }).Count) { $names.Add($s) }
    }
    try { $hn = ([Net.Dns]::GetHostEntry($DbHost).HostName -split '\.')[0]; if ($hn -and -not ($names -contains $hn)) { $names.Add($hn) } } catch {}
    return @($names)
}

# EzDent-i's image folder. The database does not record it (checked
# 2026-11-27 and 2026-11-30), so it is looked for: this PC's own disks (on the
# database host), drives mapped to the host, then the host's shares -- under
# each name the host goes by (Get-EzDentHostNames).
function Find-EzDentFilesRoot([string]$DbHost) {
    $tails = 'VATECH\Common\FM\FMData\Files', 'Common\FM\FMData\Files', 'FM\FMData\Files', 'FMData\Files'
    $isLocal = $DbHost -in '', 'localhost', '127.0.0.1', $env:COMPUTERNAME
    $names = if ($isLocal) { @() } else { @(Get-EzDentHostNames $DbHost) }
    foreach ($d in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue)) {
        $share = [string]$d.DisplayRoot
        if ($share -and -not @($names | Where-Object { $share -like "\\$_\*" }).Count) { continue }
        foreach ($t in $tails) {
            $p = "$($d.Root.TrimEnd('\'))\$t"
            $ok = $false; try { $ok = Test-Path -LiteralPath $p } catch {}
            if ($ok) { return [pscustomobject]@{ Path = $p; How = $(if ($share) { '自動找到（連到資料庫主機的磁碟）' } else { '自動找到（這台電腦的磁碟）' }); Problem = '' } }
        }
    }
    if ($isLocal) { return [pscustomobject]@{ Path = $null; How = ''; Problem = '這台電腦的磁碟上找不到 EzDent-i 的影像資料夾（FMData\Files）' } }
    # The share the clinic uses first (quick when it is there), then whatever the host shares.
    foreach ($n in $names) {
        $guess = "\\$n\D\VATECH\Common\FM\FMData\Files"
        $ok = $false; try { $ok = Test-Path -LiteralPath $guess } catch {}
        if ($ok) { return [pscustomobject]@{ Path = $guess; How = '自動找到（資料庫主機的分享資料夾）'; Problem = '' } }
    }
    $sawShares = $false
    foreach ($n in $names) {
        $shares = @()
        try { $shares = @(net view "\\$n" 2>$null | ForEach-Object { if ($_ -match '^(.+?)\s{2,}(Disk|磁碟)\b') { $Matches[1].Trim() } }) } catch {}
        if ($shares.Count) { $sawShares = $true }
        foreach ($s in $shares) {
            foreach ($t in $tails) {
                $p = "\\$n\$s\$t"
                $ok = $false; try { $ok = Test-Path -LiteralPath $p } catch {}
                if ($ok) { return [pscustomobject]@{ Path = $p; How = '自動找到（資料庫主機的分享資料夾）'; Problem = '' } }
            }
        }
    }
    $shown = ($names -join '、')
    $why = if ($sawShares) { "資料庫主機（$shown）的分享資料夾裡找不到 EzDent-i 的影像資料夾（FMData\Files）" } else { "看不到資料庫主機（$shown）的分享資料夾（可能還沒用有權限的帳號登入過）" }
    return [pscustomobject]@{ Path = $null; How = ''; Problem = $why }
}

# ffmpeg.exe (105 MB) is over GitHub's 100 MB file limit, so the project
# carries it zipped as tools\ffmpeg.zip (2026-11-30, the clinic: 需要的工具都
# 包在專案裡). Unpacked on first need; the unpacked file must match the pinned
# SHA-256 (gyan.dev "essentials" build 9.1, the one in use here) or it is removed.
$script:FfmpegExeHash = 'ED8F66CB877087A96F5BBB40A2944F0E764F2AD8870D5CB647360D912E62BC07'
function Install-BundledFfmpeg {
    $exe = "$PSScriptRoot\tools\ffmpeg.exe"
    if (Test-Path -LiteralPath $exe) { return $true }
    $zip = "$PSScriptRoot\tools\ffmpeg.zip"
    if (-not (Test-Path -LiteralPath $zip)) { return $false }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tmp = "$exe.part"
    $z = [IO.Compression.ZipFile]::OpenRead($zip)
    try {
        $entry = $z.Entries | Where-Object { $_.Name -ieq 'ffmpeg.exe' } | Select-Object -First 1
        if (-not $entry) { throw "$zip 裡沒有 ffmpeg.exe" }
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $tmp, $true)
    } finally { $z.Dispose() }
    if ((Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash -ne $script:FfmpegExeHash) { Remove-Item -LiteralPath $tmp -Force; throw "$zip 解出來的 ffmpeg.exe 跟記錄的檔案指紋不符，沒有使用。" }
    Move-Item -LiteralPath $tmp -Destination $exe -Force
    return $true
}

# Saves one site setting into attachment_settings.json, keeping everything else in it.
function Set-SiteSetting {
    param([Parameter(Mandatory)][string]$Name, $Value)
    $path = "$PSScriptRoot\attachment_settings.json"
    $s = New-Object psobject
    if (Test-Path -LiteralPath $path) { $s = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json }
    if (-not $s.PSObject.Properties['site']) { $s | Add-Member -NotePropertyName site -NotePropertyValue (New-Object psobject) }
    if ($s.site.PSObject.Properties[$Name]) { $s.site.$Name = $Value } else { $s.site | Add-Member -NotePropertyName $Name -NotePropertyValue $Value }
    [IO.File]::WriteAllText($path, ($s | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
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
    # Cooper: a value in attachment_settings.json is used as it is; "auto" is looked for once per process.
    $cooperSetting = ([string]$cfg.cooperRoot).Trim().TrimEnd('\')
    if (-not $cooperSetting -or $cooperSetting -eq 'auto') {
        # Only a success is kept: a long-running page started before Cooper's drive was connected looks again next time.
        if (-not ($global:SiteCooperFound -and $global:SiteCooperFound.Path)) { $global:SiteCooperFound = Find-CooperRoot }
        $cooper = $global:SiteCooperFound
    } else {
        $cooper = [pscustomobject]@{ Path = $cooperSetting; How = '在 attachment_settings.json 指定'; Problem = '' }
    }
    $root = [string]$cooper.Path
    # EzDent-i's database host: the setting, else EzDent-i's own config on this PC.
    $ezHost = ([string]$cfg.ezdentHost).Trim(); $ezPort = 5432; $ezHow = '在 attachment_settings.json 指定'
    if (-not $ezHost -or $ezHost -eq 'auto') {
        if ($null -eq $global:SiteEzDentDb) { $global:SiteEzDentDb = @(Find-EzDentDbConfig) }
        $db = $global:SiteEzDentDb | Select-Object -First 1
        if ($db) { $ezHost = $db.Host; $ezPort = $db.Port; $ezHow = "從 EzDent-i 的設定檔找到（$($db.Source)）" } else { $ezHost = ''; $ezHow = '' }
    }
    # Will-Master's database: the setting, else looked for once per process.
    $wmServer = ([string]$cfg.willMasterServer).Trim(); $wmHow = '在 attachment_settings.json 指定'
    if (-not $wmServer -or $wmServer -eq 'auto') {
        if ($null -eq $global:SiteWillMaster) { $global:SiteWillMaster = @(Find-WillMasterServer | Where-Object { $_ }) }
        $wm = $global:SiteWillMaster | Select-Object -First 1
        if ($wm) { $wmServer = $wm.Server; $wmHow = $wm.How } else { $wmServer = ''; $wmHow = '' }
    }
    $dimaxisDsn = $(if ([string]$cfg.dimaxisDsn -in '', 'auto') { Find-DimaxisDsn } else { [string]$cfg.dimaxisDsn })    # '' = none found
    $xraySystem = ([string]$cfg.xraySystem).Trim().ToLower()
    # i-Dixel's image PC and folder: the settings, else from i-Dixel's data source on this PC.
    $ixHost = ([string]$cfg.idixelHost).Trim(); $ixHow = '在 attachment_settings.json 指定'
    if (-not $ixHost -or $ixHost -eq 'auto') { $ixHost = Find-IDixelHost; $ixHow = $(if ($ixHost) { '從這台電腦 i-Dixel 的資料來源找到' } else { '' }) }
    $ixRoot = ([string]$cfg.idixelPhotoPath).Trim().TrimEnd('\')
    if (-not $ixRoot -or $ixRoot -eq 'auto') { $ixRoot = $(if ($ixHost) { "\\$ixHost\user_net.3dxdb\Photo" } else { '' }) }
    if ($xraySystem -notin 'dimaxis', 'willmaster', 'idixel') { $xraySystem = $(if ($dimaxisDsn) { 'dimaxis' } elseif ($wmServer) { 'willmaster' } elseif ($ixRoot) { 'idixel' } else { 'dimaxis' }) }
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
    $localEval = "$PSScriptRoot\self_eval_forms"
    $evalPath = ([string]$cfg.selfEvalPath).TrimEnd('\')
    if (-not $evalPath -or $evalPath -eq 'local') { $evalPath = $localEval }
    $evalFallback = $false
    if ($evalPath -ne $localEval) {
        if ($null -eq $global:SiteEvalReachable -or $global:SiteEvalChecked -ne $evalPath) {
            $ok = $false; try { $ok = Test-Path -LiteralPath (Split-Path $evalPath -Parent) } catch {}
            $global:SiteEvalReachable = $ok; $global:SiteEvalChecked = $evalPath
        }
        if (-not $global:SiteEvalReachable) { $evalPath = $localEval; $evalFallback = $true }
    }
    return [pscustomobject]@{
        SelfEvalPath   = $evalPath
        SelfEvalFallback = $evalFallback    # true = the shared folder could not be reached, using the local one
        CooperRoot     = $root     # '' when it was not found (CooperProblem says why)
        CooperDataRoot = "$root\e2_data"    # not Join-Path: that throws when the drive letter does not exist on this PC
        CooperHow      = [string]$cooper.How
        CooperProblem  = [string]$cooper.Problem
        CameraFolders  = [string[]]@($cfg.cameraFolders)
        DimaxisDsn     = $dimaxisDsn    # '' = none found
        XraySystem     = $xraySystem    # 'dimaxis' (Dimaxis + EzDent-i), 'willmaster' or 'idixel' (i-Dixel + RAY)
        IDixelHost     = $ixHost    # '' when neither set nor found
        IDixelHostHow  = $ixHow
        IDixelPhotoRoot = $ixRoot   # '' when neither set nor found
        RayPano        = $(if (([string]$cfg.rayPano).Trim() -eq 'none') { 'none' } else { 'auto' })
        RayIndexPath   = ([string]$cfg.rayIndexPath).Trim().TrimEnd('\')    # '' = RAY's database is on this PC
        RayImagePath   = ([string]$cfg.rayImagePath).Trim().TrimEnd('\')
        OlderFilms     = (([string]$cfg.olderFilms).Trim() -eq 'auto')
        WillMasterServer = $wmServer    # '' when neither set nor found
        WillMasterServerHow = $wmHow
        WillMasterFilesSetting = ([string]$cfg.willMasterFilesPath).Trim().TrimEnd('\')    # 'auto' or a folder; see Get-WillMasterStorageRoot
        EzDentHost     = $ezHost    # '' when neither set nor found
        EzDentPort     = $ezPort
        EzDentHostHow  = $ezHow
        EzDentFilesSetting = ([string]$cfg.ezdentFilesPath).Trim().TrimEnd('\')    # 'auto' or a folder; see Get-EzDentFilesLocation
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
    if (-not $script:Site.CooperRoot) {
        throw "$($script:Site.CooperProblem)。請先在這台電腦打開 Cooper 或連上 Cooper 用的網路磁碟，再試一次；也可以在「檢查這台電腦」按「自動安裝缺少的元件」自己選 Cooper 的資料夾。"
    }
    $probe = "$($script:Site.CooperRoot)\operate.DBF"
    $ok = $false; try { $ok = Test-Path -LiteralPath $probe } catch {}
    if (-not $ok) {
        throw "這台電腦連不到 Cooper 的資料夾（$($script:Site.CooperRoot)，$($script:Site.CooperHow)）。請確認已連上 Cooper 用的網路磁碟；位置不對時，在「檢查這台電腦」按「自動安裝缺少的元件」重新選 Cooper 的資料夾。"
    }
}

# A FILE_PATH read from E_rc13, as a path this PC can open: each PC's Cooper
# writes its own drive letter there (Y:\COOPER\E2_DATA\... on one PC,
# Z:\COOPER\E2_DATA\... on another), so the part up to E2_DATA is replaced
# with this PC's own Cooper data folder.
function ConvertTo-CooperLocalPath([string]$Recorded) {
    if ($script:Site.CooperRoot -and $Recorded -match '^(.*?\\E2_DATA)(\\.*)?$') { return $script:Site.CooperDataRoot + $Matches[2] }
    return $Recorded
}

# EzDent-i's image folder: the setting, else looked for (once per process, and
# only when asked for -- looking at another PC's shares can take seconds).
function Get-EzDentFilesLocation {
    $set = $script:Site.EzDentFilesSetting
    if ($set -and $set -ne 'auto') { return [pscustomobject]@{ Path = $set; How = '在 attachment_settings.json 指定'; Problem = '' } }
    if (-not $global:SiteEzDentFiles -or $global:SiteEzDentFilesHost -ne $script:Site.EzDentHost) {
        $global:SiteEzDentFiles = Find-EzDentFilesRoot $script:Site.EzDentHost
        $global:SiteEzDentFilesHost = $script:Site.EzDentHost
    }
    return $global:SiteEzDentFiles
}
