# nas_photo_scan.ps1
# Scans the clinic's camera NAS folders for photos, and groups consecutive
# shots (same patient, taken within a couple minutes of each other) into
# "shot groups" -- matching how staff take 2-3 photos per patient (NHI card
# + 1-2 intraoral shots) for 90012C-type (rubber dam etc.) evidence.

. "$PSScriptRoot\site_config.ps1"
$script:CameraFolders = $script:Site.CameraFolders

# Parse "20261125_144124.jpg" or "20261125_144124(0).jpg" -> [datetime]. Something
# short may stand in front (third clinic, 2026-12-25: "37-P_20261106_152809.jpg").
function ConvertFrom-CameraFileName {
    param([string]$FileName)
    if ($FileName -match '^(?:[^_]{1,20}_)?(\d{8})_(\d{6})') {
        $d = $matches[1]; $t = $matches[2]
        try {
            return Get-Date -Year ([int]$d.Substring(0,4)) -Month ([int]$d.Substring(4,2)) -Day ([int]$d.Substring(6,2)) `
                             -Hour ([int]$t.Substring(0,2)) -Minute ([int]$t.Substring(2,2)) -Second ([int]$t.Substring(4,2))
        } catch { return $null }
    }
    return $null
}

# Photo files (FileInfo[]) taken on the given date, across both camera
# folders, sorted by time. Excludes "(0)"-suffixed duplicate copies.
function Get-CameraPhotosByDate {
    param([Parameter(Mandatory)][datetime]$Date)
    $dateStr = $Date.ToString('yyyyMMdd')
    $files = foreach ($folder in $script:CameraFolders) {
        if (Test-Path $folder) {
            Get-ChildItem -Path $folder -Filter "*$dateStr*.jpg" -File -ErrorAction SilentlyContinue |
                Where-Object { $_.BaseName -notmatch '\(\d+\)$' -and $_.Name -match "^(?:[^_]{1,20}_)?${dateStr}_\d{6}" }
        }
    }
    return ,($files | Sort-Object { ConvertFrom-CameraFileName $_.Name }, Name)
}

# Photo files taken from $From to $To inclusive (by the date in the file
# name), across the camera folders, sorted by time. Used for paper record
# sheets, which are photographed days or weeks away from the visit they are
# claimed with.
function Get-CameraPhotosInRange {
    param([Parameter(Mandatory)][datetime]$From, [Parameter(Mandatory)][datetime]$To)
    $fromStr = $From.ToString('yyyyMMdd'); $toStr = $To.ToString('yyyyMMdd')
    $files = foreach ($folder in $script:CameraFolders) {
        if (Test-Path $folder) {
            Get-ChildItem -Path $folder -Filter '*.jpg' -File -ErrorAction SilentlyContinue |
                Where-Object { $_.BaseName -notmatch '\(\d+\)$' -and $_.Name -match '^(?:[^_]{1,20}_)?(\d{8})_\d{6}' -and $Matches[1] -ge $fromStr -and $Matches[1] -le $toStr }
        }
    }
    return @($files | Sort-Object { ConvertFrom-CameraFileName $_.Name }, Name)    # callers wrap the call in @()
}

# Groups one date's photos into "shots": consecutive photos within
# $GapSeconds of each other are assumed to belong to the same patient.
# Returns an array of @{ FirstTime=[datetime]; Files=[string[]] }.
function Group-CameraPhotosByShot {
    param(
        [Parameter(Mandatory, ValueFromPipeline)][System.IO.FileInfo[]]$Files,
        [int]$GapSeconds = 120
    )
    begin { $all = New-Object System.Collections.Generic.List[object] }
    process { foreach ($f in $Files) { $all.Add($f) } }
    end {
        $groups = New-Object System.Collections.Generic.List[object]
        $current = $null
        $lastTime = $null
        foreach ($f in ($all | Sort-Object { ConvertFrom-CameraFileName $_.Name }, Name)) {
            $t = ConvertFrom-CameraFileName $f.Name
            if (-not $t) { continue }
            if ($current -and $lastTime -and (($t - $lastTime).TotalSeconds -le $GapSeconds)) {
                [void]$current.Files.Add($f.FullName)
            } else {
                $current = [pscustomobject]@{ FirstTime = $t; Files = New-Object System.Collections.Generic.List[string] }
                [void]$current.Files.Add($f.FullName)
                [void]$groups.Add($current)
            }
            $lastTime = $t
        }
        return ,$groups.ToArray()
    }
}

# Convenience: shot groups for a single date, in one call.
function Get-CameraShotsByDate {
    param([Parameter(Mandatory)][datetime]$Date, [int]$GapSeconds = 120)
    return ,(Get-CameraPhotosByDate -Date $Date | Group-CameraPhotosByShot -GapSeconds $GapSeconds)
}
