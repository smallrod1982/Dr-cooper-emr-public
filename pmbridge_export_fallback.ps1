# pmbridge_export_fallback.ps1
# Original PmBridge-based periapical/pano export path (requires Dimaxis to
# be running). Superseded by dimaxis_sql_export.ps1 (direct SOLID DB access,
# no Dimaxis process needed) as the primary path in xray_export.ps1.
# Kept here as a manual fallback in case the SQL path is ever unavailable
# (e.g. SOLID DB unreachable) -- not currently called by xray_export.ps1.
#
# To use: dot-source this file instead of dimaxis_sql_export.ps1 in
# xray_export.ps1, replace Connect-DimaxisSolidDb with Wait-ForDimaxis,
# and call Export-VisitXrays (PatientID, VisitDateRoc, OutDir, NamePrefix)
# instead of Export-VisitXraysSql (Conn, PatientID, VisitDateYmd, OutDir,
# NamePrefix).

$src = @'
using System;
using System.Runtime.InteropServices;
public static class PmBridgeNative
{
    const string DLL = @"C:\Program Files\Planmeca\Dimaxis\Program\PmBridge.dll";
    [DllImport(DLL, CallingConvention = CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    public static extern short DxSelectPatient(string pszPatientID, ref short pnImageCount);
    [DllImport(DLL, CallingConvention = CallingConvention.StdCall)]
    public static extern short DxInquireImage(short nIndex, int[] arrImageParam, short[] arrToothMask);
    [DllImport(DLL, CallingConvention = CallingConvention.StdCall, CharSet = CharSet.Ansi)]
    public static extern short DxGetImage(short nIndex, short nConvertTo8bit, short nEnhance, short nFileFormat, string pszFileName);
    [DllImport(DLL, CallingConvention = CallingConvention.StdCall)]
    public static extern short DxDeselectPatient();
    [DllImport(DLL, CallingConvention = CallingConvention.StdCall)]
    public static extern short DxGetDBStatus();
}
'@
Add-Type -TypeDefinition $src -Language CSharp

function Test-DimaxisReady {
    $proc = Get-Process dimaxis -ErrorAction SilentlyContinue
    if (-not $proc) { return $false }
    try { return ([PmBridgeNative]::DxGetDBStatus() -eq 0) } catch { return $false }
}
function Wait-ForDimaxis {
    param([int]$MaxWaitSeconds = 600, [int]$PollSeconds = 5)
    if (Test-DimaxisReady) { return $true }
    $waited = 0
    while ($waited -lt $MaxWaitSeconds) {
        Start-Sleep -Seconds $PollSeconds
        $waited += $PollSeconds
        if (Test-DimaxisReady) { return $true }
    }
    return $false
}

function Roc7-ToYmd([string]$roc) {
    $roc = $roc.Trim()
    if ($roc.Length -ne 7) { return $null }
    $y = [int]$roc.Substring(0,3) + 1911
    return ("{0:D4}{1}" -f $y, $roc.Substring(3,4))
}

function Export-VisitXrays {
    param([string]$PatientID, [string]$VisitDateRoc, [string]$OutDir, [string]$NamePrefix)
    $targetYmd = Roc7-ToYmd $VisitDateRoc
    if (-not $targetYmd) { return @() }
    [int16]$count = 0
    $sel = [PmBridgeNative]::DxSelectPatient($PatientID, [ref]$count)
    if ($sel -eq 8 -or $sel -eq 9) {
        Start-Sleep -Milliseconds 500
        $sel = [PmBridgeNative]::DxSelectPatient($PatientID, [ref]$count)
    }
    if ($sel -ne 0) { return @() }
    Start-Sleep -Milliseconds 250
    if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $exportedFiles = @()
    for ($i = 0; $i -lt $count; $i++) {
        $params = New-Object 'int[]' 21
        $teeth  = New-Object 'int16[]' 33
        $st = [PmBridgeNative]::DxInquireImage([int16]$i, $params, $teeth)
        if ($st -ne 0) { continue }
        $type = $params[1]
        $date = "$($params[4])"
        if ($date -ne $targetYmd) { continue }
        if ($type -ne 0 -and $type -ne 2) { continue }
        $typeTag = if ($type -eq 0) { 'PAN' } else { 'INTRA' }
        $base = if ($NamePrefix) { $NamePrefix } else { $PatientID.TrimStart('0') }
        $fname = "{0}_{1}_{2}.jpg" -f $base, $typeTag, $i
        $outFile = Join-Path $OutDir $fname
        $getSt = [PmBridgeNative]::DxGetImage([int16]$i, [int16]1, [int16]0, [int16]1, $outFile)
        if ($getSt -eq 0 -and (Test-Path $outFile)) { $exportedFiles += $outFile }
    }
    [void][PmBridgeNative]::DxDeselectPatient()
    return $exportedFiles
}
