# ezdent_lookup.ps1
# Drives EzDent-i via Windows UI Automation (not screenshots/clicking) to
# search a patient by 病歷編號 and check whether they have a panoramic film
# usable for a given visit date -- either taken that same day, or (for
# procedure codes where an older film is acceptable, e.g. 92014C/92016C)
# the most recent one available.
#
# EzDent-i turns out to be a Qt app with full UI Automation support
# (meaningful AutomationIds throughout), so this runs without moving the
# mouse or taking a single screenshot -- confirmed working interactively
# 2026-11-26 against the real patient list.
#
# This only covers search + read (finding out whether a usable pano
# exists, and which date). The actual export (right-click -> 匯出 -> JPG ->
# pick folder) is not yet automated here -- see README/TODO at the bottom.

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

if (-not ('EzDentWin32.Mouse' -as [type])) {
Add-Type -Namespace EzDentWin32 -Name Mouse -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
[DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
[DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
[DllImport("user32.dll")] public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);
public const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
public const uint MOUSEEVENTF_LEFTUP = 0x0004;
'@
}

$script:EzDentExePath = 'C:\Program Files (x86)\VATECH\EzDent-i\Bin\VTE232.exe'

# Launches EzDent-i if not already running, returns its AutomationElement.
function Connect-EzDentWindow {
    param([int]$TimeoutSeconds = 15)

    $proc = Get-Process -Name VTE232 -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) {
        Start-Process -FilePath $script:EzDentExePath
        $waited = 0
        while (-not $proc -and $waited -lt $TimeoutSeconds) {
            Start-Sleep -Milliseconds 500
            $waited += 0.5
            $proc = Get-Process -Name VTE232 -ErrorAction SilentlyContinue | Select-Object -First 1
        }
        if (-not $proc) { throw "EzDent-i 啟動逾時。" }
        Start-Sleep -Seconds 2
    }

    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $proc.Id)
    $win = $null
    $waited = 0
    while (-not $win -and $waited -lt $TimeoutSeconds) {
        $win = $root.FindFirst([System.Windows.Automation.TreeScope]::Children, $cond)
        if (-not $win) { Start-Sleep -Milliseconds 500; $waited += 0.5 }
    }
    if (-not $win) { throw "找不到 EzDent-i 主視窗。" }
    return $win
}

# Finds the first descendant whose AutomationId ends with $IdSuffix.
# (EzDent-i's real AutomationIds are dotted/compound, e.g.
# "CImageListItemWidget.lblCategory" -- an exact match on "lblCategory"
# finds nothing; suffix match is required.)
function Find-ByIdSuffix {
    param([System.Windows.Automation.AutomationElement]$From, [string]$IdSuffix, [switch]$All)
    try {
        $items = $From.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition) |
            Where-Object { $_.Current.AutomationId -like "*$IdSuffix" }
    } catch {
        # UI tree can be transiently unavailable right after a search
        # re-renders the panel (ElementNotAvailableException); treat as
        # "nothing found yet" rather than crashing the caller.
        $items = @()
    }
    if ($All) { return ,$items }
    return $items | Select-Object -First 1
}

# THE REAL ROOT CAUSE of the "foreground focus" failures chased earlier
# (2026-11-26, same day): there was no external focus-stealer at all.
# EzDent-i has 5 top tabs (患者/擷取/檢視器/諮詢/報告); Search-EzDentPatient,
# Select-EzDentPanoByDate etc. all assume the 患者 (Patients) tab is
# active. If the app is instead sitting on 檢視器 (Viewer) -- which
# happens from an accidental double-click on a thumbnail, e.g. two
# separate script runs clicking the same thumbnail close enough together
# -- searching behaves completely differently: instead of updating the
# patient list in place, it pops a modal "患者搜尋" confirmation dialog,
# which every downstream function here chokes on in a different,
# confusing way depending on exactly where the sequence diverges
# (reproduced directly with a foreground-window logger running
# throughout a failing run: the log showed only EzDent-i's own two
# windows, "EzDent-i" then "患者搜尋" -- no other process ever took
# foreground). The individual tab headers aren't exposed as separately
# clickable UIA elements (unlike nearly everything else in this app), so
# this uses a real click at a position proportional to the main window's
# own BoundingRectangle, calibrated interactively.
function Switch-EzDentToPatientTab {
    param([System.Windows.Automation.AutomationElement]$Win)
    $r = $Win.Current.BoundingRectangle
    $x = [int]($r.X + 0.138 * $r.Width)
    $y = [int]($r.Y + 0.0151 * $r.Height)
    [EzDentWin32.Mouse]::SetForegroundWindow($Win.Current.NativeWindowHandle) | Out-Null
    Start-Sleep -Milliseconds 250
    [EzDentWin32.Mouse]::SetCursorPos($x, $y) | Out-Null
    Start-Sleep -Milliseconds 150
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTDOWN, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 60
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTUP, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 300
}

# Searches for a patient by 病歷編號. Returns $true if the search ran
# (does not itself confirm a match was found -- check the patient info
# panel / image list afterwards).
function Search-EzDentPatient {
    param([System.Windows.Automation.AutomationElement]$Win, [Parameter(Mandatory)][string]$PatientId)

    $txtSearch = Find-ByIdSuffix $Win "txtSearch"
    $btnSearch = Find-ByIdSuffix $Win "btnSearch"
    if (-not $txtSearch -or -not $btnSearch) { throw "找不到 EzDent-i 的搜尋欄位/按鈕，介面可能改版了。" }

    $txtSearch.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($PatientId) | Out-Null
    Start-Sleep -Milliseconds 300
    $btnSearch.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()

    # Poll up to ~5s for the patient info panel's chart-no label to update
    # to the searched id (search is effectively instant locally, but allow
    # for a slower day).
    $deadline = (Get-Date).AddSeconds(5)
    do {
        Start-Sleep -Milliseconds 300
        $chartNo = Find-ByIdSuffix $Win "lblChartNoText"
    } while ((Get-Date) -lt $deadline -and (-not $chartNo -or $chartNo.Current.Name -ne $PatientId))

    return ($chartNo -and $chartNo.Current.Name -eq $PatientId)
}

# Reads the panoramic dates currently shown for the searched patient.
# Returns a sorted (newest first) array of [datetime].
function Get-EzDentPanoDates {
    param([System.Windows.Automation.AutomationElement]$Win)
    Start-Sleep -Milliseconds 700   # let the thumbnail list finish rendering

    # Scope strictly to the image-thumbnail panel -- searching the whole
    # window for "*lblCategory" can pick up a stale/cached element
    # elsewhere in the UI (observed once: a phantom date from an unrelated
    # widget). The thumbnail container itself can also be transiently
    # unavailable right after a search re-renders it, so retry briefly.
    $panel = $null
    $deadline = (Get-Date).AddSeconds(3)
    while (-not $panel -and (Get-Date) -lt $deadline) {
        $panel = Find-ByIdSuffix $Win "wdtImageThumbnail"
        if (-not $panel) { Start-Sleep -Milliseconds 300 }
    }
    if (-not $panel) { return ,@() }

    $labels = Find-ByIdSuffix $panel "lblCategory" -All
    $dates = foreach ($l in $labels) {
        try { [datetime]::ParseExact($l.Current.Name, 'yyyy/MM/dd', [Globalization.CultureInfo]::InvariantCulture) } catch { }
    }
    return ,($dates | Sort-Object -Descending)
}

# High-level: search one patient and decide whether a usable pano exists
# for $VisitDate. $AllowOlder enables the "same-code-can-reuse-an-older-
# film" rule (true for 92014C/92016C-type codes per this clinic's rules;
# false forces an exact-date match only, e.g. 90012C-type evidence).
# Returns [pscustomobject]@{ Found; PatientMatched; ExactDate; UsableDate; Confidence; AllDates }
function Get-EzDentPanoMatch {
    param(
        [Parameter(Mandatory)][string]$PatientId,
        [Parameter(Mandatory)][datetime]$VisitDate,
        [bool]$AllowOlder = $true
    )
    $win = Connect-EzDentWindow
    $matched = Search-EzDentPatient -Win $win -PatientId $PatientId
    if (-not $matched) {
        return [pscustomobject]@{ Found=$false; PatientMatched=$false; ExactDate=$null; UsableDate=$null; Confidence='none'; AllDates=@() }
    }
    $dates = Get-EzDentPanoDates -Win $win
    if ($dates.Count -eq 0) {
        return [pscustomobject]@{ Found=$false; PatientMatched=$true; ExactDate=$null; UsableDate=$null; Confidence='none'; AllDates=@() }
    }
    $exact = $dates | Where-Object { $_.Date -eq $VisitDate.Date } | Select-Object -First 1
    if ($exact) {
        return [pscustomobject]@{ Found=$true; PatientMatched=$true; ExactDate=$exact; UsableDate=$exact; Confidence='high'; AllDates=$dates }
    }
    if ($AllowOlder) {
        $newest = $dates | Select-Object -First 1   # already sorted descending
        return [pscustomobject]@{ Found=$true; PatientMatched=$true; ExactDate=$null; UsableDate=$newest; Confidence='mid'; AllDates=$dates }
    }
    return [pscustomobject]@{ Found=$false; PatientMatched=$true; ExactDate=$null; UsableDate=$null; Confidence='none'; AllDates=$dates }
}

# THE ACTUAL ROOT CAUSE of nearly all the "focus" failures chased
# earlier (2026-11-26, same day, after the 檢視器-tab bug above was
# already found and fixed): there is no external focus-stealer and no
# Windows foreground-lock throttling either. Every guard here compared
# GetForegroundWindow() against $Win's OWN NativeWindowHandle -- the
# MAIN EzDent-i window's handle specifically. But the Export dialog (and
# its success message box) are REAL SEPARATE top-level HWNDs of their
# own, even though UI Automation represents them as nested descendants
# of the main window in its accessibility tree. The instant that dialog
# opens, GetForegroundWindow() correctly returns ITS handle, not the
# main window's -- confirmed directly: with the Export dialog visibly
# open and interactive, GetForegroundWindow() returned a different
# handle whose window text was literally '匯出'. So the guard was
# comparing against the wrong handle and firing every single time a
# dialog was involved, even though focus was exactly where it should be.
# Fix: check that the foreground window belongs to the SAME PROCESS as
# EzDent-i (via GetWindowThreadProcessId), not that it's the exact same
# HWND -- this still catches a genuine steal by an unrelated process
# while correctly allowing EzDent-i's own dialogs to hold focus.
function Test-EzDentHasForeground {
    param([Parameter(Mandatory)][System.Windows.Automation.AutomationElement]$Win)
    $fg = [EzDentWin32.Mouse]::GetForegroundWindow()
    $fgProcId = 0
    [EzDentWin32.Mouse]::GetWindowThreadProcessId($fg, [ref]$fgProcId) | Out-Null
    $winProcId = 0
    [EzDentWin32.Mouse]::GetWindowThreadProcessId($Win.Current.NativeWindowHandle, [ref]$winProcId) | Out-Null
    return ($fgProcId -ne 0 -and $fgProcId -eq $winProcId)
}

# Generic real click on any AutomationElement's center, with a
# foreground-verification guard (refuses to click if focus isn't on
# EzDent-i at all, rather than risk clicking whatever window happens to
# be in front). Used both for thumbnail selection (UIA Invoke on a
# thumbnail does NOT select it, confirmed 2026-11-26, only a real click
# does) and for the toolbar Export button (see Click-EzDentExportButton
# below).
function Invoke-EzDentRealClick {
    param([Parameter(Mandatory)][System.Windows.Automation.AutomationElement]$Win, [Parameter(Mandatory)][System.Windows.Automation.AutomationElement]$Element)

    [EzDentWin32.Mouse]::SetForegroundWindow($Win.Current.NativeWindowHandle) | Out-Null
    Start-Sleep -Milliseconds 400
    if (-not (Test-EzDentHasForeground -Win $Win)) {
        throw "無法將 EzDent-i 帶到前景（可能被其他視窗搶走焦點），不點擊以避免點錯視窗。"
    }

    $r = $Element.Current.BoundingRectangle
    $x = [int]($r.X + $r.Width / 2)
    $y = [int]($r.Y + $r.Height / 2)
    [EzDentWin32.Mouse]::SetCursorPos($x, $y) | Out-Null
    Start-Sleep -Milliseconds 150
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTDOWN, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 60
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTUP, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 300
}

# Finds and selects the CImageListItemWidget for the given pano date
# (must be one of the dates Get-EzDentPanoDates already returned).
function Select-EzDentPanoByDate {
    param([Parameter(Mandatory)][System.Windows.Automation.AutomationElement]$Win, [Parameter(Mandatory)][datetime]$Date)
    $panel = Find-ByIdSuffix $Win "wdtImageThumbnail"
    if (-not $panel) { throw "找不到圖片縮圖面板。" }
    $groups = Find-ByIdSuffix $panel "CImageListItemWidget" -All
    foreach ($g in $groups) {
        $label = Find-ByIdSuffix $g "lblCategory"
        if ($label -and $label.Current.Name -eq $Date.ToString('yyyy/MM/dd')) {
            # CImageListItemWidget's own BoundingRectangle is unreliable
            # (observed far wider than the visible thumbnail, clicking its
            # center can land outside the window entirely). The actual
            # clickable thumbnail is its child "VTFrameWidget" -- which,
            # unlike every other element here, is identified by .Name,
            # not .AutomationId (AutomationId is empty on it).
            $frameAll = $g.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
            $frame = $frameAll | Where-Object { $_.Current.Name -eq "VTFrameWidget" } | Select-Object -First 1
            if (-not $frame) { throw "找到日期群組但找不到可點擊的縮圖(VTFrameWidget)。" }
            Invoke-EzDentRealClick -Win $Win -Element $frame
            return $true
        }
    }
    return $false
}

# Clicks the main toolbar's "匯出" button (NOT the thumbnail's right-click
# context menu -- the user pointed out the toolbar button is simpler and
# it turns out far more reliable: no mouse movement needed at all, so it
# can't land on the wrong window, unlike a simulated right-click, which
# was observed once to land on Cooper's front-desk app instead of
# EzDent-i because that app kept stealing OS foreground focus).
# The matching date group's thumbnail must already be selected (searching
# a patient with exactly one pano auto-selects it; with several, select
# the right CImageListItemWidget first -- not yet built, see TODO below).
# Opens the Export dialog; InvokePattern.Invoke() blocks until the dialog
# closes, so call this from a background job/runspace if the caller needs
# to keep driving UI while it's open.
function Invoke-EzDentExportButton {
    param([System.Windows.Automation.AutomationElement]$Win)
    $all = $Win.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
    $btn = $all | Where-Object { $_.Current.Name -eq "匯出" -and $_.Current.ControlType.ProgrammaticName -eq "ControlType.Button" } | Select-Object -First 1
    if (-not $btn) { throw "找不到工具列的「匯出」按鈕。" }
    $btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
}

# Same toolbar button, but via a real click instead of UIA Invoke().
# Invoke() BLOCKS the calling thread until the Export dialog closes (the
# whole modal round-trip), which makes single-threaded orchestration
# impossible without a second thread -- and a background PowerShell
# runspace/job calling it was unreliable in practice (observed opening
# the dialog but leaving the caller out of sync with it, likely an
# STA/MTA apartment issue for UI Automation across threads/processes). A
# raw click has none of that: mouse_event returns immediately regardless
# of what it triggers, so the whole Export-EzDentPano flow runs on one
# thread, straight through. This is what Export-EzDentPano actually uses.
function Click-EzDentExportButton {
    param([System.Windows.Automation.AutomationElement]$Win)
    $all = $Win.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
    $btn = $all | Where-Object { $_.Current.Name -eq "匯出" -and $_.Current.ControlType.ProgrammaticName -eq "ControlType.Button" } | Select-Object -First 1
    if (-not $btn) { throw "找不到工具列的「匯出」按鈕。" }
    Invoke-EzDentRealClick -Win $Win -Element $btn
}

# The Export dialog itself (格式/匯出/取消) is a Qt-rendered child that,
# unlike the rest of the app, exposes NO descendants to UI Automation at
# all (confirmed 2026-11-26: the dialog's own Window element is visible
# -- IsEnabled=True -- but FindAll(Descendants) on it returns zero
# children; the whole app window also drops to IsEnabled=False and a
# single-element tree while it's open). So this part genuinely cannot be
# driven via UIA and uses real clicks at positions computed as a
# proportion of the dialog's own BoundingRectangle (physical pixels, same
# space as SetCursorPos) -- calibrated interactively against patient
# <病歷號> and confirmed working end-to-end, including a real
# successful export ("成功匯出檔案").
#
# The folder-picker that appears after is a separate, standard Windows
# Explorer-style dialog (unrelated to EzDent-i) -- NOT yet automated here;
# Select-EzDentExportFolder below is written but UNTESTED (the live test
# used the "桌面" sidebar shortcut by hand instead, since typing a path
# directly into that field is blocked for computer-use specifically, not
# for a standalone script -- the modern Explorer folder picker is usually
# a UIA-accessible Edit control, which is what this tries first).

# Proportional click positions within the Export dialog's own
# BoundingRectangle, calibrated interactively 2026-11-26.
$script:EzDentExportDialogPoints = @{
    FormatDropdown = @{ X = 0.268; Y = 0.715 }   # opens the 檔案格式 combobox
    FormatJpgOption = @{ X = 0.083; Y = 0.827 }  # "JPG" in the opened list (relative to dialog, not the list itself -- works because the list renders directly under the dropdown at a fixed offset)
    ExportButton = @{ X = 0.388; Y = 0.937 }     # dialog's own 匯出 button -> opens the folder picker
}

function Get-EzDentExportDialogElement {
    param([System.Windows.Automation.AutomationElement]$Win)
    return $Win.FindFirst([System.Windows.Automation.TreeScope]::Descendants,
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, "匯出")))
}

# After a real export (not just opening the dialog), a small success
# message box appears and MUST be dismissed -- otherwise it's still open
# (modal) the next time any function here tries to touch the main
# window, and everything fails with confusing "can't find X" errors
# (confirmed 2026-11-26: a second Export-EzDentPano call failed at the
# search box because the previous call's success dialog was still
# sitting there).
#
# THE ACTUAL ROOT CAUSE of this function's long-standing in-flow
# unreliability (found 2026-11-27, after a very long chase through
# several wrong theories -- Cooper's front-desk app stealing focus,
# Windows' foreground-lock-timeout, a shared-Add-Type class collision,
# raw Win32 EnumChildWindows): the "成功" box is NOT nested inside the
# main window at all -- it is a completely separate TOP-LEVEL window,
# a sibling of the main "EzDent-i" window, both owned by the same
# process (confirmed directly via FindAll(Children, ProcessIdProperty):
# exactly 2 top-level windows, "成功" and "EzDent-i", neither a
# descendant of the other). Every earlier version either searched for
# it from the wrong starting point (Connect-EzDentWindow's
# FindFirst(Children, pid) can return EITHER of the two same-process
# top-level windows depending on enumeration order -- confirmed
# directly, it returned the "成功" window itself in one test -- so a
# caller that assumed it always got the main window and then searched
# ITS descendants for the "確定" button would only succeed by chance,
# whenever that one FindFirst call happened to resolve to the dialog
# instead) or used raw Win32 EnumChildWindows on the dialog's real
# HWND, which reliably finds ZERO child windows (confirmed directly) --
# Qt does not create native child HWNDs for buttons inside a dialog
# like this, it paints them as part of its own widget tree, which is
# why UIA (via Qt's own accessibility bridge) can see the button fine
# while plain Win32 child enumeration never will.
#
# The fix: never reuse an ambiguous single-match $win. Enumerate ALL
# top-level windows for the EzDent-i process, find the one actually
# named "成功", and search for the button within THAT element's own
# descendants -- then dismiss it with the same proven real-click
# mechanism (Invoke-EzDentRealClick) used everywhere else in this file,
# using the dialog's own window handle for the foreground guard.
function Confirm-EzDentExportSuccessDialog {
    param([int]$TimeoutSeconds = 8)

    $proc = Get-Process -Name VTE232 -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) { return $false }
    $pidCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $proc.Id)
    $btnCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $dlg = $null
    while (-not $dlg -and (Get-Date) -lt $deadline) {
        $topWindows = [System.Windows.Automation.AutomationElement]::RootElement.FindAll([System.Windows.Automation.TreeScope]::Children, $pidCond)
        foreach ($w in $topWindows) {
            if ($w.Current.Name -eq '成功') { $dlg = $w; break }
        }
        if (-not $dlg) { Start-Sleep -Milliseconds 300 }
    }
    if (-not $dlg) { return $false }

    $okBtn = $dlg.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $btnCond)
    if (-not $okBtn) { return $false }

    Invoke-EzDentRealClick -Win $dlg -Element $okBtn
    return $true
}

# Re-asserts/verifies EzDent-i (any of its windows, via process-id match
# -- see Test-EzDentHasForeground) has foreground before every click.
# This matters even more here than for Invoke-EzDentRealClick, since a
# whole multi-step dialog sequence runs unattended with no screenshot
# checked in between.
function Invoke-EzDentDialogClick {
    param([System.Windows.Automation.AutomationElement]$DialogEl, [double]$RelX, [double]$RelY, [System.Windows.Automation.AutomationElement]$Win)
    if ($Win) {
        [EzDentWin32.Mouse]::SetForegroundWindow($Win.Current.NativeWindowHandle) | Out-Null
        Start-Sleep -Milliseconds 250
        if (-not (Test-EzDentHasForeground -Win $Win)) {
            throw "無法將 EzDent-i 帶到前景（可能被其他視窗搶走焦點），不點擊以避免點錯視窗。"
        }
    }
    $r = $DialogEl.Current.BoundingRectangle
    $x = [int]($r.X + $RelX * $r.Width)
    $y = [int]($r.Y + $RelY * $r.Height)
    [EzDentWin32.Mouse]::SetCursorPos($x, $y) | Out-Null
    Start-Sleep -Milliseconds 150
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTDOWN, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 60
    [EzDentWin32.Mouse]::mouse_event([EzDentWin32.Mouse]::MOUSEEVENTF_LEFTUP, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 300
}

# Sets the Export dialog's format to JPG. Call AFTER Invoke-EzDentExportButton
# has opened the dialog -- so call this from a second thread/runspace, since
# Invoke-EzDentExportButton's Invoke() blocks until the dialog closes.
function Set-EzDentExportFormatJpg {
    param([System.Windows.Automation.AutomationElement]$Win)
    $dlg = Get-EzDentExportDialogElement -Win $Win
    if (-not $dlg) { throw "找不到匯出對話框（還沒開啟，或已經關閉）。" }
    $pt = $script:EzDentExportDialogPoints.FormatDropdown
    Invoke-EzDentDialogClick -DialogEl $dlg -RelX $pt.X -RelY $pt.Y -Win $Win
    $pt2 = $script:EzDentExportDialogPoints.FormatJpgOption
    Invoke-EzDentDialogClick -DialogEl $dlg -RelX $pt2.X -RelY $pt2.Y -Win $Win
}

# Clicks the Export dialog's own 匯出 button, which opens the native
# folder-picker. This click itself does not block (unlike the toolbar
# button's Invoke()) since it is a raw mouse click, not UIA Invoke.
function Confirm-EzDentExportDialog {
    param([System.Windows.Automation.AutomationElement]$Win)
    $dlg = Get-EzDentExportDialogElement -Win $Win
    if (-not $dlg) { throw "找不到匯出對話框。" }
    $pt = $script:EzDentExportDialogPoints.ExportButton
    Invoke-EzDentDialogClick -DialogEl $dlg -RelX $pt.X -RelY $pt.Y -Win $Win
}

# Sets the folder-picker's path field and confirms, using plain Win32
# (EnumWindows/EnumChildWindows/SendMessage) instead of UI Automation.
# UIA genuinely can't reach this dialog: it doesn't appear in
# RootElement's top-level children at all (even though it's a true
# separate #32770 window per Win32), and even FromHandle() + a
# descendants query on it hangs indefinitely (confirmed 2026-11-26,
# twice) -- some COM/threading issue specific to this dialog while
# EzDent-i's own thread is blocked waiting on it. Plain Win32 has none of
# that trouble and finds the real "Edit" and "Button" child controls
# directly. Confirmed working end-to-end 2026-11-26 (real file landed in
# the target folder).
function Select-EzDentExportFolder {
    param([Parameter(Mandatory)][string]$FolderPath, [int]$TimeoutSeconds = 5)

    if (-not ('EzDentWin32.ChildCtl' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
namespace EzDentWin32 {
    public static class ChildCtl {
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        public delegate bool EnumChildProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr hWndParent, EnumChildProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, string lParam);
        [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        public const uint WM_SETTEXT = 0x000C;
        public const uint BM_CLICK = 0x00F5;
    }
}
'@
    }

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $dlgHwnd = [IntPtr]::Zero
    while ($dlgHwnd -eq [IntPtr]::Zero -and (Get-Date) -lt $deadline) {
        $cb = {
            param($h, $l)
            if ([EzDentWin32.ChildCtl]::IsWindowVisible($h)) {
                $sb = New-Object System.Text.StringBuilder 256
                [EzDentWin32.ChildCtl]::GetWindowText($h, $sb, 256) | Out-Null
                $cls = New-Object System.Text.StringBuilder 256
                [EzDentWin32.ChildCtl]::GetClassName($h, $cls, 256) | Out-Null
                if ($sb.ToString() -eq '匯出' -and $cls.ToString() -eq '#32770') { $script:_ezFoundDlg = $h }
            }
            return $true
        }
        $script:_ezFoundDlg = [IntPtr]::Zero
        [EzDentWin32.ChildCtl]::EnumWindows($cb, [IntPtr]::Zero) | Out-Null
        $dlgHwnd = $script:_ezFoundDlg
        if ($dlgHwnd -eq [IntPtr]::Zero) { Start-Sleep -Milliseconds 300 }
    }
    if ($dlgHwnd -eq [IntPtr]::Zero) { throw "找不到資料夾選取對話框（逾時）。" }

    $script:_ezEditHwnd = [IntPtr]::Zero
    $script:_ezBtnHwnd = [IntPtr]::Zero
    $childCb = {
        param($h, $l)
        $cls = New-Object System.Text.StringBuilder 256
        [EzDentWin32.ChildCtl]::GetClassName($h, $cls, 256) | Out-Null
        if ($cls.ToString() -eq 'Edit' -and $script:_ezEditHwnd -eq [IntPtr]::Zero) { $script:_ezEditHwnd = $h }
        if ($cls.ToString() -eq 'Button') {
            $sb = New-Object System.Text.StringBuilder 256
            [EzDentWin32.ChildCtl]::GetWindowText($h, $sb, 256) | Out-Null
            if ($sb.ToString() -eq '選擇資料夾') { $script:_ezBtnHwnd = $h }
        }
        return $true
    }
    [EzDentWin32.ChildCtl]::EnumChildWindows($dlgHwnd, $childCb, [IntPtr]::Zero) | Out-Null
    if ($script:_ezEditHwnd -eq [IntPtr]::Zero) { throw "找不到資料夾路徑輸入欄位。" }
    if ($script:_ezBtnHwnd -eq [IntPtr]::Zero) { throw "找不到「選擇資料夾」按鈕。" }

    [EzDentWin32.ChildCtl]::SendMessage($script:_ezEditHwnd, [EzDentWin32.ChildCtl]::WM_SETTEXT, [IntPtr]::Zero, $FolderPath) | Out-Null
    Start-Sleep -Milliseconds 200
    [EzDentWin32.ChildCtl]::SendMessage($script:_ezBtnHwnd, [EzDentWin32.ChildCtl]::BM_CLICK, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
}

# Full pipeline, confirmed working end-to-end, 100% standalone (no
# computer-use/agent assistance anywhere), 2026-11-26: produced a real
# file in the target folder from patient <病歷號>'s 2026/11/23
# panoramic. Fully synchronous, single-threaded -- every step here is a
# raw click (Click-EzDentExportButton, not the blocking UIA-Invoke
# version), so there is no dialog-opens-on-another-thread problem to
# coordinate at all. (An earlier version tried driving the toolbar
# button's blocking InvokePattern.Invoke() from a background runspace
# while this thread handled the dialog; that was unreliable in practice
# -- the dialog would open but the two threads would get out of sync --
# so it was replaced with this simpler, fully sequential version.)
function Export-EzDentPano {
    param(
        [Parameter(Mandatory)][string]$PatientId,
        [Parameter(Mandatory)][datetime]$Date,
        [Parameter(Mandatory)][string]$OutDir,
        [int]$TimeoutSeconds = 15
    )

    if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir -Force | Out-Null }
    $before = Get-ChildItem $OutDir -File -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name

    # Defensive cleanup: dismiss any lingering success dialog from a
    # previous call before doing anything else (short timeout since
    # there's usually nothing there -- this just needs to not block).
    Confirm-EzDentExportSuccessDialog -TimeoutSeconds 1 | Out-Null

    $win = Connect-EzDentWindow
    Switch-EzDentToPatientTab -Win $win
    if (-not (Search-EzDentPatient -Win $win -PatientId $PatientId)) {
        throw "EzDent-i 找不到病患 $PatientId。"
    }
    Start-Sleep -Milliseconds 800
    if (-not (Select-EzDentPanoByDate -Win $win -Date $Date)) {
        throw "病患 $PatientId 在 $($Date.ToString('yyyy/MM/dd')) 沒有環口片。"
    }

    Click-EzDentExportButton -Win $win
    Start-Sleep -Milliseconds 700
    Set-EzDentExportFormatJpg -Win $win
    Confirm-EzDentExportDialog -Win $win
    Select-EzDentExportFolder -FolderPath $OutDir -TimeoutSeconds $TimeoutSeconds

    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    $newFile = $null
    while (-not $newFile -and (Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 300
        $after = Get-ChildItem $OutDir -File -ErrorAction SilentlyContinue
        $newFile = $after | Where-Object { $_.Name -notin $before } | Select-Object -First 1
    }
    if (-not $newFile) { throw "匯出流程跑完了，但在 $OutDir 找不到新檔案，請用螢幕截圖確認目前狀態。" }
    Confirm-EzDentExportSuccessDialog | Out-Null
    return $newFile.FullName
}

# Wraps Export-EzDentPano with retries. Two real, confirmed-and-fixed
# causes of failure were found and resolved earlier in the main
# functions above (檢視器-tab divergence; comparing against the main
# window's exact HWND instead of checking process ownership, which broke
# every dialog step) -- Cooper's front-desk app and Windows'
# foreground-lock-timeout were both investigated and ruled out as
# causes. This retry wrapper remains as a cheap safety net for whatever
# residual transient flakiness is left (a genuinely slow render, a
# dropped click), not as the primary reliability mechanism.
function Export-EzDentPanoWithRetry {
    param(
        [Parameter(Mandatory)][string]$PatientId,
        [Parameter(Mandatory)][datetime]$Date,
        [Parameter(Mandatory)][string]$OutDir,
        [int]$MaxAttempts = 3
    )
    $lastError = $null
    for ($i = 1; $i -le $MaxAttempts; $i++) {
        try {
            return Export-EzDentPano -PatientId $PatientId -Date $Date -OutDir $OutDir
        } catch {
            $lastError = $_
            Write-Host "匯出第 $i 次嘗試失敗：$_" -ForegroundColor Yellow
            Start-Sleep -Seconds 2
        }
    }
    throw "匯出重試 $MaxAttempts 次仍失敗。最後錯誤：$lastError"
}
