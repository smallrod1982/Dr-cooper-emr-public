; cooper_select_image.ahk
; Handles the standard Windows "Open" dialog that appears after Cooper's
; 選圖 button is clicked (clicking 選圖 itself is done separately, by
; screen automation that can SEE the grid and select the right patient row
; first -- this script only takes over once that dialog is open, using
; Win32 control names/classes instead of screen coordinates, which is far
; more reliable than coordinate math across different tools/DPI settings.
;
; Usage:  AutoHotkey64.exe cooper_select_image.ahk "C:\path\to\xray1.jpg" ["C:\path\to\xray2.jpg" ...]

#Requires AutoHotkey v2.0
#SingleInstance Force

paths := A_Args
if (paths.Length = 0) {
    FileAppend("ERROR no file paths given`n", A_ScriptDir "\cooper_import_log.txt")
    ExitApp(1)
}

if !WinWait("ahk_class #32770", , 8) {
    FileAppend("ERROR open-file dialog never appeared`n", A_ScriptDir "\cooper_import_log.txt")
    ExitApp(2)
}

dlgTitle := "ahk_class #32770"
WinActivate(dlgTitle)
WinWaitActive(dlgTitle, , 3)

quoted := ""
for p in paths {
    quoted .= '"' p '" '
}
quoted := Trim(quoted)

try {
    ControlSetText(quoted, "Edit1", dlgTitle)
} catch as e1 {
    try {
        ControlFocus("Edit1", dlgTitle)
        Send("^a")
        SendText(quoted)
    } catch as e2 {
        FileAppend("ERROR could not set filename field: " e1.Message " / " e2.Message "`n", A_ScriptDir "\cooper_import_log.txt")
        ExitApp(3)
    }
}

FileAppend("OK filename field set to: " quoted "`n", A_ScriptDir "\cooper_import_log.txt")
ExitApp(0)
