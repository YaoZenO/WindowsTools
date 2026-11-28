' Light / dark switch. Double-click to flip the Windows theme; no console window.
' The logic lives in ThemeSwitch.ps1 next to this file, so the folder can be moved
' anywhere. Messages are ASCII on purpose: Windows Script Host reads .vbs as ANSI,
' so non-ASCII text here would show up garbled.
Option Explicit

Dim fso, sh, base, engine, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

base = fso.GetParentFolderName(WScript.ScriptFullName)
engine = fso.BuildPath(base, "ThemeSwitch.ps1")

If Not fso.FileExists(engine) Then
    MsgBox "Cannot find the switch script:" & vbCrLf & engine & vbCrLf & vbCrLf & _
           "Keep ThemeSwitch.ps1 in the same folder as this file.", 16, "Theme Switcher"
    WScript.Quit 1
End If

cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & engine & """"
sh.Run cmd, 0, False
