' 深浅色切换 —— 双击运行，在 Windows 浅色 / 深色之间切换，不弹控制台窗口。
' 切换逻辑在同目录的 ThemeSwitch.ps1 里；脚本用相对定位，整个文件夹搬到哪都能用。
Option Explicit

Dim fso, sh, base, engine, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

base = fso.GetParentFolderName(WScript.ScriptFullName)
engine = fso.BuildPath(base, "ThemeSwitch.ps1")

If Not fso.FileExists(engine) Then
    MsgBox "找不到切换脚本：" & vbCrLf & engine & vbCrLf & vbCrLf & _
           "请确认 ThemeSwitch.ps1 与本文件在同一个文件夹。", 16, "深浅色切换"
    WScript.Quit 1
End If

cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & engine & """"
sh.Run cmd, 0, False
