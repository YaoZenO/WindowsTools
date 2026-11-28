' Launcher for the local full-text search tool.
' Picks the first available pythonw.exe: local .venv, then Python 3.8 per-user
' install locations (Windows 7), then PATH. No console window appears.
Option Explicit

Dim fso, sh, baseDir, engine, candidates, i, pyw
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
engine = fso.BuildPath(baseDir, "ftsearch.py")

If Not fso.FileExists(engine) Then
    MsgBox "Engine script is missing:" & vbCrLf & engine, 16, "File Search"
    WScript.Quit 1
End If

candidates = Array( _
    fso.BuildPath(baseDir, ".venv\Scripts\pythonw.exe"), _
    sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python38\pythonw.exe"), _
    sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python38-32\pythonw.exe"), _
    "C:\Python38\pythonw.exe", _
    "C:\Python38-32\pythonw.exe", _
    "C:\Program Files\Python38\pythonw.exe", _
    "C:\Program Files (x86)\Python38-32\pythonw.exe", _
    sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python39\pythonw.exe") )

pyw = ""
For i = 0 To UBound(candidates)
    If fso.FileExists(candidates(i)) Then
        pyw = candidates(i)
        Exit For
    End If
Next

sh.CurrentDirectory = baseDir

If pyw = "" Then
    On Error Resume Next
    sh.Run "pythonw.exe """ & engine & """", 0, False
    If Err.Number <> 0 Then
        MsgBox "Python 3.8 was not found." & vbCrLf & vbCrLf & _
               "Install Python 3.8.10 (the last version supporting Windows 7)," & vbCrLf & _
               "then run this launcher again.", 16, "File Search"
    End If
    WScript.Quit 0
End If

sh.Run """" & pyw & """ """ & engine & """", 0, False
