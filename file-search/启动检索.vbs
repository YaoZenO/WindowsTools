' Launcher for the local full-text search tool.
'
' Why the tkinter probe: a Python built without Tcl/Tk starts and exits at once
' under pythonw.exe, so the window never appears and nothing is reported.
' Probing first lets the launcher fall through to an interpreter that works.
Option Explicit

Dim fso, sh, baseDir, engine, candidates, pyw, i

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
engine = fso.BuildPath(baseDir, "ftsearch.py")

If Not fso.FileExists(engine) Then
    MsgBox "Engine script is missing:" & vbCrLf & engine, 16, "File Search"
    WScript.Quit 1
End If

' Search order:
'   1. the bundled .venv (if someone made one)
'   2. Python 3.8 - the last release that installs on Windows 7
'   3. whatever else is under %LOCALAPPDATA%\Programs\Python and the uv cache
'   4. pythonw.exe on PATH
candidates = Array( _
    fso.BuildPath(baseDir, ".venv\Scripts\pythonw.exe"), _
    sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python38\pythonw.exe"), _
    sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python38-32\pythonw.exe"), _
    "C:\Python38\pythonw.exe", _
    "C:\Python38-32\pythonw.exe", _
    "C:\Program Files\Python38\pythonw.exe", _
    "C:\Program Files (x86)\Python38-32\pythonw.exe")

pyw = ""
For i = 0 To UBound(candidates)
    If fso.FileExists(candidates(i)) Then
        If HasTkinter(candidates(i)) Then
            pyw = candidates(i)
            Exit For
        End If
    End If
Next

If pyw = "" Then pyw = ScanForPyw(sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python"))
If pyw = "" Then pyw = ScanForPyw(sh.ExpandEnvironmentStrings("%APPDATA%\uv\python"))
If pyw = "" Then pyw = ScanForPyw(sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\uv\python"))
If pyw = "" Then
    If HasTkinter("pythonw.exe") Then pyw = "pythonw.exe"
End If

sh.CurrentDirectory = baseDir

If pyw = "" Then
    MsgBox "No Python with tkinter was found." & vbCrLf & vbCrLf & _
           "Looked in the bundled .venv, the usual Python 3.8 folders," & vbCrLf & _
           "%LOCALAPPDATA%\Programs\Python, the uv cache and PATH." & vbCrLf & vbCrLf & _
           "Install Python 3.8.10 from python.org (the last version that" & vbCrLf & _
           "runs on Windows 7), then start this launcher again." & vbCrLf & vbCrLf & _
           "Details: docs folder.", 16, "File Search"
    WScript.Quit 1
End If

sh.Run Quote(pyw) & " " & Quote(engine), 0, False


' ---------------------------------------------------------------- helpers
Function Quote(text)
    Quote = Chr(34) & text & Chr(34)
End Function

' Run "<pythonw> -c ""import tkinter""" hidden and wait for it.
' Exit code 0 means tkinter is importable.
Function HasTkinter(pythonwPath)
    Dim rc
    HasTkinter = False
    On Error Resume Next
    rc = sh.Run(Quote(pythonwPath) & " -c " & Quote("import tkinter"), 0, True)
    If Err.Number = 0 Then
        If rc = 0 Then HasTkinter = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

' One level deep: <root>\<any sub folder>\pythonw.exe
Function ScanForPyw(rootDir)
    Dim folder, subFolder, candidate
    ScanForPyw = ""
    If Not fso.FolderExists(rootDir) Then Exit Function
    On Error Resume Next
    Set folder = fso.GetFolder(rootDir)
    For Each subFolder In folder.SubFolders
        candidate = fso.BuildPath(subFolder.Path, "pythonw.exe")
        If fso.FileExists(candidate) Then
            If HasTkinter(candidate) Then
                ScanForPyw = candidate
                Exit Function
            End If
        End If
    Next
    On Error GoTo 0
End Function
