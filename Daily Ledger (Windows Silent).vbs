' Silent launcher for Windows 7 / 10 / 11 (starts Daily Ledger with no black console window)
Option Explicit

Dim shell, fso, appDir, cmd, pythonw
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)

pythonw = "pythonw"
If fso.FileExists(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python\Python38\pythonw.exe") Then
    pythonw = """" & shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python\Python38\pythonw.exe"""
ElseIf fso.FileExists(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python\Python38-32\pythonw.exe") Then
    pythonw = """" & shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python\Python38-32\pythonw.exe"""
ElseIf fso.FileExists("C:\Python38\pythonw.exe") Then
    pythonw = """C:\Python38\pythonw.exe"""
ElseIf fso.FileExists("C:\Python38-32\pythonw.exe") Then
    pythonw = """C:\Python38-32\pythonw.exe"""
End If

cmd = pythonw & " """ & appDir & "\ledger_desktop.py"" --port 8787"
shell.CurrentDirectory = appDir
shell.Run cmd, 0, False
