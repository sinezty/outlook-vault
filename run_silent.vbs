Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
exePath = baseDir & "\OutlookVaultSync.exe"
If fso.FileExists(exePath) Then
    shell.CurrentDirectory = baseDir
    shell.Run """" & exePath & """ --silent", 0, False
Else
    shell.CurrentDirectory = baseDir
    shell.Run "pythonw.exe """ & baseDir & "\dev\sync_app.py"" --silent", 0, False
End If
