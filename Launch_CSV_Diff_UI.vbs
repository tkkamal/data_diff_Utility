Set WshShell = CreateObject("WScript.Shell")
Set Fso = CreateObject("Scripting.FileSystemObject")
batPath = Fso.BuildPath(Fso.GetParentFolderName(WScript.ScriptFullName), "Launch_CSV_Diff_UI.bat")
WshShell.Run Chr(34) & batPath & Chr(34), 1, False
