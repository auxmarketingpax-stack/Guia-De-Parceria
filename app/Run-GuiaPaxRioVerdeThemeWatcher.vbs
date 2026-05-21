Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appFolder = fso.GetParentFolderName(WScript.ScriptFullName)
command = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & appFolder & "\Sync-GuiaPaxRioVerdeTheme.ps1"" -Watch"
shell.Run command, 0, False
