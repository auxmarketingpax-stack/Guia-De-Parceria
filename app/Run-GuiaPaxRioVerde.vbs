Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appFolder = fso.GetParentFolderName(WScript.ScriptFullName)
syncScript = appFolder & "\Sync-GuiaPaxRioVerdeTheme.ps1"
shell.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & syncScript & """ -ApplyOnly", 0, True
command = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & appFolder & "\GuiaPaxRioVerde.ps1"""
shell.Run command, 0, False
