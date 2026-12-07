Option Explicit
Dim shell, fso, src, cmd, result, installDir
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
src = fso.GetParentFolderName(WScript.ScriptFullName)
installDir = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\OriginPlotAssistant\v07"
cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File " & Chr(34) & src & "\install.ps1" & Chr(34)
result = shell.Run(cmd, 1, True)
If result = 0 Then
  MsgBox "Installed. Open Origin Plot Assistant from your desktop or Start menu.", 64, "Origin Plot Assistant"
Else
  MsgBox "Installation failed. See the error in the setup window.", 16, "Origin Plot Assistant"
End If
