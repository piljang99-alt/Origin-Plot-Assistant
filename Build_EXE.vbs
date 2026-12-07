Option Explicit
Dim sh,fso,src
Set sh=CreateObject("WScript.Shell")
Set fso=CreateObject("Scripting.FileSystemObject")
src=fso.GetParentFolderName(WScript.ScriptFullName)
sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -File " & Chr(34) & src & "\build_exe.ps1" & Chr(34),1,True
