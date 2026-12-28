Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
bridgeScript = fso.BuildPath(scriptDir, "teams256-bridge.mjs")
shell.Run "node.exe """ & bridgeScript & """", 0, False
