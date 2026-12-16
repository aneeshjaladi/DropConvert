Set sh = CreateObject("WScript.Shell")
sh.Run "pythonw """ & CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName) & "\dropconvert.py""", 0, False
