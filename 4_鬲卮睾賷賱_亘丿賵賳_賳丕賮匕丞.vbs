' تشغيل برنامج ميزان الشاحنات بدون نافذة كونسول
' يعمل كبرنامج لابتوب مستقل تماماً

Set objShell = CreateObject("WScript.Shell")
strDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
Set objShell = CreateObject("WScript.Shell")
objShell.CurrentDirectory = strDir
objShell.Run "pythonw """ & strDir & "\main.py""", 0, False
