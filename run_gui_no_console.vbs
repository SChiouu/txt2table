Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)
pythonw = "C:\Users\SChio\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\pythonw.exe"
script = appDir & "\txt2excel_gui.py"

If fso.FileExists(pythonw) Then
  shell.Run """" & pythonw & """ """ & script & """", 0, False
Else
  shell.Run "pyw """ & script & """", 0, False
End If
