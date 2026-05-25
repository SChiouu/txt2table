Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)
pythonw = "D:\Projects\.venv\Scripts\pythonw.exe"
script = appDir & "\txt2excel_gui.py"

If fso.FileExists(pythonw) Then
  shell.Run """" & pythonw & """ """ & script & """", 0, False
Else
  shell.Run "pyw """ & script & """", 0, False
End If
