Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

appDir = fso.GetParentFolderName(WScript.ScriptFullName)
pythonw = fso.BuildPath(appDir, ".venv\Scripts\pythonw.exe")
mainPy = fso.BuildPath(appDir, "main.py")

If Not fso.FileExists(pythonw) Then
    MsgBox "Chua cai dat moi truong cho ung dung." & vbCrLf & "Vui long chay file 'Cai_dat_1_lan.bat' truoc nhe!", vbExclamation, "Img2Excel"
    WScript.Quit 1
End If

shell.CurrentDirectory = appDir
shell.Run """" & pythonw & """ """ & mainPy & """", 0, False
