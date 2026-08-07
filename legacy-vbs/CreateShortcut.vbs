Set shell = CreateObject("WScript.Shell")
Set sc = shell.CreateShortcut(shell.SpecialFolders("Desktop") & "\Notepad.lnk")
sc.TargetPath = "C:\Windows\System32\notepad.exe"
sc.Save
