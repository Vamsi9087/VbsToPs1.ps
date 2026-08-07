Set shell = CreateObject("WScript.Shell")
shell.RegWrite "HKCU\Software\Demo\Version", "1.0", "REG_SZ"
MsgBox "Registry value written."
