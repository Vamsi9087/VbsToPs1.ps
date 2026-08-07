Set wmi=GetObject("winmgmts:\\.\root\cimv2")
For Each p In wmi.ExecQuery("Select * from Win32_Process Where Name='notepad.exe'")
 p.Terminate()
Next
