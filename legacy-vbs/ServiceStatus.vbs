Set wmi=GetObject("winmgmts:\\.\root\cimv2")
For Each s In wmi.ExecQuery("Select * from Win32_Service Where Name='Spooler'")
 WScript.Echo s.Name & " : " & s.State
Next
