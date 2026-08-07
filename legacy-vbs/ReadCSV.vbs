Set fso=CreateObject("Scripting.FileSystemObject")
Set f=fso.OpenTextFile("C:\Temp\users.csv",1)
Do Until f.AtEndOfStream
 WScript.Echo f.ReadLine
Loop
f.Close
