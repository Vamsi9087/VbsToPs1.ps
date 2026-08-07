Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists("C:\Backup") Then
    fso.CreateFolder("C:\Backup")
End If
fso.CopyFile "C:\Temp\*.txt", "C:\Backup\"
WScript.Echo "Backup completed."
