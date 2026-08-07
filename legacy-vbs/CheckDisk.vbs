Set objWMI = GetObject("winmgmts:\\.\root\cimv2")
For Each d In objWMI.ExecQuery("SELECT * FROM Win32_LogicalDisk")
  WScript.Echo d.DeviceID & " Free: " & d.FreeSpace
Next
