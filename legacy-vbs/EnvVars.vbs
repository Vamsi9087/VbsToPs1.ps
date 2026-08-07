Set shell = CreateObject("WScript.Shell")
WScript.Echo shell.ExpandEnvironmentStrings("%TEMP%")
WScript.Echo shell.ExpandEnvironmentStrings("%PATH%")
