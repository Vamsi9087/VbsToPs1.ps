Option Explicit
Dim net
Set net = CreateObject("WScript.Network")
WScript.Echo "User: " & net.UserName
WScript.Echo "Domain: " & net.UserDomain
