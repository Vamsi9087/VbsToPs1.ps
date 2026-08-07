Set net=CreateObject("WScript.Network")
net.MapNetworkDrive "Z:","\\SERVER\Share"
WScript.Echo "Drive mapped."
