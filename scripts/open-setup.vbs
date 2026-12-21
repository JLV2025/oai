' Open the setup wizard after the local service has started
Option Explicit
Dim shell
Set shell = CreateObject("WScript.Shell")
WScript.Sleep 2500
shell.Run "https://localhost:3000/setup.html", 1, False
