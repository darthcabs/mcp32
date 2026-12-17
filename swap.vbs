' Restart mcp32 after an upgrade: wait for the old one to exit, then start the EXE given.
' (The EXE itself is replaced from the Linux side, because other VMs may hold it open.)
' Usage: wscript swap.vbs <exe>
Set sh = CreateObject("WScript.Shell")
WScript.Sleep 2500
sh.Run """" & WScript.Arguments(0) & """", 1, False
