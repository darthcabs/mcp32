@echo off
rem Sets up mcp32 on a Windows without VB6 installed (XP, 7...).
rem The VB6 runtime ships with Windows, but the Winsock control does not.
copy /y "%~dp0MSWINSCK.OCX" "%SystemRoot%\system32\MSWINSCK.OCX"
regsvr32 /s "%SystemRoot%\system32\MSWINSCK.OCX"
regedit /s "%~dp0autostart.reg"
regedit /s "%~dp0intranet-zone.reg"
start "" "%~dp0mcp32.exe"
echo mcp32 instalado e iniciado.
pause
