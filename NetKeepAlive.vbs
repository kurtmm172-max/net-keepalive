' Silent launcher: campus network keep-alive (NetKeepAlive), no console window
' Portable version: resolves the script path from this user's LOCALAPPDATA
Set sh = CreateObject("WScript.Shell")
p = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\NetKeepAlive\NetKeepAlive.ps1"
sh.Run "powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File """ & p & """", 0, False
