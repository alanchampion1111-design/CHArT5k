@echo off
:: Start Node (with log) on the LHS (60%), with specific Tunnel on the RHS (40%)
wt.exe --maximized ^
  cmd.exe /k "C:\CHArT5k-Puppet\Start_Node.bat" ; ^
  split-pane -v -s 0.4 cmd.exe /k "C:\CHArT5k-Puppet\Start_Tunnel.bat"

:: Give the maximized container 4 seconds to register its window handle
timeout /t 4 /nobreak >nul

:: Ensure Desktop 2 exists, then teleport the Windows Terminals to Desktop 2 (index 1)
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "^
  Import-Module VirtualDesktop;  ^
  while ((Get-DesktopCount) -lt 2) { ^
    New-Desktop | Out-Null  ^
  }; ^
  $d2 = Get-Desktop 1; ^
  Get-Process -Name 'WindowsTerminal' -ErrorAction SilentlyContinue | ^
    Where-Object { $_.MainWindowHandle -ne 0 } |  ^
    ForEach-Object {  ^
      Move-Window -Hwnd $_.MainWindowHandle -Desktop $d2 ^
    }  ^
"

echo Dashboard deployed to Desktop 2!

timeout /t 4
