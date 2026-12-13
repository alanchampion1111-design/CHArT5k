@echo off
:: Auto-elevate to Administrator on normal left/double-click
net session >nul 2>&1 || (powershell -NoProfile -Command "Start-Process '%~f0' -Verb RunAs" & exit /b)
$ghUser   = "alanchampion1111-design"
$ghRepo   = "CHArT5k"
$ghBranch = "main"
$ghFolder = "Puppet"
$ghPScmd  = "Install-Star.ps1"
$execUrl  = (@("https:/", "https://githubusercontent.com", $ghUser, $ghRepo, $ghBranch, $ghFolder,$ghPScmd) -join "/")
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm ($execUrl) | iex"
pause
