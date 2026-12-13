@echo off
:: Auto-elevate to Administrator on normal left/double-click
net session >nul 2>&1 || (powershell -NoProfile -Command "Start-Process '%~f0' -Verb RunAs" & exit /b)
set GH_HOST=githubusercontent.com
set GH_USER=alanchampion1111-design
set GH_REPO=CHArT5k
set GH_BRANCH=main
set GH_FOLDER=Puppet
set GH_SCRIPT=Install-Star.ps1
set EXEC_URL=https://%GH_HOST%/%GH_USER%/%GH_REPO%/%GH_BRANCH%/%GH_FOLDER%/%GH_SCRIPT%
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm '%EXEC_URL%' | iex"
pause
