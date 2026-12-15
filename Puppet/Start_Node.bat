@echo off
title Node
cd C:\CHArT5k-Puppet
call pm2 kill >nul 2>&1
echo Starting CHArT5k-Puppet via PM2...
call npm start
call npm run logs
pause
