@echo off
rem One command on Windows 11: installs what is needed the first time, then opens the tool.
rem Needs Node.js (LTS) from https://nodejs.org
setlocal
cd /d "%~dp0"
where node >nul 2>&1
if errorlevel 1 (
  echo Node.js is not installed. Install the LTS version from https://nodejs.org and run this again.
  pause
  exit /b 1
)
if not exist node_modules\electron (
  echo First run: installing the tool. This takes a minute...
  call npm install --no-audit --no-fund
  if errorlevel 1 (
    echo Install failed. See the messages above.
    pause
    exit /b 1
  )
)
call npm start
