@echo off
rem Drag and drop folders or files onto this file.
if "%~1"=="" (
  echo Drag and drop folders onto this file.
  pause
  exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0PDF•ÏŠ·.ps1" %*
pause
