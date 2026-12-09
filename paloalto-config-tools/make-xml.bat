@echo off
rem Drag and drop a console log file onto this .bat file.
rem It creates unit2-config.xml next to the log file.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0make-xml.ps1" "%~1"
echo.
pause
