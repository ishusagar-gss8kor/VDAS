@echo off
cd /d "%~dp0"
py -3 DCM_DFC_Analyzer.py
if errorlevel 1 echo.
pause
