@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
	".venv\Scripts\python.exe" Customer_DCM_Inspector.py
) else (
	py -3 Customer_DCM_Inspector.py
)
if errorlevel 1 echo.
pause
