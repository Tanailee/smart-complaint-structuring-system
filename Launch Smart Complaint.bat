@echo off
setlocal
cd /d "%~dp0"

if exist "%~dp0SmartComplaintStructuringSystem.exe" (
    start "" "%~dp0SmartComplaintStructuringSystem.exe"
    exit /b
)

if exist "%~dp0dist\SmartComplaintStructuringSystem\SmartComplaintStructuringSystem.exe" (
    start "" "%~dp0dist\SmartComplaintStructuringSystem\SmartComplaintStructuringSystem.exe"
    exit /b
)

where py >nul 2>nul
if %errorlevel%==0 (
    start "" py "%~dp0launch_smart_complaint.py"
    exit /b
)

where python >nul 2>nul
if %errorlevel%==0 (
    start "" python "%~dp0launch_smart_complaint.py"
    exit /b
)

echo Smart Complaint Structuring System could not start.
echo No packaged EXE was found, and Python is not available on this PC.
echo.
echo Ask the owner for the packaged launcher version.
pause
