@echo off
setlocal enabledelayedexpansion
echo ======================================================
echo   AttainmentPro - Windows Desktop Installer
echo ======================================================
echo.

set "SRC_EXE=%~dp0AttainmentPro.exe"
if not exist "%SRC_EXE%" (
    echo [ERROR] AttainmentPro.exe was not found next to this installer.
    echo Make sure AttainmentPro.exe and Install_AttainmentPro.bat are in the same folder.
    pause
    exit /b 1
)

set "INSTALL_DIR=%LocalAppData%\Programs\AttainmentPro"
set "DEST_EXE=%INSTALL_DIR%\AttainmentPro.exe"
set "START_MENU_DIR=%AppData%\Microsoft\Windows\Start Menu\Programs"

echo Installing AttainmentPro to "%INSTALL_DIR%" ...
if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"
copy /Y "%SRC_EXE%" "%DEST_EXE%" >nul
if errorlevel 1 (
    echo [ERROR] Failed to copy AttainmentPro.exe. Close AttainmentPro if it is currently running and retry.
    pause
    exit /b 1
)

echo Creating Desktop and Start Menu shortcuts...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$ws = New-Object -ComObject WScript.Shell; " ^
    "$desktop = [Environment]::GetFolderPath('Desktop'); " ^
    "foreach ($lnkPath in @((Join-Path $desktop 'AttainmentPro.lnk'), '%START_MENU_DIR%\AttainmentPro.lnk')) { " ^
    "  $sc = $ws.CreateShortcut($lnkPath); " ^
    "  $sc.TargetPath = '%DEST_EXE%'; " ^
    "  $sc.WorkingDirectory = '%INSTALL_DIR%'; " ^
    "  $sc.IconLocation = '%DEST_EXE%,0'; " ^
    "  $sc.Description = 'AttainmentPro CO-PO Attainment Automation Platform'; " ^
    "  $sc.Save() " ^
    "}"

echo.
echo [SUCCESS] AttainmentPro has been installed!
echo  - Desktop Shortcut: AttainmentPro
echo  - Start Menu: AttainmentPro
echo  - Local Data Folder: "%LocalAppData%\AttainmentPro"
echo  - Default Sign-In: admin / admin123 (or click Sign Up)
echo.
set /p LAUNCH_NOW=Launch AttainmentPro now? (Y/N): 
if /I "%LAUNCH_NOW%"=="Y" start "" "%DEST_EXE%"
endlocal
