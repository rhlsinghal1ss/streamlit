@echo off
setlocal
title Billing GitHub Updater
cd /d "%%~dp0"
echo.
echo ======================================
echo       BILLING GITHUB UPDATER
echo ======================================
echo.
git --version
if errorlevel 1 goto ERROR
git rev-parse --is-inside-work-tree
if errorlevel 1 goto ERROR
echo.
echo Adding all changes...
git add -A
if errorlevel 1 goto ERROR
git diff --cached --quiet
if not errorlevel 1 goto NOCHANGES
echo.
echo Creating commit...
git commit -m "Update Billing Application"
if errorlevel 1 goto ERROR
echo.
echo Uploading to GitHub...
git push origin main
if errorlevel 1 goto ERROR
echo.
echo GITHUB UPDATE SUCCESSFUL
goto END
:NOCHANGES
echo No changes to upload.
goto END
:ERROR
echo UPDATE FAILED - Check error messages.
:END
echo.
pause
endlocal
