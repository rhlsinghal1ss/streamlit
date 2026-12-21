@echo off title Initial GitHub Setup setlocal

echo ========================================== echo STREAMLIT GITHUB INITIAL SETUP echo ========================================== echo.

cd /d "%~dp0"

set /p REPO_URL="Paste your GitHub HTTPS repository URL: "

if "%REPO_URL%"=="" ( echo ERROR: Repository URL is required. goto failed )

git --version >nul 2>&1 if errorlevel 1 ( echo ERROR: Git is not installed. goto failed )

if not exist ".git" ( git init if errorlevel 1 goto failed )

git remote get-url origin >nul 2>&1 if errorlevel 1 ( git remote add origin "%REPO_URL%" if errorlevel 1 goto failed ) else ( echo Existing Git remote found. )

echo. echo Fetching GitHub repository... git fetch origin if errorlevel 1 goto failed

echo. echo Setting up main branch... git branch -M main if errorlevel 1 goto failed

echo. echo Connecting local files to GitHub history... git reset --mixed origin/main if errorlevel 1 goto failed

echo. echo ========================================== echo SETUP COMPLETED SUCCESSFULLY echo ========================================== echo. echo Your local application is now connected. echo Run update_github.bat for future updates. echo. goto finish

:failed echo. echo SETUP FAILED. Please check the errors above. echo.

:finish pause endlocal