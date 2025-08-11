@echo off
echo ========================================
echo      SETUP SCRIPT R2 IMAGE MANAGER
echo ========================================
echo.

echo [1/4] Checking Python installation...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ERROR: Python is not installed or not in PATH
    echo Please install Python from https://python.org
    pause
    exit /b 1
)
echo Python found!

echo.
echo [2/4] Checking AWS CLI installation...
aws --version >nul 2>&1
if %errorlevel% neq 0 (
    echo ERROR: AWS CLI is not installed
    echo Please install AWS CLI from https://aws.amazon.com/cli/
    pause
    exit /b 1
)
echo AWS CLI found!

echo.
echo [3/4] Installing Python dependencies...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo ERROR: Failed to install dependencies
    pause
    exit /b 1
)
echo Dependencies installed successfully!

echo.
echo [4/4] Setup completed!
echo.
echo NEXT STEPS:
echo 1. Configure AWS CLI profile: aws configure --profile r2
echo 2. Put your Excel file in this folder or update config.py
echo 3. Run: python main.py
echo.
pause
