@echo off
TITLE Excel Add-in Python Server
COLOR 0A

:: Check if Python is installed
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in your PATH.
    pause
    exit
)

echo ============================================
echo   LAUNCHING EXCEL TO WEB PYTHON SERVER
echo ============================================
echo.
echo [1/2] Checking for SSL certificates...
if not exist cert.pem (
    echo [!] SSL certs missing. Generating them now...
    openssl req -newkey rsa:2048 -nodes -keyout key.pem -x509 -days 365 -out cert.pem -subj "/C=US/ST=State/L=City/O=Dev/CN=localhost"
)

echo [2/2] Starting server at https://localhost:3000...
echo.
echo [HINT] Keep this window open while using Excel!
echo [HINT] Press Ctrl+C to stop the server.
echo.

:: Run the server
python server.py

pause