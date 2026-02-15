@echo off
TITLE Excel Add-in Python Server
COLOR 0A

:: Check if certificates exist
if not exist cert.pem (
    echo [!] SSL certs missing. Running Python generator...
    python generate_certs.py
)

if not exist cert.pem (
    echo [ERROR] Failed to generate certificates. 
    echo Did you run 'pip install cryptography'?
    pause
    exit
)

echo ============================================
echo   LAUNCHING EXCEL TO WEB PYTHON SERVER
echo ============================================
echo.
echo [1/1] Starting server at https://localhost:3000...
echo.
echo [HINT] Open https://localhost:3000 in your browser and 'Accept Risk'.
echo.

python server.py
pause