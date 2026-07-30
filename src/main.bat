@echo off
cd /d "%~dp0"

python main.py

set "PYTHON_EXIT_CODE=%ERRORLEVEL%"

echo.
echo Proceso Python finalizado con codigo: %PYTHON_EXIT_CODE%
timeout /t 10 /nobreak

exit /b %PYTHON_EXIT_CODE%