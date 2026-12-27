@echo off
rem Abre la pagina en esta computadora. Cierre esta ventana para detenerla.
cd /d "%~dp0"
start "" /b cmd /c "ping -n 3 127.0.0.1 >nul & start http://localhost:8000"
python -m http.server 8000 --bind 127.0.0.1
if errorlevel 1 pause
