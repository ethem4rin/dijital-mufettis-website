@echo off
REM ============================================================
REM  Dijital Mufettis - Web surumunu yerelde baslatir.
REM  Cift tiklayin; tarayicida http://127.0.0.1:8000 acilir.
REM ============================================================
cd /d "%~dp0"
echo Dijital Mufettis Web baslatiliyor...
start "" http://127.0.0.1:8000
".venv\Scripts\python.exe" -m uvicorn main:app --host 127.0.0.1 --port 8000 --app-dir backend
pause
