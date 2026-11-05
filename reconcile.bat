@echo off
cd /d "%~dp0"
where py >nul 2>nul && (py reconcile.py) || (python reconcile.py)
echo.
pause
