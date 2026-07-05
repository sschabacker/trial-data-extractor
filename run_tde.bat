@echo off
cd /d "%~dp0"
title Trial Data Extractor
echo ============================================
echo   Trial Data Extractor  (local, no build)
echo ============================================
echo.
echo A browser tab will open at http://localhost:5000
echo Keep THIS window open while you work.
echo Close it (or press Ctrl+C) to stop the app.
echo.
where py >nul 2>nul && (py app.py) || (python app.py)
echo.
echo App stopped.
pause
