@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   GOOGLE MAPS ISLETME AVI baslatiliyor...
echo   Durdurmak istersen bu pencerede Ctrl+C yap veya kapat.
echo   Tekrar calistirinca kaldigi yerden devam eder.
echo ============================================================
echo.
python scraper.py
echo.
echo Bitti. Sonuclar: musteriler.csv (Excel'de ac)
pause
