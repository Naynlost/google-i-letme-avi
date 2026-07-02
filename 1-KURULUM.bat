@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   KURULUM - Bu sadece BIR KERE calistirilir
echo ============================================================
echo.
echo Gerekli paketler yukleniyor...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
echo.
echo Tarayici (Chromium) indiriliyor...
python -m playwright install chromium
echo.
echo ============================================================
echo   KURULUM TAMAM! Artik 2-CALISTIR.bat ile baslatabilirsin.
echo ============================================================
pause
