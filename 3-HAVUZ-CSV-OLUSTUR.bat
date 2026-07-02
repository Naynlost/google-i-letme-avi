@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo   HAVUZ CSV hazirlaniyor...
echo   musteriler.xlsx + yedekler birlestirilip kopyalar ayiklanir.
echo ============================================================
echo.
python havuz_hazirla.py
echo.
echo ============================================================
echo   BITTI. Simdi HAVUZ_AKTAR.csv dosyasi guncellendi.
echo   Google Sheet: Dosya - Ice aktar - HAVUZ_AKTAR.csv sec -
echo   "Geçerli sayfayi degistir" (HAM sekmesindeyken) - Ice aktar.
echo ============================================================
pause
