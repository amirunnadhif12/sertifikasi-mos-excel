@echo off
cd /d "%~dp0"
echo Mengembalikan semua 7 file Excel ke kondisi awal (kosong/bersih)...
echo Pastikan semua file Excel sudah ditutup!
echo.
python reset_ulang.py
echo.
pause
