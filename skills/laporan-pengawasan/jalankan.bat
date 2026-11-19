@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Laporan Pengawasan

rem ====== PENGATURAN (boleh diubah) =========================================
set "PROYEK=G:\My Drive\LAPORAN PENGAWASAN"
rem AI lokal untuk narasi PPT: ollama / lmstudio / tanpa
set "AI=ollama"
set "MODEL=qwen3:4b-instruct"
rem ==========================================================================

set "SKILL=%~dp0"
set "PY=python"
where python >nul 2>nul || set "PY=py"

:menu
cls
echo ============================================================
echo   LAPORAN PENGAWASAN
echo   Proyek : %PROYEK%
echo   AI     : %AI% %MODEL%
echo ============================================================
echo   1. Laporan lengkap (Excel + Word + PDF gabungan)
echo   2. Presentasi MINGGUAN (PowerPoint)
echo   3. Presentasi BULANAN  (PowerPoint)
echo   4. Lihat minggu / bulan yang tersedia
echo   5. Ganti folder proyek
echo   6. Cek AI lokal
echo   7. Pasang / perbarui library Python
echo   0. Keluar
echo ------------------------------------------------------------
set "PIL="
set /p "PIL=Pilih nomor: "
if "%PIL%"=="1" goto lengkap
if "%PIL%"=="2" goto mingguan
if "%PIL%"=="3" goto bulanan
if "%PIL%"=="4" goto daftar
if "%PIL%"=="5" goto ganti
if "%PIL%"=="6" goto cekai
if "%PIL%"=="7" goto pasang
if "%PIL%"=="0" exit /b 0
goto menu

:lengkap
echo Tutup dulu file Excel/Word hasil sebelumnya yang masih terbuka.
"%PY%" "%SKILL%scripts\buat_laporan.py" "%PROYEK%"
goto selesai

:mingguan
call :tanyapaket
set "N="
set /p "N=Minggu ke- (angka, atau ketik terakhir): "
if "%N%"=="" set "N=terakhir"
"%PY%" "%SKILL%scripts\buat_ppt.py" "%PROYEK%" --mingguan %N% %ARGPAKET% --ai %AI% --model %MODEL%
goto selesai

:bulanan
call :tanyapaket
set "N="
set /p "N=Bulan ke- (angka, atau ketik terakhir): "
if "%N%"=="" set "N=terakhir"
"%PY%" "%SKILL%scripts\buat_ppt.py" "%PROYEK%" --bulanan %N% %ARGPAKET% --ai %AI% --model %MODEL%
goto selesai

:daftar
"%PY%" "%SKILL%scripts\buat_ppt.py" "%PROYEK%" --daftar
goto selesai

:ganti
set /p "PROYEK=Folder proyek baru (boleh drag folder ke sini): "
set "PROYEK=%PROYEK:"=%"
goto menu

:cekai
"%PY%" "%SKILL%scripts\ai_lokal.py" %AI% %MODEL%
goto selesai

:pasang
"%PY%" -m pip install --user -r "%SKILL%requirements.txt"
goto selesai

:tanyapaket
set "ARGPAKET="
set "PK="
set /p "PK=Nama paket (kosongkan = semua paket): "
if not "%PK%"=="" set ARGPAKET=--paket "%PK%"
exit /b 0

:selesai
echo.
echo Hasil ada di: %PROYEK%\LAPORAN PENGAWASAN
pause
goto menu
