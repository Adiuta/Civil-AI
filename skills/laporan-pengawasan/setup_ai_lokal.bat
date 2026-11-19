@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Setup AI Lokal
rem Setup AI lokal dari nol: cek laptop -> install Ollama -> download model -> tes.
rem File ini boleh ditaruh di mana saja (mis. Desktop).
rem Semua hasil disimpan ke setup_ai_lokal_log.txt (kirim file ini ke Claude untuk dicek).

set "MODEL=qwen3:4b-instruct"
set "LOG=%~dp0setup_ai_lokal_log.txt"
echo Setup AI lokal - %DATE% %TIME% > "%LOG%"

echo.
echo [0/4] Cek laptop (GPU, Python, disk) ...
echo ===== nvidia-smi ===== >> "%LOG%"
nvidia-smi >> "%LOG%" 2>&1 || echo GAGAL: driver NVIDIA belum ada / bermasalah >> "%LOG%"
echo ===== python ===== >> "%LOG%"
python --version >> "%LOG%" 2>&1 || py --version >> "%LOG%" 2>&1 || echo Python belum terpasang >> "%LOG%"
echo ===== disk (byte kosong) ===== >> "%LOG%"
powershell -NoProfile -Command "Get-PSDrive -PSProvider FileSystem | Select-Object Name,@{n='KosongGB';e={[math]::Round($_.Free/1GB,1)}} | Format-Table -AutoSize | Out-String" >> "%LOG%" 2>&1

echo [1/4] Cek / install Ollama ...
where ollama >nul 2>nul
if errorlevel 1 (
  echo Ollama belum ada, memasang lewat winget ...
  winget install -e --id Ollama.Ollama --accept-source-agreements --accept-package-agreements >> "%LOG%" 2>&1
  set "PATH=%PATH%;%LOCALAPPDATA%\Programs\Ollama"
)
echo ===== ollama --version ===== >> "%LOG%"
ollama --version >> "%LOG%" 2>&1
if errorlevel 1 (
  echo.
  echo Ollama belum terpasang. Pasang manual dari ollama.com/download lalu jalankan file ini lagi.
  echo GAGAL: ollama tidak ditemukan >> "%LOG%"
  goto akhir
)
rem pastikan server Ollama hidup
ollama list >nul 2>nul || (start "" /min ollama serve & timeout /t 5 >nul)

echo [2/4] Download model %MODEL% (sekitar 5 GB, bisa lama) ...
ollama pull %MODEL%
echo ===== ollama list ===== >> "%LOG%"
ollama list >> "%LOG%" 2>&1

echo [3/4] Tes kualitas dan kecepatan ...
echo ===== tes jawaban (--verbose) ===== >> "%LOG%"
ollama run %MODEL% --think=false --verbose "Tulis satu paragraf laporan pengawasan: realisasi minggu ke-7 sebesar 41,784%% dari rencana 33,885%%, deviasi +7,899%%." >> "%LOG%" 2>&1
if errorlevel 1 ollama run %MODEL% --verbose "Tulis satu paragraf laporan pengawasan: realisasi minggu ke-7 sebesar 41,784%% dari rencana 33,885%%, deviasi +7,899%%." >> "%LOG%" 2>&1
echo ===== ollama ps (GPU/CPU) ===== >> "%LOG%"
ollama ps >> "%LOG%" 2>&1

echo [4/4] Tes sambungan dari skill ...
echo ===== ai_lokal.py ===== >> "%LOG%"
if exist "%~dp0scripts\ai_lokal.py" (
  python "%~dp0scripts\ai_lokal.py" ollama %MODEL% >> "%LOG%" 2>&1 || py "%~dp0scripts\ai_lokal.py" ollama %MODEL% >> "%LOG%" 2>&1
) else (
  echo Dilewati: file skill belum ada di folder ini. Setup AI lokal tetap selesai. >> "%LOG%"
  echo     dilewati - file skill belum ada di folder ini, tidak masalah.
)

:akhir
echo.
echo ============================================================
echo Selesai. Hasil tersimpan di:
echo   %LOG%
echo Kirim / tempel isi file itu ke Claude untuk dicek.
echo ============================================================
start "" notepad "%LOG%"
pause
