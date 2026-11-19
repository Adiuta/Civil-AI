@echo off
rem Buka GUI Laporan Pengawasan (tanpa jendela hitam).
cd /d "%~dp0"
where pythonw >nul 2>nul && (start "" pythonw "%~dp0scripts\gui_laporan.py" & exit /b 0)
where pyw >nul 2>nul && (start "" pyw "%~dp0scripts\gui_laporan.py" & exit /b 0)
python "%~dp0scripts\gui_laporan.py"
if errorlevel 1 pause
