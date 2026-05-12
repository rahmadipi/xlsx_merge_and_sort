@echo off
mode con: cols=52 lines=30
setlocal enabledelayedexpansion
cls

title Merge and Sort Tool v1.0

set "sysDir=%~dp0MergeAndSortTool"
set "CONFIG_FILE=%sysDir%\setting.txt"

if exist "%CONFIG_FILE%" (
    for /f "tokens=1,2 delims==" %%A in (%CONFIG_FILE%) do (
        set "%%A=%%B"
    )
) else (
    echo File setting.txt tidak ditemukan! Menggunakan default...
    echo.
    set "NAMA_HASIL=file_gabungan"
    set "JML_HEADER=1"
    set "ORDER1=5"
    set "ORDER2=1"
)

echo ===================================================
echo    Skrip Otomatis Penggabungan dan Pengurutan 
echo ===================================================
echo.
echo ===================================================
echo [1]  Memulai proses konversi Excel ke CSV...
echo ===================================================
echo.

cscript.exe //nologo "%sysDir%\run_macro.vbs" "%sysDir%\ConvertToCSV.xlsm" "ConvertXLS_to_CSV_From_Script" "%NAMA_HASIL%"

if %errorlevel% neq 0 (
    color 0C
    echo.
    echo ===================================================
    echo     Proses Macro gagal. Konversi dihentikan.
    echo ===================================================
    echo.
    pause
    goto :eof
)

echo.
echo ===================================================
echo [2]  Memulai proses penggabungan file CSV...
echo ===================================================
echo.

set "output_file=%NAMA_HASIL%.csv"

rem Hapus file output jika sudah ada
if exist "%output_file%" del "%output_file%"

rem Ambil nama file pertama yang bukan file output
for /f "delims=" %%f in ('dir /b /a-d-h "*.csv" ^| findstr /i /v /c:"%output_file%"') do (
    set "first_file=%%f"
    goto :process_first
)

color 0C
echo.
echo ===================================================
echo         Tidak ada file CSV yang ditemukan
echo  Pastikan file Excel telah dikonversi dengan benar
echo ===================================================
echo.
pause
goto :eof

:process_first
echo Menggabungkan file...

rem Proses file pertama secara terpisah (dengan header)
type "%first_file%" > "%output_file%"
del "%first_file%"

rem Proses semua file lainnya tanpa header
for %%f in (*.csv) do (
    rem Lewati file pertama dan file output
    if /i not "%%f"=="%first_file%" (
        if /i not "%%f"=="%output_file%" (
            rem mulai dari baris ke 1
            more +%JML_HEADER% "%%f" >> "%output_file%"
            rem hapus csv setelah ditempel ke file output
            del "%%f"
        )
    )
)

echo Penggabungkan selesai...

echo.
echo ===================================================
echo [3]  Mengonversi hasil gabungan ke Excel...
echo ===================================================
echo.

set "output_file2=%NAMA_HASIL%.xlsx"

rem Hapus file output jika sudah ada
if exist "%output_file2%" del "%output_file2%"

cscript.exe //nologo "%sysDir%\run_macro.vbs" "%sysDir%\ConvertToCSV.xlsm" "ConvertFinalCSV_to_XLSX" "%NAMA_HASIL%"

if %errorlevel% neq 0 (
    color 0C
    echo.
    echo ===================================================
    echo     Proses Macro gagal. Konversi dihentikan.
    echo ===================================================
    echo.
    pause
    goto :eof
)

rem Hapus file CSV gabungan
if exist "%output_file%" del "%output_file%"

set "output_file=%output_file2%"

echo.
echo ===================================================
echo [4]  Memulai proses pengurutan data...
echo ===================================================
echo.

cscript.exe //nologo "%sysDir%\sort_code.vbs" "%~dp0%output_file%" "%ORDER1%" "%ORDER2%"

if %errorlevel% neq 0 (
    color 0C
    echo.
    echo ===================================================
    echo       Proses gagal. Pengurutan dihentikan.
    echo ===================================================
    echo.
    pause
    goto :eof
)

cls
echo.
color 0A
echo ===================================================
echo           Proses penggabungan berhasil!
echo    Harap untuk memeriksa file hasil penggabungan
echo ===================================================
echo         *File output: %output_file%
echo ===================================================
echo.
pause