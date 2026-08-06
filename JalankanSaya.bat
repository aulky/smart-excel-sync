@echo off
title Automation Copy Excel Sheets
cls

echo ===================================================
echo     AUTOMATION EXCEL SHEET COPIER
echo ===================================================
echo.

set "CONFIG_FILE=%~dp0last_paths.txt"
set "SRC_PATH="
set "DEST_PATH="
set "LAST_SRC="
set "LAST_DEST="

if not "%~1"=="" set "SRC_PATH=%~1"
if not "%~2"=="" set "DEST_PATH=%~2"
if defined SRC_PATH if defined DEST_PATH goto SAVE_AND_RUN

if not exist "%CONFIG_FILE%" goto INPUT_NEW

set /a count=0
for /f "usebackq tokens=* delims=" %%A in ("%CONFIG_FILE%") do (
    call :PARSE_LINE "%%A"
)

if not defined LAST_SRC goto INPUT_NEW
if not defined LAST_DEST goto INPUT_NEW

:MENU_OPTION
echo [PILIHAN PATH EXCEL]
echo 1. Gunakan Path Sebelumnya (Last Path):
echo    Source (File A)      : %LAST_SRC%
echo    Destination (File B) : %LAST_DEST%
echo.
echo 2. Masukkan Path Baru (New Path)
echo.

set "CHOICE="
set /p "CHOICE=Pilih opsi (1/2): "

if "%CHOICE%"=="1" (
    set "SRC_PATH=%LAST_SRC%"
    set "DEST_PATH=%LAST_DEST%"
    goto SAVE_AND_RUN
)

if "%CHOICE%"=="2" goto INPUT_NEW

echo.
echo [ERROR] Pilihan tidak valid! Silakan masukkan 1 atau 2.
echo.
goto MENU_OPTION

:INPUT_NEW
echo.
echo Silakan masukkan path file Excel (bisa drag-and-drop file ke jendela ini):
set /p "SRC_PATH=Masukkan Path Source (File A)      : "
set /p "DEST_PATH=Masukkan Path Destination (File B) : "

if defined SRC_PATH set "SRC_PATH=%SRC_PATH:"=%"
if defined DEST_PATH set "DEST_PATH=%DEST_PATH:"=%"

if not defined SRC_PATH (
    echo.
    echo [ERROR] Path source tidak boleh kosong!
    goto END_PAUSE
)
if not defined DEST_PATH (
    echo.
    echo [ERROR] Path destination tidak boleh kosong!
    goto END_PAUSE
)

:SAVE_AND_RUN
(
    echo %SRC_PATH%
    echo %DEST_PATH%
) > "%CONFIG_FILE%"

echo.
echo Menjalankan VBScript...
echo.

cscript //nologo "%~dp0CopySheets.vbs" "%SRC_PATH%" "%DEST_PATH%"

echo.
if %ERRORLEVEL% EQU 0 (
    echo ===================================================
    echo [STATUS UTAMA] PROSES BERHASIL!
    echo ===================================================
) else (
    echo ===================================================
    echo [STATUS UTAMA] PROSES GAGAL / ERROR! (Exit Code: %ERRORLEVEL%)
    echo ===================================================
)
goto END_PAUSE

:PARSE_LINE
set /a count+=1
if %count%==1 set "LAST_SRC=%~1"
if %count%==2 set "LAST_DEST=%~1"
goto :eof

:END_PAUSE
echo.
echo Tekan sembarang tombol untuk menutup jendela ini...
pause > nul
