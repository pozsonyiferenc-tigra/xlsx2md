@echo off
chcp 65001 >nul
cd /d "%~dp0"
setlocal enabledelayedexpansion

echo.
echo =====================================================
echo    XLSX -- Markdown konverter
echo =====================================================
echo.

REM Python check
where python >nul 2>nul
if errorlevel 1 (
    echo  [HIBA]  Python nincs telepitve!
    echo          Telepitsd: https://www.python.org/downloads/
    pause
    exit /b 1
)

REM openpyxl check
python -c "import openpyxl" 2>nul
if errorlevel 1 (
    echo  openpyxl csomag telepitese...
    pip install openpyxl
)

REM Path: drag-and-drop argv vagy interaktiv bekeres
if "%~1"=="" (
    echo  Add meg az XLSX fajl eleresi utjat
    echo  Tipp: huzd ra a fajlt erre a .bat-ra a Windows Explorerben.
    set /p INPUT="  XLSX: "
) else (
    set "INPUT=%~1"
)

if "%INPUT%"=="" (
    echo  Nem adtal meg fajlt.
    pause
    exit /b 1
)

if not exist "%INPUT%" (
    echo  [HIBA]  A fajl nem letezik: %INPUT%
    pause
    exit /b 1
)

REM Kihagyando oszlopok (opcionalis)
echo.
echo  Szeretnel oszlopot kihagyni? (pl. egy hosszu belso ID-listat)
echo  Ha nem, csak nyomj ENTER-t. Tobb oszlop eseten vesszovel elvalasztva.
set /p SKIP_RAW="  Kihagyando oszlop(ok): "

REM Per-sheet?
choice /C IN /N /M "  Sheet-enkent kulon MD fajl legyen? (I/N): "
set PERSHEET=%errorlevel%

REM Parancs osszeallitas
set "CMD=python xlsx2md.py "%INPUT%""

if not "%SKIP_RAW%"=="" (
    set "CMD=!CMD! --skip-columns"
    REM Vesszos lista feldolgozas
    for %%S in ("%SKIP_RAW:,=" "%") do (
        set "ARG=%%~S"
        REM Trim szokozok
        for /f "tokens=* delims= " %%A in ("!ARG!") do set "ARG=%%A"
        if not "!ARG!"=="" set "CMD=!CMD! "!ARG!""
    )
)

if "%PERSHEET%"=="1" set "CMD=!CMD! --per-sheet"

echo.
echo  Futtatas...
echo.
!CMD!

echo.
echo =====================================================
pause
endlocal
