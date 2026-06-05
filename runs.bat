@echo off
title Generate SDO Performance
chcp 65001 >nul

echo =====================================================
echo GENERATE REVIEW PERFORMANCE SDO
echo =====================================================
echo.

REM Pindah ke folder tempat BAT berada
cd /d "%~dp0"

set SCRIPT=generate_sdo_performance.py
set RAW_SELLIN=Raw Data Sell IN - 2023-2025 (C0526).csv
set RAW_NOO=Raw Data NOO.csv
set RAW_VISIT=Raw Visit.csv
set SDO_INFO=Data SDO.csv
set OUTPUT=output_sdo_performance.xlsx
set SDO_LIST=daftar_sdo.csv

echo Lokasi:
echo %CD%
echo.

where python
echo.

python --version

if errorlevel 1 (
echo.
echo [ERROR] Python tidak ditemukan.
pause
exit /b 1
)

echo.
echo Mengecek file...

if not exist "%SCRIPT%" echo [ERROR] %SCRIPT% tidak ditemukan
if not exist "%RAW_SELLIN%" echo [ERROR] %RAW_SELLIN% tidak ditemukan
if not exist "%RAW_NOO%" echo [ERROR] %RAW_NOO% tidak ditemukan
if not exist "%RAW_VISIT%" echo [ERROR] %RAW_VISIT% tidak ditemukan
if not exist "%SDO_INFO%" echo [ERROR] %SDO_INFO% tidak ditemukan
if not exist "%SDO_LIST%" echo [ERROR] %SDO_LIST% tidak ditemukan

echo.
echo Menjalankan Python...
echo =====================================================
echo.

python "%SCRIPT%" "%RAW_SELLIN%" "%RAW_NOO%" "%RAW_VISIT%" "%SDO_INFO%" "%OUTPUT%" "%SDO_LIST%"

echo.
echo =====================================================
echo Exit Code = %ERRORLEVEL%
echo =====================================================

if exist "%OUTPUT%" (
echo File berhasil dibuat.
start "" "%OUTPUT%"
) else (
echo File output belum terbentuk.
)

echo.
pause
