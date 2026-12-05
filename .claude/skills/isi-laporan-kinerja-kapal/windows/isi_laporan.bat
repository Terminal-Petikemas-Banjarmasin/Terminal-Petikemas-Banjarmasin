@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
title Isi Laporan Kinerja Kapal

set "PY="
py -3 --version >nul 2>nul && set "PY=py -3"
if not defined PY (
    python --version >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo Python belum terpasang.
    echo Pasang dari https://www.python.org/downloads/ dan centang "Add python.exe to PATH".
    echo Lihat BACA-SAYA.txt.
    pause
    exit /b 1
)

%PY% -c "import openpyxl, lxml, pypdf, pdfplumber" >nul 2>nul
if errorlevel 1 (
    echo Memasang komponen yang dibutuhkan, hanya sekali, perlu internet...
    %PY% -m pip install --user --disable-pip-version-check openpyxl lxml pypdf pdfplumber
    if errorlevel 1 (
        echo Gagal memasang komponen. Pastikan laptop terhubung ke internet lalu coba lagi.
        pause
        exit /b 1
    )
)

%PY% program\jalankan.py
echo.
pause
