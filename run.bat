@echo off
title QR ERP v2.1
cd /d "%~dp0"

echo ============================================
echo   QR ERP v2.1 - Xuat Nhap Hang Hoa
echo ============================================
echo.

REM -- Tim Python --
set PY=
python  --version >nul 2>&1 && set PY=python  && goto :found
py      --version >nul 2>&1 && set PY=py      && goto :found
python3 --version >nul 2>&1 && set PY=python3 && goto :found

for %%P in (
  "%LocalAppData%\Programs\Python\Python313\python.exe"
  "%LocalAppData%\Programs\Python\Python312\python.exe"
  "%LocalAppData%\Programs\Python\Python311\python.exe"
  "%LocalAppData%\Programs\Python\Python310\python.exe"
  "C:\Python313\python.exe"
  "C:\Python312\python.exe"
  "C:\Python311\python.exe"
  "C:\Python310\python.exe"
  "%ProgramFiles%\Python313\python.exe"
  "%ProgramFiles%\Python312\python.exe"
) do (if exist %%P set PY=%%P && goto :found)

echo [LOI] Khong tim thay Python 3.10+
echo Cai tai: https://www.python.org/downloads/
echo Khi cai tick: [x] Add Python to PATH
pause & exit /b 1

:found
echo [OK] %PY%
%PY% --version
echo.

REM -- Cai thu vien --
echo [Setup] Installing dependencies...
%PY% -m pip install fastapi uvicorn[standard] python-multipart pandas openpyxl jinja2 requests pyarrow qrcode[pil] pillow apscheduler --quiet --disable-pip-version-check
if errorlevel 1 (
  %PY% -m pip install fastapi uvicorn python-multipart pandas openpyxl jinja2 requests pyarrow qrcode pillow apscheduler --user --quiet
)
echo [OK] Dependencies ready.
echo.

REM -- Kiem tra thu muc projects --
if not exist "projects\" mkdir projects
if not exist "projects\backup\" mkdir projects\backup
if not exist "projects\deleted_backup\" mkdir projects\deleted_backup
if not exist "qr_output\" mkdir qr_output
if not exist "parquet\" mkdir parquet
if not exist "db\" mkdir db
if not exist "static\data\" mkdir static\data

REM -- Xoa tunnel cu --
if exist tunnel_url.txt del tunnel_url.txt

REM -- Khoi dong --
echo [Info] Dat file Excel vao thu muc: projects\
echo [Info] Vi du: projects\A290.xlsx, projects\A291.xlsx
echo.
echo [Server] Starting at http://localhost:8000/dashboard
echo [Server] Browser will open automatically.
echo.
echo Press Ctrl+C to stop.
echo ============================================
echo.

%PY% main.py

echo.
echo [Done] Server stopped.
pause >nul
