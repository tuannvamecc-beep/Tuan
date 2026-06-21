@echo off
title Build QR ERP v2.1 - dong goi .exe
cd /d "%~dp0"

echo ============================================================
echo   DONG GOI QR ERP v2.1 thanh ban chay doc lap (.exe)
echo   (Chay 1 lan tren may CO Python. Ket qua chay moi noi.)
echo ============================================================
echo.

set "PY=py"
%PY% --version >nul 2>&1 || set "PY=python"
%PY% --version >nul 2>&1 || (echo [LOI] Khong tim thay Python. Cai Python 3.10+ roi chay lai. & pause & exit /b 1)

echo [1/3] Cai PyInstaller + thu vien...
%PY% -m pip install --upgrade pyinstaller fastapi "uvicorn[standard]" jinja2 pandas openpyxl python-multipart requests pyarrow qrcode pillow apscheduler --disable-pip-version-check

echo.
echo [2/3] Dang build (vai phut, vui long doi)...
%PY% -m PyInstaller --noconfirm QR_ERP.spec
if errorlevel 1 ( echo [LOI] Build that bai. & pause & exit /b 1 )

echo.
echo [3/3] Sao chep cloudflared.exe (tunnel) vao ban dong goi...
if exist "cloudflared.exe" copy /Y "cloudflared.exe" "dist\QR_ERP\cloudflared.exe" >nul

echo.
echo ============================================================
echo   XONG! Ban phan phoi nam o:  dist\QR_ERP\
echo.
echo   - Copy CA thu muc "dist\QR_ERP" sang may khac (khong can Python).
echo   - Dat file Excel du an vao:  dist\QR_ERP\projects\
echo   - Chay:  QR_ERP.exe   (mo trinh duyet trang dang nhap)
echo ============================================================
pause
