# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec — đóng gói QR ERP v2.1 thành thư mục chạy độc lập (onedir).
# Build:  py -m PyInstaller --noconfirm QR_ERP.spec
# Kết quả: dist\QR_ERP\  (copy cả thư mục sang máy khác, chạy QR_ERP.exe, KHÔNG cần Python)

from PyInstaller.utils.hooks import collect_all, collect_submodules

# Tài nguyên đóng gói (chỉ đọc): templates + static
datas = [('templates', 'templates'), ('static', 'static')]
binaries = []
hiddenimports = []

# uvicorn nạp nhiều submodule động → phải khai báo
hiddenimports += collect_submodules('uvicorn')
hiddenimports += [
    'anyio', 'sniffio', 'h11', 'click',
    'openpyxl', 'qrcode', 'PIL', 'pandas', 'jinja2', 'multipart',
    'email.mime.text', 'email.mime.multipart',
]

# Các gói có binary/dữ liệu riêng → gom đầy đủ (an toàn)
for _pkg in ('apscheduler', 'pyarrow'):
    try:
        _d, _b, _h = collect_all(_pkg)
        datas += _d; binaries += _b; hiddenimports += _h
    except Exception:
        pass

a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['tkinter', 'matplotlib', 'PyQt5', 'PySide2'],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='QR_ERP',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,          # giữ cửa sổ console để xem log + địa chỉ tunnel
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='QR_ERP',
)
