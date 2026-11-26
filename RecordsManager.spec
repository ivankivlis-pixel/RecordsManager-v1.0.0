# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['C:\\Users\\А\\PycharmProjects\\PythonProject\\main.py'],
    pathex=[],
    binaries=[],
    datas=[('C:\\Users\\А\\PycharmProjects\\PythonProject\\version.txt', '.'), ('C:\\Users\\А\\PycharmProjects\\PythonProject\\template.docx', '.')],
    hiddenimports=['tkinter', 'sqlite3', 'docx'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='RecordsManager',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
