# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['C:/Users/Iandme/AppData/Roaming/TRAE SOLO CN/ModularData/ai-agent/work-mode-projects/6ab2a0acd7aa2745d4e136da/校验随机数_总控.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=['压力表校验随机数', '变送器校验随机数', '热电阻校验随机数', '热电偶校验随机数', 'xlrd', 'xlwt', 'xlutils', 'xlutils.copy', 'openpyxl', 'win32com', 'win32com.client', 'docx'],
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
    name='校验随机数_总控',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
