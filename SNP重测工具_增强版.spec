# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['snp_gui_pro.py'],
    pathex=[],
    binaries=[('tools/7z.exe', 'tools'), ('tools/7z.dll', 'tools')],
    # 图标必须打进包里：窗口图标靠 iconbitmap 读这个 ICO，
    # 不打进去的话 EXE 里就没有资源可读，任务栏只能显示 Tk 默认图标。
    datas=[('app_icon.ico', '.'), ('app_icon.png', '.')],
    hiddenimports=['pandas', 'openpyxl', 'snp_reim_pro'],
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
    name='SNP重测工具_增强版',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['app_icon.ico'],
)
