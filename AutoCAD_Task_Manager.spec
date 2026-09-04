# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['src\\autocad_tasks\\main.py'],
    pathex=[],
    binaries=[],
    datas=[('process_layouts.lsp', '.'), ('setup_print.lsp', '.'), ('cleanup_dwg.lsp', '.'), ('overkill_dwg.lsp', '.'), ('audit_dwg.lsp', '.')],
    hiddenimports=[],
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
    name='AutoCAD_Task_Manager',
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
