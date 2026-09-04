# -*- mode: python ; coding: utf-8 -*-

a = Analysis(
    ['src/autocad_tasks/main.py'],
    pathex=[],
    binaries=[],
    datas=[('*.lsp', '.')],
    hiddenimports=[
        'pythoncom',
        'comtypes',
        'tkinter',
        'autocad_tasks.tasks.task1',
        'autocad_tasks.tasks.task2',
        'autocad_tasks.tasks.task3',
        'autocad_tasks.tasks.task4',
        'autocad_tasks.tasks.task5',
        'autocad_tasks.utils.autocad_utils',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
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
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
