# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['src\\main.py'],
    pathex=[],
    binaries=[],
    datas=[('resources', 'resources'), ('src\\report_generator\\reports\\scripts\\resources', 'report_generator\\reports\\scripts\\resources'), ('src\\report_generator\\reports\\scripts\\resources_recurring', 'report_generator\\reports\\scripts\\resources_recurring')],
    hiddenimports=['report_generator.reports.scripts.Quote_Report_V1', 'report_generator.reports.scripts.RecurringReports_V0', 'report_generator.reports.scripts.RecurringReports_V0_Customer_Books'],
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
    name='Report Generator',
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
