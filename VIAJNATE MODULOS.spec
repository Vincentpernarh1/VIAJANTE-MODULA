# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[('VIAJANTE', 'VIAJANTE'), ('saturacao_realizado', 'saturacao_realizado'), ('VIAJANTE_ENGENHARIA', 'VIAJANTE_ENGENHARIA')],
    hiddenimports=['VIAJANTE.main', 'VIAJANTE.DB', 'saturacao_realizado.main', 'saturacao_realizado.DB', 'VIAJANTE_ENGENHARIA.main', 'VIAJANTE_ENGENHARIA.DB', 'common.bd_path', 'common.update_database.Update_Manager', 'common.update_database.Update_Navigation', 'playwright', 'playwright.sync_api', 'dotenv'],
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
    name='VIAJNATE MODULOS',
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
    icon=['VIAJANTE\\Viajante.ico'],
)
