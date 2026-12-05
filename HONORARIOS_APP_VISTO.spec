# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['main.py'],
    pathex=[],
    binaries=[],
    datas=[('honorarios_app/resources', 'honorarios_app/resources'), ('honorarios_app/config/settings.json', 'honorarios_app/config')],
    # Las especialidades se cargan por nombre (importlib) desde specialties/registro.py; PyInstaller no las ve solo.
    # Si se agrega una especialidad nueva hay que agregarla aquí (una prueba lo avisa).
    hiddenimports=[
        'honorarios_app.specialties.nefrologia',
        'honorarios_app.specialties.neumologia',
        'honorarios_app.specialties.neurocirugia',
        'honorarios_app.specialties.pediatria',
        'honorarios_app.specialties.urology',
    ],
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
    [],
    exclude_binaries=True,
    name='HONORARIOS_APP_VISTO',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['honorarios_app\\resources\\icono_visto.ico'],
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='HONORARIOS_APP_VISTO',
)
