# -*- mode: python ; coding: utf-8 -*-
#
# Spec de PyInstaller para el Pre-Validador OPS. Modo --onedir (no --onefile):
# evita el patron de auto-extraccion a una carpeta temporal antes de correr,
# que EDR como SentinelOne suele interpretar como comportamiento de "dropper".
#
# Build: pyinstaller pre_validador.spec
# Salida: dist/PreValidadorOPS/ (PreValidadorOPS.exe + dependencias + config.ini)

a = Analysis(
    ['pre-validador.py'],
    pathex=[],
    binaries=[],
    # config.ini queda junto al .exe (no dentro de _internal/) para que
    # TI pueda editarlo sin recompilar.
    datas=[('config.ini', '.')],
    # pyxlsb solo se referencia como string ("engine='pyxlsb'") en
    # validador/carga.py, nunca como "import pyxlsb" -> el analisis estatico
    # de PyInstaller no lo detecta solo. Sin esto, el build funciona con
    # archivos .xlsx de prueba y falla con ModuleNotFoundError la primera
    # vez que un usuario real abre un .xlsb.
    hiddenimports=['pyxlsb'],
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
    name='PreValidadorOPS',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    # UPX desactivado a proposito: un .exe comprimido con UPX y sin
    # metadata de version es un patron clasico de falso positivo para
    # EDR/antivirus (SentinelOne, Qualys).
    upx=False,
    # console=True es obligatorio: escribir() y los input() interactivos
    # (nombre de proceso de respaldo, registro de usuario la primera vez)
    # requieren una consola real.
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    version='version_info.txt',
    # Layout "plano" (sin subcarpeta _internal/): PyInstaller 6.x por defecto
    # mete todo (incluido config.ini via datas) dentro de _internal/, lejos
    # del .exe. contents_directory='.' restaura el layout onedir clasico
    # donde config.ini queda justo al lado del ejecutable, editable a simple
    # vista.
    contents_directory='.',
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='PreValidadorOPS',
)
