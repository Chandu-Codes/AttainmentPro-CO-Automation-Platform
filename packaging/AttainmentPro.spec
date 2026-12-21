# -*- mode: python ; coding: utf-8 -*-
import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_submodules, collect_data_files

ROOT = Path(SPECPATH).parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

hidden = []
hidden += collect_submodules('apps')
hidden += collect_submodules('config')
print(f"Collected {len(hidden)} app/config submodules for AttainmentPro")
hidden += collect_submodules('whitenoise')
hidden += collect_submodules('waitress')
hidden += collect_submodules('openpyxl')
hidden += collect_submodules('django.contrib')
hidden += [
    'sklearn.cluster._kmeans',
    'sklearn.utils._cython_blas',
    'sklearn.neighbors._typedefs',
    'sklearn.neighbors._quad_tree',
    'sklearn.tree._utils',
    'scipy.special._cdflib',
    'threadpoolctl',
    'joblib',
    'sqlite3',
]

datas = [
    (str(ROOT / 'templates'), 'templates'),
    (str(ROOT / 'static'), 'static'),
    (str(ROOT / 'staticfiles'), 'staticfiles'),
    (str(ROOT / 'apps' / 'core' / 'migrations'), 'apps/core/migrations'),
]
datas += collect_data_files('sklearn')

a = Analysis(
    [str(ROOT / 'desktop_launcher.py')],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['tests', 'IPython', 'matplotlib', 'notebook', 'pytest'],
    noarchive=False,
    optimize=0,
)
a.datas = [d for d in a.datas if not str(d[0]).lower().endswith('.sqlite3')]
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AttainmentPro',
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
    icon=str(ROOT / 'packaging' / 'attainmentpro.ico'),
)
