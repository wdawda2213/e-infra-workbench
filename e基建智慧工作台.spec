# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [
    ('ui', 'ui'),
    ('modules', 'modules'),
    ('models', 'models'),
]
binaries = []
hiddenimports = [
    'clr',
    'websocket',
    'cryptography',
    'openpyxl',
    'docx',
    'onnxruntime',
    'cv2',
    'PIL',
    'psutil',
]
tmp_ret = collect_all('playwright')
datas += tmp_ret[0]
binaries += tmp_ret[1]
hiddenimports += tmp_ret[2]


a = Analysis(
    ['workbench_app.py'],
    pathex=['modules'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'torch',
        'torchvision',
        'torchaudio',
        'transformers',
        'diffusers',
        'accelerate',
        'huggingface_hub',
        'scipy',
        'matplotlib',
        'pandas',
        'numba',
        'llvmlite',
        'librosa',
        'tensorflow',
        'keras',
        'sklearn',
        'PyQt5',
        'PyQt6',
        'PySide6',
        'IPython',
        'jupyter',
        'notebook',
        'pytest',
    ],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='e基建智慧工作台',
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
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='e基建智慧工作台',
)
