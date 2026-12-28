# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['E:\\Work - 2026\\PO Wise Production Report\\PO Wise Report Gen Daily\\gui_app.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=['pandas', 'openpyxl', 'numpy', 'tkinter', 'pathlib', 'queue', 'threading', 'datetime'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['torch', 'torchvision', 'torchaudio', 'pygame', 'matplotlib', 'scipy', 'sympy', 'PIL', 'jupyter', 'notebook', 'IPython', 'jupyter_client', 'jupyter_core', 'jupyter_server', 'jupyterlab', 'nbformat', 'nbconvert', 'nbclassic', 'qtpy', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'wx', 'cairo', 'gtk', 'gtk3', 'pytest', 'scikit-learn', 'sklearn', 'skimage', 'opencv', 'cv2', 'torchvision', 'torchaudio', 'transformers', 'accelerate', 'peft', 'trl', 'datasets', 'tokenizers', 'huggingface_hub', 'safetensors', 'xgboost', 'lightgbm', 'catboost', 'shap', 'optuna', 'ray', 'tensorflow', 'keras', 'flax', 'jax', 'mlx', 'mlx.nn', 'mlx.optimizers', 'mlx.data', 'mlx.core'],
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
    name='PO_Wise_Report_Generator',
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
